"""メイン画面（app/ui/main_window.py）の印刷: 押してから終わるまでを、本物の JobExecutor で通す。

偽物は 4 つの backend だけ。どのファイルが、どのプリンターへ、何部・どの設定で渡ったかを確かめる。
"""

import threading
import time
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.controller.excel_orientation_analyzer import ExcelOrientationResult
from app.controller.job_executor import JobExecutor
from app.i18n import set_language
from app.model.print_job import JobStatus
from app.ui import main_window
from app.ui.excel_orientation_dialog import ExcelOrientationDialog
from app.ui.log_summary_dialog import LogSummaryDialog
from app.ui.progress_dialog import ProgressDialog
from tests.support import wait_until
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, MainWindowTestCase, No, Printed, Yes

WAITING, SUCCESS, FAILED, CANCELLED = (
    JobStatus.WAITING,
    JobStatus.SUCCESS,
    JobStatus.FAILED,
    JobStatus.CANCELLED,
)


class PrintingTestCase(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.context.settings.pdf_warn_if_clip = False
        # 失敗のお知らせ。[詳細ログを開く] を押すときだけ、テストが差し替える。
        self.failure_notices: list[str] = []
        self.answer(QtWidgets.QMessageBox, lambda box: self.failure_notices.append(box.text()))

    def open_with(self, *paths: str) -> None:
        self.manager.add_files([f"C:/{path}" for path in paths])
        self.open_window()

    def start(self) -> None:
        self.window.start_print_action.trigger()

    def print_all(self) -> None:
        self.start()
        self.wait_for_printing()

    def progress(self) -> ProgressDialog:
        return self.window.findChildren(ProgressDialog)[-1]

    def may_close(self) -> bool:
        """Windows が「閉じてよいか」と聞いてきたときの答え。

        本物の呼びかけは、画面なしのテストには届かない。つないであることだけを見て、通しでは e2e が確かめる。
        """
        asked = QtCore.SIGNAL("commitDataRequest(QSessionManager&)")
        self.assertEqual(QtWidgets.QApplication.instance().receivers(asked), 1)
        session = mock.Mock(spec=["cancel"])
        self.window._on_asked_to_close(session)
        return not session.cancel.called


class PrintingEverythingTest(PrintingTestCase):
    def test_each_file_reaches_its_printer_with_the_settings_on_the_screen(self):
        """このアプリの約束そのもの。順番・プリンター・部数・両面・用紙のどれが違っても、紙が無駄になる。"""
        self.context.update_rule(".xlsx", SLIPS)
        self.open_with("a.pdf", "b.docx", "c.xlsx", "d.pptx")
        self.panel.copies_spin.setValue(3)
        self.pick(self.panel.duplex_combo, "長辺とじ")
        self.pick(self.panel.paper_combo, "A3")
        self.manager.set_job_printer(self.job("b.docx").id, COLOR)
        self.print_all()

        self.assertEqual(
            self.backends.printed,
            [
                Printed("a.pdf", "PdfBackend", DEFAULT, 3, "長辺とじ", "A3"),
                Printed("b.docx", "WordBackend", COLOR, 3, "長辺とじ", "A3"),
                Printed("c.xlsx", "ExcelBackend", SLIPS, 3, "長辺とじ", "A3"),
                Printed("d.pptx", "PptBackend", DEFAULT, 3, "長辺とじ", "A3"),
            ],
        )
        self.assertEqual(set(self.statuses().values()), {SUCCESS})
        self.assertEqual(self.window.statusBar().currentMessage(), "ジョブ数: 4 | 完了: 4 | 失敗: 0")

    def test_unticked_files_are_not_printed(self):
        """チェックを外したものが出てしまうと、外した意味が無い。"""
        self.open_with("a.pdf", "b.pdf", "c.pdf")
        self.manager.set_job_enabled(self.job("b.pdf").id, False)
        self.print_all()
        self.assertEqual(self.backends.files(), ["a.pdf", "c.pdf"])
        self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.pdf": WAITING, "c.pdf": SUCCESS})

    def test_there_is_a_message_when_nothing_can_be_printed(self):
        """押しても何も起きない、で終わらせない。"""
        self.open_window()
        self.start()
        self.manager.add_files(["C:/a.pdf"])
        self.manager.set_job_enabled(self.job("a.pdf").id, False)
        self.start()
        self.assertEqual(
            [text for _kind, text in self.messages],
            ["印刷するファイルがありません。", "印刷するチェックが入ったファイルがありません。"],
        )
        self.assertEqual(self.executors, [])

    def test_the_window_can_be_used_again_afterwards(self):
        """1 回印刷したら画面が固まったまま、だと、毎回アプリを開き直すことになる。"""
        self.open_with("a.pdf")
        self.print_all()
        for part in (self.files, self.panel, self.window.command_bar, self.window.menuBar(), self.window.preview_panel):
            self.assertTrue(part.isEnabled())
        self.process_events()
        self.assertFalse(self.progress().isVisible(), "閉じないと、後ろの画面が押せない")
        self.print_all()
        self.assertEqual(self.backends.files(), ["a.pdf", "a.pdf"])

    def test_the_result_of_the_last_run_is_cleared_when_printing_again(self):
        """前の「失敗」が残ったままだと、今回も失敗したように見える。"""
        self.open_with("a.pdf", "b.pdf")
        self.backends.failures["b.pdf"] = "だめ"
        self.print_all()
        self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.pdf": FAILED})
        self.manager.set_job_enabled(self.job("b.pdf").id, False)
        self.print_all()
        self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.pdf": WAITING})
        self.assertEqual(self.job("b.pdf").message, "")

    def test_the_printing_thread_has_ended_before_it_is_let_go(self):
        """動いているスレッドを手放すと、Qt はアプリごと落とす。印刷が終わったところで、一覧も結果も消える。"""
        run = JobExecutor.run

        def slow_to_return(executor):
            run(executor)
            time.sleep(0.1)

        self.patch(JobExecutor, "run", slow_to_return)
        self.open_with("a.pdf")
        self.print_all()
        self.assertFalse(self.executors[0].isRunning())


class PrintingTheSelectionTest(PrintingTestCase):
    def test_only_the_selected_rows_are_printed(self):
        """1 枚だけ刷り直したいときに、全部が出てくると取り返しがつかない。"""
        self.open_with("a.pdf", "b.pdf", "c.pdf")
        self.manager.set_job_status(self.job("a.pdf").id, SUCCESS, "")
        self.select("c.pdf", "b.pdf")
        self.window.print_selected_action.trigger()
        self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["b.pdf", "c.pdf"], "出てくる順は一覧の順")
        self.assertEqual(self.statuses()["a.pdf"], SUCCESS, "選んでいない行の結果は、そのまま")

    def test_what_was_printed_does_not_come_out_again_with_the_next_row(self):
        """刷った行が選ばれたままだと、次の行をクリックして押しただけで、前の請求書の 2 枚目が出る。"""
        self.open_with("a.pdf", "b.pdf", "c.pdf")
        for name in ("a.pdf", "c.pdf"):
            self.click(name)
            self.window.print_selected_action.trigger()
            self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["a.pdf", "c.pdf"])

    def test_a_row_picked_before_printing_everything_does_not_come_out_again(self):
        """プレビューのために選んであった行も同じ。全部を刷ったあとの「選択印刷」に、混ざって出る。"""
        self.open_with("a.pdf", "b.pdf")
        self.click("a.pdf")
        self.print_all()
        self.click("b.pdf")
        self.window.print_selected_action.trigger()
        self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["a.pdf", "b.pdf", "b.pdf"])

    def test_an_empty_selection_is_explained(self):
        """選び忘れたときに、全部を印刷したり黙ったりしない。"""
        self.open_with("a.pdf")
        self.files.print_selected_requested.emit([])
        self.assertEqual(self.messages, [("information", "選択された行がありません。")])
        self.assertEqual(self.executors, [])


class WhilePrintingTest(PrintingTestCase):
    def setUp(self):
        super().setUp()
        self.open_with("a.pdf", "b.pdf", "c.pdf")
        self.backends.block_on = "b.pdf"

    def start_and_stop_at_b(self) -> None:
        self.start()
        wait_until(lambda: self.backends.blocked.is_set() and self.progress().progress_bar.value() == 1)

    def finish(self) -> None:
        self.backends.release.set()
        self.wait_for_printing()

    def test_the_progress_says_which_file_and_how_many(self):
        """100 件流している途中で、今どこまで出たのかが分かる。"""
        self.start_and_stop_at_b()
        wait_until(lambda: "b.pdf" in self.progress().status_label.text())
        self.assertTrue(self.progress().isVisible())
        self.assertEqual(self.progress().progress_bar.maximum(), 3)
        self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.pdf": JobStatus.PRINTING, "c.pdf": WAITING})
        self.finish()
        self.assertEqual(self.progress().progress_bar.value(), 3)
        self.assertEqual(self.progress().status_label.text(), "完了しました")

    def test_a_request_to_close_does_not_cut_the_printing_short(self):
        """「閉じてよい」と答えると、［印刷中］の窓が × と同じに閉じられて、残りのファイルが出ない。"""
        self.assertTrue(self.may_close())
        self.start_and_stop_at_b()
        self.assertFalse(self.may_close())
        self.finish()
        self.assertTrue(self.may_close(), "いつまでも断ると、更新も入らず、パソコンも切れない")

    def test_after_cancel_the_pc_can_be_switched_off(self):
        """見えない Word がパスワードを聞いて止まると、［キャンセル］を押しても終わらない。断り続けると、帰れない。"""
        self.start_and_stop_at_b()
        QtTest.QTest.mouseClick(self.progress().cancel_button, QtCore.Qt.LeftButton)
        self.assertTrue(self.may_close())
        self.finish()

    def test_when_the_pc_goes_off_the_file_being_sent_is_waited_for(self):
        """Word と Excel は、既定のプリンターを借りることがある。返す前に消えると、次の日も、伝票プリンターのまま。"""
        self.window._on_quitting()  # 印刷していなければ、何も待たない
        self.start_and_stop_at_b()
        self.assertEqual(QtWidgets.QApplication.instance().receivers(QtCore.SIGNAL("aboutToQuit()")), 1)
        threading.Timer(0.2, self.backends.release.set).start()
        self.window._on_quitting()
        self.assertFalse(self.executors[0].isRunning())
        self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["a.pdf", "b.pdf"], "残りは、送り始めない")

    def test_a_file_that_hangs_does_not_hold_up_the_pc(self):
        """見えない Word が何かを聞いて止まっている。待ち切ろうとすると、Windows に「応答していません」と言われる。

        その Word のために借りた既定のプリンターは、戻してから消える。
        """
        put_back = self.patch(main_window, "put_default_printer_back")
        self.start_and_stop_at_b()
        self.assertLess(main_window._LAST_FILE_MS, 5000)
        self.patch(main_window, "_LAST_FILE_MS", 50)
        self.window._on_quitting()
        self.assertTrue(self.executors[0].isRunning())
        put_back.assert_called_once_with()
        self.finish()

    def test_nothing_can_be_changed_or_started_twice(self):
        """印刷中に一覧や設定を触れると、途中から違う設定で出る。二重に始まれば、二重に出る。"""
        self.start_and_stop_at_b()
        for part in (self.files, self.panel, self.window.command_bar, self.window.menuBar()):
            self.assertFalse(part.isEnabled())
        self.assertFalse(self.window.delete_action.isEnabled())
        self.assertFalse(self.window.print_selected_action.isEnabled())
        self.assertFalse(self.window.retry_failed_action.isEnabled())
        self.window._on_start_printing()
        self.window._on_print_selected([self.job("a.pdf").id])
        self.window._on_retry_failed()
        self.finish()
        self.assertEqual(len(self.executors), 1)
        self.assertEqual(self.backends.files(), ["a.pdf", "b.pdf", "c.pdf"])

    def test_the_window_refuses_to_close(self):
        """途中で閉じると、残りが黙って印刷されない。"""
        self.start_and_stop_at_b()
        self.assertFalse(self.window.close())
        self.assertTrue(self.window.isVisible())
        self.assertEqual(self.messages, [("information", "印刷中です。完了を待つか、キャンセルしてください。")])
        self.finish()
        self.assertTrue(self.window.close())

    def test_cancel_stops_before_the_next_file(self):
        """間違いに気づいて止めたのに、残りが出続けると、紙も時間も無駄になる。"""
        self.start_and_stop_at_b()
        QtTest.QTest.mouseClick(self.progress().cancel_button, QtCore.Qt.LeftButton)
        self.finish()
        self.assertEqual(self.backends.files(), ["a.pdf", "b.pdf"])
        self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.pdf": SUCCESS, "c.pdf": CANCELLED})
        self.assertEqual(self.progress().status_label.text(), "キャンセルしました")
        self.assertTrue(self.files.isEnabled())


class FailuresTest(PrintingTestCase):
    def setUp(self):
        super().setUp()
        self.open_with("a.pdf", "b.docx", "c.pdf")
        self.backends.failures["b.docx"] = "ファイルが見つかりません。\nC:/b.docx"

    def test_a_failure_is_shown_and_the_rest_still_prints(self):
        """1 件の失敗で残りが止まると、朝に流したものが昼まで出ない。どれが・なぜ失敗したかも要る。"""
        with self.assertLogs(self.log, "ERROR") as logged:
            self.print_all()
        self.assertIn("C:/b.docx", logged.records[0].exc_text or str(logged.records[0].exc_info[1]))
        self.assertEqual(self.backends.files(), ["a.pdf", "c.pdf"])
        self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.docx": FAILED, "c.pdf": SUCCESS})
        [notice] = self.failure_notices
        self.assertEqual(notice, "b.docx\nファイルが見つかりません。\n\nC:/b.docx", "同じ文を 2 度は言わない")
        self.assertEqual(self.window.statusBar().currentMessage(), "ジョブ数: 3 | 完了: 2 | 失敗: 1")
        self.assertTrue(self.window.retry_failed_action.isEnabled())

    def test_retry_prints_only_what_failed(self):
        """出たものまでもう一度出すと、同じ書類が 2 部になる。"""
        self.manager.set_job_printer(self.job("b.docx").id, COLOR)
        self.assertFalse(self.window.retry_failed_action.isEnabled())
        self.print_all()
        self.backends.failures.clear()
        self.backends.printed.clear()
        self.window.retry_failed_action.trigger()
        self.wait_for_printing()
        self.assertEqual([(one.file, one.printer) for one in self.backends.printed], [("b.docx", COLOR)])
        self.assertEqual(set(self.statuses().values()), {SUCCESS})
        self.assertFalse(self.window.retry_failed_action.isEnabled())

    def test_retry_without_a_failure_says_so(self):
        """失敗が無いのに押されても、何も印刷しない。"""
        self.window._on_retry_failed()
        self.assertEqual(self.messages, [("information", "失敗した印刷はありません。")])
        self.assertEqual(self.executors, [])

    def test_the_log_can_be_opened_from_the_failure(self):
        """問い合わせのときに、ログの場所を探させない。ほかのボタンでは開かない。"""
        opened = self.patch(QtGui.QDesktopServices, "openUrl")

        def escape(box):
            box.show()
            QtTest.QTest.keyClick(box, QtCore.Qt.Key_Escape)
            self.assertFalse(box.isVisible(), "読むだけの人は、Esc や × で閉じる")

        self.answer(QtWidgets.QMessageBox, escape)
        self.print_all()
        opened.assert_not_called()

        def open_log(box):
            [button] = [button for button in box.buttons() if button.text() == "詳細ログを開く"]
            button.click()

        self.answer(QtWidgets.QMessageBox, open_log)
        self.print_all()
        [call] = opened.call_args_list
        self.assertEqual(Path(call.args[0].toLocalFile()), self.context.log_path)

    def test_a_failure_that_nobody_has_read_keeps_the_app_open(self):
        """席を外しているあいだに会社が新しい版を入れると、知らせごと消えて、出ていない書類があることに気づけない。"""
        answers = []

        def away(_box):
            wait_until(lambda: self.window._executor is None)
            answers.append(self.may_close())

        self.answer(QtWidgets.QMessageBox, away)
        self.print_all()
        self.assertEqual(answers, [False])
        self.assertTrue(self.may_close())

    def test_a_failure_of_a_file_no_longer_listed_is_still_told(self):
        """理由も名前も分からなくても、「失敗した」ことだけは伝える。"""
        self.window._on_job_failed("もう無い")
        self.assertEqual(self.failure_notices, ["-\n印刷に失敗しました。"])

    def test_many_failures_open_one_window_at_a_time(self):
        """プリンターが止まっていると全部が失敗する。その数だけ窓が重なると、閉じきれないうえに、百数十件でアプリごと落ちる。"""
        open_now, most, summaries = [], [], []

        def read_while_the_rest_fails(box):
            open_now.append(box.text())
            wait_until(lambda: self.window._executor is None)
            most.append(len(open_now))
            open_now.pop()

        def read_summary(dialog):
            summaries.append([dialog.table.item(row, 0).text() for row in range(dialog.table.rowCount())])

        self.answer(QtWidgets.QMessageBox, read_while_the_rest_fails)
        self.answer(LogSummaryDialog, read_summary)
        for name in ("a.pdf", "c.pdf"):
            self.backends.failures[name] = "プリンターがオフラインです。"
        self.print_all()
        self.assertEqual(most, [1])
        self.assertEqual(summaries, [["a.pdf", "b.docx", "c.pdf"]], "残りは、最後にまとめて 1 つの表で")

    def test_a_failed_file_that_was_unticked_is_still_known_to_have_failed(self):
        """壊れた 1 件のチェックを外して残りを再印刷すると、その失敗と理由が消え、出ていないことに誰も気付けない。"""
        self.manager.set_job_status(self.job("a.pdf").id, FAILED, "紙づまり")
        self.manager.set_job_status(self.job("b.docx").id, FAILED, "紙づまり")
        self.manager.set_job_enabled(self.job("a.pdf").id, False)
        self.backends.failures.clear()
        self.window.retry_failed_action.trigger()
        self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["b.docx"])
        self.assertEqual((self.job("a.pdf").status, self.job("a.pdf").message), (FAILED, "紙づまり"))
        self.assertFalse(self.window.retry_failed_action.isEnabled(), "押せるのに「失敗した印刷はない」と言われる")
        listed = []
        self.answer(LogSummaryDialog, lambda dialog: listed.append(dialog.table.item(0, 0).text()))
        self.window.log_summary_action.trigger()
        self.assertEqual(listed, ["a.pdf"])


GONE = "外したプリンター"


class FakeQPrinter:
    """余白（印字できない縁）の幅だけを答える QPrinter。"""

    HighResolution = main_window.QtPrintSupport.QPrinter.HighResolution
    DevicePixel = main_window.QtPrintSupport.QPrinter.DevicePixel
    margins: dict[str, int] = {}
    asked: list["FakeQPrinter"] = []

    def __init__(self, _mode) -> None:
        self._name = self._size = ""
        self.asked.append(self)

    def setPrinterName(self, name: str) -> None:
        self._name = DEFAULT if name == GONE else name  # 本物の Qt は、もう無い名前を無視して、既定のままにする

    def printerName(self) -> str:
        return self._name

    def setPageSize(self, size: QtGui.QPageSize) -> bool:
        self._size = size.key()
        return True

    def described(self) -> tuple[str, str]:
        return self._name, self._size

    def paperRect(self, _unit) -> QtCore.QRectF:
        return QtCore.QRectF(0, 0, 0, 0) if self._name not in self.margins else QtCore.QRectF(0, 0, 1000, 1400)

    def pageRect(self, _unit) -> QtCore.QRectF:
        margin = self.margins.get(self._name)
        return QtCore.QRectF() if margin is None else QtCore.QRectF(margin, 0, 1000 - margin, 1400)


class ClippingWarningTest(PrintingTestCase):
    """原寸の PDF を余白のあるプリンターへ出すと、端が欠ける。その前に聞く。"""

    def setUp(self):
        super().setUp()
        self.context.settings.pdf_warn_if_clip = True
        self.context.settings.pdf_scale_mode = "none"
        self.patch(FakeQPrinter, "margins", {DEFAULT: 40, SLIPS: 0, COLOR: 2})
        self.patch(FakeQPrinter, "asked", [])
        self.patch(main_window.QtPrintSupport, "QPrinter", FakeQPrinter)
        no_own_papers = SimpleNamespace(supportedPageSizes=lambda: [])
        self.patch(main_window.QtPrintSupport, "QPrinterInfo", lambda _printer: no_own_papers)

    WARNING = (
        "warning",
        "印字可能領域が小さいため、PDFが見切れる可能性があります。\nこのまま印刷しますか？",
    )

    def test_no_prints_nothing(self):
        """「いいえ」と答えたのに出てしまっては、聞いた意味が無い。画面も元に戻る。"""
        self.open_with("a.pdf")
        self.reply = No
        self.start()
        self.assertEqual(self.messages, [self.WARNING])
        self.assertEqual(self.executors, [])
        self.assertTrue(self.files.isEnabled())
        self.assertTrue(self.panel.isEnabled())

    def test_no_keeps_the_rows_selected(self):
        """「いいえ」のあとは、大きさを直して、同じ行を刷る。何十件も選び直しにしない。"""
        self.open_with("a.pdf", "b.pdf")
        self.reply = No
        self.click("a.pdf")
        self.window.print_selected_action.trigger()
        self.assertEqual((self.messages, self.executors), ([self.WARNING], []))
        self.assertEqual(self.files.selected_job_ids(), [self.job("a.pdf").id])

    def test_yes_prints_as_asked(self):
        """承知のうえなら、原寸のまま出す。聞くのは 1 回だけ。"""
        self.open_with("a.pdf", "b.pdf")
        self.reply = Yes
        self.print_all()
        self.assertEqual(self.messages, [self.WARNING])
        self.assertEqual(self.backends.files(), ["a.pdf", "b.pdf"])
        self.assertEqual(self.backends.pdf_options["a.pdf"].scale_mode, "none")

    def test_the_margins_of_the_printer_and_paper_of_each_file_are_checked(self):
        """既定のプリンターの余白で判断すると、欠ける出力先を見逃す。"""
        self.context.settings.paper_size = "A3"
        self.open_with("a.pdf", "b.pdf")
        self.manager.set_job_printer(self.job("a.pdf").id, SLIPS)
        self.reply = No
        self.start()
        self.assertEqual([one.described() for one in FakeQPrinter.asked], [(SLIPS, "A3"), (DEFAULT, "A3")])
        self.assertEqual(self.messages, [self.WARNING])

    def test_there_is_no_question_when_nothing_can_be_cut_off(self):
        """欠けない印刷のたびに聞かれると、本当に欠けるときも読まずに「はい」を押すようになる。"""
        self.open_with("a.pdf", "b.docx")
        for name, change in (
            ("縁なしのプリンター", lambda: self.manager.set_job_printer(self.job("a.pdf").id, SLIPS)),
            ("誤差くらいの余白", lambda: self.manager.set_job_printer(self.job("a.pdf").id, COLOR)),
            ("寸法の分からないプリンター", lambda: self.manager.set_job_printer(self.job("a.pdf").id, "不明")),
            ("もう無いプリンター（刷るときに断る）", lambda: self.manager.set_job_printer(self.job("a.pdf").id, GONE)),
            ("このファイルは縮小する", lambda: self.fit("a.pdf")),
            ("PDF が無い", lambda: self.manager.set_job_enabled(self.job("a.pdf").id, False)),
        ):
            with self.subTest(name):
                change()
                self.print_all()
                self.assertEqual(self.messages, [])

    def fit(self, name: str) -> None:
        self.manager.apply_rules(force=True)
        self.job(name).pdf_scale_mode = "fit"

    def test_the_warning_can_be_turned_off(self):
        """「見切れ警告を表示」を外した人には、聞かない。"""
        self.open_with("a.pdf")
        self.panel.pdf_warn_clip_check.setChecked(False)
        self.print_all()
        self.assertEqual(self.messages, [])
        self.assertEqual(self.backends.files(), ["a.pdf"])

    def test_a_file_without_a_printer_is_checked_against_the_default(self):
        """プリンターの指定が無いものは既定のプリンターから出るので、そちらの余白で決める。"""
        self.open_with("a.pdf")
        self.job("a.pdf").printer_name = ""
        self.reply = No
        self.assertFalse(self.window._confirm_pdf_clipping(self.manager.jobs()))
        self.assertEqual([one.described() for one in FakeQPrinter.asked], [(DEFAULT, "")])
        self.win32print.default = ""
        self.assertFalse(self.window._printer_has_margins("", ""))

    def test_no_keeps_the_results_of_the_last_run(self):
        """「いいえ」は「何もしなかった」。失敗の印と理由が消えると、再印刷のボタンも押せず、どれが出ていないか分からない。"""
        self.open_with("a.pdf", "b.pdf")
        self.manager.set_job_status(self.job("a.pdf").id, SUCCESS, "")
        self.manager.set_job_status(self.job("b.pdf").id, FAILED, "紙づまり")
        self.reply = No
        for name in ("retry_failed_action", "start_print_action", "print_selected_action"):
            with self.subTest(name):
                self.messages.clear()
                self.select("b.pdf")
                getattr(self.window, name).trigger()
                self.assertEqual(self.messages, [self.WARNING])
                self.assertEqual(self.statuses(), {"a.pdf": SUCCESS, "b.pdf": FAILED})
                self.assertEqual(self.job("b.pdf").message, "紙づまり")
                self.assertTrue(self.window.retry_failed_action.isEnabled())
                self.assertTrue(self.files.isEnabled())

    def test_the_question_comes_after_the_orientation_check_too(self):
        """Excel が混ざっているときだけ聞き忘れると、端の欠けた PDF がそのまま出る。"""
        self.context.settings.excel_orientation_mode = "ask"
        self.patch(main_window, "ExcelOrientationAnalyzer", FakeAnalyzer)
        self.open_with("a.pdf", "b.xlsx")
        self.reply = No
        self.start()
        self.assertEqual(self.messages, [])
        self.window._orientation_analyzer.finish({"b.xlsx": ""})
        self.process_events()
        self.assertEqual(self.messages, [self.WARNING])
        self.assertEqual(self.executors, [])
        self.assertTrue(self.files.isEnabled())


class FakeAnalyzer(QtCore.QObject):
    """Excel を開かない ExcelOrientationAnalyzer。結果は、テストがシグナルで送る。"""

    completed = QtCore.Signal(list)
    failed = QtCore.Signal(str)

    def __init__(self, jobs) -> None:
        super().__init__()
        self.jobs = jobs
        self.running = False

    def start(self) -> None:
        self.running = True

    def isRunning(self) -> bool:
        return self.running

    def wait(self) -> None:
        if self.running:
            raise AssertionError("the window would freeze until Excel has finished")

    def finish(self, recommendations: dict[str, str]) -> None:
        self.running = False
        results = [ExcelOrientationResult(job.id, job.file_name, recommendations[job.file_name]) for job in self.jobs]
        self.completed.emit(results)

    def fail(self, message: str) -> None:
        self.running = False
        self.failed.emit(message)


class AskingTheOrientationTest(PrintingTestCase):
    """「Excel の向き: 確認してから」。"""

    def setUp(self):
        super().setUp()
        self.context.settings.excel_orientation_mode = "ask"
        self.analyzers: list[FakeAnalyzer] = []

        def make(jobs):
            self.analyzers.append(FakeAnalyzer(jobs))
            return self.analyzers[-1]

        self.patch(main_window, "ExcelOrientationAnalyzer", make)

    def analyzer(self) -> FakeAnalyzer:
        [only] = self.analyzers
        return only

    def checking(self) -> bool:
        return any(one.isVisible() for one in self.window.findChildren(QtWidgets.QProgressDialog))

    def test_the_answer_decides_which_workbooks_are_turned(self):
        """印を外したものまで向きが変わると、縦のつもりの表が横で出る。"""
        self.open_with("a.pdf", "横.xlsx", "縦.xlsx", "外.xlsx")
        self.manager.set_job_enabled(self.job("外.xlsx").id, False)
        self.job("縦.xlsx").excel_auto_orientation = True

        def untick_the_second(dialog):
            dialog.table.item(1, 3).setCheckState(QtCore.Qt.Unchecked)
            dialog.accept()

        self.answer(ExcelOrientationDialog, untick_the_second)
        self.start()
        self.assertTrue(self.checking())
        self.assertEqual([job.file_name for job in self.analyzer().jobs], ["横.xlsx", "縦.xlsx"])
        self.assertEqual(self.executors, [], "答えを聞く前に刷り始めない")

        self.analyzer().finish({"横.xlsx": "landscape", "縦.xlsx": "portrait"})
        self.wait_for_printing()
        self.assertFalse(self.checking())
        self.assertEqual(self.backends.files(), ["a.pdf", "横.xlsx", "縦.xlsx"])
        self.assertTrue(self.job("横.xlsx").excel_auto_orientation)
        self.assertFalse(self.job("縦.xlsx").excel_auto_orientation)

    def test_the_advice_is_given_in_the_language_of_the_screen(self):
        """英語の画面に「横向き」と出ても、読めない人は、どちらを選べばよいか分からない。"""
        self.open_with("横.xlsx", "縦.xlsx")
        set_language("en")
        shown = []

        def read(dialog):
            table = dialog.table
            shown.extend(table.item(row, column).text() for row in range(2) for column in (1, 2))
            dialog.reject()

        self.answer(ExcelOrientationDialog, read)
        self.start()
        self.analyzer().finish({"横.xlsx": "landscape", "縦.xlsx": "portrait"})
        self.process_events()
        wide, tall = "The table is wider than it is tall", "The table is not wider than it is tall"
        self.assertEqual(shown, ["Landscape", wide, "Portrait", tall])

    def test_cancelling_the_question_prints_nothing(self):
        """やめたのに PDF だけ出る、も含めて、何も出ない。"""
        self.open_with("a.pdf", "横.xlsx")
        self.answer(ExcelOrientationDialog, lambda dialog: dialog.reject())
        self.start()
        self.analyzer().finish({"横.xlsx": "landscape"})
        self.process_events()
        self.assertEqual(len(self.asked), 1)
        self.assertEqual(self.executors, [])
        self.assertTrue(self.files.isEnabled())

    def test_a_selection_is_asked_about_too_and_only_it_is_printed(self):
        """「選択印刷」でも同じように聞き、聞いたあとに全部を刷り始めない。"""
        self.open_with("a.xlsx", "b.xlsx")
        self.answer(ExcelOrientationDialog, lambda dialog: dialog.accept())
        self.select("b.xlsx")
        self.window.print_selected_action.trigger()
        self.analyzer().finish({"b.xlsx": "landscape"})
        self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["b.xlsx"])

    def test_workbooks_that_cannot_be_judged_are_printed_without_a_question(self):
        """中身の無い質問を出さない。印刷は止めない。"""
        self.open_with("a.xlsx")
        self.start()
        self.analyzer().finish({"a.xlsx": ""})
        self.wait_for_printing()
        self.assertEqual(self.asked, [])
        self.assertEqual(self.backends.files(), ["a.xlsx"])

    def test_printing_goes_on_when_the_check_itself_fails(self):
        """向きを調べられなかっただけで、印刷ごと無かったことにしない。調べられなかったことは伝える。"""
        self.open_with("a.pdf", "b.xlsx")
        self.start()
        self.analyzer().fail("Excel の向きを解析できませんでした。")
        self.wait_for_printing()
        self.assertFalse(self.checking())
        self.assertEqual(self.messages, [("warning", "Excel の向きを解析できませんでした。")])
        self.assertEqual(self.backends.files(), ["a.pdf", "b.xlsx"])

    def test_pressing_start_again_during_the_check_does_not_print_twice(self):
        """待ちきれずにもう一度押しても、1 回ぶんしか出ない。"""
        self.open_with("a.xlsx")
        self.answer(ExcelOrientationDialog, lambda dialog: dialog.accept())
        self.start()
        self.start()
        self.analyzer().finish({"a.xlsx": "縦向き"})
        self.wait_for_printing()
        self.assertEqual(self.backends.files(), ["a.xlsx"])

    def test_there_is_no_check_without_a_workbook(self):
        """Excel が 1 つも無いのに、Excel を立ち上げて待たせない。"""
        self.open_with("a.pdf")
        self.print_all()
        self.assertEqual(self.analyzers, [])
        self.assertEqual(self.backends.files(), ["a.pdf"])

    def each_way_to_leave(self):
        """調べている途中の窓を閉じる、2 つのやり方。Qt は、別々の合図を送ってくる。"""
        for how in ("Esc", "×"):
            with self.subTest(how):
                self.start()
                [checking] = [one for one in self.window.findChildren(QtWidgets.QProgressDialog) if one.isVisible()]
                if how == "Esc":
                    QtTest.QTest.keyClick(checking, QtCore.Qt.Key_Escape)
                else:
                    checking.close()
                self.assertFalse(self.checking())
                yield
                for seen in (self.analyzers, self.executors, self.backends.printed, self.asked):
                    seen.clear()

    def test_leaving_the_check_means_do_not_print(self):
        """窓が消えたので、やめたつもりでいる。調べ終わったところで急に全部が出たり、同じものが 2 回出る。"""
        self.open_with("a.xlsx", "b.pdf")
        for _ in self.each_way_to_leave():
            self.assertTrue(self.may_close())
            self.select("b.pdf")
            self.window.print_selected_action.trigger()
            self.wait_for_printing()
            self.analyzer().finish({"a.xlsx": ""})
            self.process_events()
            self.assertEqual(len(self.executors), 1)
            self.assertEqual(self.backends.files(), ["b.pdf"])

    def test_a_check_that_fails_after_leaving_is_not_worth_a_word(self):
        """やめたあとで「調べられませんでした」と出たり、何も入っていない印刷が始まったりしない。"""
        self.open_with("a.xlsx")
        for _ in self.each_way_to_leave():
            self.analyzer().fail("Excel の向きを解析できませんでした。")
            self.process_events()
            self.assertEqual((self.messages, self.executors), ([], []))
            self.assertTrue(self.files.isEnabled())

    def test_another_selection_after_leaving_is_checked_and_printed_alone(self):
        """「印刷開始」を押し間違えてやめ、選び直して「選択印刷」。前の確認がまだ動いていても、選んだものだけが出る。"""
        self.open_with("a.xlsx", "b.xlsx")
        self.answer(ExcelOrientationDialog, lambda dialog: dialog.accept())
        for _ in self.each_way_to_leave():
            self.select("b.xlsx")
            self.window.print_selected_action.trigger()
            self.assertTrue(self.checking(), "押したのに何も起きないように見える")
            self.analyzers[0].finish({"a.xlsx": "横向き", "b.xlsx": "横向き"})
            self.assertEqual(self.asked, [], "選んでいないファイルのことまで聞かない")
            self.assertEqual([job.file_name for job in self.analyzers[1].jobs], ["b.xlsx"])
            self.analyzers[1].finish({"b.xlsx": "横向き"})
            self.wait_for_printing()
            self.assertFalse(self.checking())
            self.assertEqual(self.backends.files(), ["b.xlsx"])

    def test_the_app_is_not_closed_between_the_button_and_the_paper(self):
        """［印刷開始］を押したのに、調べている途中で窓ごと消えると、何も出ないうえに、一覧も作り直しになる。"""
        self.open_with("a.xlsx")
        self.start()
        self.assertFalse(self.may_close())
        self.analyzer().finish({"a.xlsx": ""})
        self.wait_for_printing()
        self.assertTrue(self.may_close())


if __name__ == "__main__":
    unittest.main()
