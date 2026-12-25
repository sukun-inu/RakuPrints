"""小さな窓（app/ui/*_dialog.py・printer_selector.py・excel_sheet_selector.py・preview_window.py）。

どれも本物を作って、本物のボタンを押す。`exec()`（人の返事を待って止まる）だけは、`self.answer(...)` の操作に替える。
"""

import re
import unittest
from pathlib import Path

import pywintypes
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.i18n import set_language, t
from app.ui import about_dialog, printer_selector
from app.ui.about_dialog import AboutDialog
from app.ui.excel_orientation_dialog import ExcelOrientationDialog
from app.ui.excel_sheet_selector import ExcelSheetSelectorDialog
from app.ui.licenses_dialog import LicensesDialog
from app.ui.log_summary_dialog import LogSummaryDialog
from app.ui.pdf_options_dialog import PdfOptionSelection, PdfOptionsDialog
from app.ui.preview_window import PreviewWindow
from app.ui.printer_selector import PrinterSelectorDialog
from app.ui.progress_dialog import ProgressDialog
from app.ui.update_prompt_dialog import UpdatePromptDialog
from app.ui.usage_dialog import UsageDialog
from app.ui.widgets import CheckColumn
from app.version import __version__
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, Button, UiTestCase
from tests.update_samples import make_update

Checked = QtCore.Qt.Checked


class DialogTestCase(UiTestCase):
    def keep(self, dialog: QtWidgets.QWidget):
        """テストが終わったら捨てる。"""
        self.addCleanup(self.discard, dialog)
        return dialog


class ProgressDialogTest(DialogTestCase):
    def setUp(self):
        super().setUp()
        self.dialog = self.keep(ProgressDialog())
        self.dialog.show()

    def test_it_follows_the_printing_from_start_to_end(self):
        """止まっているのか進んでいるのかが分からないと、途中で電源を切られる。"""
        label, bar = self.dialog.status_label, self.dialog.progress_bar
        self.assertEqual(label.text(), "準備しています...")
        self.dialog.set_total(4)
        self.assertEqual((bar.value(), bar.maximum(), self.dialog.count_label.text()), (0, 4, "0 / 4"))
        self.dialog.update_progress(1, 5, "見積.pdf")
        self.assertEqual((bar.value(), bar.maximum(), label.text()), (1, 5, "印刷中: 見積.pdf"))
        self.dialog.update_progress(2, 5, "")
        self.assertEqual(label.text(), "印刷中...")
        self.dialog.set_finished(False)
        self.assertEqual(label.text(), "完了しました")
        self.assertFalse(self.dialog.cancel_button.isEnabled(), "終わったあとに止めるものは無い")

    def test_a_cancelled_run_does_not_say_done(self):
        """途中で止めたのに「完了しました」と出ると、全部出たと思ってしまう。"""
        self.dialog.set_finished(True)
        self.assertEqual(self.dialog.status_label.text(), "キャンセルしました")

    def test_the_cancel_button_asks_to_stop(self):
        """印刷を止められる、ただ 1 つのボタン。"""
        asked = []
        self.dialog.cancel_requested.connect(lambda: asked.append(True))
        QtTest.QTest.mouseClick(self.dialog.cancel_button, QtCore.Qt.LeftButton)
        self.assertEqual(asked, [True])

    def test_pressing_cancel_is_answered_at_once(self):
        """止まるのは、いま送っている分のあと。画面が何も変わらないと、効いていないと思って、何度も押す。"""
        label, answer = (
            self.dialog.status_label,
            "キャンセルしています...（いまのファイルまでは、出ることがあります）",
        )
        self.dialog.update_progress(1, 5, "見積.pdf")
        QtTest.QTest.mouseClick(self.dialog.cancel_button, QtCore.Qt.LeftButton)
        self.assertEqual(label.text(), answer)
        self.assertEqual(label.shown_text(), answer, "途中が「…」にならない")
        self.dialog.update_progress(2, 5, "見積.pdf")
        self.assertEqual((label.text(), self.dialog.count_label.text()), (answer, "2 / 5"))
        self.dialog.set_finished(True)
        self.assertEqual(label.text(), "キャンセルしました")

    def test_a_second_press_of_enter_does_not_stop_the_printing(self):
        """印刷を始めるときの Enter を、2 度押す人や、押したままの人がいる。始めたばかりの印刷が、黙って止まる。"""
        asked = []
        self.dialog.cancel_requested.connect(lambda: asked.append(True))
        QtTest.QTest.keyClick(self.dialog, QtCore.Qt.Key_Return)
        self.assertEqual((asked, self.dialog.isVisible()), ([], True))

    def test_it_tells_how_many_are_left(self):
        """「40%」とだけ出ても、あと何分待てばよいのかは分からない。何件のうちの何件かを出す。

        帯の上には書かない。帯がそこまで伸びると、色の付いたところの字が読めなくなる。
        """
        bar, count, widths = self.dialog.progress_bar, self.dialog.count_label, set()
        for done in (4, 10, 100):
            self.dialog.update_progress(done, 100, "見積.pdf")
            self.process_events()
            self.assertEqual(count.text(), f"{done} / 100")
            self.assertFalse(bar.isTextVisible() or bar.geometry().intersects(count.geometry()))
            widths.add(bar.width())
        self.assertEqual(len(widths), 1, "桁が増えるたびに、帯の長さが変わると、戻ったように見える")

    def test_the_window_keeps_its_size_whatever_the_file_is_called(self):
        """1 件ごとに窓が伸び縮みすると、[キャンセル] が逃げて押せない。長い名前は、両端を残して短くする。"""
        self.process_events()
        size = self.dialog.size()
        for name in ("a.pdf", "とても長い名前の見積書" * 12 + "_最終版.pdf"):
            self.dialog.update_progress(1, 2, name)
            self.process_events()
            self.assertEqual(self.dialog.size(), size)
        self.assertTrue(self.dialog.status_label.shown_text().endswith("最終版.pdf"))

    def test_other_windows_wait_while_it_is_open(self):
        """印刷中に、後ろの画面を触らせない。"""
        self.assertTrue(self.dialog.isModal())

    def test_escape_and_the_close_button_ask_to_stop_and_the_window_stays(self):
        """窓だけが消えると、印刷は続いているのに止めるボタンが無く、本体も「印刷中です」と言って閉じられない。"""
        asked = []
        self.dialog.cancel_requested.connect(lambda: asked.append(True))
        QtTest.QTest.keyClick(self.dialog, QtCore.Qt.Key_Escape)
        self.assertEqual((asked, self.dialog.isVisible()), ([True], True))
        self.dialog.close()
        self.assertEqual((asked, self.dialog.isVisible()), ([True, True], True))
        self.dialog.set_finished(True)
        QtTest.QTest.keyClick(self.dialog, QtCore.Qt.Key_Escape)
        self.assertFalse(self.dialog.isVisible(), "終わったあとは、閉じられる")


class PrinterSelectorTest(DialogTestCase):
    def names(self, dialog) -> list[str]:
        return [dialog.printer_list.item(row).text() for row in range(dialog.printer_list.count())]

    def test_every_printer_is_offered_and_the_choice_is_returned(self):
        """選んだものと違うプリンターが返ると、そのまま違うところへ印刷される。"""
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.assertEqual(PrinterSelectorDialog.get_printer(None, DEFAULT), (SLIPS, True))
        self.assertEqual(self.names(self.asked[0]), sorted([DEFAULT, SLIPS, COLOR]))

    def test_the_current_printer_is_marked(self):
        """名前の一部が同じ別のプリンターに、印が付かない。"""
        self.win32print.printers = ["複合機", "複合機 (コピー 1)", "旧 複合機"]
        dialog = self.keep(PrinterSelectorDialog("複合機"))
        self.assertEqual(dialog.selected_printer(), "複合機")
        self.assertEqual(self.keep(PrinterSelectorDialog("外したプリンター")).selected_printer(), "")
        self.assertEqual(self.keep(PrinterSelectorDialog()).selected_printer(), "")

    def test_ok_waits_for_a_choice(self):
        """何も選ばずに OK を押せると、「選んだ」のか「やめた」のか、どちらのつもりだったのか分からない。"""
        dialog = self.keep(PrinterSelectorDialog("外したプリンター"))
        dialog.show()
        ok = dialog.button_box.button(Button.Ok)
        self.assertFalse(ok.isEnabled())
        self.press(dialog, Button.Ok)
        self.assertTrue(dialog.isVisible())
        dialog.printer_list.setCurrentRow(1)
        self.assertTrue(ok.isEnabled())
        self.assertTrue(self.keep(PrinterSelectorDialog(SLIPS)).button_box.button(Button.Ok).isEnabled())

    def test_a_double_click_chooses(self):
        """ファイルを選ぶ窓と同じように、2 回押せば決まる。"""

        def double_click(dialog):
            dialog.show()
            self.process_events()
            rows, [item] = dialog.printer_list, dialog.printer_list.findItems(SLIPS, QtCore.Qt.MatchExactly)
            where = rows.visualItemRect(item).center()
            no_key = QtCore.Qt.KeyboardModifier.NoModifier
            for press in (QtTest.QTest.mouseClick, QtTest.QTest.mouseDClick):
                press(rows.viewport(), QtCore.Qt.LeftButton, no_key, where)
            self.assertFalse(dialog.isVisible())

        self.answer(PrinterSelectorDialog, double_click)
        self.assertEqual(PrinterSelectorDialog.get_printer(None, DEFAULT), (SLIPS, True))

    def test_a_double_click_that_unmarks_the_printer_chooses_nothing(self):
        """Ctrl を押しながらだと、いまのプリンターから印が外れる。そのまま閉じると、空のプリンターに決まる。"""
        dialog = self.keep(PrinterSelectorDialog(SLIPS))
        dialog.show()
        self.process_events()
        rows, [item] = dialog.printer_list, dialog.printer_list.findItems(SLIPS, QtCore.Qt.MatchExactly)
        where = rows.visualItemRect(item).center()
        for press in (QtTest.QTest.mouseClick, QtTest.QTest.mouseDClick):
            press(rows.viewport(), QtCore.Qt.LeftButton, QtCore.Qt.KeyboardModifier.ControlModifier, where)
        self.assertEqual(dialog.isVisible(), not dialog.selected_printer())

    def test_cancel_is_reported_as_cancel(self):
        """やめたのに、選んだことにしない。押しても閉じないと、選ばずに戻る道が無くなる。"""

        def cancel(dialog):
            dialog.show()
            self.press(dialog, Button.Cancel)
            self.assertFalse(dialog.isVisible())

        self.answer(PrinterSelectorDialog, cancel)
        self.assertFalse(PrinterSelectorDialog.get_printer(None, SLIPS)[1])

    def test_a_list_that_cannot_be_read_is_explained(self):
        """空の一覧だけが出ると、プリンターが消えたように見える。"""
        stopped = pywintypes.error(1722, "EnumPrinters", "RPC サーバーを利用できません。")
        self.patch(printer_selector, "list_printers", side_effect=stopped)
        dialog = self.keep(PrinterSelectorDialog("複合機"))
        self.assertEqual(self.names(dialog), [])
        self.assertEqual(self.messages, [("warning", "RPC サーバーを利用できません。")])


class PdfOptionsDialogTest(DialogTestCase):
    @staticmethod
    def values(combo: QtWidgets.QComboBox) -> list[str]:
        return [combo.itemData(index) for index in range(combo.count())]

    def test_it_starts_with_changing_nothing(self):
        """開いて OK を押しただけで、前に決めた指定が消えない。"""
        self.answer(PdfOptionsDialog, lambda dialog: self.press(dialog, Button.Ok))
        selection, ok = PdfOptionsDialog.get_options(3)
        self.assertTrue(ok)
        self.assertEqual(selection, PdfOptionSelection("keep", "keep", 100, "keep", "keep"))
        [label] = [one for one in self.asked[0].findChildren(QtWidgets.QLabel) if one.text().startswith("対象")]
        self.assertEqual(label.text(), "対象: 3 件")

    def test_every_choice_is_offered_and_returned_in_its_own_place(self):
        """回転とセンタリングを取り違えると、横向きの図面が切れて出る。"""

        def fill(dialog):
            dialog.scale_mode_combo.setCurrentIndex(dialog.scale_mode_combo.findData("shrink"))
            self.assertFalse(dialog.scale_percent_spin.isEnabled(), "「カスタム」のときだけ数を入れられる")
            dialog.scale_percent_combo.setCurrentIndex(dialog.scale_percent_combo.findData("custom"))
            self.assertTrue(dialog.scale_percent_spin.isEnabled())
            dialog.scale_percent_spin.setValue(64)
            dialog.auto_rotate_combo.setCurrentIndex(dialog.auto_rotate_combo.findData("on"))
            dialog.center_combo.setCurrentIndex(dialog.center_combo.findData("off"))
            self.press(dialog, Button.Cancel)

        self.answer(PdfOptionsDialog, fill)
        selection, ok = PdfOptionsDialog.get_options(1)
        self.assertFalse(ok)
        self.assertEqual(selection, PdfOptionSelection("shrink", "custom", 64, "on", "off"))
        dialog = self.asked[0]
        self.assertEqual(self.values(dialog.scale_mode_combo), ["keep", "default", "auto", "fit", "shrink", "none"])
        self.assertEqual(self.values(dialog.scale_percent_combo), ["keep", "default", "custom"])
        for combo in (dialog.auto_rotate_combo, dialog.center_combo):
            self.assertEqual(self.values(combo), ["keep", "default", "on", "off"])
        self.assertEqual((dialog.scale_percent_spin.minimum(), dialog.scale_percent_spin.maximum()), (10, 200))

    def test_each_choice_does_what_its_name_says(self):
        """「原寸」を選んだのに縮小される、「OFF」で回る、は、刷り上がるまで気付けない。"""
        dialog = self.keep(PdfOptionsDialog(1))
        common = {"変更しない": "keep", "共通設定に従う": "default"}
        for combo, expected in (
            (
                dialog.scale_mode_combo,
                {
                    **common,
                    "自動（はみ出し時のみ縮小）": "auto",
                    "用紙に合わせる": "fit",
                    "縮小のみ（拡大しない）": "shrink",
                    "原寸": "none",
                },
            ),
            (dialog.scale_percent_combo, {**common, "カスタム": "custom"}),
            (dialog.auto_rotate_combo, {**common, "ON": "on", "OFF": "off"}),
            (dialog.center_combo, {**common, "ON": "on", "OFF": "off"}),
        ):
            with self.subTest(choices=list(expected)):
                self.assertEqual({combo.itemText(row): combo.itemData(row) for row in range(combo.count())}, expected)


class ExcelSheetSelectorTest(DialogTestCase):
    SHEETS = ["売上", "仕入", "控え"]

    def test_every_sheet_is_ticked_at_first(self):
        """何も決めていなければ全部印刷する。画面もそう見える。"""
        self.answer(ExcelSheetSelectorDialog, lambda dialog: self.press(dialog, Button.Ok))
        self.assertEqual(ExcelSheetSelectorDialog.get_sheets("表.xlsx", self.SHEETS), (self.SHEETS, True))
        self.assertEqual(self.asked[0].title.text(), "表.xlsx のシートを選んでください")

    def test_only_what_is_ticked_is_returned(self):
        """前に選んだものから始まり、印の付いたものだけがブックの順に返る。"""

        def change(dialog):
            self.assertEqual(dialog.selected_sheets(), ["仕入"])
            dialog.list_widget.item(2).setCheckState(Checked)
            self.press(dialog, Button.Cancel)

        self.answer(ExcelSheetSelectorDialog, change)
        chosen = ExcelSheetSelectorDialog.get_sheets("表.xlsx", self.SHEETS, selected=["仕入"])
        self.assertEqual(chosen, (["仕入", "控え"], False))

    def test_enter_takes_the_ticks_as_they_are(self):
        """印を外して Enter を押すと、［全選択］が押されて、印が戻る。気付かずに［OK］を押すと、ブックが全部出る。"""
        dialog = self.keep(ExcelSheetSelectorDialog("表.xlsx", self.SHEETS))
        dialog.show()
        dialog.list_widget.setCurrentRow(0)
        for key in (QtCore.Qt.Key_Space, QtCore.Qt.Key_Return):
            QtTest.QTest.keyClick(dialog.list_widget, key)
        self.assertEqual((dialog.result(), dialog.selected_sheets()), (QtWidgets.QDialog.Accepted, self.SHEETS[1:]))

    def test_at_least_one_sheet_is_required(self):
        """全部外して OK を押すと「全シート」の意味になってしまう。逆のことが起きないように止める。"""
        dialog = self.keep(ExcelSheetSelectorDialog("表.xlsx", self.SHEETS))
        dialog.show()
        dialog.clear_button.click()
        self.press(dialog, Button.Ok)
        self.assertEqual(self.messages, [("information", "1つ以上選んでください。")])
        self.assertTrue(dialog.isVisible(), "閉じずに、選び直せる")
        dialog.select_all_button.click()
        self.press(dialog, Button.Ok)
        self.assertFalse(dialog.isVisible())
        self.assertEqual(dialog.result(), QtWidgets.QDialog.Accepted)
        self.assertEqual(dialog.selected_sheets(), self.SHEETS)


class ExcelOrientationDialogTest(DialogTestCase):
    ITEMS = [("id1", "a.xlsx", "4月, 明細"), ("id2", "b.xlsx", "一覧")]

    def test_the_sheets_are_shown_and_the_ticked_files_are_returned(self):
        """どのブックを横にするかを、シートの名前を見て決められる。印を外したものは返らない。"""

        def untick(dialog):  # 開いてすぐ Space を押すと、1 件目の印が外れる
            table = dialog.table
            rows = [[table.item(row, column).text() for column in range(2)] for row in range(table.rowCount())]
            self.assertEqual(rows, [list(item[1:]) for item in self.ITEMS])
            self.assertEqual(dialog.selected_job_ids(), ["id1", "id2"], "はじめは全部に印")
            self.assertIsInstance(table.itemDelegateForColumn(2), CheckColumn)
            QtTest.QTest.keyClick(table, QtCore.Qt.Key_Space)
            self.press(dialog, Button.Ok)

        self.answer(ExcelOrientationDialog, untick)
        self.assertEqual(ExcelOrientationDialog.get_selection(iter(self.ITEMS)), (["id2"], True))
        self.answer(ExcelOrientationDialog, lambda dialog: self.press(dialog, Button.Cancel))
        self.assertFalse(ExcelOrientationDialog.get_selection(self.ITEMS)[1])

    def test_enter_takes_the_ticks_as_they_are(self):
        """印を外して Enter を押すと、［すべて適用］が押されて、印が戻る。気付かずに［OK］を押すと、横向きで出る。"""
        dialog = self.keep(ExcelOrientationDialog(self.ITEMS))
        dialog.show()
        for key in (QtCore.Qt.Key_Space, QtCore.Qt.Key_Return):
            QtTest.QTest.keyClick(dialog.table, key)
        self.assertEqual((dialog.result(), dialog.selected_job_ids()), (QtWidgets.QDialog.Accepted, ["id2"]))

    def test_all_can_be_ticked_or_cleared_at_once(self):
        """何十件もあるときに、1 件ずつ外させない。"""
        dialog = self.keep(ExcelOrientationDialog(self.ITEMS))
        dialog.clear_button.click()
        self.assertEqual(dialog.selected_job_ids(), [])
        dialog.select_all_button.click()
        self.assertEqual(dialog.selected_job_ids(), ["id1", "id2"])


class LogSummaryDialogTest(DialogTestCase):
    def setUp(self):
        super().setUp()
        self.opened = self.patch(QtGui.QDesktopServices, "openUrl")

    def test_the_log_file_opens_from_the_button(self):
        """問い合わせのときに送ってもらうファイル。名前に日本語や空白があっても開く。"""
        path = self.folder / "ログ 1" / "app.log"
        dialog = self.keep(LogSummaryDialog(str(path), [("a.pdf", "要約", "詳細")]))
        dialog.show()
        table = dialog.table
        headers = [table.horizontalHeaderItem(column).text() for column in range(3)]
        self.assertEqual(headers, ["ファイル名", "要約", "詳細"])
        self.assertEqual([table.item(0, column).text() for column in range(3)], ["a.pdf", "要約", "詳細"])
        dialog.open_log_button.click()
        [call] = self.opened.call_args_list
        self.assertEqual(Path(call.args[0].toLocalFile()), path)
        dialog.close_button.click()
        self.assertFalse(dialog.isVisible())

    def test_enter_closes_the_summary(self):
        """読み終わって Enter を押したら、ログのファイルが別の窓で開く、では驚く。"""
        dialog = self.keep(LogSummaryDialog("app.log", [("a.pdf", "要約", "詳細")]))
        dialog.show()
        QtTest.QTest.keyClick(dialog, QtCore.Qt.Key_Return)
        self.assertFalse(dialog.isVisible())
        self.opened.assert_not_called()

    def test_no_failures_is_said_in_words(self):
        """空の表だけだと、読み込みに失敗したように見える。"""
        dialog = self.keep(LogSummaryDialog("app.log", []))
        self.assertEqual(dialog.table.rowCount(), 1)
        self.assertEqual(dialog.table.item(0, 0).text(), "失敗した印刷はありません。")
        self.assertEqual(dialog.table.columnSpan(0, 0), 3)


class HelpDialogsTest(DialogTestCase):
    def test_about_shows_the_version_that_is_running(self):
        """問い合わせで最初に聞くのが版。違う版が出ていると、直っているはずの不具合を追いかける。"""
        dialog = self.keep(AboutDialog())
        self.assertIn(f"バージョン: {__version__}", dialog.informativeText())
        self.assertIn("らーく印刷", dialog.text())

    def test_about_closes_in_every_usual_way(self):
        """Qt は、どれが「閉じる」のボタンか分からないと、Esc を無視し、× を押せなくする。"""
        for close in (
            lambda dialog: QtTest.QTest.keyClick(dialog, QtCore.Qt.Key_Escape),
            lambda dialog: QtTest.QTest.keyClick(dialog, QtCore.Qt.Key_Return),
            lambda dialog: dialog.close(),
            lambda dialog: next(button for button in dialog.buttons() if button.text() == "閉じる").click(),
        ):
            dialog = self.keep(AboutDialog())
            dialog.show()
            close(dialog)
            self.assertFalse(dialog.isVisible())

    def test_about_leads_to_the_release_notes_and_the_licences(self):
        """何が変わったのかと、どんな条件で使えるのかを、アプリの中から読める（中身は、それぞれの窓のテスト）。"""
        for name, label in (("ReleaseNotesDialog", "リリースノート"), ("LicensesDialog", "ライセンス")):
            with self.subTest(label):
                window = type(name, (QtWidgets.QDialog,), {})
                self.patch(about_dialog, name, window)
                self.answer(window, lambda dialog: None)
                dialog = self.keep(AboutDialog())
                [button] = [one for one in dialog.buttons() if one.text() == label]
                button.click()
                self.assertIs(type(self.asked[-1]), window)

    def test_about_says_on_what_terms_the_app_may_be_used(self):
        """AGPL が、画面で知らせるように求めていること: 著作権・保証が無いこと・配ってよいこと・文の読み方。"""
        for language, no_warranty in {
            "ja": "保証はありません",
            "en": "no warranty",
            "ko": "보증은 없습니다",
            "zh": "不提供任何担保",
        }.items():
            with self.subTest(language):
                set_language(language)
                dialog = self.keep(AboutDialog())
                [button] = [one.text() for one in dialog.buttons() if one.text() == t("licenses_title")]
                for words in ("Copyright ©", "AGPL 3.0", no_warranty, button):
                    self.assertIn(words, dialog.informativeText())

    def bold(self, view: QtWidgets.QTextBrowser) -> list[str]:
        """見出しでない所の、太字。"""
        blocks, block = [], view.document().begin()
        while block.isValid():
            blocks += [] if block.blockFormat().headingLevel() else [block]
            block = block.next()
        parts = [part.fragment() for block in blocks for part in block]
        return [part.text() for part in parts if part.charFormat().fontWeight() >= QtGui.QFont.Bold]

    def test_the_usage_is_readable_in_every_language(self):
        """使い方が空だったり、記号のまま（## など）出たり、違う所が太字になったりしない。

        「**自動（…）**は」のように、かっこのすぐ後ろに字が続くと、そこで太字が終わらない。
        """
        for language, title in (("ja", "使い方"), ("en", "How to Use"), ("ko", None), ("zh", None)):
            with self.subTest(language=language):
                set_language(language)
                dialog = self.keep(UsageDialog())
                text = dialog.body_view.toPlainText()
                self.assertIn("Ctrl+O", text)
                self.assertGreater(len(text), 500)
                for mark in ("##", "**", "`"):
                    self.assertNotIn(mark, text)
                self.assertEqual(self.bold(dialog.body_view), re.findall(r"\*\*(.+?)\*\*", t("usage_body")))
                if title:
                    self.assertEqual(dialog.windowTitle(), title)
                dialog.show()
                dialog.close_button.click()
                self.assertFalse(dialog.isVisible())


class SmallScreenTest(DialogTestCase):
    def test_every_window_fits_on_a_small_notebook(self):
        """1280 x 720（フル HD を 150% で使うノート PC）から、タスクバーと窓の枠を引いた広さ。下のボタンが隠れない。"""
        failures = [("とても長い名前の見積書" * 6 + ".pdf", "プリンターに問題があります。", "長い理由。" * 60)] * 30
        sheets = [f"{month} 月の売上と仕入の控え" for month in range(1, 60)]
        books = [(str(number), "とても長い名前" * 9 + ".xlsx", ", ".join(sheets)) for number in range(40)]
        for language in ("ja", "en", "ko", "zh"):
            set_language(language)
            self.dress()
            for dialog in (
                ProgressDialog(),
                PrinterSelectorDialog(DEFAULT),
                PdfOptionsDialog(300),
                ExcelSheetSelectorDialog("とても長い名前の見積書" * 6 + ".xlsx", sheets),
                ExcelOrientationDialog(books),
                LogSummaryDialog("app.log", failures),
                AboutDialog(),
                LicensesDialog(),
                UsageDialog(),
                UpdatePromptDialog(UpdatePromptTest.UPDATE),
            ):
                with self.subTest(language=language, dialog=type(dialog).__name__):
                    self.keep(dialog).show()
                    self.process_events()
                    self.assertLessEqual(dialog.minimumSizeHint().height(), 640)
                    self.assertLessEqual(dialog.height(), 640)
                    if self.app.platformName() != "offscreen":  # 字の幅が、本物と違う
                        self.assertLessEqual(dialog.width(), 1240)
                    for button in dialog.findChildren(QtWidgets.QPushButton):
                        self.assertTrue(dialog.rect().contains(button.mapTo(dialog, button.rect().bottomRight())))
                        self.assertGreaterEqual(button.width(), button.minimumSizeHint().width(), button.text())


class MainButtonTest(DialogTestCase):
    def test_enter_presses_the_colored_button_of_every_window(self):
        """開いてすぐ Enter を押す人は、色の付いたボタンを押したつもり。"""
        self.dress()
        accent = self.app.palette().color(QtGui.QPalette.Highlight)
        for dialog in (
            PrinterSelectorDialog(DEFAULT),
            PdfOptionsDialog(2),
            ExcelSheetSelectorDialog("表.xlsx", ExcelSheetSelectorTest.SHEETS),
            ExcelOrientationDialog(ExcelOrientationDialogTest.ITEMS),
            LogSummaryDialog("app.log", []),
            LicensesDialog(),
            UsageDialog(),
            UpdatePromptDialog(UpdatePromptTest.UPDATE),
        ):
            with self.subTest(dialog=type(dialog).__name__):
                self.keep(dialog).show()
                self.process_events()
                buttons = dialog.findChildren(QtWidgets.QPushButton)
                colored = [each for each in buttons if each.grab().toImage().pixelColor(6, 6) == accent]
                self.assertEqual(len(colored), 1)
                self.assertEqual([each for each in buttons if each.isDefault()], colored)


class UpdatePromptTest(DialogTestCase):
    UPDATE = make_update(b"MZ", "9.9.9")._replace(notes="# 直したこと\n- 印刷が速い")

    def ask(self, action) -> bool:
        self.answer(UpdatePromptDialog, action)
        return UpdatePromptDialog.get_result(self.UPDATE)

    def test_updating_starts_only_from_the_update_button(self):
        """「あとで」や × で更新が始まると、仕事の途中でアプリが終わってしまう。"""
        self.assertIs(self.ask(lambda dialog: dialog.update_button.click()), True)
        self.assertIs(self.ask(lambda dialog: dialog.cancel_button.click()), False)
        self.assertIs(self.ask(lambda dialog: dialog.close()), False)

    def test_it_tells_which_version_and_what_changed(self):
        """何が変わるのかと、断ったらどうなるのかを読んでから、更新するかを決められる。"""
        dialog = self.keep(UpdatePromptDialog(self.UPDATE))
        labels = " ".join(label.text() for label in dialog.findChildren(QtWidgets.QLabel))
        self.assertIn("9.9.9", labels)
        self.assertIn("次に聞くのは 7 日後です", labels)
        self.assertIn("印刷が速い", dialog.notes_view.toPlainText())
        self.assertNotIn("#", dialog.notes_view.toPlainText())

    def test_the_page_of_that_version_opens_in_the_browser(self):
        """アプリの中から更新できない人は、ここから落とす。"""
        opened = self.patch(QtGui.QDesktopServices, "openUrl")
        self.keep(UpdatePromptDialog(self.UPDATE)).open_browser_button.click()
        [call] = opened.call_args_list
        self.assertEqual(call.args[0].toString(), "https://github.com/sukun-inu/RakuPrints/releases/tag/v9.9.9")

    def test_a_version_without_notes_says_so(self):
        empty = self.keep(UpdatePromptDialog(self.UPDATE._replace(notes="")))
        self.assertEqual(empty.notes_view.toPlainText(), "このバージョンの内容はありません。")


class PreviewWindowTest(DialogTestCase):
    def test_closing_is_announced_and_the_window_can_be_shown_again(self):
        """× で閉じた窓を、もう一度開ける（捨ててしまうと、2 回目に開かない）。"""
        window = self.keep(PreviewWindow())
        closed = []
        window.closed.connect(lambda: closed.append(True))
        window.show()
        window.close()
        self.process_events()
        self.assertEqual(closed, [True])
        window.show()
        self.assertTrue(window.isVisible())


if __name__ == "__main__":
    unittest.main()
