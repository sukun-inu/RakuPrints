"""印刷待ちの一覧（app/controller/job_manager.py）。

枚数の数え上げは、別スレッドが Office を起動して行う。ここでは偽物に差し替え、何を頼んだか・返事をどう受け取るか
だけを見る（最後の 1 つだけ、本物のスレッドと本物の PDF で通しで確かめる）。
"""

import sys
import unittest
from pathlib import Path

from PySide6 import QtCore

from app.controller import job_manager
from app.controller.job_manager import JobManager
from app.i18n import TRANSLATIONS, set_language, t
from app.model.print_job import DuplexMode, FileType, JobStatus, PrintJob
from tests.support import AppTestCase, wait_until


class FakeWorker(QtCore.QObject):
    """PageCountWorker の代わり。start しても何もせず、テストが好きなときに返事を出す。"""

    page_count_ready = QtCore.Signal(str, int, int)
    page_count_failed = QtCore.Signal(str, int)
    finished = QtCore.Signal()
    created: list["FakeWorker"] = []

    def __init__(self, requests) -> None:
        super().__init__()
        self.requests = list(requests)
        self.running = False
        self.interrupted = False
        FakeWorker.created.append(self)

    def start(self) -> None:
        self.running = True

    def isRunning(self) -> bool:
        return self.running

    def requestInterruption(self) -> None:
        self.interrupted = True

    def finish(self) -> None:
        self.running = False
        self.finished.emit()


class JobManagerTestCase(AppTestCase):
    def setUp(self):
        super().setUp()
        # シグナルから呼ばれた関数の例外は、Qt の中で表示されるだけで消える。受け止めておいて、最後にテストを落とす。
        self.errors: list[BaseException] = []
        self.patch(sys, "excepthook", lambda _type, error, _trace: self.errors.append(error))
        FakeWorker.created = []
        self.patch(job_manager, "PageCountWorker", FakeWorker)
        self.default_printer = self.patch(job_manager, "get_default_printer_name", return_value="既定")
        self.manager = JobManager(self.context)
        self.changes = 0
        self.updated: list[str] = []
        self.manager.jobs_changed.connect(self.count_change)
        self.manager.job_updated.connect(self.updated.append)

    def tearDown(self):
        self.assertEqual(self.errors, [])
        super().tearDown()

    def count_change(self):
        self.changes += 1

    def add(self, *names: str) -> list[PrintJob]:
        """`C:/書類/<名前>` を足し、知らせの記録を空にして返す。"""
        self.manager.add_files([f"C:/書類/{name}" for name in names])
        self.changes = 0
        self.updated.clear()
        return self.manager.jobs()

    def names(self) -> list[str]:
        return [job.file_name for job in self.manager.jobs()]


class AddFilesTest(JobManagerTestCase):
    def test_every_supported_kind_is_accepted_and_the_rest_is_ignored(self):
        """フォルダーごと落とすと、印刷できないものも混ざる。混ざったものだけを外し、残りは順番どおりに並べる。"""
        names = ["a.pdf", "b.doc", "c.docx", "d.xls", "e.XLSX", "f.xlsm", "g.ppt", "h.pptx"]
        self.manager.add_files([f"C:/書類/{name}" for name in ["メモ.txt", *names, "写真.jpg", "拡張子なし"]])
        self.assertEqual(self.names(), names)
        self.assertEqual(
            [job.file_type for job in self.manager.jobs()],
            [FileType.PDF] + [FileType.WORD] * 2 + [FileType.EXCEL] * 3 + [FileType.PPT] * 2,
        )
        self.assertEqual((self.manager.job_count(), self.changes), (8, 1))

    def test_nothing_happens_when_no_file_can_be_printed(self):
        """対象が無いのに一覧を作り直すと、選んでいた行が外れる。"""
        self.manager.add_files(["C:/書類/メモ.txt"])
        self.manager.add_files([])
        self.assertEqual((self.manager.job_count(), self.changes), (0, 0))
        self.assertEqual(FakeWorker.created, [])

    def test_the_same_file_is_added_only_once(self):
        """同じファイルを 2 回落としただけで、2 部出てしまわないように。区切りの向きが違っても同じファイル。"""
        self.manager.add_files(["C:/書類/a.pdf", "C:/書類/a.pdf"])
        self.manager.add_files(["C:\\書類\\a.pdf"])
        self.assertEqual(self.names(), ["a.pdf"])

    def test_a_new_job_takes_the_current_copies_duplex_and_paper_size(self):
        """右の設定で 3 部・両面・A4 にしてからファイルを足した人は、そのとおりに出ると思っている。"""
        settings = self.context.settings
        settings.copies, settings.duplex, settings.paper_size = 3, DuplexMode.LONG_EDGE, "A4"
        (job,) = self.add("a.pdf")
        self.assertEqual((job.copies, job.duplex, job.paper_size), (3, DuplexMode.LONG_EDGE, "A4"))
        self.assertEqual((job.status, job.enabled, job.manual_printer), (JobStatus.WAITING, True, False))

    def test_the_printer_follows_the_rule_then_the_windows_default(self):
        """伝票（PDF）は伝票用へ、ほかはいつものプリンターへ。"""
        self.context.rules = {".pdf": {"printer": "伝票"}}
        pdf, word = self.add("a.pdf", "b.docx")
        self.assertEqual((pdf.printer_name, word.printer_name), ("伝票", "既定"))

    def test_the_chosen_printer_is_used_when_the_windows_default_is_turned_off(self):
        """「既定を使う」を外して選んだのに、既定のほうへ出てはいけない。拡張子のルールは、それよりも優先。"""
        self.context.settings.use_default_printer = False
        self.context.settings.selected_printer = "事務所"
        self.context.rules = {".docx": {"printer": "カラー機"}}
        pdf, word = self.add("a.pdf", "b.docx")
        self.assertEqual((pdf.printer_name, word.printer_name), ("事務所", "カラー機"))
        self.default_printer.assert_not_called()

    def test_files_can_be_added_even_when_windows_cannot_tell_the_default_printer(self):
        """印刷サービスが止まっている PC でも、一覧に並べるところまではできること。"""
        self.default_printer.side_effect = RuntimeError("spooler is stopped")
        (job,) = self.add("a.pdf")
        self.assertEqual(job.printer_name, "")

    def put(self, *names: str) -> None:
        for name in names:
            path = self.folder / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(b"x")

    def test_a_folder_is_added_with_everything_below_it(self):
        """月ごとのフォルダーをまとめて落とす使い方。下の階層を見落とすと、足りないことに気づけない。"""
        self.put("書類/a.pdf", "書類/4月/b.xlsx", "2024.pdf/c.docx", "2024.pdf/下書き.pdf/メモ.txt")
        refused = self.manager.add_paths([str(self.folder / "書類"), str(self.folder / "2024.pdf"), "C:/d.pdf"])
        self.assertCountEqual(self.names(), ["a.pdf", "b.xlsx", "c.docx", "d.pdf"])  # 「下書き.pdf」はフォルダー
        self.assertEqual((refused, self.changes), ([], 1))

    def test_a_folder_is_added_in_the_order_the_explorer_shows(self):
        """紙は、一覧の上から順に出る。「請求書10」が「請求書2」より先に出ると、フォルダーと見比べられない。"""
        self.put("書類/10月/い.pdf", "書類/9月/う.pdf", "書類/9月/控え/え.pdf")
        self.put("書類/請求書10.pdf", "書類/請求書2.pdf", "書類/請求書1.pdf")
        self.manager.add_paths([str(self.folder / "書類")])
        self.assertEqual(self.names(), ["請求書1.pdf", "請求書2.pdf", "請求書10.pdf", "う.pdf", "え.pdf", "い.pdf"])

    def test_what_cannot_be_printed_is_named(self):
        """黙って捨てると、落とし方が悪いのかと、何度もやり直す。

        フォルダーは、中に 1 つでも印刷できるものがあれば、混ざっていたものまでは言わない（隠しファイルなどもある）。
        """
        self.put("書類/a.pdf", "書類/メモ.txt", "写真/旅行.jpg")
        (self.folder / "空").mkdir()
        given = [str(self.folder / name) for name in ("書類", "写真", "空", "外したドライブ")]
        refused = self.manager.add_paths([*given, "C:/書類/メモ.txt", "C:/書類/b.pdf"])
        self.assertEqual(refused, ["写真", "空", "外したドライブ", "メモ.txt"])
        self.assertEqual(self.names(), ["a.pdf", "b.pdf"])

    def test_a_drive_without_anything_to_print_is_named(self):
        """ドライブには「名前」が無い。空の行で「足しませんでした」と出ても、何のことか分からない。"""
        self.patch(JobManager, "_files_below", staticmethod(lambda _folder: []))
        self.patch(Path, "is_dir", lambda _path: True)
        self.assertEqual(self.manager.add_paths(["Q:/"]), ["Q:\\"])

    def test_a_lock_file_of_office_is_not_worth_a_word(self):
        """だれかが開いているブックと並んで見えていることがある。「印刷できません」と出ると、ブックのほうだと思う。"""
        self.assertEqual(self.manager.add_paths(["C:/見積.xlsx", "C:/~$見積.xlsx"]), [])
        self.assertEqual(self.names(), ["見積.xlsx"])

    def test_the_lock_files_of_office_are_not_documents(self):
        """だれかが開いているブックの隣には、隠しファイル「~$見積.xlsx」がある。足すと、必ず失敗する行になる。"""
        self.put("見積.xlsx", "~$見積.xlsx", "~$案内.docx")
        self.manager.add_paths([str(self.folder)])
        self.assertEqual(self.names(), ["見積.xlsx"])

    def test_adding_many_files_redraws_the_list_only_once(self):
        """1 件ごとに一覧を探して描き直すと、4,000 件のフォルダーで、何秒も「応答なし」になる。"""
        self.manager.add_files([f"C:/書類/{number}.pdf" for number in range(50)])
        self.assertEqual((self.changes, self.updated), (1, []))

    def test_the_same_file_written_in_other_letters_is_added_only_once(self):
        """Windows では //NAS/書類 も //nas/書類 も同じ場所。同じ請求書が 2 部出て、2 回送られてしまわないように。"""
        self.manager.add_files(["//NAS/書類/Invoice.pdf", "//nas/書類/invoice.PDF"])
        self.manager.add_files(["//Nas/書類/Invoice.pdf"])
        self.assertEqual(self.names(), ["Invoice.pdf"])


class QueueOrderTest(JobManagerTestCase):
    """印刷は一覧の順に出る。並びが崩れると、紙の束の順番が変わる。"""

    def ids(self, *names: str) -> list[str]:
        return [job.id for job in self.manager.jobs() if job.file_name in names]

    def test_a_dragged_row_lands_where_it_was_dropped(self):
        """下の外に落としたら最後、上の外に落としたら先頭。"""
        self.add("a.pdf", "b.pdf", "c.pdf")
        self.manager.move_job(0, 2)
        self.assertEqual(self.names(), ["b.pdf", "c.pdf", "a.pdf"])
        self.manager.move_job(2, 1)
        self.assertEqual(self.names(), ["b.pdf", "a.pdf", "c.pdf"])
        self.manager.move_job(0, 99)
        self.assertEqual(self.names(), ["a.pdf", "c.pdf", "b.pdf"])
        self.manager.move_job(2, -5)
        self.assertEqual(self.names(), ["b.pdf", "a.pdf", "c.pdf"])
        self.manager.move_job(2, -1)
        self.assertEqual(self.names(), ["c.pdf", "b.pdf", "a.pdf"])
        self.assertEqual(self.changes, 5)

    def test_a_move_that_changes_nothing_is_not_announced(self):
        """無い行を動かそうとしても、並びは変わらず、落ちもしない。"""
        self.add("a.pdf", "b.pdf")
        for origin, target in ((-1, 0), (2, 0), (1, 1), (1, 2), (1, 99)):
            self.manager.move_job(origin, target)
        self.assertEqual((self.names(), self.changes), (["a.pdf", "b.pdf"], 0))

    def test_selected_rows_move_up_together(self):
        """離れた 2 行を選んで「上へ」。互いの順番は変えず、先頭にいるものはそのまま。"""
        self.add("a.pdf", "b.pdf", "c.pdf", "d.pdf")
        self.manager.move_jobs_up(self.ids("b.pdf", "d.pdf"))
        self.assertEqual(self.names(), ["b.pdf", "a.pdf", "d.pdf", "c.pdf"])
        self.manager.move_jobs_up(self.ids("b.pdf", "d.pdf"))
        self.assertEqual(self.names(), ["b.pdf", "d.pdf", "a.pdf", "c.pdf"])
        self.assertEqual(self.changes, 2)
        self.manager.move_jobs_up(self.ids("b.pdf", "d.pdf"))
        self.manager.move_jobs_up([])
        self.assertEqual((self.names(), self.changes), (["b.pdf", "d.pdf", "a.pdf", "c.pdf"], 2))

    def test_selected_rows_move_down_together(self):
        """「下へ」も同じ。最後にいるものは、選んだ仲間に追い越されない。"""
        self.add("a.pdf", "b.pdf", "c.pdf", "d.pdf")
        self.manager.move_jobs_down(self.ids("a.pdf", "c.pdf"))
        self.assertEqual(self.names(), ["b.pdf", "a.pdf", "d.pdf", "c.pdf"])
        self.manager.move_jobs_down(self.ids("a.pdf", "c.pdf"))
        self.assertEqual(self.names(), ["b.pdf", "d.pdf", "a.pdf", "c.pdf"])
        self.assertEqual(self.changes, 2)
        self.manager.move_jobs_down(self.ids("a.pdf", "c.pdf"))
        self.manager.move_jobs_down([])
        self.assertEqual((self.names(), self.changes), (["b.pdf", "d.pdf", "a.pdf", "c.pdf"], 2))

    def test_sorting_by_each_column_orders_the_queue(self):
        """見出しを押した列で並ぶこと。別の列で並ぶと、思っていない順に出る。"""
        self.add("B.pdf", "a.xlsx", "c.docx")
        pdf, excel, word = self.manager.jobs()
        word.enabled = False
        pdf.page_count, excel.page_count = 10, 9
        pdf.printer_name, excel.printer_name, word.printer_name = "b機", "", "A機"
        excel.excel_sheets = ["4月"]
        pdf.status, excel.status, word.status = JobStatus.FAILED, JobStatus.WAITING, JobStatus.SUCCESS
        for column, expected in (
            (0, ["c.docx", "B.pdf", "a.xlsx"]),  # 印刷する印。無いものが先
            (1, ["a.xlsx", "B.pdf", "c.docx"]),  # 名前。大文字と小文字は区別しない
            (2, ["a.xlsx", "B.pdf", "c.docx"]),  # 場所
            (3, ["a.xlsx", "B.pdf", "c.docx"]),  # 種類（Excel / PDF / Word）
            (4, ["a.xlsx", "B.pdf", "c.docx"]),  # 札
            (5, ["B.pdf", "c.docx", "a.xlsx"]),  # シート。Excel だけにある
            (6, ["c.docx", "a.xlsx", "B.pdf"]),  # 枚数。数として比べ（9 < 10）、まだのものが先
            (7, ["c.docx", "B.pdf", "a.xlsx"]),  # プリンター。無いものは「自動」として並ぶ
            (8, ["B.pdf", "c.docx", "a.xlsx"]),  # 状態（失敗 / 完了 / 待機）
        ):
            with self.subTest(column=column):
                self.manager._jobs = [pdf, excel, word]
                self.manager.sort_jobs(column)
                self.assertEqual(self.names(), expected)
        self.assertEqual(self.changes, 9)
        self.manager.sort_jobs(6, descending=True)
        self.assertEqual(self.names(), ["B.pdf", "a.xlsx", "c.docx"])

    def test_numbers_in_names_are_sorted_by_their_size(self):
        """エクスプローラーと同じ順。1, 10, 2 と並ぶと、紙も、その順に出る。"""
        self.manager.add_files(["C:/10月/a2.pdf", "C:/9月/a10.pdf", "C:/9月/A9.pdf"])
        self.manager.sort_jobs(1)
        self.assertEqual(self.names(), ["a2.pdf", "A9.pdf", "a10.pdf"])
        self.manager.sort_jobs(2)
        self.assertEqual(self.names(), ["A9.pdf", "a10.pdf", "a2.pdf"])

    def test_sorting_by_the_place_keeps_the_files_of_a_folder_together(self):
        """見えているのはフォルダーの名前。下のフォルダーのファイルが途中に割り込むと、紙も 2 つに分かれて出る。"""
        self.manager.add_files(["C:/仕事/b.pdf", "C:/仕事/a/x.pdf", "C:/仕事/A.pdf", "C:/あ/z.pdf"])
        self.manager.sort_jobs(2)
        self.assertEqual(self.names(), ["z.pdf", "A.pdf", "b.pdf", "x.pdf"])

    def test_sorting_by_the_kind_keeps_old_and_new_formats_together(self):
        """同じ「Word文書」のうち .doc だけ離れて並ぶと、まとめて選んで印刷したつもりで、そこだけ漏れる。"""
        self.add(
            "1.doc", "2.xls", "3.ppt", "4.docx", "5.xlsm", "6.pdf", "7.pptx", "8.xlsx", "9.doc", "10.ppt", "11.xls"
        )
        self.manager.sort_jobs(4)
        self.assertEqual(
            self.names(),
            ["2.xls", "5.xlsm", "8.xlsx", "11.xls", "6.pdf", "3.ppt", "7.pptx", "10.ppt", "1.doc", "4.docx", "9.doc"],
        )

    def test_sorting_by_the_sheets_tells_a_choice_from_all_sheets(self):
        """全シートが出る行と、選んだシートだけの行。混ざって並ぶと、枚数の多い行を見落とす。"""
        everything, chosen = self.add("全部.xlsx", "選んだ.xlsx")
        chosen.excel_sheets = ["4月"]
        self.manager.sort_jobs(5)
        self.assertEqual(self.manager.jobs(), [chosen, everything])

    def test_sorting_by_the_status_groups_the_same_words_in_every_language(self):
        """「失敗」だけを固めて見たいときに押す列。どの状態も、画面に見えている言葉の順に並ぶ。"""
        for language, expected in (
            ("ja", ["CANCELLED", "SKIPPED", "PRINTING", "FAILED", "SUCCESS", "WAITING"]),
            ("ko", ["SKIPPED", "WAITING", "FAILED", "SUCCESS", "PRINTING", "CANCELLED"]),
        ):
            with self.subTest(language=language):
                set_language(language)
                self.manager.clear()
                for job, status in zip(self.add(*[f"{number}.pdf" for number in range(6)]), JobStatus):
                    job.status = status
                self.manager.sort_jobs(8)
                self.assertEqual([job.status.name for job in self.manager.jobs()], expected)

    def test_sorting_by_the_kind_and_sheets_uses_the_words_on_the_screen(self):
        """札・シートの列は、いまの言語で見えている文字の順に並ぶ。"""
        set_language("en")
        jobs = self.add("z.xlsx", "y.pptx", "x.docx", "w.pdf")
        jobs[0].excel_sheets = ["B" * 30]
        self.manager.sort_jobs(4)
        self.assertEqual(self.names(), ["z.xlsx", "w.pdf", "y.pptx", "x.docx"])
        self.manager.sort_jobs(5)
        self.assertEqual(self.names()[-1], "z.xlsx")
        # シートを選んでいない Excel は「All sheets」。選んだ「B…」より前に来る。
        self.manager.add_files(["C:/書類/v.xlsx"])
        self.manager.sort_jobs(5)
        self.assertEqual(self.names()[-2:], ["v.xlsx", "z.xlsx"])
        self.manager.sort_jobs(99)
        self.assertEqual(self.names()[-1], "z.xlsx")


class EditJobsTest(JobManagerTestCase):
    def test_only_the_selected_jobs_are_switched_off(self):
        """チェックを外した行だけが、印刷の対象から外れる。"""
        first, second, third = self.add("a.pdf", "b.pdf", "c.pdf")
        self.manager.set_job_enabled(first.id, False)
        self.assertEqual(self.updated, [first.id])
        self.manager.set_jobs_enabled([second.id], False)
        self.assertEqual(self.changes, 1)
        self.assertEqual(self.manager.get_enabled_jobs(), [third])
        self.manager.set_jobs_enabled([first.id, second.id], True)
        self.assertEqual(self.manager.get_enabled_jobs(), [first, second, third])

    def test_a_printer_chosen_by_hand_is_protected_from_the_rules(self):
        """手で決めた行まで「ルールで自動設定」が書き換えると、選び直した意味が無くなる。"""
        first, second, third = self.add("a.pdf", "b.pdf", "c.pdf")
        self.manager.set_job_printer(first.id, "カラー機")
        self.assertEqual(self.updated, [first.id])
        self.manager.set_jobs_printer([second.id], "大判機")
        self.assertEqual(self.changes, 1)
        self.context.rules = {".pdf": {"printer": "伝票"}}
        self.manager.apply_rules()
        self.assertEqual([job.printer_name for job in self.manager.jobs()], ["カラー機", "大判機", "伝票"])
        self.assertEqual(self.changes, 2)

    def test_overwriting_everything_with_the_rules_also_clears_the_protection(self):
        """「ルールで全部上書き」のあとは、次のルール変更にも普通についてくる。"""
        (job,) = self.add("a.pdf")
        self.manager.set_job_printer(job.id, "カラー機")
        self.context.rules = {".pdf": {"printer": "伝票"}}
        self.manager.apply_rules(force=True)
        self.assertEqual((job.printer_name, job.manual_printer), ("伝票", False))
        self.context.rules = {}
        self.manager.apply_rules()
        self.assertEqual(job.printer_name, "既定")

    def test_changing_copies_duplex_or_paper_reaches_the_jobs_already_listed(self):
        """並べたあとで「2 部」に変えた人は、並んでいるもの全部が 2 部になると思っている。"""
        self.add("a.pdf", "b.docx")
        settings = self.context.settings
        settings.copies, settings.duplex, settings.paper_size = 2, DuplexMode.SHORT_EDGE, "B5"
        self.manager.apply_settings_to_jobs()
        for job in self.manager.jobs():
            self.assertEqual((job.copies, job.duplex, job.paper_size), (2, DuplexMode.SHORT_EDGE, "B5"))
        self.assertEqual(self.changes, 1)

    def test_only_the_selected_jobs_are_removed(self):
        """消すのは選んだ行だけ。"""
        first, second, third = self.add("a.pdf", "b.pdf", "c.pdf")
        self.manager.remove_jobs([first.id, third.id])
        self.assertEqual((self.manager.jobs(), self.changes), ([second], 1))
        self.manager.remove_jobs([])
        self.manager.remove_jobs(["もう無い番号"])
        self.assertEqual((self.manager.jobs(), self.changes), ([second], 1))

    def test_clearing_empties_the_list(self):
        """空にしたはずの一覧に残りがあると、次の印刷に混ざる。"""
        self.add("a.pdf", "b.pdf")
        self.manager.clear()
        self.assertEqual((self.manager.job_count(), self.changes), (0, 1))

    def test_the_caller_cannot_change_the_queue_through_the_list_it_was_given(self):
        """印刷中のスレッドも同じ一覧を読む。渡した一覧をいじられて、並びが崩れないように。"""
        self.add("a.pdf", "b.pdf")
        self.manager.jobs().clear()
        self.assertEqual(self.names(), ["a.pdf", "b.pdf"])
        self.assertEqual(self.manager.get_job(1).file_name, "b.pdf")

    def test_messages_about_a_job_that_was_removed_are_ignored(self):
        """消した行への返事が遅れて届いても、落ちず、別の行にも付けない。"""
        (job,) = self.add("a.pdf")
        before = PrintJob(**vars(job))
        self.manager.set_job_enabled("無い", False)
        self.manager.set_job_printer("無い", "伝票")
        self.manager.set_job_sheets("無い", ["4月"])
        self.manager.set_job_status("無い", JobStatus.FAILED, "x")
        self.manager.set_jobs_enabled(["無い"], False)
        self.manager.set_jobs_printer(["無い"], "伝票")
        self.manager.reset_statuses_for(["無い"])
        self.assertEqual(job, before)
        self.assertEqual((self.changes, self.updated), (0, []))
        self.assertIsNone(self.manager.find_job_by_id("無い"))

    def test_the_sheet_names_come_from_the_workbook(self):
        """選ぶ画面には、そのブックのシートが出る。"""
        asked = []

        class Backend:
            def __init__(self, context):
                asked.append(context)

            def list_sheets(self, path):
                asked.append(path)
                return ["4月", "5月"]

        self.patch(job_manager, "ExcelBackend", Backend)
        self.assertEqual(self.manager.list_excel_sheets("C:/a.xlsx"), ["4月", "5月"])
        self.assertEqual(asked, [self.context, "C:/a.xlsx"])


class StatusTest(JobManagerTestCase):
    def test_a_failure_keeps_the_reason_and_the_next_success_clears_it(self):
        """やり直して成功したのに、前の失敗の理由が残っていると、出たのか出ていないのか分からない。"""
        (job,) = self.add("a.pdf")
        self.manager.set_job_status(job.id, JobStatus.FAILED, "ファイルが見つかりません。")
        self.assertEqual((job.status, job.message), (JobStatus.FAILED, "ファイルが見つかりません。"))
        self.assertEqual(job.summary, "ファイルが見つかりません。")
        self.manager.set_job_status(job.id, JobStatus.SUCCESS)
        self.assertEqual((job.status, job.message, job.summary), (JobStatus.SUCCESS, "", ""))
        self.assertEqual(self.updated, [job.id, job.id])

    def test_a_cancelled_job_is_not_reported_as_a_failure(self):
        """自分で止めたものに「印刷に失敗しました」と出ると、プリンターの故障だと思う。"""
        (job,) = self.add("a.pdf")
        self.manager.set_job_status(job.id, JobStatus.CANCELLED, "キャンセルしました")
        self.assertEqual((job.status, job.summary), (JobStatus.CANCELLED, ""))
        self.assertEqual(self.manager.get_failed_jobs(), [])

    def test_the_summary_tells_the_user_what_to_check(self):
        """原因の見出しが違うと、紙を替えればいいだけなのに、ケーブルを調べ始める。"""
        (job,) = self.add("a.pdf")
        for message, expected in (
            ("PDF 印刷には PyMuPDF が必要です。", "PDF 印刷に必要な部品が見つかりません。"),
            ("PyMuPDF is required", "PDF 印刷に必要な部品が見つかりません。"),
            ("Excel 印刷には pywin32 が必要です。", "Office 印刷に必要な部品が見つかりません。"),
            ("No module named 'win32com'", "Office 印刷に必要な部品が見つかりません。"),
            ("Word の用紙サイズが選択したサイズと一致しません。", "用紙サイズが一致しません。"),
            ("paper size does not match", "用紙サイズが一致しません。"),
            (
                "プリンターが選択した用紙サイズに対応していません。",
                "プリンターが用紙サイズに対応していません。",
            ),
            ("paper size is not supported", "プリンターが用紙サイズに対応していません。"),
            ("Excel の用紙サイズを確認できません。", "用紙サイズに問題があります。"),
            ("File not found", "ファイルが見つかりません。"),
            ("ファイルが見つかりません。\nC:/用紙サイズの見本/プリンター.pdf", "ファイルが見つかりません。"),
            ("Failed to initialize printer", "プリンターに問題があります。"),
            ("プリンターが見つかりません。", "プリンターに問題があります。"),
            ("Access is denied.", "権限が足りません。"),
            ("このファイルを開く権限がありません", "権限が足りません。"),
            ("PDF の読み込みに失敗しました。", "印刷に失敗しました。"),
            ("pymupdf: cannot open broken document", "印刷に失敗しました。"),
        ):
            with self.subTest(message=message):
                self.manager.set_job_status(job.id, JobStatus.FAILED, message)
                self.assertEqual(job.summary, expected)

    def test_only_failed_jobs_are_printed_again(self):
        """「失敗だけ再印刷」で成功ぶんまで出ると、同じ書類が 2 部になる。"""
        done, failed, _waiting = self.add("a.pdf", "b.pdf", "c.pdf")
        self.manager.set_job_status(done.id, JobStatus.SUCCESS)
        self.manager.set_job_status(failed.id, JobStatus.FAILED, "Access is denied.")
        self.assertEqual(self.manager.get_failed_jobs(), [failed])

    def test_a_failed_row_switched_off_by_hand_is_not_printed_again(self):
        """チェックを外すのは「これは出さない」の印。「失敗だけ再印刷」で、勝手に出てはいけない。"""
        off, on = self.add("a.pdf", "b.pdf")
        for job in (off, on):
            self.manager.set_job_status(job.id, JobStatus.FAILED, "Access is denied.")
        self.manager.set_job_enabled(off.id, False)
        self.assertEqual(self.manager.get_failed_jobs(), [on])

    def test_starting_a_new_run_puts_every_job_back_to_waiting(self):
        """前回の「完了」が残っていると、今回まだ出ていないものが、出たように見える。"""
        jobs = self.add("a.pdf", "b.pdf")
        self.manager.set_job_status(jobs[0].id, JobStatus.SUCCESS)
        self.manager.set_job_status(jobs[1].id, JobStatus.FAILED, "Access is denied.")
        self.manager.reset_statuses()
        for job in jobs:
            self.assertEqual((job.status, job.message, job.summary), (JobStatus.WAITING, "", ""))
        self.assertEqual(self.changes, 1)

    def test_printing_a_selection_resets_only_that_selection(self):
        """選んだ行だけ印刷し直すとき、ほかの行の「完了」「失敗」は記録として残す。"""
        first, second = self.add("a.pdf", "b.pdf")
        for job in (first, second):
            self.manager.set_job_status(job.id, JobStatus.FAILED, "Access is denied.")
        self.manager.reset_statuses_for([first.id])
        self.assertEqual((first.status, first.message, first.summary), (JobStatus.WAITING, "", ""))
        self.assertEqual((second.status, second.message), (JobStatus.FAILED, "Access is denied."))
        self.assertEqual(self.changes, 1)

    def test_a_refused_access_is_recognized_as_windows_and_python_really_say_it(self):
        """日本語の Windows は「Access is denied」とは言わない。「接続できません」と出て、ケーブルを調べ始める。"""
        (job,) = self.add("a.docx")
        for message in (
            "(-2147024891, 'アクセスが拒否されました。', None, None)",
            "(5, 'StartDocPrinter', 'アクセスが拒否されました。')",
            "[Errno 13] Permission denied: 'a.docx'",
        ):
            with self.subTest(message=message):
                self.manager.set_job_status(job.id, JobStatus.FAILED, message)
                self.assertEqual(job.summary, "権限が足りません。")

    def test_the_reasons_a_pdf_was_refused_are_recognized_in_every_language(self):
        """どの言語でも、見出しと理由が食い違わないこと。用紙の話なのに「接続できません」と出ると、配線を調べ始める。"""
        (job,) = self.add("a.pdf")
        for reason, summary in (
            ("pdf_refused_printer", "fail_printer"),
            ("pdf_refused_start", "fail_printer"),
            ("pdf_refused_page", "fail_printer"),
            ("pdf_refused_paper", "fail_paper_unsupported"),
            ("pdf_refused_damaged", "msg_print_failed"),
            ("pdf_refused_memory", "msg_print_failed"),
            ("pdf_refused_password", "msg_print_failed"),
        ):
            for language in TRANSLATIONS:
                with self.subTest(reason=reason, language=language):
                    set_language(language)
                    message = t(reason, printer="複合機", paper="B5", page=3)
                    self.manager.set_job_status(job.id, JobStatus.FAILED, message)
                    self.assertEqual(job.summary, t(summary))

    def test_every_reason_has_the_right_headline_in_every_language(self):
        """理由の文も、画面の言語で出る。言葉を見て見出しを決めているので、どの言語でも同じ見出しになること。"""
        (job,) = self.add("a.pdf")
        for reason, headline, values in (
            ("error_needs_part", "fail_pdf_part", {"app": "PDF", "part": "PyMuPDF"}),
            ("error_needs_part", "fail_office_part", {"app": "Excel", "part": "pywin32"}),
            ("error_paper_unsupported", "fail_paper_unsupported", {}),
            ("error_paper_mismatch", "fail_paper_mismatch", {"app": "Word"}),
            ("error_excel_paper", "fail_paper", {}),
            ("fail_file_missing", "fail_file_missing", {}),
            ("error_printer_missing", "fail_printer", {}),
            ("error_office_missing", "msg_print_failed", {}),
            ("error_sheet_missing", "msg_print_failed", {"sheet": "売上"}),
            ("error_pdf_unreadable", "msg_print_failed", {}),
            ("error_pdf_empty", "msg_print_failed", {}),
            ("error_pdf_timeout", "msg_print_failed", {}),
            ("error_pdf_silent", "msg_print_failed", {"code": "C0000005"}),
            ("error_unexpected", "msg_print_failed", {}),
        ):
            for language in TRANSLATIONS:
                with self.subTest(reason=reason, language=language, **values):
                    set_language(language)
                    self.manager.set_job_status(job.id, JobStatus.FAILED, t(reason, **values))
                    self.assertEqual(job.summary, t(headline))

    def test_the_summary_is_in_the_language_of_the_screen(self):
        """英語の画面で「Failed: 用紙サイズが一致しません。」と出ても、何を直せばいいのか読めない。"""
        (job,) = self.add("a.pdf")
        set_language("en")
        for message in (
            "PDF 印刷には PyMuPDF が必要です。",
            "Excel 印刷には pywin32 が必要です。",
            "Word の用紙サイズが選択したサイズと一致しません。",
            "プリンターが選択した用紙サイズに対応していません。",
            "Excel の用紙サイズを確認できません。",
            "ファイルが見つかりません。",
            "プリンターが見つかりません。",
            "Access is denied.",
            "PDF の読み込みに失敗しました。",
        ):
            with self.subTest(message=message):
                self.manager.set_job_status(job.id, JobStatus.FAILED, message)
                self.assertRegex(job.summary, r"^[ -~]+$")


class PageCountTest(JobManagerTestCase):
    """一覧の「枚数」の列。印刷する前に、どれだけ紙が要るかを見るためのもの。"""

    def test_the_pages_are_counted_when_a_file_is_added(self):
        """頼んだ内容と返事が、同じ行に結び付くこと。"""
        pdf, excel = self.add("a.pdf", "b.xlsx")
        (worker,) = FakeWorker.created
        self.assertTrue(worker.running)
        asked = [(r.job_id, r.file_path, r.file_type, r.excel_sheets) for r in worker.requests]
        self.assertEqual(
            asked, [(pdf.id, pdf.file_path, FileType.PDF, []), (excel.id, excel.file_path, FileType.EXCEL, [])]
        )
        worker.page_count_ready.emit(excel.id, 12, worker.requests[1].revision)
        worker.page_count_failed.emit(pdf.id, worker.requests[0].revision)
        self.assertEqual((excel.page_count, excel.page_count_failed), (12, False))
        self.assertEqual((pdf.page_count, pdf.page_count_failed), (None, True))
        self.assertEqual(self.updated, [excel.id, pdf.id])

    def test_choosing_sheets_counts_again_with_only_those_sheets(self):
        """20 シートのうち 1 つだけ選んだのに、全シートぶんの枚数が出たままだと、紙を用意しすぎる。"""
        (job,) = self.add("a.xlsx")
        (first,) = FakeWorker.created
        first.page_count_ready.emit(job.id, 40, first.requests[0].revision)
        first.finish()
        self.manager.set_job_sheets(job.id, ["4月"])
        self.assertEqual(job.excel_sheets, ["4月"])
        self.assertIsNone(job.page_count)
        self.assertEqual(FakeWorker.created[-1].requests[0].excel_sheets, ["4月"])

    def test_the_setting_decides_whether_sheets_are_turned_before_counting(self):
        """「自動で調整」だけは、聞かずに横向きにして印刷する。ほかは、ファイルの向きで何枚かを見せる。"""
        for mode, turned in (("auto", True), ("ask", False), ("none", False)):
            with self.subTest(mode=mode):
                self.context.settings.excel_orientation_mode = mode
                self.manager.clear()
                self.add("a.xlsx")
                self.assertEqual([request.turn_sheets for request in FakeWorker.created[-1].requests], [turned])
                FakeWorker.created[-1].finish()

    def test_another_way_to_turn_sheets_counts_only_the_workbooks_again(self):
        """枚数が変わるのは Excel だけ。300 件の PDF まで数え直すと、そのあいだ、枚数が全部消える。"""
        pdf, counted, failed = self.add("a.pdf", "b.xlsx", "c.xls")
        (first,) = FakeWorker.created
        first.page_count_ready.emit(pdf.id, 3, pdf.page_count_revision)
        first.page_count_ready.emit(counted.id, 8, counted.page_count_revision)
        first.page_count_failed.emit(failed.id, failed.page_count_revision)
        first.finish()
        self.manager.count_excel_again()
        self.assertEqual([request.job_id for request in FakeWorker.created[-1].requests], [counted.id, failed.id])
        self.assertEqual([job.page_count for job in (pdf, counted, failed)], [3, None, None])
        self.assertFalse(failed.page_count_failed)
        self.assertEqual(self.changes, 1, "古い枚数を、画面に残さない")

    def test_another_way_to_turn_sheets_does_not_wait_for_the_old_count(self):
        """もう要らない枚数を最後まで数えてから、数え直しを始めると、倍の時間がかかる。残っていた PDF も忘れない。"""
        excel, pdf = self.add("a.xlsx", "b.pdf")
        (first,) = FakeWorker.created
        self.add("c.xlsx")
        old = first.requests[0].revision
        self.manager.count_excel_again()
        self.assertTrue(first.interrupted)
        first.page_count_ready.emit(excel.id, 8, old)
        self.assertIsNone(excel.page_count, "前の決め方で数えた枚数")
        first.finish()
        self.assertEqual(
            [Path(r.file_path).name for r in FakeWorker.created[-1].requests], ["a.xlsx", "b.pdf", "c.xlsx"]
        )

    def test_a_file_that_could_not_be_counted_is_counted_again_after_choosing_sheets(self):
        """数えられなかった印「-」が残ったままだと、数え直しているのか、あきらめたのか分からない。"""
        (job,) = self.add("a.xlsx")
        (first,) = FakeWorker.created
        first.page_count_failed.emit(job.id, first.requests[0].revision)
        first.finish()
        self.assertTrue(job.page_count_failed)
        self.manager.set_job_sheets(job.id, ["4月"])
        self.assertEqual((job.page_count, job.page_count_failed), (None, False))
        second = FakeWorker.created[-1]
        second.page_count_ready.emit(job.id, 2, second.requests[0].revision)
        self.assertEqual((job.page_count, job.page_count_failed), (2, False))

    def test_an_answer_to_an_old_question_is_ignored(self):
        """シートを選び直したあとに、選び直す前の枚数が遅れて届いても、新しい枚数を上書きしない。"""
        (job,) = self.add("a.xlsx")
        (first,) = FakeWorker.created
        old = first.requests[0].revision
        self.manager.set_job_sheets(job.id, ["4月"])
        first.page_count_ready.emit(job.id, 40, old)
        first.page_count_failed.emit(job.id, old)
        self.assertEqual((job.page_count, job.page_count_failed), (None, False))

    def test_an_answer_about_a_removed_job_is_ignored(self):
        """数えている間に消した行の返事が届いても、落ちない。"""
        gone, kept = self.add("a.pdf", "b.pdf")
        (worker,) = FakeWorker.created
        self.manager.remove_jobs([gone.id])
        self.updated.clear()
        worker.page_count_ready.emit(gone.id, 3, 1)
        worker.page_count_failed.emit(gone.id, 1)
        self.assertEqual((kept.page_count, kept.page_count_failed, self.updated), (None, False, []))

    def test_files_added_while_counting_wait_for_their_turn(self):
        """数えるたびに Office が起動する。同時に走らせず、終わってから残りをまとめて数える。取りこぼしもしない。"""
        self.add("a.pdf")
        later = self.add("b.pdf", "c.pdf")[1:]
        self.assertEqual(len(FakeWorker.created), 1)
        FakeWorker.created[0].finish()
        self.assertEqual(len(FakeWorker.created), 2)
        second = FakeWorker.created[1]
        self.assertTrue(second.running)
        self.assertEqual([r.job_id for r in second.requests], [job.id for job in later])
        second.finish()
        self.assertEqual(len(FakeWorker.created), 2)

    def test_clearing_the_list_drops_the_files_still_waiting_to_be_counted(self):
        """空にしたあとも、裏で Office が開き続けないように。"""
        self.add("a.pdf")
        self.add("b.pdf")
        self.manager.clear()
        FakeWorker.created[0].finish()
        self.assertEqual(len(FakeWorker.created), 1)

    def test_removing_a_file_while_counting_asks_again_only_for_the_rest(self):
        """数え終わったものや数えられなかったものまで数え直すと、1 行消すたびに、Office が全部のファイルを開き直す。"""
        done, failed, gone, waiting = self.add("a.pdf", "b.xlsx", "c.pdf", "d.docx")
        (first,) = FakeWorker.created
        first.page_count_ready.emit(done.id, 3, done.page_count_revision)
        first.page_count_failed.emit(failed.id, failed.page_count_revision)
        self.manager.remove_jobs([gone.id])
        self.assertTrue(first.interrupted)
        first.finish()
        self.assertEqual([request.job_id for request in FakeWorker.created[1].requests], [waiting.id])

    def test_a_late_finish_signal_does_not_throw_away_the_running_count(self):
        """前の数え上げの「終わった」が届く前に次を足すと、動いているスレッドが捨てられ、アプリごと落ちる。"""
        self.add("a.pdf")
        first = FakeWorker.created[0]
        first.running = False  # もう終わったが、知らせはまだ届いていない（大きいフォルダーを読んでいる間など）
        self.add("b.pdf")
        second = FakeWorker.created[1]
        first.finished.emit()
        self.assertIs(self.manager._page_count_worker, second)
        self.add("c.pdf")
        self.assertEqual(len(FakeWorker.created), 2)
        second.finish()
        self.assertEqual([Path(request.file_path).name for request in FakeWorker.created[2].requests], ["c.pdf"])


class RealPageCountTest(AppTestCase):
    def test_a_real_pdf_gets_its_page_count_from_the_background_thread(self):
        """差し替えなしで通す 1 本。画面の「...」が、いつまでも枚数に変わらないことがないように。"""
        import pymupdf

        path = self.folder / "3枚.pdf"
        with pymupdf.open() as doc:
            for _ in range(3):
                doc.new_page()
            doc.save(path)
        broken = self.folder / "壊れた.pdf"
        broken.write_bytes(b"not a pdf")
        self.patch(job_manager, "get_default_printer_name", return_value="")
        manager = JobManager(self.context)
        manager.add_files([str(path), str(broken)])
        good, bad = manager.jobs()
        self.assertEqual(Path(good.file_path), path)
        # スレッドが片づくまで待つ（動いたまま捨てると、Qt がプロセスごと落とす）。
        wait_until(lambda: manager._page_count_worker is None)
        self.assertEqual((good.page_count, good.page_count_failed), (3, False))
        self.assertEqual((bad.page_count, bad.page_count_failed), (None, True))

    def test_removed_files_are_not_opened_any_more(self):
        """違うフォルダーを足して消し、やり直す。消したぶんを全部開き終わるまで、新しい枚数が出ない。"""
        from threading import Event

        opened: list[str] = []
        gate = Event()

        def count(path: str) -> int:
            opened.append(Path(path).name)
            gate.wait(10)
            return 1

        self.patch("app.controller.page_count_worker._count_pdf", count)
        self.patch(job_manager, "get_default_printer_name", return_value="")
        manager = JobManager(self.context)
        manager.add_files(["C:/1.pdf", "C:/2.pdf", "C:/3.pdf"])
        manager.add_files(["C:/4.pdf", "C:/5.pdf"])
        wait_until(lambda: opened == ["1.pdf"])
        manager.remove_jobs([job.id for job in manager.jobs() if job.file_name != "5.pdf"])
        gate.set()
        wait_until(lambda: manager._page_count_worker is None)
        self.assertEqual(opened, ["1.pdf", "5.pdf"])
        self.assertEqual([(job.file_name, job.page_count) for job in manager.jobs()], [("5.pdf", 1)])


if __name__ == "__main__":
    unittest.main()
