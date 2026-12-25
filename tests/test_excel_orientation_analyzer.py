"""印刷の前に聞く、横向きにするシート（app/controller/excel_orientation_analyzer.py）。Excel は偽物。"""

import unittest

from PySide6 import QtCore

from app.controller.excel_orientation_analyzer import ExcelOrientationAnalyzer, ExcelOrientationResult
from app.model.print_job import FileType, PrintJob
from tests.fake_office import ComError, OfficeTestCase, Sheet, Workbook, Worksheets
from tests.support import wait_until

WIDE = {"size": (400, 200), "pages": (2, 1)}  # 縦向きだと 2 枚に分かれ、横向きにすると 1 枚に入る
FORM = {"size": (400, 200)}  # 横長でも、縦向きで 1 枚に入る


class ExcelOrientationAnalyzerTest(OfficeTestCase):
    def setUp(self):
        super().setUp()
        self.failures: list[str] = []

    def book(self, name: str, *sheets: dict, **values) -> PrintJob:
        """`sheets` の中身のシートが Sheet1 から順に並んだブックを置き、その 1 件を返す。"""
        path = f"C:/帳票/{name}"
        self.office.files[path] = Workbook(*(Sheet(f"Sheet{n}", **sheet) for n, sheet in enumerate(sheets, 1)))
        return self.job(path, FileType.EXCEL, **values)

    def analyzer(self, *jobs: PrintJob) -> tuple[ExcelOrientationAnalyzer, list]:
        analyzer = ExcelOrientationAnalyzer(list(jobs))
        completed: list[list[ExcelOrientationResult]] = []
        analyzer.completed.connect(completed.append)
        analyzer.failed.connect(self.failures.append)
        return analyzer, completed

    def analyze(self, *jobs: PrintJob) -> dict[str, list[str]]:
        analyzer, completed = self.analyzer(*jobs)
        analyzer.run()
        self.assertEqual(len(completed), 1)
        self.assertEqual([result.job_id for result in completed[0]], [job.id for job in jobs])
        return {result.file_name: result.sheets for result in completed[0]}

    def test_the_sheets_that_printing_would_turn_are_named(self):
        """この答えを見て「はい」を押す。印刷するときと決め方が違うと、見せたのと違う向きで出る。"""
        found = self.analyze(self.book("集計.xlsx", WIDE, FORM, WIDE), self.book("様式.xlsx", FORM, FORM))
        self.assertEqual(found, {"集計.xlsx": ["Sheet1", "Sheet3"], "様式.xlsx": []})

    def test_only_the_selected_sheets_are_looked_at(self):
        """印刷しないシートのことまで聞かれても、答えようがない。"""
        found = self.analyze(self.book("売上.xlsx", WIDE, FORM, WIDE, excel_sheets=["Sheet2", "Sheet3"]))
        self.assertEqual(found["売上.xlsx"], ["Sheet3"])

    def test_a_hidden_sheet_is_not_asked_about(self):
        """ブックを開いても見えないシートの名前を出すと、何のことか分からない。紙にも出ない。"""
        self.assertEqual(
            self.analyze(self.book("売上.xlsx", WIDE, {**WIDE, "hidden": True})), {"売上.xlsx": ["Sheet1"]}
        )

    def test_a_broken_workbook_does_not_spoil_the_others(self):
        """1 冊が開けないだけで、残りの見立てまで出なくなるのを防ぐ。"""
        broken = self.book("壊れた.xlsx", WIDE)
        self.office.files[broken.file_path] = ComError("ファイルが壊れています")
        gone = self.book("シート無し.xlsx", WIDE, excel_sheets=["旧シート"])
        found = self.analyze(broken, gone, self.book("横長.xlsx", WIDE))
        self.assertEqual(found, {"壊れた.xlsx": [], "シート無し.xlsx": [], "横長.xlsx": ["Sheet1"]})
        self.assertEqual(self.failures, [])

    def test_the_workbooks_are_only_read_and_excel_is_closed_afterwards(self):
        """見るだけのつもりが、共有のブックをつかんだり、Excel を残したりしない。"""
        jobs = [self.book("a.xlsx", WIDE), self.book("b.xlsx", FORM)]
        self.analyze(*jobs)
        self.assertEqual([self.office.files[job.file_path].read_only for job in jobs], [True, True])
        self.assertEqual(len(self.office.apps), 1, "ブックごとに Excel を起こすと、1 冊に数秒ずつ待たされる")
        self.assert_order(
            "CoInitialize", "DispatchEx Excel", "Open", "Close", "Open", "Close", "Quit", "CoUninitialize"
        )
        self.assertEqual(self.office.printouts, [])

    def test_a_pc_without_excel_is_told_and_the_waiting_window_can_close(self):
        """知らせが来ないと「確認しています」の窓が閉じず、アプリごと終わらせるしかなくなる。"""
        self.office.not_installed = {"Excel.Application"}
        analyzer, completed = self.analyzer(self.book("a.xlsx", WIDE))
        analyzer.run()
        self.assertEqual(self.failures, ["Excel の向きを解析できませんでした。"])
        self.assertEqual(completed, [], "失敗と完了の両方が届くと、同じものを 2 回印刷してしまう")

    def test_a_missing_pywin32_is_reported_in_words(self):
        """部品の欠けた配布物を出してしまったときに、原因が画面に出る。"""
        self.replace_module("pythoncom", None)
        analyzer, completed = self.analyzer(self.book("a.xlsx", WIDE))
        analyzer.run()
        self.assertEqual(self.failures, ["Excel 印刷には pywin32 が必要です。"])
        self.assertEqual(completed, [])

    def test_the_result_reaches_the_window_from_the_other_thread(self):
        """本番では別のスレッドで動く。COM はスレッドごとに用意しないと、必ず失敗する。"""
        analyzer, completed = self.analyzer(self.book("横長.xlsx", WIDE))
        analyzer.start()
        try:
            wait_until(lambda: bool(completed or self.failures))
        finally:
            analyzer.wait(10000)
        self.assertEqual([result.sheets for result in completed[0]], [["Sheet1"]])

    def test_trouble_while_closing_one_book_neither_spoils_the_rest_nor_leaves_excel_behind(self):
        """共有フォルダーのブックは、閉じるときにエラーになることがある。見終わった分まで「解析できません」にしない。"""
        trouble = self.book("共有.xlsx", WIDE)
        self.office.files[trouble.file_path].close_error = ComError("サーバーに接続できません")
        self.office.quit_error = ComError("RPC サーバーを利用できません")
        found = self.analyze(trouble, self.book("様式.xlsx", FORM))
        self.assertEqual(list(found.values()), [["Sheet1"], []])
        self.assertEqual(self.failures, [])

    def test_a_workbook_the_user_opens_meanwhile_stays_open(self):
        """「確認中」の窓を待つ間に、エクスプローラーで開いたブックが、調べ終わると、打ちかけのまま消える。"""
        book = self.book("a.xlsx", WIDE)
        self.office.opened_by_the_user[book.file_path] = "書類"
        self.assertEqual(self.analyze(book), {"a.xlsx": ["Sheet1"]})
        self.assertTrue(self.office.apps[0].running)

    def test_closing_the_app_stops_the_check_and_closes_excel(self):
        """待ち窓もアプリも、調べている途中で閉じられる。残りを調べ続けると、見えない Excel を置いたまま消える。"""
        first, second = self.book("a.xlsx", WIDE), self.book("b.xlsx", WIDE)

        class LastBook(Workbook):
            def Close(self, SaveChanges=None) -> None:
                QtCore.QThread.currentThread().requestInterruption()  # この 1 冊の途中で、アプリが閉じられた
                super().Close(SaveChanges)

        self.office.files[first.file_path] = LastBook(Sheet("Sheet1", **WIDE))
        analyzer, completed = self.analyzer(first, second)
        analyzer.start()
        self.assertTrue(analyzer.wait(10000))
        self.app.processEvents()
        self.assertEqual(len(self.office.opened), 1)
        self.assertEqual(completed, [], "途中までの見立てで、印刷を始めない")
        self.assert_order("Open", "Close", "Quit", "CoUninitialize")

    def test_a_workbook_with_many_sheets_does_not_hold_up_the_closing(self):
        """1 枚に 1 秒近くかかる。12 か月ぶんを見終えるまで待たせると、アプリは 5 秒で諦めて消え、Excel だけが残る。"""
        asked = []

        class ClosedMeanwhile(Worksheets):
            def __call__(self, name: str) -> Sheet:
                asked.append(name)
                QtCore.QThread.currentThread().requestInterruption()  # 1 枚目の途中で、アプリが閉じられた
                return super().__call__(name)

        job = self.book("月別.xlsx", *[WIDE] * 12)
        book = self.office.files[job.file_path]
        book.Worksheets = ClosedMeanwhile(tuple(book.Worksheets))
        analyzer, completed = self.analyzer(job)
        analyzer.start()
        self.assertTrue(analyzer.wait(10000))
        self.app.processEvents()
        self.assertEqual((asked, completed), (["Sheet1"], []))
        self.assert_order("Open", "Close", "Quit", "CoUninitialize")


if __name__ == "__main__":
    unittest.main()
