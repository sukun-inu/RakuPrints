"""一覧に出すページ数の数え上げ（app/controller/page_count_worker.py）。Office は偽物、PDF は本物を作って数える。"""

import sys
import unittest
from unittest import mock

import pymupdf
from PySide6 import QtCore

from app.controller.page_count_worker import PageCountRequest, PageCountWorker
from app.model.print_job import FileType
from tests.fake_office import ComError, Document, OfficeTestCase, Presentation, Sheet, Workbook, Worksheets
from tests.support import wait_until

PDF, WORD, EXCEL, PPT = FileType.PDF, FileType.WORD, FileType.EXCEL, FileType.PPT
FAILED = "失敗"


class PageCountWorkerTest(OfficeTestCase):
    def setUp(self):
        super().setUp()
        self.requests: list[PageCountRequest] = []
        self.answers: list[tuple[str, object, int]] = []

    def ask(self, file_type: FileType, content=None, sheets=(), name: str = "", turn: bool = False) -> str:
        """1 件ぶんの頼みを足して、その番号を返す。`content` は Office の文書（か、開いたときの例外）。"""
        job_id = name or f"{len(self.requests) + 1}"
        path = f"C:/文書/{job_id}"
        if content is not None:
            self.office.files[path] = content
        self.requests.append(PageCountRequest(job_id, path, file_type, list(sheets), 100 + len(self.requests), turn))
        return job_id

    def ask_pdf(self, pages: int) -> str:
        path = self.folder / f"{pages}ページ.pdf"
        with pymupdf.open() as document:
            for _ in range(pages):
                document.new_page()
            document.save(path)
        self.requests.append(PageCountRequest(str(path), str(path), PDF, [], 7))
        return str(path)

    def worker(self) -> PageCountWorker:
        worker = PageCountWorker(self.requests)
        worker.page_count_ready.connect(lambda job_id, count, revision: self.answers.append((job_id, count, revision)))
        worker.page_count_failed.connect(lambda job_id, revision: self.answers.append((job_id, FAILED, revision)))
        return worker

    def count(self) -> dict[str, object]:
        """全部数えて、番号ごとの答えを返す。どの頼みにも、ちょうど 1 回ずつ、頼んだ順に答えること。"""
        self.worker().run()
        self.assertEqual([job_id for job_id, _, _ in self.answers], [request.job_id for request in self.requests])
        return {job_id: result for job_id, result, _ in self.answers}


class CountTest(PageCountWorkerTest):
    def test_every_kind_of_file_is_counted(self):
        """紙が何枚いるかを、印刷の前に見て決める。3 枚と 300 枚を取り違えると、止めるのが間に合わない。"""
        pdf = self.ask_pdf(3)
        word = self.ask(WORD, Document(pages=12))
        excel = self.ask(EXCEL, Workbook(Sheet("売上", pages=4), Sheet("経費", pages=1)))
        slides = self.ask(PPT, Presentation(slides=30))
        self.assertEqual(self.count(), {pdf: 3, word: 12, excel: 5, slides: 30})

    def test_the_answer_carries_the_revision_it_was_asked_with(self):
        """シートを選び直すと数え直す。前の頼みの答えが遅れて届いても、新しい数を上書きしないための番号。"""
        self.ask(WORD, Document(pages=2))
        self.ask(WORD, ComError("壊れています"))
        self.count()
        self.assertEqual([revision for _, _, revision in self.answers], [100, 101])

    def test_only_the_selected_sheets_are_counted(self):
        """1 シートだけ選んだのにブック全体の枚数が出ると、多すぎると思って印刷をやめてしまう。"""
        book = Workbook(Sheet("売上", pages=4), Sheet("明細", pages=200), Sheet("経費", pages=2))
        job = self.ask(EXCEL, book, sheets=["売上", "経費"])
        self.assertEqual(self.count(), {job: 6})

    def test_a_sheet_that_will_be_turned_is_counted_the_way_it_comes_out(self):
        """印刷するときに横向きにするシートは、縦向きの枚数を見せると、出てくる紙より多い。"""
        for turn, pages in ((True, 6), (False, 9)):
            for chosen in ([], ["明細", "様式"]):
                with self.subTest(turn=turn, chosen=chosen):
                    self.requests, self.answers = [], []
                    book = Workbook(Sheet("明細", size=(400, 200), pages=(8, 5)), Sheet("様式", size=(400, 200)))
                    job = self.ask(EXCEL, book, sheets=chosen, turn=turn)
                    self.assertEqual(self.count(), {job: pages})

    def test_the_page_breaks_are_counted_when_excel_does_not_give_the_pages(self):
        """古い Excel は Pages に答えない。縦 2 つ・横 1 つの改ページなら、3 x 2 で 6 枚。"""
        broken = self.ask(EXCEL, Workbook(Sheet("売上", pages=None, breaks=(2, 1))))
        single = self.ask(EXCEL, Workbook(Sheet("売上", pages=None, breaks=(0, 0))))
        self.assertEqual(self.count(), {broken: 6, single: 1})

    def test_sheets_with_nothing_on_them_use_no_paper(self):
        """使っていない Sheet2 と Sheet3 が残ったブックは多い。1 枚ずつと数えると、出てくる紙より多い。"""
        blank = [Sheet(name, pages=0, breaks=(0, 0)) for name in ("Sheet2", "Sheet3")]
        for chosen in ([], ["請求書", "Sheet2"]):
            with self.subTest(chosen=chosen):
                self.requests, self.answers = [], []
                job = self.ask(EXCEL, Workbook(Sheet("請求書", pages=2), *blank), sheets=chosen)
                self.assertEqual(self.count(), {job: 2})

    def test_a_sheet_that_says_zero_is_asked_again_in_front(self):
        """「ページ レイアウト」で保存した国の様式。改ページの数から出すと、5 枚のブックが、2 千万枚になる。"""
        sheets = [Sheet("第１面", pages=3), Sheet("第２面", pages=0, breaks=(1023, 22126), in_front=2)]
        job = self.ask(EXCEL, Workbook(*sheets))
        self.assertEqual(self.count(), {job: 5})
        self.assertTrue(self.office.apps[0].EnableEvents)

    def test_a_protected_sheet_is_still_counted(self):
        """保護されたシートは、改ページの表示を変えさせない。それでも枚数は読める。"""

        class ProtectedSheet(Sheet):
            @property
            def DisplayPageBreaks(self) -> bool:
                return False

            @DisplayPageBreaks.setter
            def DisplayPageBreaks(self, value: bool) -> None:
                raise ComError("シートは保護されています")

        job = self.ask(EXCEL, Workbook(ProtectedSheet("保護", pages=3)))
        self.assertEqual(self.count(), {job: 3})

    def test_the_counting_does_not_change_or_lock_the_users_files(self):
        """一覧に足しただけのファイルを、書き換えたり「使用中」にしたり、窓に出したりしない。"""
        documents = [Document(), Workbook(Sheet("売上")), Presentation()]
        for file_type, document in zip((WORD, EXCEL, PPT), documents):
            self.ask(file_type, document)
        self.count()
        self.assertEqual([document.read_only for document in documents], [True, True, True])
        self.assertIs(documents[2].with_window, False)
        self.assertEqual(self.office.printouts, [])

    def test_a_whole_workbook_is_counted_the_way_it_comes_out(self):
        """グラフだけのシートは紙に出て、隠した計算用のシートは出ない。違う枚数を見せると、用意する紙が合わない。"""
        sheets = [Sheet("請求書", pages=2), Sheet("計算", pages=300, hidden=True)]
        job = self.ask(EXCEL, Workbook(*sheets, charts=["推移グラフ", "構成比"]))
        self.assertEqual(self.count(), {job: 4})


class FailureTest(PageCountWorkerTest):
    def test_a_file_that_cannot_be_opened_does_not_stop_the_rest(self):
        """1 件の失敗で止まると、残りの行がずっと「計算中」のままになる。"""
        broken = [self.ask(kind, ComError("壊れています")) for kind in (WORD, EXCEL, PPT)]
        good = [
            self.ask(WORD, Document(pages=2)),
            self.ask(EXCEL, Workbook(Sheet("売上", pages=2))),
            self.ask(PPT, Presentation(slides=2)),
        ]
        self.assertEqual(self.count(), {**dict.fromkeys(broken, FAILED), **dict.fromkeys(good, 2)})

    def test_a_missing_or_broken_pdf_fails_alone(self):
        """移動したファイルと、途中で切れたファイル。"""
        missing = self.ask(PDF)
        path = self.folder / "壊れた.pdf"
        path.write_bytes(b"\x00\x01\x02")
        self.requests.append(PageCountRequest("壊れた", str(path), PDF, [], 1))
        good = self.ask_pdf(2)
        self.assertEqual(self.count(), {missing: FAILED, "壊れた": FAILED, good: 2})

    def test_zero_pages_is_a_failure_and_not_a_number(self):
        """「0 ページ」と出すと、空の書類だと思われる。数えられなかったことが分かるようにする。"""
        self.ask(WORD, Document(pages=0))
        self.ask(PPT, Presentation(slides=0))
        self.ask(EXCEL, Workbook())
        self.ask(EXCEL, Workbook(Sheet("Sheet1", pages=0, breaks=(0, 0))))
        self.ask(EXCEL, Workbook(Sheet("売上", pages=3), Sheet("経費", pages=None)))
        self.assertEqual(set(self.count().values()), {FAILED})

    def test_a_pdf_without_pages_is_a_failure(self):
        """中身の抜けた PDF。数えられないものとして扱い、つかんだまま残さない。"""
        document = mock.Mock(page_count=0)
        document.close.side_effect = ValueError("document closed")
        self.patch(pymupdf, "open", return_value=document)
        job = self.ask(PDF)
        self.assertEqual(self.count(), {job: FAILED})
        document.close.assert_called_once_with()

    def test_a_selected_sheet_that_is_gone_is_a_failure(self):
        """無いシートを 0 枚と数えて足すと、少ない枚数を信じて紙が足りなくなる。"""
        job = self.ask(EXCEL, Workbook(Sheet("売上", pages=4)), sheets=["売上", "旧シート"])
        self.assertEqual(self.count(), {job: FAILED})

    def test_a_sheet_that_cannot_be_asked_again_is_a_failure(self):
        """0 枚と答えたまま、前に出せないシート。0 枚と数えて足すと、紙が足りなくなる。ほかの行は、数える。"""

        class StuckSheet(Sheet):
            def Activate(self) -> None:
                raise ComError("Worksheet クラスの Activate メソッドが失敗しました。")

        stuck = self.ask(EXCEL, Workbook(Sheet("売上", pages=4), StuckSheet("様式", pages=0, breaks=(1023, 22126))))
        good = self.ask(EXCEL, Workbook(Sheet("売上", pages=2)))
        self.assertEqual(self.count(), {stuck: FAILED, good: 2})
        self.assertTrue(self.office.apps[0].EnableEvents)

    def test_an_unknown_kind_of_file_fails_alone(self):
        """数え方の無いもの。ほかの行は数える。"""
        unknown = self.ask(FileType.UNKNOWN)
        word = self.ask(WORD, Document(pages=2))
        self.assertEqual(self.count(), {unknown: FAILED, word: 2})

    def test_a_pc_without_one_of_the_office_apps_counts_the_others(self):
        """Word と Excel だけの PC は多い。PowerPoint が無いことに、ほかの行を巻き込まない。"""
        self.office.not_installed = {"PowerPoint.Application"}
        slides, word = self.ask(PPT, Presentation()), self.ask(WORD, Document(pages=2))
        self.assertEqual(self.count(), {slides: FAILED, word: 2})

    def test_without_pywin32_the_pdfs_are_still_counted(self):
        """Office の部品が無い PC でも、PDF だけの人は困らずに使える。"""
        self.replace_module("pythoncom", None)
        office = [self.ask(kind, Document()) for kind in (WORD, EXCEL, PPT)]
        pdf = self.ask_pdf(2)
        self.assertEqual(self.count(), {**dict.fromkeys(office, FAILED), pdf: 2})

    def test_without_pymupdf_the_office_files_are_still_counted(self):
        """逆に、PDF の部品が無くても、Office の書類は数える。"""
        pdf, word = self.ask_pdf(2), self.ask(WORD, Document(pages=2))
        with mock.patch.dict(sys.modules, {"pymupdf": None}):
            self.assertEqual(self.count(), {pdf: FAILED, word: 2})

    def test_a_document_that_crashes_word_does_not_spoil_the_ones_after_it(self):
        """壊れた文書で、Word ごと落ちることがある。落ちた Word に聞き続けると、後ろの行が全部「-」になる。"""

        class Crasher(Document):
            def ComputeStatistics(self, statistic: int) -> int:
                self.app.crash()
                raise ComError("RPC サーバーを利用できません")

        crasher = self.ask(WORD, Crasher())
        after = [self.ask(WORD, Document(pages=2)), self.ask(WORD, Document(pages=2))]
        self.assertEqual(self.count(), {crasher: FAILED, **dict.fromkeys(after, 2)})

    def test_a_powerpoint_that_crashes_while_closing_does_not_spoil_the_next_file(self):
        """閉じるところで落ちたときは、その資料の数は出ている。落ちた PowerPoint に聞き続けると、残りが「-」になる。"""

        class Crasher(Presentation):
            def Close(self) -> None:
                self.app.crash()
                raise ComError("RPC サーバーを利用できません")

        jobs = [self.ask(PPT, Crasher(slides=2)), self.ask(PPT, Presentation(slides=2))]
        self.assertEqual(self.count(), dict.fromkeys(jobs, 2))


class OfficeAppsTest(PageCountWorkerTest):
    def test_each_office_app_is_started_once_and_closed_at_the_end(self):
        """50 個のファイルを足すたびに Word が 50 個起きると、PC が動かなくなる。"""
        for _ in range(3):
            self.ask(WORD, Document())
            self.ask(EXCEL, Workbook(Sheet("売上")))
            self.ask(PPT, Presentation())
        self.count()
        started = [line for line in self.office.log if line.startswith("DispatchEx")]
        self.assertEqual(len(started), 3)
        self.assertEqual(len(set(started)), 3)
        self.assertEqual(self.office.log.count("Quit"), 3)
        self.assert_order("CoInitialize", "DispatchEx", "Quit", "CoUninitialize")

    def test_trouble_while_closing_does_not_lose_the_counts_or_leave_an_app_behind(self):
        """閉じるときのエラーは、数え終わったあとのこと。数は出し、残りの Office も全部終わらせる。"""
        contents = {WORD: Document(pages=2), EXCEL: Workbook(Sheet("売上", pages=2)), PPT: Presentation(slides=2)}
        for file_type, content in contents.items():
            content.close_error = ComError("サーバーに接続できません")
            self.ask(file_type, content)
        self.office.quit_error = ComError("RPC サーバーを利用できません")
        self.assertEqual(set(self.count().values()), {2})
        self.assertEqual(self.office.log.count("Quit"), 3)

    def test_office_is_not_started_for_pdfs(self):
        """PDF しか使わない人に、Excel の起動を待たせない。"""
        self.ask_pdf(1)
        self.count()
        self.assertEqual(self.office.log, [])

    def test_the_counts_reach_the_window_from_the_other_thread(self):
        """本番では別のスレッドで動く。COM はスレッドごとに用意しないと、必ず失敗する。"""
        job = self.ask(WORD, Document(pages=9))
        worker = self.worker()
        worker.start()
        try:
            wait_until(lambda: bool(self.answers))
        finally:
            worker.wait(10000)
        self.assertEqual(self.answers, [(job, 9, 100)])

    def test_closing_the_app_stops_the_counting_and_closes_word(self):
        """100 件を足してすぐ閉じると、数えている途中で終わることになる。残りを数え続けると、Word を置いたまま消える。

        窓の無い Word が書類をつかんでいるので、次に開くと「使用中」と言われる。
        """

        class LastDocument(Document):
            def ComputeStatistics(self, statistic: int) -> int:
                QtCore.QThread.currentThread().requestInterruption()  # この 1 件の途中で、アプリが閉じられた
                return super().ComputeStatistics(statistic)

        first = self.ask(WORD, LastDocument(pages=2))
        self.ask(WORD, Document())
        self.ask(EXCEL, Workbook(Sheet("売上")))
        worker = self.worker()
        worker.start()
        self.assertTrue(worker.wait(10000))
        wait_until(lambda: bool(self.answers))
        self.assertEqual(self.answers, [(first, 2, 100)])
        self.assertEqual(len(self.office.opened), 1)
        self.assert_order("Open", "Close", "Quit", "CoUninitialize")

    def test_a_workbook_with_many_sheets_does_not_hold_up_the_closing(self):
        """ブックを足してすぐ閉じた。全部のシートを数えるまで待たせると、アプリは 5 秒で諦めて、Excel だけが残る。"""
        asked = []

        class ClosedMeanwhile(Worksheets):
            def __call__(self, name: str) -> Sheet:
                asked.append(name)
                QtCore.QThread.currentThread().requestInterruption()  # 1 枚目の途中で、アプリが閉じられた
                return super().__call__(name)

        book = Workbook(*(Sheet(f"{month}月") for month in range(1, 13)))
        book.Worksheets = ClosedMeanwhile(tuple(book.Worksheets))
        job = self.ask(EXCEL, book)
        worker = self.worker()
        worker.start()
        self.assertTrue(worker.wait(10000))
        wait_until(lambda: bool(self.answers))
        self.assertEqual((asked, self.answers), (["1月"], [(job, FAILED, 100)]))
        self.assert_order("Open", "Close", "Quit", "CoUninitialize")

    def test_a_document_the_user_opens_meanwhile_is_handed_over_at_once(self):
        """100 件を数えている何分かの間に、エクスプローラーで開いた書類は、このアプリの見えない Office に入ってくる。

        数え終わったところで終わらせると、打ちかけのまま消える。それまで使い続けても、数える書類が、目の前で次々に開く。
        """
        for kind, make in ((WORD, Document), (EXCEL, lambda: Workbook(Sheet("売上")))):
            with self.subTest(kind=kind):
                self.requests, self.answers = [], []
                files = [make() for _ in range(3)]
                jobs = [self.ask(kind, file, name=f"{kind.name}{number}") for number, file in enumerate(files)]
                self.office.opened_by_the_user[self.requests[0].file_path] = "書類"
                self.assertEqual(self.count(), dict.fromkeys(jobs, 1))
                first, second, third = (file.app for file in files)
                self.assertTrue(first.running)
                self.assertIsNot(second, first)
                self.assertIs(third, second)

    def test_an_excel_the_user_is_typing_into_is_handed_over_properly(self):
        """数えている間に開いたブックに、もう打ち始めている。1 度断られただけで手を放すと、確認の窓を止めたままなので、
        あとで × を押したときに、保存するかを聞かれずに消える。
        """
        book = Workbook(Sheet("売上"))
        book.typing_after = [False] * 3
        job = self.ask(EXCEL, book)
        self.office.opened_by_the_user[self.requests[0].file_path] = "書類"
        self.assertEqual(self.count(), {job: 1})
        self.assertGreater(self.office.waited, 0, "断られなかった")

    def test_counting_slides_does_not_close_the_powerpoint_the_user_is_working_in(self):
        """一覧に .pptx を足しただけで、利用者が作りかけの資料ごと、PowerPoint が閉じてしまう。"""
        self.office.users_presentations = 1
        slides = self.ask(PPT, Presentation(slides=2))
        self.assertEqual(self.count(), {slides: 2})
        self.assertNotIn("Quit", self.office.log)

    def test_slides_the_user_is_working_on_are_counted_without_touching_them(self):
        """作りかけの資料を、開いたまま一覧に入れた。開いているほうを閉じると、保存するかも聞かれずに消える。"""
        path = self.folder / "提案書.pptx"
        path.write_bytes(b"what was saved")
        self.office.users_slides, self.office.users_presentations = {str(path)}, 1
        self.office.copies["提案書.pptx"] = Presentation(slides=2)
        self.requests.append(PageCountRequest("提案書", str(path), PPT, [], 1))
        self.assertEqual(self.count(), {"提案書": 2})


if __name__ == "__main__":
    unittest.main()
