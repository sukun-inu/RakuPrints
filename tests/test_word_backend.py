"""Word の印刷（app/backend/word_backend.py）。Word もプリンターも偽物（tests/fake_office.py）。"""

import itertools
import re
import unittest
from types import SimpleNamespace

from app.backend import word_backend
from app.backend.word_backend import WordBackend
from app.model.print_job import FileType
from tests.fake_office import SLIPS, USUAL, ComError, Document, OfficeTestCase

LETTER = "C:/文書/案内状.docx"


class WordBackendTest(OfficeTestCase):
    def setUp(self):
        super().setUp()
        self.backend = WordBackend(self.context)
        self.waits: list[float] = []
        self.patch(word_backend, "time", SimpleNamespace(sleep=self.waits.append))
        self.put(Document())

    def put(self, document) -> None:
        self.office.files[LETTER] = document

    def print(self, **values) -> None:
        self.backend.print(self.job(LETTER, FileType.WORD, **values))

    def margins(self) -> tuple[float, float]:
        setup = self.office.printouts[-1].setup
        return setup["LeftMargin"], setup["RightMargin"]


class PrintingTest(WordBackendTest):
    def test_the_document_goes_to_the_chosen_printer_with_the_chosen_copies(self):
        """案内状 50 部のつもりが 1 部しか出ない、別の部屋のプリンターに出る、を防ぐ。"""
        self.print(printer_name=SLIPS, copies=50)
        self.assertEqual(self.printed(), [("案内状.docx", 50, SLIPS)])

    def test_without_a_chosen_printer_it_goes_to_the_usual_one(self):
        """プリンターを選んでいない人は、Windows の「いつものプリンター」に出るつもりでいる。"""
        self.print(copies=2)
        self.assertEqual(self.printed(), [("案内状.docx", 2, USUAL)])

    def test_the_usual_printer_of_windows_is_the_same_as_before(self):
        """Word でプリンターを選ぶと、Windows の既定も変わる。次に足すファイルも、ほかのアプリも、そちらへ出る。

        閉じるところで、Word が止まることがある。戻すのは、その前。
        """
        self.print(printer_name=SLIPS)
        self.assert_order("PrintOut", f"SetDefaultPrinter {USUAL}", "Close")
        self.assertEqual(self.office.win32print.default, USUAL)
        self.put(Document(print_error=ComError("プリンターがオフラインです")))
        with self.assertRaisesRegex(ComError, "オフライン"):
            self.print(printer_name=SLIPS)
        self.assertEqual(self.office.win32print.default, USUAL)

    def test_another_window_waits_until_this_file_is_done(self):
        """もう 1 つの窓の印刷が重なると、どちらの Word も、あとから選んだプリンターへ出しかねない。"""
        self.log_the_turns()
        self.print(printer_name=USUAL)
        self.assert_order("WaitForSingleObject", "DispatchEx", "Quit", "ReleaseMutex")

    def test_the_usual_printer_is_not_set_again_when_it_has_not_changed(self):
        """決め直すと、Windows が開いている窓の全部に知らせるので、件数の分だけ、ほかのアプリがちらつく。"""
        self.print(printer_name=USUAL)
        self.assertNotIn(f"SetDefaultPrinter {USUAL}", self.office.log)

    def test_the_printer_is_chosen_only_once_for_each_document(self):
        """プリンターを選ぶたびに、Word は、そのプリンターへ聞きに行く。共有プリンターだと、1 度に何秒もかかる。"""
        self.print(printer_name=SLIPS)
        self.assertEqual([line for line in self.office.log if "ActivePrinter" in line], [f"ActivePrinter {SLIPS}"])

    def test_a_usual_printer_that_somebody_chose_meanwhile_is_left_alone(self):
        """印刷している間に、利用者が Windows で選び直した。前のものに戻すと、選んだことが、何も言わずに消える。"""
        windows = self.office.win32print
        windows.ports["カラー機"] = "USB002"

        class ChosenMeanwhile(Document):
            def PrintOut(self, **options) -> None:
                super().PrintOut(**options)
                windows.default = "カラー機"

        self.put(ChosenMeanwhile())
        self.print(printer_name=SLIPS)
        self.assertEqual(windows.default, "カラー機")

    def test_a_usual_printer_that_somebody_chose_while_word_started_is_kept(self):
        """Word が起きて文書を開くまで、数秒かかる。そのあいだに選び直すと、1 件が終わったところで、元に戻っていた。"""
        windows = self.office.win32print
        windows.ports["カラー機"] = "USB002"
        self.office.while_opening[LETTER] = lambda: setattr(windows, "default", "カラー機")
        for printer in (SLIPS, USUAL):
            with self.subTest(printer=printer):
                windows.default = USUAL
                self.print(printer_name=printer)
                self.assertEqual(self.printed()[-1], ("案内状.docx", 1, printer))
                self.assertEqual(windows.default, "カラー機")

    def test_a_printer_that_word_refuses_stops_the_job(self):
        """選べなかったまま続けると、いつものプリンターに出てしまう。"""
        self.office.refused_printers = {SLIPS}
        with self.assertRaisesRegex(ComError, "ActivePrinter"):
            self.print(printer_name=SLIPS)
        self.assertEqual(self.printed(), [])

    def test_word_waits_until_the_pages_are_handed_over_before_closing(self):
        """印刷の途中で Word を終わらせると、残りのページが出ないまま「完了」になる。"""
        self.office.background = iter([2, 2, 1])
        self.print()
        self.assertFalse(self.office.printouts[0].background, "裏で印刷させると、送り終わる前に次へ進む")
        self.assertEqual(len(self.waits), 2)
        self.assertGreater(min(self.waits), 0, "休まずに聞き続けると、CPU を使い切る")
        self.assert_order("PrintOut", "BackgroundPrintingStatus", "Close", "Quit")
        last_check = len(self.office.log) - 1 - self.office.log[::-1].index("BackgroundPrintingStatus")
        self.assertLess(last_check, self.office.log.index("Close"))

    def test_a_queue_that_never_empties_does_not_hold_up_the_next_jobs_forever(self):
        """プリンターの電源が切れていると、いつまでも 0 にならない。30 秒ほどで見切って、次の仕事へ進む。"""
        self.office.background = itertools.repeat(1)
        self.print()
        self.assertAlmostEqual(sum(self.waits), 30, delta=5)
        self.assert_order("PrintOut", "Close", "Quit", "CoUninitialize")


class PaperSizeTest(WordBackendTest):
    """用紙を選んで印刷するとき。"""

    # その用紙の書類の、ページの大きさ（ポイント）。A4 と B4 は、国の様式を開いた Word が答えたもの。
    PAPERS = {
        "A3": (841.9, 1190.55),
        "A4": (595.3, 841.9),
        "A5": (419.55, 595.3),
        "B4": (728.6, 1031.95),
        "B5": (515.95, 728.6),
        "Letter": (612.0, 792.0),
        "Legal": (612.0, 1008.0),
    }
    REFUSED = "Word の用紙サイズが選択したサイズと一致しません"

    def test_a_document_made_for_the_chosen_paper_is_printed(self):
        """プリンターごとに用紙の呼び名は違う（「JIS B4」「B5 (JIS)」）。同じ用紙だと分かること。

        日本の B4 の書類を、Word は「ユーザー設定」の用紙だと答える。それで比べて、B4 を選んだ人の B4 を断っていた。
        """
        names = {"A4 210 x 297 mm": "A4", "JIS B4": "B4", "B4 (JIS)": "B4", "B5 (JIS)": "B5"}
        for name, paper in {**{paper: paper for paper in self.PAPERS}, **names}.items():
            width, height = self.PAPERS[paper]
            for size in ((width, height), (height, width)):
                with self.subTest(name=name, size=size):
                    self.put(Document(papers=[size]))
                    self.print(paper_size=name)
                    setup = self.office.printouts[-1].setup
                    self.assertEqual((setup["PageWidth"], setup["PageHeight"]), size, "書類の用紙は、変えない")

    def test_pages_of_both_directions_in_one_document_are_printed(self):
        """縦の文章に、横の表が 1 枚はさまった書類。用紙は、どのページも同じ。

        Word に用紙を書き込んではいけない。横のページまで、縦になる（国の様式で確かめた）。
        """
        wide, tall = self.PAPERS["A4"][::-1], self.PAPERS["A4"]
        self.put(Document(papers=[tall, wide, tall]))
        self.print(paper_size="A4")
        [printed] = self.office.printouts
        self.assertNotIn("PaperSize", printed.setup)

    def test_a_long_merged_document_is_asked_only_once(self):
        """差し込み印刷でまとめた書類は、1 人が 1 章。本物の Word は、1 章に 30 ミリ秒ほどかかる。"""
        document = Document(papers=[self.PAPERS["A4"]] * 300)
        document.Sections = None  # 1 章ずつ聞きに行くと、エラーになる
        self.put(document)
        self.print(paper_size="A4")
        self.assertEqual(len(self.printed()), 1)

    def test_a_document_made_for_another_paper_is_refused(self):
        """A3 の図面を A4 に出すと切れる。用紙が入り交じった書類も、選んだ 1 つの用紙では出せない。

        どの PC でも断ること。配った先の PC では wdPaperA4 のような名前が引けず、A3 が黙って A3 の紙に出ていた。
        """
        own_size = (567.0, 794.0)  # 200 x 280 mm
        for name, size in self.PAPERS.items():
            others = [other for other in self.PAPERS.values() if other != size]
            for papers in [[other] for other in others] + [[size, others[0]], [others[0], size], [own_size]]:
                with self.subTest(name=name, papers=papers):
                    self.put(Document(papers=papers))
                    with self.assertRaisesRegex(RuntimeError, self.REFUSED):
                        self.print(paper_size=name)
        self.assertEqual(self.printed(), [])

    def test_the_refusal_tells_which_paper_was_found(self):
        """海外のソフトで作った書類は、レターになっていることがある。画面では、A4 と見分けがつかない。"""
        letter, large, usual = self.PAPERS["Letter"], self.PAPERS["A3"], self.PAPERS["A4"]
        for papers, told in (
            ([letter], "(LETTER, 選択: A4)"),
            ([usual, large], "(A3, 選択: A4)"),
            ([(283.45, 419.55)], "(100 x 148 mm, 選択: A4)"),
        ):
            with self.subTest(papers=papers):
                self.put(Document(papers=papers))
                with self.assertRaisesRegex(RuntimeError, f"{self.REFUSED}。 {re.escape(told)}$"):
                    self.print(paper_size="A4 210 x 297 mm")

    def test_the_paper_is_not_checked_when_none_is_chosen(self):
        """用紙を選んでいなければ、文書に書いてあるとおりに出す。"""
        for papers in ([self.PAPERS["A3"]], [self.PAPERS["A4"], self.PAPERS["A3"]]):
            with self.subTest(papers=papers):
                self.put(Document(papers=papers))
                self.print()
        self.assertEqual(len(self.printed()), 2)


class PrinterPaperTest(WordBackendTest):
    """選んだ用紙が、そのプリンターで使えるか。"""

    def setUp(self):
        super().setUp()
        self.papers = {USUAL: ["A3", "A4"], SLIPS: ["A5"]}
        self.patch(word_backend, "list_paper_sizes", lambda name: self.papers[name])

    def test_a_paper_the_chosen_printer_does_not_have_stops_the_job(self):
        """そのまま出すと、プリンターが手差しの紙を待って止まり、後ろの仕事も全部待たされる。"""
        with self.assertRaisesRegex(RuntimeError, "プリンターが選択した用紙サイズに対応していません"):
            self.print(printer_name=SLIPS, paper_size="A4")
        self.assertEqual(self.printed(), [])

    def test_the_usual_printer_is_checked_when_none_is_chosen(self):
        """プリンターを選んでいない人にも、同じことが起きる。"""
        with self.assertRaisesRegex(RuntimeError, "対応していません"):
            self.print(paper_size="B5")
        self.print(paper_size="A4")
        self.assertEqual(self.printed(), [("案内状.docx", 1, USUAL)])

    def test_a_printer_that_does_not_tell_its_papers_is_trusted(self):
        """用紙の一覧を返さないドライバーもある。分からないことを理由に、印刷を止めない。"""
        self.papers = {SLIPS: []}
        self.print(printer_name=SLIPS, paper_size="A4")
        self.papers = {}
        self.print(printer_name=SLIPS, paper_size="A4")
        self.assertEqual(len(self.printed()), 2)

    def test_a_pc_whose_usual_printer_cannot_be_read_still_prints(self):
        """既定のプリンターの問い合わせに失敗しても、Word 自身が出せるなら出す。"""
        self.patch(word_backend, "get_default_printer_name", side_effect=RuntimeError("スプーラーが止まっています"))
        self.print(paper_size="A4")
        self.assertEqual(len(self.printed()), 1)


class CenteringTest(WordBackendTest):
    def test_uneven_margins_are_evened_out_without_changing_the_width_of_the_text(self):
        """左右の余白の合計を変えると、行の折り返しがずれて、最後の 1 行だけが次のページに出る。"""
        self.put(Document(LeftMargin=100.0, RightMargin=50.0, MirrorMargins=True))
        self.print()
        self.assertEqual(self.margins(), (75.0, 75.0))
        self.assertFalse(self.office.printouts[0].setup["MirrorMargins"], "見開きのままだと、偶数ページが逆に寄る")

    def test_even_margins_are_left_alone(self):
        """そろっている文書には手を出さない（余白を書かせない文書でも、そのまま印刷できる）。"""
        self.put(Document(LeftMargin=70.0, RightMargin=70.005))
        self.print()
        self.assertEqual(self.margins(), (70.0, 70.005))

    def test_a_document_with_different_margins_in_each_section_is_printed_as_it_is(self):
        """章ごとに余白の違う文書は多く、Word は 9999999 と答える。そろえようが無いだけで、印刷は止めない。"""
        self.put(Document(LeftMargin=9999999.0, RightMargin=70.0))
        self.print()
        self.assertEqual(self.margins(), (9999999.0, 70.0))

    def test_a_document_that_refuses_the_margins_is_still_printed(self):
        """保護された文書は余白を変えさせない。中央に寄せられないだけで、印刷は止めない。"""
        refusals = ({"refuse": ["LeftMargin"]}, {"refuse": ["MirrorMargins"]}, {"unreadable": ["RightMargin"]})
        for options in refusals:
            with self.subTest(options=options):
                self.put(Document(LeftMargin=100.0, RightMargin=50.0, **options))
                self.print()
        self.assertEqual(len(self.printed()), len(refusals))

    def test_a_document_without_a_page_setup_is_still_printed(self):
        """ページ設定を持たない文書（Web 用に保存したものなど）でも、印刷は止めない。"""

        class NoSetup(Document):
            @property
            def PageSetup(self):
                raise ComError("この文書では使えません")

            @PageSetup.setter
            def PageSetup(self, value):
                pass

            def PrintOut(self, Background=True, Copies=1):
                self._print("", Copies, {}, Background)

        self.put(NoSetup())
        self.print()
        self.assertEqual(self.printed(), [("案内状.docx", 1, USUAL)])


class CleanUpTest(WordBackendTest):
    """どう終わっても、見えない Word を残さない（残っていないことは tearDown が毎回確かめる）。"""

    def test_the_users_file_is_opened_read_only_and_never_saved(self):
        """余白をそろえたまま保存すると、利用者の文書が書き換わる。"""
        document = self.office.files[LETTER]
        self.print()
        self.assertIs(document.read_only, True)
        self.assertIs(document.closed_with, False)
        self.assert_order("CoInitialize", "DispatchEx Word", "Open", "PrintOut", "Close", "Quit", "CoUninitialize")

    def test_word_is_closed_even_when_printing_fails(self):
        """失敗のたびに Word が 1 つずつ残ると、数十件の一括印刷のあとで PC が動かなくなる。"""
        self.put(Document(print_error=ComError("プリンターがオフラインです")))
        with self.assertRaisesRegex(ComError, "オフライン"):
            self.print()
        self.assert_order("PrintOut", "Close", "Quit", "CoUninitialize")

    def test_a_document_that_cannot_be_opened_fails_with_the_reason(self):
        """壊れたファイルや、消えたファイル。黙って「完了」にしない。"""
        self.put(ComError("ファイルが壊れています"))
        with self.assertRaisesRegex(ComError, "壊れて"):
            self.print()
        self.assert_order("Open", "Quit", "CoUninitialize")

    def test_a_pc_without_word_fails_instead_of_pretending_to_print(self):
        """Word の無い PC でも、何も出ないまま「完了」にはしない。"""
        self.office.not_installed = {"Word.Application"}
        with self.assertRaisesRegex(ComError, "クラスが登録されていません"):
            self.print()
        self.assert_order("CoInitialize", "CoUninitialize")

    def test_a_missing_pywin32_is_reported_in_words(self):
        """部品の欠けた配布物を出してしまったときに、原因が画面に出る（英語の ImportError だけにしない）。"""
        self.replace_module("pythoncom", None)
        with self.assertRaisesRegex(RuntimeError, "Word 印刷には pywin32 が必要です"):
            self.print()

    def test_a_document_the_user_opens_meanwhile_stays_open(self):
        """エクスプローラーから開いた文書は、印刷に使う見えない Word に入る。終わらせると、打ちかけで消える。"""
        self.office.opened_by_the_user[LETTER] = "書類"
        self.print()
        self.assertTrue(self.office.apps[0].running)

    def test_a_word_that_is_handed_over_prints_to_the_usual_printer(self):
        """伝票プリンターを選んだまま渡すと、利用者が自分の文書を印刷したときに、そちらへ出る。"""
        self.office.opened_by_the_user[LETTER] = "書類"
        self.print(printer_name=SLIPS)
        self.assertEqual(self.printed(), [("案内状.docx", 1, SLIPS)])
        self.assertEqual((self.office.apps[0].ActivePrinter, self.office.win32print.default), (USUAL, USUAL))

    def test_trouble_while_closing_neither_fails_a_printed_job_nor_leaves_word_behind(self):
        """共有フォルダーが切れると、閉じるところでエラーになる。紙は出ているのに「失敗」と言うと、もう一度印刷される。"""
        self.office.files[LETTER].close_error = ComError("サーバーに接続できません")
        self.office.quit_error = ComError("RPC サーバーを利用できません")
        self.print()
        self.assertEqual(self.printed(), [("案内状.docx", 1, USUAL)])


if __name__ == "__main__":
    unittest.main()
