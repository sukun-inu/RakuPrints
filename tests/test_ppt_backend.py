"""PowerPoint の印刷（app/backend/ppt_backend.py）。PowerPoint もプリンターも偽物（tests/fake_office.py）。"""

import tempfile
import threading
import unittest
from pathlib import Path
from types import SimpleNamespace

from app.backend import ppt_backend
from app.backend.ppt_backend import PptBackend
from app.model.print_job import FileType
from tests.fake_office import SLIPS, USUAL, ComError, OfficeTestCase, Presentation

SLIDES = "C:/資料/提案書.pptx"
MM = 72 / 25.4


def paper(width_mm: float, height_mm: float) -> tuple[float, float]:
    return width_mm * MM, height_mm * MM


class PptBackendTest(OfficeTestCase):
    def setUp(self):
        super().setUp()
        self.backend = PptBackend(self.context)
        self.put(Presentation())

    def put(self, presentation) -> None:
        self.office.files[SLIDES] = presentation

    def print(self, **values) -> None:
        self.backend.print(self.job(SLIDES, FileType.PPT, **values))


class PrintingTest(PptBackendTest):
    def test_the_slides_are_printed_with_the_chosen_copies(self):
        """会議の人数分のつもりが 1 部しか出ない、を防ぐ。"""
        self.print(copies=8)
        self.assertEqual(self.printed(), [("提案書.pptx", 8, USUAL)])

    def test_the_slides_go_to_the_chosen_printer(self):
        """選ばなくても「いつものプリンター」の名前が入る。ここで断られると、PowerPoint の印刷は 1 件も出ない。"""
        self.print(printer_name=SLIPS, copies=2)
        self.assertEqual(self.printed(), [("提案書.pptx", 2, SLIPS)])

    def test_powerpoint_sends_every_page_before_it_is_closed(self):
        """裏で印刷させると、送り終わる前に終わらせてしまい、後ろのスライドが出ないまま「完了」になる。"""
        self.print()
        self.assertFalse(self.office.printouts[0].background)

    def test_every_slide_is_fitted_to_the_paper(self):
        """頼まないと、スライドの大きさのまま出る。いまの資料（16:9）は A4 より広く、左右が 2 センチずつ切れる。"""
        self.put(Presentation(size=(960, 540)))
        self.print()
        self.assertIs(self.office.printouts[0].setup["FitToPage"], True)

    def test_all_the_slides_come_out_however_they_were_printed_last_time(self):
        """「1 枚に 6 スライド」や「3 枚目だけ」で刷って保存した資料が、その形で出る。一覧の枚数とも見本とも違う。"""
        six_on_a_page, some_slides = 4, 4
        self.put(Presentation(slides=12, OutputType=six_on_a_page, RangeType=some_slides, PrintHiddenSlides=False))
        self.print()
        setup = self.office.printouts[0].setup
        self.assertEqual((setup["OutputType"], setup["RangeType"], setup["PrintHiddenSlides"]), (1, 1, True))

    def test_review_comments_do_not_come_out_on_sheets_of_their_own(self):
        """「値引きは 2 割まで」のような社内のメモが、別の紙になって、客に配る束に混ざる。一覧の枚数とも合わない。"""
        self.put(Presentation(slides=3, comments=[0, 2, 0]))
        self.print()
        self.assertIs(self.office.printouts[0].setup["PrintComments"], False)

    def test_comments_are_left_out_when_powerpoint_does_not_tell_whether_there_are_any(self):
        """分からないまま出すと、メモが混ざっても気づけない。出さないほうなら、スライドは全部そろう。"""
        self.put(Presentation(comments=None))
        self.print()
        self.assertEqual(self.printed(), [("提案書.pptx", 1, USUAL)])
        self.assertIs(self.office.printouts[0].setup["PrintComments"], False)

    def test_slides_without_comments_are_not_asked_to_leave_anything_out(self):
        """古い PowerPoint では、設定が「コメントおよびインク注釈」で 1 つ。止めると、手書きの線まで消えかねない。"""
        self.put(Presentation(slides=3, comments=[0, 0, 0]))
        self.print()
        self.assertIs(self.office.printouts[0].setup["PrintComments"], True)

    def test_a_setting_that_powerpoint_refuses_does_not_stop_the_slides(self):
        """会社の PowerPoint の版は、まちまち。1 つ断られただけで、資料が 1 件も刷れなくなってはいけない。"""
        self.put(Presentation(refuse=["OutputType"]))
        with self.assertLogs("app.backend.ppt_backend", "WARNING") as told:
            self.print(copies=2)
        self.assertEqual(len(told.output), 1)
        self.assertIn("refused OutputType", told.output[0])
        self.assertEqual(self.printed(), [("提案書.pptx", 2, USUAL)])
        self.assertIs(self.office.printouts[0].setup["FitToPage"], True)

    def test_the_original_is_opened_read_only(self):
        """共有フォルダーの資料が、印刷している間「使用中」になり、開いている人が保存できなくなる。"""
        self.print()
        self.assertIs(self.office.files[SLIDES].read_only, True)


class SlideSizeTest(PptBackendTest):
    def test_slides_made_for_the_chosen_paper_are_printed_in_either_orientation(self):
        """A4 の提案書は横で作ることが多い。縦横が逆なだけで「用紙が違う」と断らない。"""
        for size in (paper(297, 210), paper(210, 297)):
            with self.subTest(size=size):
                self.put(Presentation(size=size))
                self.print(paper_size="A4 210 x 297 mm")
        self.assertEqual(len(self.printed()), 2)

    def test_slides_made_for_another_paper_are_refused(self):
        """A3 で作ったポスターを A4 に出すと、読めない大きさに縮む。出さずに伝える。"""
        self.put(Presentation(size=paper(420, 297)))
        told = r"PowerPoint の用紙サイズが選択したサイズと一致しません。 \(A3, 選択: A4\)$"
        with self.assertRaisesRegex(RuntimeError, told):
            self.print(paper_size="A4")
        self.assertEqual(self.printed(), [])

    def test_screen_shaped_slides_are_printed_on_any_paper(self):
        """16:9 のスライドは、どの用紙とも一致しない。ほとんどの資料がこれなので、断ると何も印刷できなくなる。"""
        self.put(Presentation(size=(960, 540)))
        self.print(paper_size="A4")
        self.assertEqual(self.printed(), [("提案書.pptx", 1, USUAL)])

    def test_the_size_is_not_checked_when_no_paper_is_chosen(self):
        """用紙を選んでいなければ、資料に書いてあるとおりに出す。"""
        self.put(Presentation(size=paper(420, 297)))
        self.print()
        self.assertEqual(len(self.printed()), 1)

    def test_a_paper_the_app_does_not_know_does_not_stop_the_job(self):
        """ハガキのように大きさを知らない用紙では、比べようがない。資料が A4 でも、断らずに出す。"""
        self.patch(ppt_backend, "list_paper_sizes", lambda name: ["ハガキ"])
        self.print(paper_size="ハガキ")
        self.assertEqual(len(self.printed()), 1)


class PrinterPaperTest(PptBackendTest):
    """選んだ用紙が、そのプリンターで使えるか。"""

    def setUp(self):
        super().setUp()
        self.papers = {USUAL: ["A3", "A4"], SLIPS: ["A5"]}
        self.patch(ppt_backend, "list_paper_sizes", lambda name: self.papers[name])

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
        self.assertEqual(self.printed(), [("提案書.pptx", 1, USUAL)])

    def test_a_printer_that_does_not_tell_its_papers_is_trusted(self):
        """用紙の一覧を返さないドライバーもある。分からないことを理由に、印刷を止めない。"""
        self.papers = {USUAL: []}
        self.print(paper_size="A4")
        self.papers = {}
        self.print(paper_size="A4")
        self.assertEqual(len(self.printed()), 2)

    def test_a_pc_whose_usual_printer_cannot_be_read_still_prints(self):
        """既定のプリンターの問い合わせに失敗しても、PowerPoint 自身が出せるなら出す。"""
        self.patch(ppt_backend, "get_default_printer_name", side_effect=RuntimeError("スプーラーが止まっています"))
        self.print(paper_size="A4")
        self.assertEqual(len(self.printed()), 1)


class CleanUpTest(PptBackendTest):
    """どう終わっても、PowerPoint を残さない（残っていないことは tearDown が毎回確かめる）。"""

    def test_no_window_is_opened_and_everything_is_closed_in_order(self):
        """一括印刷の間に資料の窓が次々と開くと、ほかの作業ができない。"""
        presentation = self.office.files[SLIDES]
        self.print()
        self.assertIs(presentation.with_window, False)
        self.assert_order(
            "CoInitialize", "DispatchEx PowerPoint", "Open", "PrintOut", "Close", "Quit", "CoUninitialize"
        )

    def test_powerpoint_is_closed_even_when_printing_fails(self):
        """失敗のたびに PowerPoint が残ると、資料が「使用中」のままになって、開けなくなる。"""
        self.put(Presentation(print_error=ComError("プリンターがオフラインです")))
        with self.assertRaisesRegex(ComError, "オフライン"):
            self.print()
        self.assert_order("PrintOut", "Close", "Quit", "CoUninitialize")

    def test_a_file_that_cannot_be_opened_fails_with_the_reason(self):
        """壊れたファイルや、消えたファイル。黙って「完了」にしない。"""
        self.put(ComError("ファイルが壊れています"))
        with self.assertRaisesRegex(ComError, "壊れて"):
            self.print()
        self.assert_order("Open", "Quit", "CoUninitialize")

    def test_a_pc_without_powerpoint_fails_instead_of_pretending_to_print(self):
        """PowerPoint の無い PC でも、何も出ないまま「完了」にはしない。"""
        self.office.not_installed = {"PowerPoint.Application"}
        with self.assertRaisesRegex(ComError, "クラスが登録されていません"):
            self.print()
        self.assert_order("CoInitialize", "CoUninitialize")

    def test_a_missing_pywin32_is_reported_in_words(self):
        """部品の欠けた配布物を出してしまったときに、原因が画面に出る（英語の ImportError だけにしない）。"""
        self.replace_module("pythoncom", None)
        with self.assertRaisesRegex(RuntimeError, "PowerPoint 印刷には pywin32 が必要です"):
            self.print()

    def assert_powerpoint_is_left_open(self) -> None:
        self.print()
        self.assertEqual(self.printed(), [("提案書.pptx", 1, USUAL)])
        self.assertNotIn("Quit", self.office.log)

    def test_the_powerpoint_the_user_is_working_in_is_not_closed(self):
        """PowerPoint は 1 つしか起動しない。印刷のたびに終わらせると、利用者が作りかけの資料ごと消える。"""
        self.office.users_presentations = 1
        self.assert_powerpoint_is_left_open()

    def test_a_powerpoint_window_without_a_presentation_is_not_closed_either(self):
        """メールの添付を「保護ビュー」で読んでいる間は、開いている資料の数に入らない。読んでいる最中に消える。"""
        self.office.users_powerpoint = True
        self.assert_powerpoint_is_left_open()

    def test_a_powerpoint_that_makes_a_preview_at_the_same_time_is_not_closed(self):
        """プレビューとページ数の数え上げも、同じ PowerPoint を窓なしで使う。先に終わらせると、絵も枚数も出ない。"""
        self.office.other_presentations = 1
        self.assert_powerpoint_is_left_open()

    def test_a_presentation_the_user_opens_while_we_print_is_not_closed(self):
        """印刷のあいだに資料をダブルクリックすると、こちらが起こした PowerPoint の中で開く。もう利用者のもの。"""
        slides = self.office.files[SLIDES]
        send = slides.PrintOut

        def print_out(**options) -> None:
            send(**options)
            self.office.users_presentations = 1

        slides.PrintOut = print_out
        self.print()
        self.assertNotIn("Quit", self.office.log)

    def test_a_powerpoint_that_is_ours_is_asked_no_questions_and_told_so(self):
        """借りたかどうかを取り違えると、プレビューの後始末が、利用者の PowerPoint を強制的に止める。"""
        for in_use, ours in ((0, True), (1, False)):
            with self.subTest(in_use=in_use):
                self.office.users_presentations = in_use
                self.office.CoInitialize()
                app, alerts = ppt_backend.start_powerpoint(SimpleNamespace(DispatchEx=self.office.DispatchEx))
                self.assertIs(ppt_backend.quit_powerpoint(app, alerts), ours)
                self.office.CoUninitialize()

    def test_trouble_while_closing_neither_fails_a_printed_job_nor_leaves_powerpoint_behind(self):
        """共有フォルダーが切れると、閉じるところでエラーになる。紙は出ているのに「失敗」と言うと、もう一度印刷される。"""
        self.office.files[SLIDES].close_error = ComError("サーバーに接続できません")
        self.office.quit_error = ComError("RPC サーバーを利用できません")
        self.print()
        self.assertEqual(self.printed(), [("提案書.pptx", 1, USUAL)])


class SlidesTheUserHasOpenTest(PptBackendTest):
    """Microsoft 365 の PowerPoint（2508 から）は、開いてある資料を開くと、2 つ目ではなく、利用者のものをそのまま返す。

    それに触っていないことは、偽物が見張り、tearDown が毎回確かめる。
    """

    def setUp(self):
        super().setUp()
        self.slides = self.folder / "提案書.pptx"
        self.slides.write_bytes(b"what was saved")
        self.office.users_slides = {str(self.slides)}
        self.office.users_presentations = 1
        self.temporary = self.folder / "temp"
        self.temporary.mkdir()
        self.patch(tempfile, "tempdir", str(self.temporary))

    def print(self, **values) -> None:
        self.backend.print(self.job(str(self.slides), FileType.PPT, **values))

    def test_what_was_saved_is_printed_and_the_open_slides_are_left_alone(self):
        """閉じると、打ちかけの資料が、保存するかも聞かれずに消える。"""
        copy = self.office.copies["提案書.pptx"] = Presentation()
        send, printed = copy.PrintOut, []

        def print_out(**options) -> None:
            printed.append(Path(copy.path).read_bytes())
            send(**options)

        copy.PrintOut = print_out
        self.print(printer_name=SLIPS)
        self.assertEqual(self.printed(), [("提案書.pptx", 1, SLIPS)])
        self.assertEqual(printed, [b"what was saved"])
        self.assertEqual((copy.read_only, copy.with_window), (True, False))
        self.assertEqual(list(self.temporary.iterdir()), [], "写しが残った")

    def test_the_open_slides_stay_open_even_when_no_copy_can_be_made(self):
        """ディスクがいっぱいのときなど。印刷は失敗でよいが、打ちかけの資料を巻き込まない。"""
        self.patch(ppt_backend.shutil, "copy", side_effect=OSError("空き容量が足りません"))
        with self.assertRaisesRegex(OSError, "空き容量"):
            self.print()
        self.assertEqual(self.printed(), [])
        self.assertEqual(list(self.temporary.iterdir()), [], "写しが残った")

    def test_two_of_our_own_jobs_never_have_slides_open_at_the_same_time(self):
        """一覧に入れてすぐ印刷すると、ページ数を数えるほうが先に終わって、印刷中の資料を閉じてしまう。"""
        self.office.CoInitialize()
        app, alerts = ppt_backend.start_powerpoint(SimpleNamespace(DispatchEx=self.office.DispatchEx))
        counted = []

        def count() -> None:
            with ppt_backend.open_slides(app, SLIDES) as presentation:
                counted.append(presentation.Slides.Count)

        other = threading.Thread(target=count)
        with ppt_backend.open_slides(app, SLIDES):
            other.start()
            other.join(0.3)  # 待たずに開くなら、このあいだに開く
            self.assertEqual(counted, [])
        other.join(10)
        self.assertEqual(counted, [1])
        ppt_backend.quit_powerpoint(app, alerts)
        self.office.CoUninitialize()


if __name__ == "__main__":
    unittest.main()
