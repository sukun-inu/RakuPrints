"""PDF の印刷（app/backend/pdf_worker.py）。

プリンターの代わりに PDF ファイルへ刷り、出てきた紙を開いて、何が・どこに・どの大きさで載ったかを確かめる。
"""

from __future__ import annotations

import contextlib
import io
import itertools
import json
import subprocess
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import pymupdf
from PySide6 import QtCore, QtGui, QtPrintSupport

from app.backend import pdf_backend, pdf_draw, pdf_worker, qt_print_utils
from app.i18n import TRANSLATIONS, set_language
from tests.pdf_samples import (
    A3,
    A4,
    A5,
    CARD,
    CORNERS,
    CORRUPT_PDF,
    LETTER,
    ZERO_PAGE_PDF,
    Sheet,
    cut_off,
    make_cropped_pdf,
    make_form,
    make_pdf,
    read_sheets,
    turned,
)
from tests.support import AppTestCase

ROOT = Path(__file__).resolve().parents[1]
Printer = QtPrintSupport.QPrinter
TOLERANCE = 2.0
USUAL, SLIPS = "いつもの複合機", "伝票プリンター"


class FilePrinter(Printer):
    """本物のプリンターには何も送らず、PDF ファイルに刷る QPrinter。言われたことを順に控える。

    作るたびに Windows の既定のプリンターへ問い合わせが行く（遅い）ので、1 台を使い回し、テストごとに装い直す。
    """

    def __init__(self) -> None:
        super().__init__(Printer.HighResolution)
        self.setOutputFormat(Printer.PdfFormat)

    def dress(self, case: PdfWorkerTestCase) -> FilePrinter:
        self.setOutputFileName(str(case.output))
        self.setResolution(case.resolution)
        self.setFullPage(False)
        paper = QtGui.QPageSize(case.loaded_paper)
        self.setPageLayout(QtGui.QPageLayout(paper, case.loaded_orientation, QtCore.QMarginsF(*case.margins)))
        self.told = case.told_printer
        self.silent_about = case.silent_about
        self.installed = case.installed
        self.selected = case.installed[0]
        self.pages_left = case.pages_accepted
        return self

    def setPrinterName(self, name: str) -> None:
        self.told.append(("name", name))
        # 本物の QPrinter と同じ。知らない名前（大文字と小文字の違いも）なら、何も言わずに、いつものプリンターのまま。
        self.selected = name if name in self.installed else self.installed[0]

    def printerName(self) -> str:
        return self.selected

    def newPage(self) -> bool:
        self.pages_left -= 1
        return self.pages_left > 0 and super().newPage()

    def setCopyCount(self, count: int) -> None:
        self.told.append(("copies", count))

    def setCollateCopies(self, on: bool) -> None:
        self.told.append(("sorted", on))

    def setDuplex(self, duplex) -> None:
        self.told.append(("duplex", duplex))

    def pageLayout(self):
        if "printable area" in self.silent_about:
            return SimpleNamespace(paintRectPixels=lambda _dpi: QtCore.QRect(), fullRect=lambda _unit: QtCore.QRectF())
        return super().pageLayout()

    def pageRect(self, unit):
        return QtCore.QRectF() if "page" in self.silent_about else super().pageRect(unit)

    def paperRect(self, unit):
        return QtCore.QRectF() if "paper" in self.silent_about else super().paperRect(unit)


_printers: list[FilePrinter] = []


def tearDownModule() -> None:
    # QApplication より後に片付くと Qt が落ちることがあるので、先に手放す。
    _printers.clear()


class PdfWorkerTestCase(AppTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.output = self.folder / "printed.pdf"
        self.told_printer: list[tuple] = []
        self.margins = (10.0, 10.0, 10.0, 10.0)
        self.loaded_paper = QtGui.QPageSize.A4
        self.loaded_orientation = QtGui.QPageLayout.Portrait
        self.resolution = 72
        self.silent_about: set[str] = set()
        self.installed = [USUAL, SLIPS]  # 先頭が「いつもの」
        self.driver_papers: list[QtGui.QPageSize] = []  # ドライバーが自分で名乗る用紙
        self.pages_accepted = 1000  # プリンターが受け付ける枚数。越えると newPage が断る
        self.stderr = ""
        # main() は自分で QApplication を作る（別プロセスで動く前提）。テストの中では、1 つだけあるものを使わせる。
        self.patch(pdf_worker, "QtWidgets", SimpleNamespace(QApplication=lambda _args: self.app))
        printer_class = mock.Mock(side_effect=lambda _mode: self.file_printer())
        for name in ("HighResolution", "DevicePixel", "DuplexNone", "DuplexLongSide", "DuplexShortSide"):
            setattr(printer_class, name, getattr(Printer, name))
        self.patch(pdf_worker, "QtPrintSupport", SimpleNamespace(QPrinter=printer_class))
        info = SimpleNamespace(supportedPageSizes=lambda: list(self.driver_papers))
        self.patch(qt_print_utils, "QtPrintSupport", SimpleNamespace(QPrinterInfo=lambda _printer: info))

    def file_printer(self) -> FilePrinter:
        if not _printers:
            _printers.append(FilePrinter())
        return _printers[0].dress(self)

    def print_payload(self, payload: dict | str) -> int:
        """ワーカーを 1 回動かして、終了コードを返す。"""
        text = payload if isinstance(payload, str) else json.dumps(payload)
        captured = io.StringIO()
        with mock.patch("sys.stdin", io.StringIO(text)), contextlib.redirect_stderr(captured):
            code = pdf_worker.main()
        self.stderr = captured.getvalue().strip()
        return code

    def print_sheets(self, source: str, **options) -> list[Sheet]:
        """印刷が通ることを確かめて、刷り上がった紙を返す。"""
        self.output.unlink(missing_ok=True)
        code = self.print_payload({"file_path": source, **options})
        self.assertEqual((code, self.stderr), (0, ""))
        return read_sheets(self.output)

    def print_sheet(self, source: str, **options) -> Sheet:
        sheets = self.print_sheets(source, **options)
        self.assertEqual(len(sheets), 1)
        return sheets[0]

    def pdf(self, *pages, name: str = "source.pdf", **options) -> str:
        return make_pdf(self.folder / name, *pages, **options)

    def assert_near(self, actual, expected, tolerance: float = TOLERANCE) -> None:
        self.assertEqual(len(actual), len(expected))
        for a, b in zip(actual, expected):
            self.assertAlmostEqual(a, b, delta=tolerance, msg=f"{actual} is not near {expected}")

    def assert_inside(self, sheet: Sheet, area: tuple[float, float, float, float]) -> None:
        x0, y0, x1, y1 = sheet.box
        self.assertTrue(
            x0 >= area[0] and y0 >= area[1] and x1 <= area[2] and y1 <= area[3], f"{sheet.box} sticks out of {area}"
        )

    def assert_nothing_printed(self) -> None:
        self.assertFalse(self.output.exists(), "something was sent to the printer")


class ScaleTest(PdfWorkerTestCase):
    def test_fit_puts_the_whole_page_in_the_middle_of_the_printable_area(self):
        """請求書の端が欠けたり、片側に寄ったりしたまま、お客さんに渡ってしまう。"""
        for size, paper in ((A4, "A4"), (A5, "A4"), (A3, "A4"), (LETTER, "A4"), (A4, "A3"), (CARD, "A4")):
            with self.subTest(size=size, paper=paper):
                sheet = self.print_sheet(self.pdf((size, "yellow")), pdf_scale_mode="fit", paper_size=paper)
                width, height = sheet.size
                self.assert_inside(sheet, (10, 10, width - 10, height - 10))
                self.assert_near(sheet.middle, (width / 2, height / 2))
                factor = min((width - 20) / size[0], (height - 20) / size[1])
                self.assert_near(sheet.content_size, (size[0] * factor, size[1] * factor), 7)
                self.assertEqual(sheet.corners, CORNERS)
                self.assertEqual(sheet.centre, "yellow")

    def test_shrink_reduces_large_pages_and_leaves_small_ones_at_their_real_size(self):
        """「大きいときだけ縮小」で小さな伝票まで引き伸ばされると、専用の用紙の枠に合わなくなる。"""
        small = self.print_sheet(self.pdf((A5, "cyan")), pdf_scale_mode="shrink")
        self.assert_near(small.content_size, A5)
        self.assert_near(small.middle, (A4[0] / 2, A4[1] / 2))
        large = self.print_sheet(self.pdf((A3, "cyan")), pdf_scale_mode="shrink")
        self.assert_inside(large, (10, 10, A4[0] - 10, A4[1] - 10))
        self.assertGreater(large.content_size[0], 560)
        self.assertEqual(large.corners, CORNERS)

    def test_auto_keeps_the_real_size_when_the_page_fits(self):
        """既定の設定。はがき大の原稿が、何も指定していないのに紙いっぱいに拡大されてしまう。"""
        sheet = self.print_sheet(self.pdf((CARD, "cyan")), pdf_scale_mode="auto")
        self.assert_near(sheet.content_size, CARD)
        self.assertEqual(sheet.corners, CORNERS)

    def test_auto_never_enlarges_past_the_printable_area(self):
        """倍率を上げたまま忘れていても、自動なら端が切れない。切れると合計欄が読めない書類が出る。"""
        sheet = self.print_sheet(self.pdf((A5, "cyan")), pdf_scale_mode="auto", pdf_scale_percent=200)
        self.assert_inside(sheet, (10, 10, A4[0] - 10, A4[1] - 10))
        self.assertGreater(sheet.content_size[0], 560)
        self.assertEqual(sheet.corners, CORNERS)

    def test_none_prints_at_the_real_size_even_when_the_page_is_larger_than_the_paper(self):
        """型紙や図面は、はみ出しても寸法が正しいことのほうが大事。縮むと、当てて測ったときに寸法が狂う。"""
        sheet = self.print_sheet(self.pdf((A3, "magenta")), pdf_scale_mode="none")
        self.assertEqual(sheet.size, A4)
        self.assert_near(sheet.content_size, A3)
        self.assert_near(sheet.middle, (A4[0] / 2, A4[1] / 2))
        self.assertEqual(sheet.centre, "magenta")

    def test_the_percentage_scales_the_result_of_every_mode(self):
        """プリンターごとの倍率の補正（98% など）が効かず、プレ印刷の用紙と文字がずれる。"""
        source = self.pdf((CARD, "cyan"))
        for mode in ("none", "shrink", "auto"):
            for percent in (10, 50, 150, 200):
                with self.subTest(mode=mode, percent=percent):
                    sheet = self.print_sheet(source, pdf_scale_mode=mode, pdf_scale_percent=percent)
                    self.assert_near(sheet.content_size, (CARD[0] * percent / 100, CARD[1] * percent / 100))
                    self.assert_near(sheet.middle, (A4[0] / 2, A4[1] / 2))
        half = self.print_sheet(self.pdf((A4, "cyan")), pdf_scale_mode="fit", pdf_scale_percent=50)
        self.assert_near(half.content_size, (A4[0] * 0.48, A4[1] * 0.48), 3)

    def test_only_auto_holds_back_a_percentage_that_is_too_large_for_the_paper(self):
        """「原寸」の 120% は、端が切れても、その大きさがほしい人が選ぶ。黙って 100% で出すと、寸法が合わない。"""
        source = self.pdf((A4, "magenta"))
        for mode, factor in (("none", 1.2), ("auto", 575 / 595)):
            with self.subTest(mode=mode):
                sheet = self.print_sheet(source, pdf_scale_mode=mode, pdf_scale_percent=120)
                self.assert_near(sheet.content_size, (A4[0] * factor, A4[1] * factor), 3)

    def test_a_percentage_outside_10_to_200_is_brought_back_into_range(self):
        """設定ファイルの打ち間違い（1000% や 0%）で、巨大な画像を作って固まったり、白紙が出たりする。"""
        source = self.pdf((CARD, "cyan"))
        for percent, used in ((0, 10), (-5, 10), (9, 10), (201, 200), (5000, 200)):
            with self.subTest(percent=percent):
                sheet = self.print_sheet(source, pdf_scale_mode="none", pdf_scale_percent=percent)
                self.assert_near(sheet.content_size, (CARD[0] * used / 100, CARD[1] * used / 100))

    def test_an_unreadable_percentage_prints_at_100(self):
        """壊れた設定が残っていても、印刷そのものは止めない。"""
        source = self.pdf((CARD, "cyan"))
        for percent in ("大きめ", None, [50]):
            with self.subTest(percent=percent):
                sheet = self.print_sheet(source, pdf_scale_mode="none", pdf_scale_percent=percent)
                self.assert_near(sheet.content_size, CARD)

    def test_an_unknown_mode_behaves_like_auto(self):
        """新しい版の設定ファイルを古い版で読んでも、勝手に拡大したり端を切ったりしない。"""
        small = self.print_sheet(self.pdf((CARD, "cyan")), pdf_scale_mode="stretch")
        self.assert_near(small.content_size, CARD)
        large = self.print_sheet(self.pdf((A3, "cyan")), pdf_scale_mode="stretch", pdf_scale_percent=200)
        self.assert_inside(large, (10, 10, A4[0] - 10, A4[1] - 10))
        self.assertEqual(large.corners, CORNERS)

    def test_no_mode_at_all_fits_the_page_to_the_paper(self):
        """倍率の指定がまったく届かなくても、欠けのない 1 枚になる。"""
        source = self.pdf((A5, "cyan"))
        for options in ({}, {"pdf_scale_mode": ""}, {"pdf_scale_mode": None}):
            with self.subTest(options=options):
                sheet = self.print_sheet(source, **options)
                self.assertGreater(sheet.content_size[0], 560)
                self.assertEqual(sheet.corners, CORNERS)

    def test_only_the_part_inside_the_crop_box_is_printed(self):
        """印刷会社から届く PDF は、仕上がりの外側にトンボや塗り足しを隠し持っている。それまで刷ると中身が縮む。"""
        sheet = self.print_sheet(make_cropped_pdf(self.folder / "入稿.pdf", A5, "cyan"), pdf_scale_mode="none")
        self.assert_near(sheet.content_size, A5)
        self.assert_near(sheet.middle, (A4[0] / 2, A4[1] / 2))
        self.assertEqual((sheet.corners, sheet.centre), (CORNERS, "cyan"))

    def test_a_drawing_saved_in_a_larger_unit_keeps_its_real_size(self):
        """大きな図面は、目盛りの単位を変えて保存される。見落とすと、実寸のはずの図面が半分の大きさで出る。"""
        source = self.folder / "図面.pdf"
        with pymupdf.open(self.pdf((CARD, "cyan"))) as doc:
            doc.xref_set_key(doc[0].xref, "UserUnit", "2")
            doc.save(source)
        sheet = self.print_sheet(str(source), pdf_scale_mode="none")
        self.assert_near(sheet.content_size, (CARD[0] * 2, CARD[1] * 2))
        self.assertEqual(sheet.corners, CORNERS)

    def test_a_huge_drawing_is_shrunk_onto_ordinary_paper(self):
        """A0 の図面を 600 dpi の複合機で縮めて刷ると「Overly large image」で 1 枚も出ない。A1 でも 3 GB を使う。"""
        self.resolution = 600
        sheet = self.print_sheet(self.pdf(((2384, 3370), "cyan")), pdf_scale_mode="auto")
        self.assert_inside(sheet, (10, 10, A4[0] - 10, A4[1] - 10))
        self.assertGreater(sheet.content_size[0], 560)
        self.assertEqual(sheet.corners, CORNERS)
        self.assertEqual(sheet.centre, "cyan")


class AutoScaleTest(PdfWorkerTestCase):
    """既定の「自動」。線や字が刷れる範囲に入るなら 100%、入らないときだけ、入るところまで縮める。"""

    def setUp(self) -> None:
        super().setUp()
        self.resolution = 144

    def form(self, size: tuple[int, int], *blocks) -> str:
        return make_form(self.folder / "form.pdf", size, *blocks)

    def framed(self, size: tuple[int, int], left=0.0, top=0.0, right=0.0, bottom=0.0, colour="black") -> str:
        """端からの距離で決めた、1 つの大きな四角だけがあるページ。"""
        return self.form(size, ((left, top, size[0] - right, size[1] - bottom), colour))

    def assert_scale(self, sheet: Sheet, size: tuple[int, int], factor: float) -> None:
        self.assert_near(sheet.content_size, (size[0] * factor, size[1] * factor))
        self.assert_near(sheet.middle, (sheet.size[0] / 2, sheet.size[1] / 2), 1)

    def test_a_form_that_keeps_clear_of_the_edge_is_printed_at_its_real_size(self):
        """「拡大・縮小をしないで印刷」と決まっている届出が、プリンターの余白のぶん 3% 縮んで出て、窓口で断られる。"""
        source = self.framed(A4, 12, 12, 12, 12)
        sheet = self.print_sheet(source, pdf_scale_mode="auto")
        self.assert_scale(sheet, A4, 1)
        self.assert_near(sheet.ink, (12, 12, A4[0] - 12, A4[1] - 12), 1)
        for mode in ("shrink", "fit"):  # ページの端まで入れたい人が選ぶもの
            with self.subTest(mode=mode):
                self.assert_scale(self.print_sheet(source, pdf_scale_mode=mode), A4, 574 / 595)

    def test_a_form_that_leaves_exactly_the_margin_free_keeps_its_real_size(self):
        """まわりを 5 mm あけて作ってあるハローワークの届出を、余白 5 mm のプリンターで刷る。測り方の粗さで縮めない。

        B5 と B4 は、Qt の紙のほうが 0.17 mm 大きい。その真ん中に置くと、少し寄ったぶんだけ縮む。
        """
        self.resolution = 600
        for name, margin in (("A4", 5), ("JisB5", 5), ("JisB4", 4.23)):
            with self.subTest(paper=name):
                self.loaded_paper = getattr(QtGui.QPageSize, name)
                paper = QtGui.QPageSize(self.loaded_paper).size(QtGui.QPageSize.Millimeter) * (72 / 25.4)
                page, self.margins = (paper.width(), paper.height()), (margin * 72 / 25.4,) * 4
                sheet = self.print_sheet(self.framed(page, *self.margins), pdf_scale_mode="auto")
                self.assert_near(sheet.content_size, page, 0.3)
                self.assert_near(sheet.middle, (page[0] / 2, page[1] / 2), 0.2)

    def test_a_thin_line_in_the_margin_is_not_lost(self):
        """見逃してよいのは、線の外側の、ほんの少しだけ。細い罫線が丸ごと余白に入ると、紙に出ない。"""
        inner = 9.6  # 余白は 10。太さ 0.14 mm の線が、その 0.14 mm 外にある
        sheet = self.print_sheet(self.form(A4, ((9.2, 60, inner, 700), "black")), pdf_scale_mode="auto")
        factor = sheet.content_size[0] / A4[0]
        self.assertGreater(A4[0] / 2 - (A4[0] / 2 - inner) * factor, 10)

    def test_a_thin_line_is_not_moved_to_where_the_paper_has_already_ended(self):
        """Qt の B5 と A5 は、本当の紙より 0.17 mm 大きい。その分まで紙と思って寄せると、細い線は紙に出ない。"""
        self.resolution, self.margins = 600, (12,) * 4
        for name, axis in (("JisB5", 1), ("A5", 0)):  # B5 は下、A5 は右の端
            with self.subTest(paper=name):
                self.loaded_paper = getattr(QtGui.QPageSize, name)
                paper = QtGui.QPageSize(self.loaded_paper).size(QtGui.QPageSize.Millimeter) * (72 / 25.4)
                size = (paper.width(), paper.height())
                line = [100, 100, 200, 200]
                line[axis], line[axis + 2] = size[axis] - 10.3, size[axis] - 10  # 太さ 0.1 mm
                sheet = self.print_sheet(self.form(size, (line, "black")), pdf_scale_mode="auto")
                end = sheet.box[axis] + line[axis + 2] * sheet.content_size[axis] / size[axis]
                self.assertLess(end, size[axis] - 12 + 0.15)

    def test_a_line_in_the_margin_shrinks_the_page_no_more_than_it_has_to(self):
        """どれか 1 つの端に、プリンターが刷れないところまで罫線がある。100% で出すと、その罫線だけが無い届出になる。"""
        clear = {"left": 60, "top": 60, "right": 60, "bottom": 60}
        for side, half in (("left", A4[0] / 2), ("top", A4[1] / 2), ("right", A4[0] / 2), ("bottom", A4[1] / 2)):
            with self.subTest(side=side):
                sheet = self.print_sheet(self.framed(A4, **{**clear, side: 4}), pdf_scale_mode="auto")
                self.assert_scale(sheet, A4, (half - 10.5) / (half - 4))
                x0, y0, x1, y1 = sheet.ink
                self.assertTrue(x0 >= 10 and y0 >= 10 and x1 <= A4[0] - 10 and y1 <= A4[1] - 10, sheet.ink)

    def test_each_margin_of_the_printer_is_compared_with_its_own_side_of_the_page(self):
        """下の余白だけ広いプリンターは多い。上や横の線まで、その余白に合わせて縮めると、どの書類も 100% にならない。"""
        self.margins = (10, 20, 40, 60)
        self.assert_scale(self.print_sheet(self.framed(A4, 12, 22, 42, 62), pdf_scale_mode="auto"), A4, 1)
        sheet = self.print_sheet(self.framed(A4, 12, 22, 42, 30), pdf_scale_mode="auto")
        self.assert_scale(sheet, A4, (421 - 60.5) / (421 - 30))

    def test_a_turned_page_is_measured_the_way_it_lies_on_the_paper(self):
        """横長の様式は、回して刷る。回す前の左右で余白を見ると、紙の上の端に来た線が切れる。"""
        self.margins = (3, 30, 3, 3)
        source = self.framed(turned(A4), left=5, top=100, right=100, bottom=100)
        sheet = self.print_sheet(source, pdf_scale_mode="auto", pdf_auto_rotate=True)
        self.assert_scale(sheet, A4, (421 - 30.5) / (421 - 5))
        self.assertGreaterEqual(sheet.ink[1], 30)
        source = self.framed(turned(A4), left=35, top=5, right=5, bottom=5)
        self.assert_scale(self.print_sheet(source, pdf_scale_mode="auto", pdf_auto_rotate=True), A4, 1)

    def test_writing_in_one_corner_only_does_not_shrink_the_page(self):
        """宛名だけの送り状のように、紙の片側にしか字が無いもの。その字が余白にかかれば、その側のぶんだけ縮める。"""
        for edges, factor in (((12, 12, 400, 700), 1), ((400, 700, 12, 12), 1), ((4, 12, 400, 700), 287 / 293.5)):
            with self.subTest(edges=edges):
                self.assert_scale(self.print_sheet(self.framed(A4, *edges), pdf_scale_mode="auto"), A4, factor)

    def test_only_what_can_be_seen_on_paper_counts(self):
        """スキャンした書類の地は、真っ白ではない。それを線と数えると、いつも縮む。目に見える薄い色は、切ってはいけない。"""
        for shade, factor in ((252, 1), ((253, 253, 249), 1), (240, 574 / 595), ((255, 255, 153), 574 / 595)):
            with self.subTest(shade=shade):
                source = self.form(A4, ((0, 0, *A4), shade), ((60, 60, 535, 782), "black"))
                self.assert_scale(self.print_sheet(source, pdf_scale_mode="auto"), A4, factor)

    def test_a_button_that_is_not_printed_does_not_shrink_the_page(self):
        """申請書の上の端にある「印刷する」のボタンは、紙に出ない。紙にだけ出る印は、端にあれば数える。"""
        for flags, factor in ((0, 1), (4 | 32, (421 - 10.5) / 421)):  # 4 = 印刷する、32 = 画面に出さない
            with self.subTest(flags=flags), pymupdf.open(self.framed(A4, 60, 60, 60, 60)) as doc:
                mark = doc[0].add_rect_annot(pymupdf.Rect(200, 0, 400, 8))
                mark.set_colors(stroke=(0, 0, 1), fill=(0, 0, 1))
                mark.set_border(width=0)
                mark.update()
                doc.xref_set_key(mark.xref, "F", str(flags))
                source = str(self.folder / "button.pdf")
                doc.save(source)
                self.assert_scale(self.print_sheet(source, pdf_scale_mode="auto"), A4, factor)

    def test_a_page_a_little_larger_than_the_paper_also_keeps_its_real_size(self):
        """A4 の届出のまわりに、断ち落としの余白が付いた PDF がある。紙いっぱいに縮めると、中の A4 が 89% になる。"""
        for size, edge in (((667, 914), 50), (LETTER, 22)):
            with self.subTest(size=size):
                sheet = self.print_sheet(self.framed(size, edge, edge, edge, edge), pdf_scale_mode="auto")
                self.assert_near(sheet.ink[2:], (A4[0] / 2 + size[0] / 2 - edge, A4[1] / 2 + size[1] / 2 - edge), 1)
        sheet = self.print_sheet(self.framed((667, 914), 40, 60, 60, 60), pdf_scale_mode="auto")
        self.assert_near((sheet.ink[0],), (10.5,), 1)

    def test_a_much_larger_page_is_shrunk_onto_the_paper_even_when_little_is_written_on_it(self):
        """字の少ないページだけが原寸で出ると、同じファイルの中で字の大きさがばらばらになり、紙の端まで字が来る。"""
        sheet = self.print_sheet(self.framed(A3, 300, 400, 300, 400), pdf_scale_mode="auto")
        self.assert_scale(sheet, A3, A4[0] / A3[0])
        receipt = (400, 1400)
        sheet = self.print_sheet(self.framed(receipt, 100, 500, 100, 500), pdf_scale_mode="auto")
        self.assert_scale(sheet, receipt, A4[1] / 1400)
        self.loaded_orientation = QtGui.QPageLayout.Landscape
        slide = (960, 540)
        sheet = self.print_sheet(self.framed(slide, 200, 100, 200, 100), pdf_scale_mode="auto")
        self.assert_scale(sheet, slide, A4[1] / 960)

    def test_the_percentage_starts_from_the_real_size_and_never_cuts(self):
        """「98%」と決めたのに、余白のぶんと重なって 95% になる。上げたまま忘れていれば、端が切れる。"""
        source = self.framed(A4, 12, 12, 12, 12)
        for percent, factor in ((98, 0.98), (50, 0.5), (110, 1), (200, 1)):
            with self.subTest(percent=percent):
                sheet = self.print_sheet(source, pdf_scale_mode="auto", pdf_scale_percent=percent)
                self.assert_scale(sheet, A4, factor)
        shrunk = self.print_sheet(self.framed(A4, 4, 60, 60, 60), pdf_scale_mode="auto", pdf_scale_percent=110)
        self.assertGreaterEqual(shrunk.ink[0], 10)
        self.assert_scale(shrunk, A4, (297.5 - 10.5) / (297.5 - 4))

    def test_a_percentage_below_100_is_not_shrunk_once_more_for_the_margin(self):
        """端に近い線のあるページだけ 97% になると、98% に合わせたプレ印刷の用紙と、1 枚だけ文字がずれる。"""
        for edge, percent, factor in ((8, 98, 0.98), (0, 50, 0.5), (0, 98, (297.5 - 10.5) / 297.5)):
            with self.subTest(edge=edge, percent=percent):
                source = self.framed(A4, edge, 60, 60, 60)
                sheet = self.print_sheet(source, pdf_scale_mode="auto", pdf_scale_percent=percent)
                self.assert_scale(sheet, A4, factor)
        sheet = self.print_sheet(self.framed(A3, 300, 400, 300, 400), pdf_scale_mode="auto", pdf_scale_percent=98)
        self.assert_scale(sheet, A3, A4[0] / A3[0] * 0.98)

    def test_a_blank_page_is_printed_like_the_others(self):
        """両面の裏にするための白いページ。測る線が無くても、止まらずに 1 枚出る。大きければ、紙に合わせる。"""
        for size, factor in ((A4, 1), (A3, A4[0] / A3[0])):
            with self.subTest(size=size), pymupdf.open() as doc:
                doc.new_page(width=size[0], height=size[1])
                doc.save(self.folder / "blank.pdf")
                sheet = self.print_sheet(str(self.folder / "blank.pdf"), pdf_scale_mode="auto")
                self.assert_scale(sheet, size, factor)

    def test_without_centring_the_whole_page_still_fits(self):
        """左上に寄せて刷る設定では、100% にすると、余白の 2 つぶんだけ右と下が切れる。"""
        sheet = self.print_sheet(self.framed(A4, 12, 12, 12, 12), pdf_scale_mode="auto", pdf_center=False)
        self.assert_near(sheet.box[:2], (10, 10), 1)
        self.assert_inside(sheet, (10, 10, A4[0] - 10, A4[1] - 10))

    def test_a_pdf_printer_saves_the_page_at_exactly_its_size(self):
        """「PDF に保存」を通すたびに、ほんの少しずつ小さくなる。端まで色のあるページは、切らずに載せる。"""
        self.margins = (20, 30, 40, 60)
        sheet = self.print_sheet(self.framed(A4, 2, 2, 2, 2), pdf_scale_mode="auto", pdf_use_paper_rect=True)
        self.assert_near(sheet.box, (0, 0, *A4), 0.3)
        full = self.print_sheet(self.pdf((A4, "cyan")), pdf_scale_mode="auto", pdf_use_paper_rect=True)
        self.assert_inside(full, (0, 0, *A4))
        self.assertEqual(full.corners, CORNERS)

    def test_a_photo_that_is_only_named_pdf_is_measured_too(self):
        """名前だけ .pdf に変えた写真やスキャン。PDF でないファイルは、描き方が違う。"""
        with pymupdf.open(self.framed(A4, 12, 12, 12, 12)) as doc:
            picture = doc[0].get_pixmap(dpi=144)
        photo = self.folder / "写真.pdf"
        photo.write_bytes(picture.tobytes("png"))
        self.assert_scale(self.print_sheet(str(photo), pdf_scale_mode="auto"), A4, 1)

    def test_a_driver_with_a_strange_printable_area_still_gets_the_page(self):
        """刷れる範囲が紙の片側だけ、と答えるドライバーがある。そのまま割り算すると、点だけの紙が出る。"""
        self.margins = (320, 10, 10, 10)
        sheet = self.print_sheet(self.framed(A4, 12, 12, 12, 12), pdf_scale_mode="auto")
        self.assertGreater(sheet.content_size[0], 250)

    def test_nothing_that_is_drawn_lies_outside_the_measured_box(self):
        """測った四角が小さすぎると、端の線が切れる。大きすぎると、100% で出るはずの様式が縮む。"""
        for size in (A4, (2384, 3370)):
            drawn = pymupdf.Rect(20.1, 30.2, size[0] - 40.3, size[1] - 50.4)
            # 見出し・表・ページ番号。左右の端は、表の行にしか無い。
            heading, table, number = (250, drawn.y0, 300, 60), (drawn.x0, 100, drawn.x1, 400), (280, 500, 290, drawn.y1)
            source = self.form(size, *((block, "black") for block in (heading, table, number)))
            with self.subTest(size=size), pymupdf.open(source) as doc:
                box = pdf_draw.ink_box(pymupdf, doc[0])
                self.assertTrue(box.contains(drawn), f"{box} does not hold {drawn}")
                self.assert_near(tuple(box), tuple(drawn), max(size) / 2000)

    def test_a_huge_page_is_measured_coarsely(self):
        """5 m の横断幕を、A4 と同じ細かさで描くと、測るだけで 4.5 GB を使って、印刷が止まる。"""
        picture = SimpleNamespace(samples=b"", width=1, stride=3)
        with pymupdf.open() as doc, mock.patch.object(pdf_draw, "draw_for_print", return_value=picture) as draw:
            pdf_draw.ink_box(pymupdf, doc.new_page(width=14000, height=14000))
        self.assertLess(14000 * draw.call_args.args[2].a, 2401)


class PlacementTest(PdfWorkerTestCase):
    def test_uneven_margins_still_centre_the_page_on_the_paper_without_cutting_it(self):
        """片側だけ余白の広いプリンターで、中身が紙の真ん中からずれるか、広い余白の側で欠けるかする。"""
        self.margins = (10, 20, 40, 60)
        for mode in ("fit", "auto", "shrink"):
            with self.subTest(mode=mode):
                sheet = self.print_sheet(self.pdf((A4, "cyan")), pdf_scale_mode=mode)
                self.assert_near(sheet.middle, (A4[0] / 2, A4[1] / 2))
                self.assert_inside(sheet, (10, 20, A4[0] - 40, A4[1] - 60))
                self.assertGreater(sheet.content_size[0], 480)
                self.assertEqual(sheet.corners, CORNERS)

    def test_a_large_page_is_limited_by_the_narrower_side_of_uneven_margins(self):
        """横長でも縦長でも、余白の広い側に合わせて縮めないと、紙の中心に置いたときに端が欠ける。"""
        self.margins = (5, 5, 100, 5)
        wide = self.print_sheet(self.pdf((turned(A4), "cyan")), pdf_scale_mode="fit")
        self.assert_inside(wide, (5, 5, A4[0] - 100, A4[1] - 5))
        self.assertEqual(wide.corners, CORNERS)
        self.margins = (5, 5, 5, 200)
        tall = self.print_sheet(self.pdf(((300, 842), "cyan")), pdf_scale_mode="fit")
        self.assert_inside(tall, (5, 5, A4[0] - 5, A4[1] - 200))
        self.assertEqual(tall.corners, CORNERS)

    def test_turning_centring_off_starts_at_the_top_left_of_the_printable_area(self):
        """ラベルや伝票は左上を基準に位置を合わせてある。真ん中に寄ると、枠から外れて刷り直しになる。"""
        self.margins = (15, 25, 40, 60)
        sheet = self.print_sheet(self.pdf((CARD, "cyan")), pdf_scale_mode="none", pdf_center=False)
        self.assert_near(sheet.box, (15, 25, 15 + CARD[0], 25 + CARD[1]))
        self.assertEqual(sheet.corners, CORNERS)
        full = self.print_sheet(self.pdf((A4, "cyan")), pdf_scale_mode="fit", pdf_center=False)
        self.assert_inside(full, (15, 25, A4[0] - 40, A4[1] - 60))
        self.assertGreater(full.content_size[0], 530)

    def test_a_pdf_printer_uses_the_whole_sheet(self):
        """「PDF に保存」では余白が要らない。余白のぶん縮むと、保存するたびに書類が小さくなっていく。"""
        self.margins = (20, 30, 40, 60)
        for centred in (True, False):
            with self.subTest(centred=centred):
                sheet = self.print_sheet(
                    self.pdf((A4, "cyan")), pdf_scale_mode="fit", pdf_use_paper_rect=True, pdf_center=centred
                )
                self.assert_near(sheet.box, (0, 0, *A4), 3)
                self.assertEqual(sheet.corners, CORNERS)
        card = self.print_sheet(self.pdf((CARD, "cyan")), pdf_scale_mode="none", pdf_use_paper_rect=True)
        self.assert_near(card.middle, (A4[0] / 2, A4[1] / 2))

    def test_the_size_on_paper_does_not_depend_on_the_resolution_of_the_printer(self):
        """プリンターを替えただけで、同じ設定の書類の大きさや位置が変わってしまう。"""
        source = self.pdf((A5, "cyan"))
        for resolution in (72, 100, 150):
            with self.subTest(resolution=resolution):
                self.resolution = resolution
                sheet = self.print_sheet(source, pdf_scale_mode="none")
                self.assertEqual(sheet.size, A4)
                self.assert_near(sheet.content_size, A5)
                self.assert_near(sheet.middle, (A4[0] / 2, A4[1] / 2))

    def test_a_lower_rendering_resolution_still_fills_the_sheet(self):
        """粗く描くように指定しても（おかしな値でも）、紙の上の大きさは変わらない。小さく印刷されては困る。"""
        source = self.pdf((A4, "cyan"))
        for dpi in (36, "36", 0, -1, "速く", None):
            with self.subTest(dpi=dpi):
                sheet = self.print_sheet(source, pdf_scale_mode="fit", dpi=dpi)
                self.assertGreater(sheet.content_size[0], 560)
                self.assertEqual(sheet.corners, CORNERS)

    def test_fine_lines_stay_separate_at_the_resolution_of_the_printer(self):
        """プリンターの解像度で描かないと、小さな文字がつぶれて読めない。"""
        source = self.folder / "stripes.pdf"
        with pymupdf.open() as doc:
            page = doc.new_page(width=100, height=100)
            for x in range(0, 100, 2):  # 太さも間も 1 ポイントの縦線
                page.draw_rect(pymupdf.Rect(x, 0, x + 1, 100), color=None, fill=(0, 0, 0))
            doc.save(source)
        self.resolution = 144
        for dpi, separate in ((None, True), (0, True), ("x", True), (36, False)):
            with self.subTest(dpi=dpi):
                self.print_sheet(str(source), pdf_scale_mode="fit", dpi=dpi)
                self.assertEqual(self.contrast() > 200, separate)

    def test_fine_lines_stay_sharp_when_the_page_is_shrunk(self):
        """A4 の PDF も、余白のぶん縮めて刷る。端数の 1 点を合わせ直すだけで、細い線が消えかけ、小さな字がぼける。"""
        source = self.folder / "lines.pdf"
        with pymupdf.open() as doc:
            # 幅は、A4 の 595 点のちょうど 2 倍。高さは奇数なので、半分にすると、端数が出る。
            page = doc.new_page(width=595 * 2, height=1601)
            for y in range(0, 1601, 4):  # 半分になると、太さも間も 1 点の横線
                page.draw_rect(pymupdf.Rect(0, y, 595 * 2, y + 2), color=None, fill=(0, 0, 0))
            doc.save(source)
        self.print_sheet(str(source), pdf_scale_mode="auto", pdf_use_paper_rect=True)
        self.assertGreater(self.contrast(across=False), 200)

    def contrast(self, across: bool = True) -> int:
        """刷った画像の真ん中の行（across でなければ、列）の、いちばん明るいところと暗いところの差。"""
        with pymupdf.open(self.output) as printed:
            image = pymupdf.Pixmap(printed, printed[0].get_images()[0][0])
        if across:
            line = [image.pixel(x, image.height // 2)[0] for x in range(image.width // 4, image.width * 3 // 4)]
        else:
            line = [image.pixel(image.width // 2, y)[0] for y in range(image.height // 4, image.height * 3 // 4)]
        return max(line) - min(line)

    def test_a_driver_that_reports_no_printable_area_still_gets_a_full_page(self):
        """印刷できる範囲を返さないドライバーがある。大きさ 0 のまま計算すると、白紙か点だけの紙が出る。"""
        self.margins = (30, 30, 30, 30)
        silences = (({"printable area"}, 30), ({"printable area", "page"}, 0))
        for (silent_about, edge), mode in itertools.product(silences, ("fit", "auto")):
            with self.subTest(silent_about=silent_about, mode=mode):
                self.silent_about = silent_about
                sheet = self.print_sheet(self.pdf((A4, "cyan")), pdf_scale_mode=mode)
                self.assertGreater(sheet.content_size[0], A4[0] - 2 * edge - 8)
                self.assert_inside(sheet, (edge, edge, A4[0] - edge, A4[1] - edge))
                self.assertEqual(sheet.corners, CORNERS)

    def test_a_driver_that_reports_no_paper_size_falls_back_to_the_printable_area(self):
        """用紙の大きさを返さないドライバーでも、印刷できる範囲の真ん中に全体が載る。"""
        self.silent_about = {"paper"}
        self.margins = (10, 20, 40, 60)
        for whole_sheet, mode in itertools.product((False, True), ("fit", "auto")):
            with self.subTest(whole_sheet=whole_sheet, mode=mode):
                sheet = self.print_sheet(self.pdf((A4, "cyan")), pdf_scale_mode=mode, pdf_use_paper_rect=whole_sheet)
                self.assert_inside(sheet, (10, 20, A4[0] - 40, A4[1] - 60))
                self.assertGreater(sheet.content_size[0], 480)
                self.assertEqual(sheet.corners, CORNERS)


class RotationTest(PdfWorkerTestCase):
    def test_a_landscape_page_is_turned_to_fill_portrait_paper(self):
        """横長の表が、縦の紙の真ん中に小さく印刷されて、数字が読めない。"""
        sheet = self.print_sheet(self.pdf((turned(A4), "yellow")), pdf_auto_rotate=True)
        self.assertEqual(sheet.size, A4)
        self.assertGreater(sheet.content_size[1], 800)
        # 右に 90 度。裏返しなら、この並びにはならない。
        self.assertEqual(sheet.corners, ("blue", "red", "black", "green"))
        self.assertEqual(sheet.centre, "yellow")

    def test_a_portrait_page_is_turned_to_fill_landscape_paper(self):
        """横置きが既定のプリンターでは、縦の書類のほうを回さないと小さくなる。"""
        self.loaded_orientation = QtGui.QPageLayout.Landscape
        sheet = self.print_sheet(self.pdf((A4, "yellow")), pdf_auto_rotate=True)
        self.assertEqual(sheet.size, turned(A4))
        self.assertGreater(sheet.content_size[0], 800)
        self.assertEqual(sheet.corners, ("blue", "red", "black", "green"))

    def test_a_page_that_already_matches_the_paper_is_not_turned(self):
        """向きの合っている書類まで回ると、束の中で 1 枚だけ横倒しになる。"""
        portrait = self.print_sheet(self.pdf((A4, "yellow")), pdf_auto_rotate=True)
        self.assertEqual(portrait.corners, CORNERS)
        self.assertGreater(portrait.content_size[1], 800)
        self.loaded_orientation = QtGui.QPageLayout.Landscape
        landscape = self.print_sheet(self.pdf((turned(A4), "yellow")), pdf_auto_rotate=True)
        self.assertEqual(landscape.corners, CORNERS)
        self.assertGreater(landscape.content_size[0], 800)

    def test_nothing_is_turned_unless_asked(self):
        """自動回転を切っているのに回ると、とじる向きが合わない。"""
        source = self.pdf((turned(A4), "yellow"))
        for options in ({}, {"pdf_auto_rotate": False}, {"pdf_auto_rotate": None}):
            with self.subTest(options=options):
                sheet = self.print_sheet(source, **options)
                self.assertEqual(sheet.corners, CORNERS)
                self.assertGreater(sheet.content_size[0], sheet.content_size[1])

    def test_each_page_of_a_mixed_file_is_turned_on_its_own(self):
        """縦の表紙と横の図面が 1 つのファイルに混ざっているとき、最初のページの向きで全部が決まってしまう。"""
        source = self.pdf((A4, "yellow"), (turned(A4), "cyan"), (A5, "magenta"), (turned(A3), "yellow"))
        sheets = self.print_sheets(source, pdf_auto_rotate=True, pdf_scale_mode="fit")
        turned_corners = ("blue", "red", "black", "green")
        self.assertEqual([sheet.corners for sheet in sheets], [CORNERS, turned_corners, CORNERS, turned_corners])
        self.assertEqual([sheet.centre for sheet in sheets], ["yellow", "cyan", "magenta", "yellow"])
        for sheet in sheets:
            self.assertEqual(sheet.size, A4)
            self.assertGreater(sheet.content_size[1], 790)

    def test_a_page_saved_with_a_rotation_flag_prints_the_way_it_looks_on_screen(self):
        """スキャナーは、横に読んだ紙に「90 度回して見せる」印を付けて保存する。無視すると横倒しで印刷される。"""
        sheet = self.print_sheet(self.pdf((turned(A4), "yellow"), rotation=90), pdf_auto_rotate=True)
        self.assertEqual(sheet.corners, ("blue", "red", "black", "green"))
        self.assertGreater(sheet.content_size[1], 800)

    def test_every_rotation_flag_is_honoured_even_when_nothing_is_turned_automatically(self):
        """さかさまに読み込んだ紙は「180 度回して見せる」印だけで直してある。無視すると、さかさまに印刷される。"""
        for rotation, corners in (
            (90, ("blue", "red", "black", "green")),
            (180, ("black", "blue", "green", "red")),
            (270, ("green", "black", "red", "blue")),
        ):
            with self.subTest(rotation=rotation):
                sheet = self.print_sheet(self.pdf((A4, "yellow"), rotation=rotation))
                self.assertEqual(sheet.corners, corners)
                self.assertEqual(sheet.centre, "yellow")


class PaperTest(PdfWorkerTestCase):
    def test_the_chosen_paper_reaches_the_printer(self):
        """A3 を選んだのに A4 の紙に印刷される。ドライバーごとに名前の書き方が違っても、同じ紙として扱う。"""
        self.loaded_paper = QtGui.QPageSize.Executive
        source = self.pdf((A4, "cyan"))
        for name, size in (
            ("A3", A3),
            ("A4", A4),
            ("A5", A5),
            ("Letter", LETTER),
            ("LEGAL", (612, 1008)),
            ("a4", A4),
            ("A4 (210 x 297 mm)", A4),
            ("A-3", A3),
            ("Letter 8 1/2 x 11 in", LETTER),
        ):
            with self.subTest(name=name):
                sheet = self.print_sheet(source, paper_size=name)
                self.assertEqual(sheet.size, size)
                self.assertEqual(sheet.corners, CORNERS)

    def test_without_a_choice_the_paper_set_in_the_printer_is_used(self):
        """用紙を「プリンターの設定に従う」にしているのに、勝手に A4 にされる。"""
        self.loaded_paper = QtGui.QPageSize.A5
        source = self.pdf((A4, "cyan"))
        for options in ({}, {"paper_size": ""}, {"paper_size": None}):
            with self.subTest(options=options):
                self.assertEqual(self.print_sheet(source, **options).size, A5)

    def test_b4_and_b5_are_the_japanese_sizes(self):
        """ISO の B4 を頼むと、日本の B4 の紙では「用紙が違います」と止まるか、7 mm ずつ小さく刷られる。"""
        source = self.pdf((A4, "cyan"))
        for name, size in (("B4", (729, 1032)), ("B4 (JIS)", (729, 1032)), ("B5", (516, 729)), ("JIS B5", (516, 729))):
            with self.subTest(name=name):
                self.assert_near(self.print_sheet(source, paper_size=name).size, size)

    def test_a_paper_that_only_the_printer_knows_is_used(self):
        """プリンターの一覧から「はがき」や封筒を選んだのに、A4 で出て「完了」になる。"""
        unit, exact = QtGui.QPageSize.Millimeter, QtGui.QPageSize.ExactMatch
        self.driver_papers = [
            QtGui.QPageSize(QtCore.QSizeF(*size), unit, name, exact)
            for name, size in (("はがき", (100, 148)), ("封筒 角形2号", (240, 332)), ("A4 縮小", (200, 280)))
        ]
        source = self.pdf((A4, "cyan"))
        for name, size in (("はがき", (283, 420)), ("封筒 角形2号", (680, 941)), ("A4 縮小", (567, 794))):
            with self.subTest(name=name):
                self.assert_near(self.print_sheet(source, paper_size=name).size, size)

    def test_a_paper_nobody_knows_is_refused_instead_of_using_another_one(self):
        """選んだ紙が無いプリンターに回ったとき、黙って別の紙に刷ると、束がまるごと刷り直しになる。"""
        payload = {"file_path": self.pdf((A4, "cyan")), "paper_size": "封筒 長形3号"}
        self.assertNotEqual(self.print_payload(payload), 0)
        self.assertIn("封筒 長形3号", self.stderr)
        self.assert_nothing_printed()


class ScaleFactorTest(unittest.TestCase):
    def test_a_missing_dimension_never_scales_to_nothing(self):
        """大きさを取れないプリンターで 0 倍になると、白紙が出る（0 で割ると印刷が止まる）。"""
        for sizes in ((0, 10, 10, 10), (10, 0, 10, 10), (10, 10, 0, 10), (10, 10, 10, 0), (-1, 10, 10, 10)):
            with self.subTest(sizes=sizes):
                self.assertEqual(pdf_worker._scale_factor("fit", *sizes), 1.0)


class PageRangeTest(PdfWorkerTestCase):
    COLOURS = ("red", "green", "blue", "black", "yellow", "magenta", "cyan")

    def printed(self, count: int = 7, **options) -> list[str]:
        source = self.pdf(*((CARD, colour) for colour in self.COLOURS[:count]))
        return [sheet.centre for sheet in self.print_sheets(source, **options)]

    def test_every_page_is_printed_once_and_in_order(self):
        """ページが抜けたり、順番が入れ替わったりした契約書が出る。"""
        self.assertEqual(self.printed(), list(self.COLOURS))

    def test_only_the_requested_pages_are_printed(self):
        """長い書類は 10 ページずつ分けて送る。境目がずれると、ページが抜けるか、2 回印刷される。"""
        for start, end, expected in (
            (0, 2, ["red", "green", "blue"]),
            (3, 5, ["black", "yellow", "magenta"]),
            (6, 6, ["cyan"]),
            (4, None, ["yellow", "magenta", "cyan"]),
            (None, 1, ["red", "green"]),
        ):
            with self.subTest(start=start, end=end):
                self.assertEqual(self.printed(page_start=start, page_end=end), expected)

    def test_a_range_past_either_end_is_cut_to_the_pages_that_exist(self):
        """数え終わったあとにファイルが短くなっていても、ある分は印刷する。"""
        self.assertEqual(self.printed(3, page_start=1, page_end=99), ["green", "blue"])
        self.assertEqual(self.printed(3, page_start=1, page_end=3), ["green", "blue"])
        self.assertEqual(self.printed(3, page_start=-4, page_end=0), ["red"])
        self.assertEqual(self.printed(3, page_start=0, page_end=-1), ["red"])

    def test_a_backwards_range_is_refused_before_anything_is_printed(self):
        """終わりが始まりより前なら、白紙を出さずに、範囲がおかしいと伝える。"""
        source = self.pdf((A4, "red"), (A4, "blue"), (A4, "cyan"))
        self.assertEqual(self.print_payload({"file_path": source, "page_start": 2, "page_end": 1}), 6)
        self.assertEqual(self.stderr, "Invalid page range")
        self.assert_nothing_printed()

    def test_pages_of_different_sizes_all_fit_the_same_paper(self):
        """A3 の図面と A4 の説明が混ざったファイルで、大きいページだけ端が切れる。"""
        source = self.pdf((A4, "yellow"), (A3, "cyan"), (LETTER, "magenta"), (turned(A3), "yellow"))
        sheets = self.print_sheets(source, pdf_scale_mode="auto")
        self.assertEqual([sheet.centre for sheet in sheets], ["yellow", "cyan", "magenta", "yellow"])
        for sheet in sheets:
            self.assertEqual(sheet.size, A4)
            self.assert_inside(sheet, (10, 10, A4[0] - 10, A4[1] - 10))
            self.assertEqual(sheet.corners, CORNERS)

    def test_a_range_that_lies_entirely_past_the_end_prints_nothing(self):
        """長い PDF を刷っている間に短い版で上書きされると、続きの代わりに最後のページが何度も出て「完了」になる。"""
        source = self.pdf((A4, "red"), (A4, "blue"), (A4, "cyan"))
        for start, end in ((3, 5), (10, 19), (20, None)):
            with self.subTest(start=start, end=end):
                self.assertNotEqual(self.print_payload({"file_path": source, "page_start": start, "page_end": end}), 0)
                self.assertTrue(self.stderr)
                self.assert_nothing_printed()


class PrinterSettingsTest(PdfWorkerTestCase):
    def told(self, **options) -> list[tuple]:
        self.told_printer.clear()
        self.print_sheet(self.pdf((CARD, "cyan")), **options)
        return list(self.told_printer)

    def test_the_named_printer_gets_the_copies_and_duplex_that_were_asked_for(self):
        """違うプリンターに出る、部数が足りない、両面のはずが片面になる。どれも紙と時間が無駄になる。"""
        for label, duplex in (
            ("しない", Printer.DuplexNone),
            ("長辺とじ", Printer.DuplexLongSide),
            ("短辺とじ", Printer.DuplexShortSide),
            ("", Printer.DuplexNone),
        ):
            with self.subTest(duplex=label):
                told = self.told(printer_name=SLIPS, copies=3, duplex=label)
                # 名前を変えると、部数と両面の設定は新しいプリンターの既定に戻る。だから名前が必ず先。
                self.assertEqual(told, [("name", SLIPS), ("copies", 3), ("sorted", True), ("duplex", duplex)])

    def test_two_copies_are_sorted_too(self):
        """いちばん多い 2 部で「そろえる」を言い忘れると、同じページが 2 枚ずつ続けて出る。"""
        self.assertEqual(self.told(copies=2), [("copies", 2), ("sorted", True), ("duplex", Printer.DuplexNone)])

    def test_without_a_name_the_default_printer_is_left_selected(self):
        """空の名前を渡すと、Qt は「プリンターなし」にして、PDF ファイルへ書き出してしまう。"""
        self.assertEqual(self.told(copies=1), [("copies", 1), ("duplex", Printer.DuplexNone)])

    def test_the_number_of_copies_defaults_to_one_and_is_never_set_below_one(self):
        """部数が抜けていたり 0 だったりしても、1 部は出る。"""
        self.assertIn(("copies", 1), self.told())
        for copies in (0, -2):
            with self.subTest(copies=copies):
                self.assertNotIn("copies", [name for name, _value in self.told(copies=copies)])

    def test_a_printer_that_has_gone_is_reported_instead_of_using_the_usual_one(self):
        """取り外した・名前を変えたプリンターあての書類が、黙って「いつもの」プリンターから出る。社外秘なら漏れる。"""
        source = self.pdf((A4, "cyan"))
        for name in ("取り外したプリンター", SLIPS + " (コピー 1)"):
            with self.subTest(name=name):
                self.assertNotEqual(self.print_payload({"file_path": source, "printer_name": name}), 0)
                self.assertIn(name, self.stderr)
                self.assert_nothing_printed()

    def test_the_print_job_carries_the_name_of_the_file(self):
        """名前がないと、印刷待ちの一覧や複合機の画面で全部が「document1」になり、止めたい 1 件を選べない。"""
        self.print_sheet(self.pdf((CARD, "cyan"), name="見積書 第２版.pdf"))
        with pymupdf.open(self.output) as printed:
            self.assertEqual(printed.metadata["title"], "見積書 第２版.pdf")


class FailureTest(PdfWorkerTestCase):
    def assert_fails(self, payload: dict | str, code: int, message: str) -> None:
        self.assertEqual(self.print_payload(payload), code)
        self.assertIn(message, self.stderr)
        self.assertTrue(self.stderr)

    def test_a_missing_path_is_reported(self):
        """何も届かなかったときに「完了」と表示されると、印刷されていないことに気づけない。"""
        for payload in ("", {}, {"file_path": ""}):
            with self.subTest(payload=payload):
                self.assert_fails(payload, 2, "File path is required")
                self.assert_nothing_printed()

    def test_a_file_that_has_gone_is_reported(self):
        """一覧に入れたあとで、共有フォルダーから消されたり名前が変わったりする。"""
        self.assert_fails({"file_path": str(self.folder / "消えた.pdf")}, 2, "File not found")
        self.assert_nothing_printed()

    def test_a_missing_pdf_library_is_reported(self):
        """インストーラーから部品が欠けたときに、理由のわからない失敗にしない。"""
        source = self.pdf((A4, "cyan"))
        with mock.patch.dict(sys.modules, {"pymupdf": None}):
            self.assert_fails({"file_path": source}, 3, "PyMuPDF is required")
        self.assert_nothing_printed()

    def test_a_pdf_without_pages_is_reported(self):
        """書き出しに失敗した空の PDF で、白紙を出したり「完了」と言ったりしない。"""
        source = self.folder / "empty.pdf"
        source.write_bytes(ZERO_PAGE_PDF)
        self.assert_fails({"file_path": str(source)}, 4, "No pages in PDF")
        self.assert_nothing_printed()

    def test_a_printer_that_cannot_start_is_reported(self):
        """電源が切れている・取り外されたプリンターに送って「完了」と出ると、誰も刷り直さない。"""
        self.output = self.folder / "ないフォルダー" / "out.pdf"
        self.assert_fails({"file_path": self.pdf((A4, "cyan"))}, 10, "Failed to initialize printer")

    def test_a_broken_file_is_reported_without_printing_anything(self):
        """ダウンロードが途中で切れた PDF、0 バイトの PDF、フォルダー。白紙も出さず、失敗と伝える。"""
        broken = self.folder / "broken.pdf"
        broken.write_bytes(CORRUPT_PDF)
        empty = self.folder / "zero.pdf"
        empty.write_bytes(b"")
        for path in (broken, empty, self.folder):
            with self.subTest(path=path.name):
                self.assertEqual(self.print_payload({"file_path": str(path)}), 10)
                self.assertTrue(self.stderr)
                self.assert_nothing_printed()

    def test_an_error_without_a_message_still_says_something(self):
        """理由の文が空の例外でも、画面に空の失敗が並ばない。"""
        source = self.pdf((A4, "cyan"))
        self.patch(pymupdf, "open", side_effect=RuntimeError(""))
        self.assert_fails({"file_path": source}, 10, "PDF print failed")

    def test_a_page_that_cannot_be_drawn_makes_the_whole_job_fail(self):
        """途中のページで落ちたのに成功と言うと、後ろのページがないまま書類が渡る。"""
        source = self.pdf((CARD, "red"), (CARD, "blue"), (CARD, "cyan"))
        real = pymupdf.Document.load_page

        def load(doc, number=0):
            if number == 1:
                raise RuntimeError("壊れたページ")
            return real(doc, number)

        with mock.patch.object(pymupdf.Document, "load_page", load):
            self.assert_fails({"file_path": source}, 10, "壊れたページ")
        # 印刷の途中で投げ出さず、きちんと閉じている（閉じないと、スプーラーに終わらない印刷が残る）。
        self.assertEqual(read_sheets(self.output)[0].centre, "red")

    def test_a_password_protected_file_is_reported(self):
        """開くのにパスワードが要る PDF は印刷できない。「完了」ではなく、失敗と出す。"""
        source = self.pdf((A4, "cyan"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret", owner_pw="owner")
        self.assertNotEqual(self.print_payload({"file_path": source}), 0)
        self.assertTrue(self.stderr)

    def test_the_source_file_is_free_again_after_success_and_after_failure(self):
        """掴んだままだと、印刷したあとに名前の変更や上書き保存ができない。"""
        good = self.pdf((CARD, "cyan"), name="good.pdf")
        locked = self.pdf((CARD, "cyan"), name="locked.pdf", encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret")
        self.print_payload({"file_path": good})
        self.print_payload({"file_path": locked})
        for path in (good, locked):
            with self.subTest(path=path):
                Path(path).unlink()
                self.assertFalse(Path(path).exists())

    def test_a_page_the_printer_refuses_makes_the_job_fail(self):
        """途中のページを受け付けてもらえなかったのに「完了」と出ると、後ろのページがないまま書類が渡る。"""
        source = self.pdf((CARD, "red"), (CARD, "blue"), (CARD, "cyan"))
        for accepted in (1, 2):
            with self.subTest(accepted=accepted):
                self.pages_accepted = accepted
                self.assertNotEqual(self.print_payload({"file_path": source}), 0)
                self.assertTrue(self.stderr)

    def test_a_file_that_was_cut_off_is_refused_before_anything_is_printed(self):
        """ダウンロードが途中で切れた PDF。無くなったページは白紙で出て「完了」になるので、抜けたまま取引先に渡る。"""
        for lost_from, whole_page in ((3, False), (5, False), (5, True)):
            with self.subTest(lost_from=lost_from, whole_page=whole_page):
                source = self.pdf(*((A4, colour) for colour in ("red", "green", "blue", "yellow", "magenta", "cyan")))
                cut_off(source, lost_from, whole_page)
                self.assertNotEqual(self.print_payload({"file_path": source}), 0)
                self.assert_nothing_printed()
                self.assertIn(f"page {lost_from + 1}", self.stderr)

    def test_a_page_that_does_not_fit_in_memory_is_reported(self):
        """メモリーが足りないと、Qt は空の画像を返すだけで何も言わない。白紙が出て「完了」になる。"""
        for size, step in ((A4, "copy"), (CARD, "scaled")):  # 縮めて刷るページと、広げて刷るページ
            source = self.pdf((size, "cyan"))
            with self.subTest(step=step), mock.patch.object(QtGui.QImage, step, lambda *_args: QtGui.QImage()):
                self.assert_fails({"file_path": source}, 10, "Not enough memory to draw page 1")

    def test_a_page_too_large_to_draw_is_reported(self):
        """何メートルもある図面を原寸で刷ろうとしたとき。「Overly large image」では、何を直せばよいか分からない。"""
        self.resolution = 600
        source = self.pdf((CARD, "red"), ((14000, 14000), "cyan"))
        self.assert_fails({"file_path": source, "pdf_scale_mode": "none"}, 10, "Not enough memory to draw page 2")


class RefusalTest(PdfWorkerTestCase):
    """断った理由は「項目の名前とページ」で親のプロセスに届き、画面の言葉になる。両側の約束が合っていること。"""

    def refused(self, payload: dict) -> RuntimeError:
        """ワーカーの返事を親のプロセス（PdfBackend）に渡して、利用者に見せる失敗を返す。"""
        code = self.print_payload(payload)
        answer = subprocess.CompletedProcess([], code, "", f"QPrinter: ドライバーのひとりごと\n{self.stderr}\n")
        with mock.patch.object(pdf_backend.subprocess, "run", return_value=answer):
            with self.assertRaises(RuntimeError) as caught:
                pdf_backend.PdfBackend._run_worker(payload)
        return caught.exception

    def test_every_reason_is_told_in_the_language_of_the_screen(self):
        """英語のままでは、用紙を選び直せばいいだけなのに、電話がかかってくる。英語は、調べるときのためにログに残す。"""
        self.resolution = 600
        good = self.pdf((CARD, "red"), (CARD, "blue"), name="good.pdf")
        huge = self.pdf((CARD, "red"), ((14000, 14000), "blue"), name="huge.pdf")
        cut = self.pdf((CARD, "red"), (CARD, "blue"), name="cut.pdf")
        cut_off(cut, 1)
        for key, page, changes in (
            ("pdf_refused_printer", 0, {"printer_name": "外したプリンター"}),
            ("pdf_refused_paper", 0, {"paper_size": "封筒 長形3号"}),
            ("pdf_refused_page", 2, {}),
            ("pdf_refused_damaged", 2, {"file_path": cut}),
            ("pdf_refused_memory", 2, {"file_path": huge}),
            ("pdf_refused_start", 0, {}),
        ):
            payload = {"file_path": good, "printer_name": SLIPS, "paper_size": "", "pdf_scale_mode": "none", **changes}
            names = {"printer": payload["printer_name"], "paper": payload["paper_size"], "page": page}
            self.pages_accepted = 1 if key == "pdf_refused_page" else 1000
            self.output = self.folder / ("ないフォルダー/out.pdf" if key == "pdf_refused_start" else "printed.pdf")
            for language, texts in TRANSLATIONS.items():
                with self.subTest(key=key, language=language):
                    set_language(language)
                    error = self.refused(payload)
                    self.assertEqual(str(error), texts[key].format(**names))
                    self.assertIn(self.stderr, str(error.__cause__))


class SourceFileTest(PdfWorkerTestCase):
    def test_the_names_that_people_really_use_are_printed(self):
        """「見積書 (最終) 第２版.pdf」のような名前が普通に使われる。% や # や絵文字のある 1 件だけ出ない、も困る。"""
        for name in ("見積書 (最終) 第２版 ①.pdf", "100%確定 #3 & 控え.pdf", "'済' 御請求書👍….PDF"):
            with self.subTest(name=name):
                sheet = self.print_sheet(self.pdf((CARD, "magenta"), name=name))
                self.assertEqual(sheet.centre, "magenta")

    def test_an_untidy_but_complete_file_prints_every_page(self):
        """メールや古いスキャナーを通った PDF は、前後に余計な文字が付き、目次がずれる。中身が揃っていれば全部刷る。"""
        intact = Path(self.pdf((CARD, "yellow"), (CARD, "cyan"), (CARD, "red"))).read_bytes()
        source = self.folder / "untidy.pdf"
        pymupdf.TOOLS.mupdf_display_errors(False)
        self.addCleanup(pymupdf.TOOLS.mupdf_display_errors, True)
        for case, content in (
            ("text in front", b"Content-Type: application/pdf\r\n\r\n" + intact),
            ("text at the end", intact + b"\r\n--boundary--\r\n" * 200),
            ("index in the wrong place", intact.replace(b"startxref\n", b"startxref\n9")),
            ("index cut off", intact[: intact.rindex(b"xref\n0 ")]),
        ):
            with self.subTest(case=case):
                source.write_bytes(content)
                sheets = self.print_sheets(str(source))
                self.assertEqual([sheet.centre for sheet in sheets], ["yellow", "cyan", "red"])

    def test_a_file_that_only_restricts_editing_is_printed(self):
        """取引先の PDF には、開くのは自由でも編集を禁じたものが多い。パスワードなしで開けるなら印刷する。"""
        source = self.pdf((A4, "magenta"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="", owner_pw="owner")
        self.assertEqual(self.print_sheet(source).corners, CORNERS)

    def test_a_photo_that_is_only_named_pdf_is_printed(self):
        """名前だけ .pdf に変えた写真も、これまでは刷れた。PDF だけの描き方を当てはめると、刷れなくなる。"""
        with pymupdf.open(self.pdf((CARD, "cyan"))) as doc:
            photo = doc[0].get_pixmap().tobytes("png")
        path = self.folder / "写真.pdf"
        path.write_bytes(photo)
        self.assertEqual(self.print_sheet(str(path)).centre, "cyan")

    def test_only_what_is_meant_for_paper_is_printed(self):
        """申請書の「入力をクリア」ボタン（印刷しない印つき）が紙に出て、「印刷のときだけ」の「写」の印が出ない。"""
        source = self.folder / "申請書.pdf"
        with pymupdf.open() as doc:
            page = doc.new_page(width=A4[0], height=A4[1])
            button, stamp = (page.add_rect_annot(pymupdf.Rect(200, y, 400, y + 60)) for y in (300, 500))
            # 4 = 印刷する、32 = 画面に出さない
            for mark, colour, flags in ((button, (0, 0, 1), 0), (stamp, (1, 0, 0), 4 | 32)):
                mark.set_colors(stroke=colour, fill=colour)
                mark.update()
                doc.xref_set_key(mark.xref, "F", str(flags))
            doc.save(source)
        sheet = self.print_sheet(str(source), pdf_scale_mode="none", pdf_use_paper_rect=True)
        self.assertEqual((sheet.colour(300, 330), sheet.colour(300, 530)), ("white", "red"))


class CommandLineTest(unittest.TestCase):
    """アプリは印刷のたびに `python -m app.backend.pdf_worker` を別プロセスで起こす。

    ここでは本物のプロセスを動かすので、プリンターに触る前に必ず止まる入力（開けないファイル）しか渡さない。
    """

    def run_module(self, payload: dict) -> subprocess.CompletedProcess:
        return subprocess.run(
            [sys.executable, "-m", "app.backend.pdf_worker"],
            input=json.dumps(payload),
            text=True,
            capture_output=True,
            timeout=60,
            cwd=ROOT,
        )

    def test_the_exit_code_and_the_message_reach_the_parent_process(self):
        """終了コードが 0 のままだと、印刷に失敗したジョブが、一覧では「完了」になる。"""
        with tempfile.TemporaryDirectory(prefix="rakuprint_test_") as folder, ThreadPoolExecutor() as pool:
            broken = Path(folder) / "broken.pdf"
            broken.write_bytes(CORRUPT_PDF)
            paths = (Path(folder) / "このファイルはない.pdf", broken)
            missing, damaged = pool.map(self.run_module, [{"file_path": str(path)} for path in paths])
        self.assertEqual((missing.returncode, missing.stderr.strip()), (2, "File not found"))
        self.assertEqual(damaged.returncode, 10)
        self.assertTrue(damaged.stderr.strip())

    def test_nothing_but_the_reason_is_written(self):
        """ここに出たものが、そのまま失敗の理由として記録に残る。

        部品の警告が混ざると、プリンターのドライバーごと落ちたときに、手がかりの終了コードの代わりに、関係のない警告が
        残る（PyMuPDF 2.0 からの `import fitz` が、そうなる）。
        """
        with tempfile.TemporaryDirectory(prefix="rakuprint_test_") as folder:
            empty = Path(folder) / "empty.pdf"
            empty.touch()
            done = self.run_module({"file_path": str(empty)})
        self.assertEqual((done.returncode, done.stdout), (10, ""))
        self.assertRegex(done.stderr, r"\ACannot open empty file: .*\n\Z")


if __name__ == "__main__":
    unittest.main()
