"""選んだファイルのプレビュー（app/ui/document_preview_panel.py）。

PDF は本物を描いて、カードに出た色で「どのファイルの、どのページか」を見分ける。Word・Excel・PowerPoint は、偽物の
Office に PDF を書き出させる。
"""

from __future__ import annotations

import os
import signal
import sys
import tempfile
import threading
import unittest
from pathlib import Path
from types import SimpleNamespace

import pymupdf
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.i18n import TRANSLATIONS, set_language, t
from app.model.print_job import FileType, PrintJob
from app.ui import document_preview_panel as preview
from app.ui.document_preview_panel import DocumentPreviewPanel
from tests.fake_office import ComError, Document, ExcelApp, OfficeTestCase, Presentation, Workbook
from tests.pdf_samples import (
    A4,
    A5,
    CARD,
    CORNERS,
    CORRUPT_PDF,
    ZERO_PAGE_PDF,
    colour_name,
    make_cropped_pdf,
    make_pdf,
    turned,
)
from tests.support import WindowsShown, wait_until

EXCEL_PID = 4321
MARKS = frozenset(CORNERS[:3])  # 黒は、カードの枠と見分けがつかない


def traced(run):
    """QThread は Python の threading を通らずに始まるので、そのままでは coverage が中を数えられない。"""

    def run_with_trace(worker) -> None:
        sys.settrace(threading.gettrace())
        run(worker)

    return run_with_trace


class ExportMixin:
    """PDF に書き出せる文書。`colour` のページを 1 枚出す。`export_error` があれば、そこまで書いたところで断る。"""

    colour = "magenta"
    export_error: Exception | None = None
    writes_nothing = False

    def _export(self, path: str) -> None:
        self.app.office.log.append("Export")
        if not self.writes_nothing:
            make_pdf(Path(path), (A4, self.colour))
        if self.export_error is not None:
            raise self.export_error


class WordFile(ExportMixin, Document):
    def ExportAsFixedFormat(self, OutputFileName: str, ExportFormat: int) -> None:
        assert ExportFormat == 17, "wdExportFormatPDF ではない"
        self._export(OutputFileName)


class ExcelFile(ExportMixin, Workbook):
    def ExportAsFixedFormat(self, Type: int, Filename: str) -> None:
        assert Type == 0, "xlTypePDF ではない"
        self._export(Filename)


class PowerPointFile(ExportMixin, Presentation):
    """`refuses_export` は、pywin32 から ExportAsFixedFormat を呼べない PC（よくある）。"""

    refuses_export = False

    def ExportAsFixedFormat(self, Path: str, FixedFormatType: int) -> None:
        assert FixedFormatType == 2, "ppFixedFormatTypePDF ではない"
        if self.refuses_export:
            raise ComError("The Python instance can not be converted to a COM object")
        self._export(Path)

    def SaveAs(self, FileName: str, FileFormat: int) -> None:
        assert FileFormat == 32, "ppSaveAsPDF ではない"
        self._export(FileName)


class PreviewTestCase(OfficeTestCase):
    def setUp(self) -> None:
        super().setUp()
        preview.clear_preview_blob_cache()
        self.addCleanup(preview.clear_preview_blob_cache)
        self.temporary = self.folder / "temp"
        self.temporary.mkdir()
        self.patch(tempfile, "tempdir", str(self.temporary))
        for worker in (preview.PdfPreviewWorker, preview.SinglePdfPreviewWorker):
            self.patch(worker, "run", traced(worker.run))
        # 本物のプロセスには、絶対に合図を送らない。
        self.killed: list[tuple[int, int]] = []
        self.patch(preview.os, "kill", lambda pid, number: self.killed.append((pid, number)))

        # 描いた記録（ファイルの名前と、頼まれた長辺）。止めておきたいファイルは、合図があるまで描き終わらない。
        self.renders: list[tuple[str, int]] = []
        self.held: dict[str, SimpleNamespace] = {}
        self.draw = preview._render_pdf_preview
        self.patch(preview, "_render_pdf_preview", self.render)
        self.panel = self.new_panel()

    def new_panel(self, **options) -> DocumentPreviewPanel:
        panel = DocumentPreviewPanel(**options)
        self.addCleanup(panel.deleteLater)
        self.addCleanup(panel.release_cached_previews)
        self.addCleanup(self.let_everything_go)
        panel.resize(900, 600)
        return panel

    def render(self, path: str, edge: int, pymupdf):
        name = Path(path).name
        self.renders.append((name, edge))
        held = self.held.get(name)
        if held is not None:
            held.started.set()
            thread = QtCore.QThread.currentThread()
            for _ in range(2000):
                if held.go.wait(0.005) or (held.until_cancelled and thread.isInterruptionRequested()):
                    break
        return self.draw(path, edge, pymupdf)

    def hold(self, name: str, until_cancelled: bool = False) -> SimpleNamespace:
        """`name` を描くのに時間がかかることにする。`go` を立てるか、取りやめを頼まれるまで終わらない。"""
        self.held[name] = SimpleNamespace(
            started=threading.Event(), go=threading.Event(), until_cancelled=until_cancelled
        )
        return self.held[name]

    def let_everything_go(self) -> None:
        for held in self.held.values():
            held.go.set()

    def rendered(self) -> list[str]:
        return [name for name, _edge in self.renders]

    def pdf(self, name: str, *colours: str, size: tuple[int, int] = CARD) -> PrintJob:
        make_pdf(self.folder / name, *((size, colour) for colour in colours))
        return self.job(str(self.folder / name), FileType.PDF)

    def office_file(self, name: str, content) -> PrintJob:
        """`content` を持つ Office のファイルを置いて、そのジョブを返す。"""
        path = self.folder / name
        path.write_bytes(b"office")
        self.office.files[str(path)] = content
        kinds = {".docx": FileType.WORD, ".xlsx": FileType.EXCEL, ".pptx": FileType.PPT}
        return self.job(str(path), kinds[path.suffix])

    def show_jobs(self, *jobs: PrintJob) -> None:
        self.panel.set_jobs(list(jobs))
        self.settle()

    def settle(self) -> None:
        wait_until(lambda: not self.panel._workers)

    def card(self, job: PrintJob) -> QtGui.QImage:
        """一覧に出ている、そのジョブのカードの絵。"""
        view = self.panel.preview_list
        for row in range(view.count()):
            if view.item(row).data(QtCore.Qt.UserRole) == job.id:
                return view.item(row).icon().pixmap(view.iconSize()).toImage()
        raise AssertionError(f"{job.file_name} is not in the list")

    def colour(self, job: PrintJob) -> str:
        return middle_colour(self.card(job))

    def shown_names(self) -> list[str]:
        view = self.panel.preview_list
        return [view.item(row).text().split("\n")[0] for row in range(view.count())]

    def assert_loading(self, loading: bool) -> None:
        self.assertEqual(self.panel.loading_label.text(), t("preview_loading") if loading else "")

    def assert_no_temporary_files(self) -> None:
        self.assertEqual(os.listdir(self.temporary), [])


def middle_colour(image: QtGui.QImage) -> str:
    return colour_name(image.pixelColor(image.width() // 2, image.height() // 2).getRgb()[:3])


def corner_colours(image: QtGui.QImage) -> tuple[str, ...]:
    right, bottom = image.width() - 5, image.height() - 5
    return tuple(colour_name(image.pixelColor(x, y).getRgb()[:3]) for y in (4, bottom) for x in (4, right))


def marks_box(image: QtGui.QImage) -> tuple[int, int, int, int]:
    """カードの中で、ページの四隅の印が出ている範囲（左・上・右・下）。"""
    points = [
        (x, y)
        for x in range(0, image.width(), 2)
        for y in range(0, image.height(), 2)
        if image.pixelColor(x, y).saturation() > 200 and colour_name(image.pixelColor(x, y).getRgb()[:3]) in MARKS
    ]
    xs, ys = [x for x, _y in points], [y for _x, y in points]
    return min(xs), min(ys), max(xs), max(ys)


class BuildingTest(PreviewTestCase):
    def test_building_the_panel_shows_no_window(self):
        """作っている途中の部品が、題名のない小さな窓になって、起動のたびに一瞬出ていた（v0.3.3 まで）。"""
        shown = WindowsShown(self.app)
        self.addCleanup(shown.stop)
        panel = DocumentPreviewPanel()
        self.addCleanup(panel.deleteLater)
        self.assertEqual(shown.seen, [])


class CardTest(PreviewTestCase):
    def test_each_selected_file_shows_its_own_first_page(self):
        """プレビューが隣のファイルや別のページのものだと、違う書類を印刷してしまう。"""
        jobs = [self.pdf("a.pdf", "cyan", "red"), self.pdf("b.pdf", "magenta", "red"), self.pdf("c.pdf", "yellow")]
        self.panel.set_jobs(jobs)
        self.assert_loading(True)
        self.settle()
        self.assertEqual([self.colour(job) for job in jobs], ["cyan", "magenta", "yellow"])
        self.assertEqual(self.shown_names(), ["a.pdf", "b.pdf", "c.pdf"])
        self.assert_loading(False)

    def test_the_whole_page_is_shown_in_its_own_proportions(self):
        """縦の書類がつぶれて見えたり、端が切れて見えたりすると、印刷の設定が間違っていると思ってしまう。"""
        for size in (A4, turned(A4)):
            with self.subTest(size=size):
                job = self.pdf(f"{size[0]}.pdf", "cyan", size=size)
                self.show_jobs(job)
                image = self.card(job)
                left, top, right, bottom = marks_box(image)
                self.assertAlmostEqual((right - left) / (bottom - top), size[0] / size[1], delta=0.05)
                # 真ん中に置かれている。
                self.assertAlmostEqual(left + right, image.width(), delta=8)
                self.assertAlmostEqual(top + bottom, image.height(), delta=8)

    def test_the_card_says_what_kind_of_file_it_is_and_how_many_pages(self):
        """100 ページの書類だと気づかずに印刷を始めてしまう。"""
        labels = {
            FileType.PDF: "label_pdf",
            FileType.WORD: "label_word",
            FileType.EXCEL: "label_excel",
            FileType.PPT: "label_ppt",
            FileType.UNKNOWN: "label_unknown",
        }
        for kind, label in labels.items():
            with self.subTest(kind=kind):
                known = self.job("C:/x/資料.bin", kind, page_count=12)
                unknown = self.job("C:/x/資料.bin", kind)
                self.assertEqual(self.panel._item_text(known), f"資料.bin\n{t(label)}・12 ページ")
                self.assertEqual(self.panel._item_text(unknown), f"資料.bin\n{t(label)}")

    def card_lines(self, job: PrintJob) -> list[str]:
        """カードの下に、本当に描かれる行。"""
        self.panel.show()
        self.show_jobs(job)
        self.app.processEvents()
        view = self.panel.preview_list
        index = view.model().index(0, 0)
        option = QtWidgets.QStyleOptionViewItem()
        view.initViewItemOption(option)
        option.rect = view.visualRect(index)
        view.itemDelegate().initStyleOption(option, index)
        for line in option.text.split("\u2028"):
            self.assertLessEqual(option.fontMetrics.horizontalAdvance(line), option.rect.width(), line)
        picture = option.decorationSize.height()
        self.assertGreaterEqual(option.rect.height() - picture, 3 * option.fontMetrics.lineSpacing() + 16)
        return option.text.split("\u2028")

    def test_a_long_name_does_not_push_out_the_kind_and_the_pages(self):
        """名前が 3 行にも 4 行にもなると、下の「3 ページ」が見えなくなる。2 行までにして、後ろ（日付や版）も残す。"""
        name = "株式会社サンプル商事 御中 2026年12月度 ご請求書 兼 納品書" * 3 + "_最終版.pdf"
        job = self.pdf(name[:60] + name[-8:], "cyan")
        job.page_count = 3
        first, second, kind = self.card_lines(job)
        self.assertTrue(job.file_name.startswith(first))
        self.assertIn("…", second)
        self.assertTrue(second.endswith("最終版.pdf"))
        self.assertEqual(kind, "PDF資料・3 ページ")
        short = self.pdf("a.pdf", "cyan")
        self.assertEqual(self.card_lines(short), ["a.pdf", "PDF資料"])

    def test_the_cards_are_drawn_again_when_the_theme_changes(self):
        """暗い画面に替えたのに、カードの絵だけ、前の明るい枠のまま残る。"""
        self.undress_later()
        self.app.setPalette(QtGui.QPalette(QtGui.QColor("white")))
        job = self.job(str(self.folder / "写真.xyz"), FileType.UNKNOWN)
        self.panel.show()
        self.show_jobs(job)
        before = self.panel.preview_list.item(0).icon().cacheKey()
        self.app.setPalette(QtGui.QPalette(QtGui.QColor("black")))
        wait_until(lambda: self.panel.preview_list.item(0).icon().cacheKey() != before)

    def test_files_that_cannot_be_drawn_do_not_stop_the_others(self):
        """壊れた PDF が 1 つ混ざっただけで、後ろのファイルのプレビューが全部出なくなる。"""
        broken = self.pdf("broken.pdf", "red")
        Path(broken.file_path).write_bytes(CORRUPT_PDF)
        empty = self.pdf("empty.pdf", "red")
        Path(empty.file_path).write_bytes(ZERO_PAGE_PDF)
        locked = self.pdf("locked.pdf", "red")
        make_pdf(Path(locked.file_path), (CARD, "red"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret")
        gone = self.job(str(self.folder / "消えた.pdf"), FileType.PDF)
        good = self.pdf("good.pdf", "magenta")
        self.panel._icon_provider = SimpleNamespace(icon=lambda _info: solid_icon("yellow"))
        self.show_jobs(broken, empty, locked, gone, good)
        self.assertEqual(self.colour(good), "magenta")
        for job in (broken, empty, locked, gone):
            with self.subTest(file=job.file_name):
                self.assertEqual(self.colour(job), "yellow")
        self.assert_loading(False)

    def test_a_file_that_cannot_be_previewed_shows_the_icon_of_its_type(self):
        """プレビューできない種類でも、何を選んだかはわかる。いつまでも「生成中」と出したままにしない。"""
        job = self.job(str(self.folder / "写真.xyz"), FileType.UNKNOWN)
        asked = []
        self.panel._icon_provider = SimpleNamespace(
            icon=lambda info: asked.append(info.fileName()) or solid_icon("yellow")
        )
        self.panel.set_jobs([job])
        self.assert_loading(False)
        self.assertEqual(self.colour(job), "yellow")
        self.assertEqual(asked, ["写真.xyz"])
        self.assertEqual((self.renders, self.office.log), ([], []))

    def test_a_plain_icon_is_used_when_windows_has_none(self):
        """Windows がアイコンを返さないときに、カードが真っ白だと、何も選ばれていないように見える。"""
        job = self.job(str(self.folder / "写真.xyz"), FileType.UNKNOWN)
        self.panel._icon_provider = SimpleNamespace(icon=lambda _info: QtGui.QIcon())
        self.panel.set_jobs([job])
        image = self.card(job)
        row = {image.pixel(x, image.height() // 2) for x in range(image.width() // 3, image.width() * 2 // 3)}
        self.assertGreater(len(row), 1, "the middle of the card is blank")

    def test_only_the_first_eight_are_drawn_and_the_summary_says_so(self):
        """数百件を選んだときに全部描くと固まる。何件のうちの何件かを出さないと、選び漏れに見える。"""
        jobs = [self.pdf(f"{number}.pdf", "cyan") for number in range(10)]
        self.show_jobs(*jobs)
        self.assertEqual(self.shown_names(), [f"{number}.pdf" for number in range(8)])
        self.assertEqual(len(self.renders), 8)
        self.assertEqual(self.panel.summary_label.text(), "10 件選択 / 8 件表示")

    def test_nothing_selected_shows_the_guide_instead_of_the_last_files(self):
        """選択を外したのに前のファイルが残ると、まだ選ばれていると思ってしまう。"""
        self.assertIs(self.panel.stack.currentWidget(), self.panel.empty_label)
        self.assertEqual(self.panel.empty_label.text(), t("preview_empty"))
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        self.assertIs(self.panel.stack.currentWidget(), self.panel.preview_list)
        self.show_jobs()
        self.assertIs(self.panel.stack.currentWidget(), self.panel.empty_label)
        self.assertEqual(self.shown_names(), [])
        self.assertEqual(self.panel.summary_label.text(), "")

    def test_a_file_that_cannot_be_drawn_says_so(self):
        """壊れた PDF やパスワード付きの PDF が、ただのアイコンで出て、刷ってみるまで使えないと気づけない。"""
        locked = self.pdf("locked.pdf", "red")
        make_pdf(Path(locked.file_path), (CARD, "red"), encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret")
        good = self.pdf("good.pdf", "cyan")
        self.show_jobs(locked, good)
        view = self.panel.preview_list
        self.assertEqual(view.item(0).text(), f"locked.pdf\n{t('preview_failed')}")
        self.assertNotIn(t("preview_failed"), view.item(1).text())
        self.panel._open_fullscreen_preview(locked.id)
        wait_until(lambda: self.panel._fullscreen_worker is None)
        self.assertEqual(self.panel._fullscreen_dialog.status_label.text(), t("preview_failed"))


def solid_icon(colour: str) -> QtGui.QIcon:
    pixmap = QtGui.QPixmap(480, 480)
    pixmap.fill(QtGui.QColor(colour))
    return QtGui.QIcon(pixmap)


class RenderTest(PreviewTestCase):
    def image(self, *pages, edge: int = 640, **options) -> QtGui.QImage:
        return self.draw(make_pdf(self.folder / "page.pdf", *pages, **options), edge, pymupdf)

    def test_the_page_is_drawn_upright_with_its_long_side_at_the_requested_size(self):
        """横倒しや裏返しに見えると、正しいファイルなのに直そうとしてしまう。"""
        for size in (A4, turned(A4), A5):
            with self.subTest(size=size):
                image = self.image((size, "cyan"))
                self.assertAlmostEqual(max(image.width(), image.height()), 640, delta=1)
                self.assertAlmostEqual(image.width() / image.height(), size[0] / size[1], delta=0.01)
                self.assertEqual(corner_colours(image), CORNERS)
                self.assertEqual(middle_colour(image), "cyan")

    def test_a_page_saved_with_a_rotation_flag_is_drawn_the_way_other_viewers_show_it(self):
        """スキャナーの PDF は、回転の印だけで向きを直していることが多い。"""
        image = self.image((A4, "cyan"), rotation=90)
        self.assertGreater(image.width(), image.height())
        self.assertEqual(corner_colours(image), ("blue", "red", "black", "green"))

    def test_only_the_part_inside_the_crop_box_is_shown(self):
        """印刷では出ないトンボや塗り足しが見えると、刷り上がりを確かめたことにならない。"""
        image = self.draw(make_cropped_pdf(self.folder / "入稿.pdf", A5, "cyan"), 640, pymupdf)
        self.assertAlmostEqual(image.width() / image.height(), A5[0] / A5[1], delta=0.01)
        self.assertEqual((corner_colours(image), middle_colour(image)), (CORNERS, "cyan"))

    def test_very_small_and_very_large_pages_stay_within_a_reasonable_size(self):
        """切手の大きさや看板の大きさの PDF で、メモリーを使い切って固まらない。"""
        small = self.image(((50, 40), "cyan"), edge=4000)
        self.assertEqual((small.width(), small.height()), (250, 200))
        large = self.image(((6000, 3000), "cyan"), edge=320)
        self.assertEqual((large.width(), large.height()), (1200, 600))

    def test_the_preview_shows_what_will_be_on_paper(self):
        """紙には出ないボタンがプレビューに見え、紙に出る「写」の印が見えないと、刷ってから気づくことになる。"""
        path = self.folder / "form.pdf"
        with pymupdf.open() as doc:
            page = doc.new_page(width=200, height=200)
            for y, colour, flags in ((0, (0, 0, 1), 0), (100, (1, 0, 0), 4 | 32)):  # 4 = 印刷する、32 = 画面に出さない
                mark = page.add_rect_annot(pymupdf.Rect(0, y, 200, y + 100))
                mark.set_colors(stroke=colour, fill=colour)
                mark.update()
                doc.xref_set_key(mark.xref, "F", str(flags))
            doc.save(path)
        image = self.draw(str(path), 640, pymupdf)
        shown = [colour_name(image.pixelColor(320, y).getRgb()[:3]) for y in (160, 480)]
        self.assertEqual(shown, ["white", "red"])


class SwitchingTest(PreviewTestCase):
    def test_a_slow_file_does_not_appear_after_another_one_was_chosen(self):
        """前に選んだファイルの絵が遅れて出てくると、違う書類を見て「これでよし」と印刷してしまう。"""
        slow, queued, chosen = self.pdf("slow.pdf", "red"), self.pdf("queued.pdf", "red"), self.pdf("b.pdf", "cyan")
        held = self.hold("slow.pdf")
        self.panel.set_jobs([slow, queued])
        self.assertTrue(held.started.wait(10))
        self.panel.set_jobs([chosen])
        self.assertEqual(self.shown_names(), ["b.pdf"])
        self.assert_loading(True)
        held.go.set()
        self.settle()
        self.assertEqual(self.colour(chosen), "cyan")
        self.assertEqual(self.shown_names(), ["b.pdf"])
        self.assertNotIn(slow.id, self.panel._images_by_job)
        self.assert_loading(False)
        # 選び直したあとは、前の選択の残りを描かない（描くと、そのぶん待たされる）。
        self.assertEqual(self.rendered(), ["slow.pdf", "b.pdf"])

    def test_only_the_last_of_several_quick_choices_is_drawn(self):
        """矢印キーで一覧を流すと、通り過ぎたファイルを全部描き終えるまで待たされる。"""
        held = self.hold("slow.pdf")
        self.panel.set_jobs([self.pdf("slow.pdf", "red")])
        self.assertTrue(held.started.wait(10))
        for name in ("p1.pdf", "p2.pdf", "p3.pdf"):
            self.panel.set_jobs([self.pdf(name, "yellow")])
        last = self.pdf("last.pdf", "magenta")
        self.panel.set_jobs([last])
        held.go.set()
        self.settle()
        self.assertEqual(self.rendered(), ["slow.pdf", "last.pdf"])
        self.assertEqual(self.colour(last), "magenta")

    def test_clearing_the_selection_while_drawing_leaves_it_empty(self):
        """選択を外したあとで、描き終わったファイルが勝手に戻ってこない。"""
        held = self.hold("slow.pdf")
        job = self.pdf("slow.pdf", "red")
        self.panel.set_jobs([job])
        self.assertTrue(held.started.wait(10))
        self.panel.set_jobs([self.pdf("next.pdf", "cyan")])
        self.panel.set_jobs([])
        held.go.set()
        self.settle()
        self.assertEqual(self.shown_names(), [])
        self.assertIs(self.panel.stack.currentWidget(), self.panel.empty_label)
        self.assert_loading(False)
        self.assertEqual(self.rendered(), ["slow.pdf"])

    def test_choosing_an_already_drawn_file_while_another_is_drawing_shows_it_at_once(self):
        """一度見たファイルに戻ったときに、別のファイルの描画を待たされたり、「生成中」が消えなかったりする。"""
        seen = self.pdf("seen.pdf", "cyan")
        self.show_jobs(seen)
        held = self.hold("slow.pdf")
        self.panel.set_jobs([self.pdf("slow.pdf", "red")])
        self.assertTrue(held.started.wait(10))
        self.panel.set_jobs([seen])
        self.assertEqual(self.colour(seen), "cyan")
        self.assert_loading(False)
        held.go.set()
        self.settle()
        self.assertEqual(self.colour(seen), "cyan")
        self.assertEqual(self.shown_names(), ["seen.pdf"])

    def test_choosing_another_file_at_the_very_moment_the_last_one_finishes(self):
        """描き終わった知らせが届く前に選び直すと、新しいほうが描かれないまま「生成中」で止まる。"""
        first, second = self.pdf("a.pdf", "red"), self.pdf("b.pdf", "cyan")
        self.panel.set_jobs([first])
        [worker] = self.panel._workers
        self.assertTrue(worker.wait(10000))  # 知らせ（イベント）は、まだ受け取っていない
        held = self.hold("b.pdf")
        self.panel.set_jobs([second])
        self.assertTrue(held.started.wait(10))
        wait_until(lambda: len(self.panel._workers) == 1)
        self.assert_loading(True)  # 前の作業の「終わった」で消えない
        held.go.set()
        self.settle()
        self.assertEqual(self.shown_names(), ["b.pdf"])
        self.assertEqual(self.colour(second), "cyan")
        self.assert_loading(False)

    def test_a_file_already_shown_is_not_drawn_again(self):
        """行を行き来するたびに描き直すと、共有フォルダーの大きな PDF で毎回待たされる。"""
        first, second = self.pdf("a.pdf", "cyan"), self.pdf("b.pdf", "yellow")
        for job in (first, second, first, second):
            self.show_jobs(job)
        self.assertEqual(self.rendered(), ["a.pdf", "b.pdf"])
        self.assertEqual(self.colour(second), "yellow")

    def test_a_file_that_was_overwritten_is_drawn_again(self):
        """直して保存し直したのに古い絵のままだと、直っていないと思ってもう一度直してしまう。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "cyan")
        os.utime(self.pdf("a.pdf", "magenta").file_path, ns=(1, 1))
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "magenta")

    def test_the_same_file_listed_twice_shows_on_both_cards(self):
        """部数や用紙を変えて、同じファイルを 2 行に分けて並べることがある。"""
        first = self.pdf("a.pdf", "cyan")
        again = self.job(first.file_path, FileType.PDF)
        self.show_jobs(first, again)
        self.assertEqual([self.colour(first), self.colour(again)], ["cyan", "cyan"])

    def test_a_missing_pdf_library_leaves_the_icons_and_stops_the_loading_message(self):
        """部品が欠けたインストールで、プレビューが永遠に「生成中」のままになる。"""
        self.replace_module("pymupdf", None)
        job = self.pdf("a.pdf", "magenta")
        self.show_jobs(job)
        self.assert_loading(False)
        self.assertNotEqual(self.colour(job), "magenta")


class OfficeExportTest(PreviewTestCase):
    KINDS = (("a.docx", WordFile, "Word"), ("a.xlsx", ExcelFile, "Excel"), ("a.pptx", PowerPointFile, "PowerPoint"))

    def test_office_files_are_shown_and_office_is_closed_again(self):
        """プレビューのたびに見えない Office が残ると、メモリーが減り、元のファイルが「使用中」で保存できなくなる。"""
        for name, kind, app in self.KINDS:
            with self.subTest(name=name):
                self.office.log.clear()
                content = kind()
                job = self.office_file(name, content)
                self.show_jobs(job)
                self.assertEqual(self.colour(job), "magenta")
                self.assertEqual(
                    self.office.log,
                    [
                        "CoInitialize",
                        f"DispatchEx {app}.Application",
                        f"Open {job.file_path}",
                        "Export",
                        "Close",
                        "Quit",
                        "CoUninitialize",
                    ],
                )
                self.assert_no_temporary_files()
        self.assertEqual(self.killed, [])

    def test_the_original_is_opened_without_taking_it_from_its_owner(self):
        """読み取り専用で開かないと、共有フォルダーのファイルを開いている人が保存できなくなる。画面も出さない。"""
        word, excel, slides = WordFile(), ExcelFile(), PowerPointFile()
        self.show_jobs(
            self.office_file("a.docx", word), self.office_file("a.xlsx", excel), self.office_file("a.pptx", slides)
        )
        self.assertEqual((word.read_only, excel.read_only, slides.read_only), (True, True, True))
        self.assertIs(slides.with_window, False)

    def test_powerpoint_saves_as_pdf_when_it_cannot_export(self):
        """PDF への書き出しを断る PowerPoint があり、もう 1 つのやり方が要る。ないと、いつも絵が出ない。"""
        content = PowerPointFile()
        content.refuses_export = True
        job = self.office_file("a.pptx", content)
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "magenta")

    def test_office_is_closed_even_when_the_preview_fails(self):
        """壊れた文書やパスワード付きの文書を選ぶたびに、見えない Office と一時ファイルが溜まっていく。"""
        for name, kind, _app in self.KINDS:
            refused = kind()
            refused.export_error = ComError("書き出せません")
            silent = kind()
            silent.writes_nothing = True
            for case, content in (
                ("cannot open", ComError("パスワードが違います")),
                ("cannot export", refused),
                ("exports nothing", silent),
            ):
                with self.subTest(name=name, case=case):
                    self.office.log.clear()
                    job = self.office_file(f"{case} {name}", content)
                    self.show_jobs(job)
                    self.assertNotEqual(self.colour(job), "magenta")
                    self.assertEqual(self.office.log[-2:], ["Quit", "CoUninitialize"])
                    self.assert_loading(False)
                    self.assert_no_temporary_files()

    def test_a_document_that_cannot_be_closed_still_shows_and_office_still_quits(self):
        """閉じるところで COM が断っても、もう描けている絵は出し、Office は必ず終わらせる。"""

        def refuse(content):
            def close(*_args) -> None:
                content.is_open = False
                content.closed_with = False
                raise ComError("閉じられません")

            return close

        for name, kind, _app in self.KINDS:
            with self.subTest(name=name):
                self.office.log.clear()
                content = kind()
                content.Close = refuse(content)
                job = self.office_file(name, content)
                self.show_jobs(job)
                self.assertEqual(self.colour(job), "magenta")
                self.assertEqual(self.office.log[-2:], ["Quit", "CoUninitialize"])

    def test_a_temporary_file_that_cannot_be_removed_does_not_hide_the_picture(self):
        """ウイルス対策ソフトが書き出したばかりの PDF を調べている間は消せない。もう描けている絵は出す。"""
        job = self.office_file("a.docx", WordFile())
        removed = self.patch(preview.os, "remove", side_effect=PermissionError("使用中です"))
        self.show_jobs(job)
        removed.assert_called_once()
        self.assertEqual(self.colour(job), "magenta")
        self.assert_loading(False)

    def test_without_office_the_icon_stays_and_the_next_file_is_still_drawn(self):
        """Office の入っていない PC でも、PDF のプレビューは動く。"""
        self.office.not_installed = {"Word.Application"}
        word, pdf = self.office_file("a.docx", WordFile()), self.pdf("b.pdf", "cyan")
        self.show_jobs(word, pdf)
        self.assertNotEqual(self.colour(word), "magenta")
        self.assertEqual(self.colour(pdf), "cyan")
        self.assertEqual(self.office.log[-1], "CoUninitialize")
        self.assert_no_temporary_files()

    def test_without_the_windows_bridge_the_icon_stays(self):
        """pywin32 が欠けていても、アプリは落ちない。"""
        self.replace_module("pythoncom", None)
        job = self.office_file("a.docx", WordFile())
        self.show_jobs(job)
        self.assertNotEqual(self.colour(job), "magenta")
        self.assert_loading(False)
        self.assert_no_temporary_files()

    def test_an_unknown_kind_never_starts_office(self):
        """種類のわからないファイルを Office に渡さない（渡すと、変換の確認で止まる）。"""
        request = preview.PreviewRequest("1", "C:/x.bin", FileType.UNKNOWN, None)
        self.assertIsNone(preview._render_request_preview(request, 640, pymupdf))
        self.assertEqual(self.office.apps, [])
        self.assert_no_temporary_files()

    def test_office_is_not_started_again_for_a_file_seen_in_this_session(self):
        """Word を起こすのに何秒もかかる。プレビューを閉じて開き直しただけで、また待たせない。"""
        job = self.office_file("a.docx", WordFile())
        self.show_jobs(job)
        self.panel.release_cached_previews()
        self.panel = self.new_panel()
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "magenta")
        self.assertEqual(self.office.log.count("DispatchEx Word.Application"), 1)

    def test_clearing_everything_forgets_the_drawn_pages(self):
        """社外秘の書類の絵を、アプリを閉じるときに手放す。"""
        job = self.office_file("a.docx", WordFile())
        self.show_jobs(job)
        self.panel.release_cached_previews(clear_shared_blob_cache=True)
        self.show_jobs(job)
        self.assertEqual(self.office.log.count("DispatchEx Word.Application"), 2)

    def test_the_powerpoint_that_the_user_is_working_in_is_left_alone(self):
        """行を選んだだけで、利用者が開いている PowerPoint が、保存していない資料ごと閉じるか、強制的に止められる。"""

        class PowerPointWithWindow(self.office.APPS["PowerPoint.Application"]):
            HWND = 77

        self.office.APPS = {**self.office.APPS, "PowerPoint.Application": PowerPointWithWindow}
        self.replace_module("win32process", SimpleNamespace(GetWindowThreadProcessId=lambda _handle: (1, 5555)))
        self.patch(preview, "_is_process_alive", lambda _pid: True)
        now = iter(range(1000))
        self.patch(preview, "time", SimpleNamespace(monotonic=lambda: next(now), sleep=lambda _seconds: None))
        self.office.users_presentations = 2
        job = self.office_file("a.pptx", PowerPointFile())
        self.show_jobs(job)
        self.assertNotIn("Quit", self.office.log)
        self.assertEqual(self.killed, [])
        self.assertEqual(self.colour(job), "magenta")

    def test_the_slides_that_the_user_is_working_on_are_shown_without_touching_them(self):
        """作りかけの資料の行を選んだだけで、開いているほうが、保存するかも聞かれずに閉じてしまう。"""
        job = self.office_file("a.pptx", PowerPointFile())
        self.office.copies["a.pptx"] = self.office.files.pop(job.file_path)
        self.office.users_slides, self.office.users_presentations = {job.file_path}, 1
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "magenta")
        self.assert_no_temporary_files()

    def test_a_running_office_is_told_apart_from_one_that_has_exited(self):
        """見分けられないと、固まった Excel がいつまでも残るか、終わったあとの番号を継いだ別のプロセスを止める。"""
        child = QtCore.QProcess()
        child.start(sys.executable, ["-c", "input()"])
        self.assertTrue(child.waitForStarted(10_000))
        pid = child.processId()
        alive = preview._is_process_alive(pid)
        child.closeWriteChannel()
        self.assertTrue(child.waitForFinished(30_000))
        self.assertEqual((alive, preview._is_process_alive(pid)), (True, False))
        self.assertFalse(preview._is_process_alive(0x7FFFFFFC), "a number that no process has")
        self.assertEqual(self.killed, [], "asking must not send a signal")

    def test_the_sheet_that_will_be_printed_is_the_one_that_is_shown(self):
        """「請求書」シートだけを印刷するのに、プレビューはいつもブックの先頭の「表紙」で、確かめたことにならない。"""

        def sheet(name: str, colour: str) -> SimpleNamespace:
            def export(Type: int, Filename: str) -> None:
                make_pdf(Path(Filename), (A4, colour))

            return SimpleNamespace(Name=name, ExportAsFixedFormat=export)

        # ブックまるごとを書き出したときだけ magenta になる。
        job = self.office_file("a.xlsx", ExcelFile(sheet("表紙", "yellow"), sheet("請求書", "cyan")))
        for sheets, colour in ((["請求書"], "cyan"), (["表紙", "請求書"], "yellow"), ([], "magenta")):
            with self.subTest(sheets=sheets):
                job.excel_sheets = sheets
                self.show_jobs(job)
                self.assertEqual(self.colour(job), colour)
                self.panel._open_fullscreen_preview(job.id)
                wait_until(lambda: self.panel._fullscreen_worker is None)
                large = self.panel._fullscreen_dialog.preview_label.pixmap().toImage()
                self.assertEqual(middle_colour(large), colour)

    def test_a_vanished_temporary_folder_does_not_stop_the_other_previews(self):
        """掃除のソフトが一時フォルダーごと消すと、後ろのファイルの絵が出ず、「生成中」のまま止まる。"""
        word, pdf = self.office_file("a.docx", WordFile()), self.pdf("b.pdf", "cyan")
        self.temporary.rmdir()
        self.addCleanup(self.temporary.mkdir)
        self.show_jobs(word, pdf)
        self.assertEqual(self.colour(pdf), "cyan")
        self.assert_loading(False)
        self.panel._open_fullscreen_preview(word.id)
        wait_until(lambda: self.panel._fullscreen_worker is None)
        self.assertNotEqual(self.panel._fullscreen_dialog.status_label.text(), t("preview_fullscreen_loading"))


class OfficeProcessTest(PreviewTestCase):
    """終わらない Excel の後始末。プロセスの生死は、時刻で決めた偽物が答える。"""

    def setUp(self) -> None:
        super().setUp()
        self.now = 0.0
        self.exits_at = 0.0
        self.patch(preview, "time", SimpleNamespace(monotonic=lambda: self.now, sleep=self.advance))
        self.patch(preview, "_is_process_alive", lambda pid: pid == EXCEL_PID and self.now < self.exits_at)
        self.windows = {77: EXCEL_PID}
        self.replace_module(
            "win32process",
            SimpleNamespace(GetWindowThreadProcessId=lambda handle: (1, self.windows[handle])),
        )
        self.handle: object = 77
        case = self

        class ExcelWithWindow(ExcelApp):
            @property
            def Hwnd(self):
                return case.handle

        self.office.APPS = {**self.office.APPS, "Excel.Application": ExcelWithWindow}

    def advance(self, seconds: float) -> None:
        self.now += seconds

    def preview_excel(self, opened_by_the_user: str = "") -> None:
        job = self.office_file("a.xlsx", ExcelFile())
        if opened_by_the_user:
            self.office.opened_by_the_user[job.file_path] = opened_by_the_user
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "magenta")

    def test_an_excel_that_does_not_exit_is_terminated(self):
        """Quit しても終わらない Excel が残ると、次に開いたファイルが「使用中」になる。"""
        self.exits_at = 999.0
        self.preview_excel()
        self.assertEqual(self.killed, [(EXCEL_PID, signal.SIGTERM)])
        self.assertGreaterEqual(self.now, 1.4)

    def test_a_workbook_the_user_opens_meanwhile_is_neither_closed_nor_terminated(self):
        """エクスプローラーから開いたブックは、プレビューの見えない Excel に入ってくる。止めると、打ちかけで消える。"""
        self.exits_at = 999.0
        self.preview_excel(opened_by_the_user="書類")
        self.assertTrue(self.office.apps[0].running)
        self.assertEqual(self.killed, [])

    def test_an_excel_that_exits_a_little_later_is_left_alone(self):
        """片付けの途中の Excel を止めると、次の起動で「前回は正しく終了しませんでした」と出る。"""
        self.exits_at = 1.0
        self.preview_excel()
        self.assertEqual(self.killed, [])
        self.assertLess(self.now, 1.2)

    def test_nothing_is_terminated_when_the_process_is_not_known(self):
        """プロセスがわからないまま止めると、利用者が開いているほかのアプリを巻き込む。"""
        self.exits_at = 999.0
        for case, handle, windows in (
            ("no window", 0, {}),
            ("not a number", "窓", {}),
            ("window has gone", 5, {}),
            ("no process", 77, {77: 0}),
            ("process is not a number", 77, {77: "x"}),
        ):
            with self.subTest(case=case):
                self.handle, self.windows = handle, windows
                preview.clear_preview_blob_cache()
                self.panel.release_cached_previews()
                self.preview_excel()
                self.assertEqual(self.killed, [])
        self.assertIsNone(preview._office_process_pid(None, None))

    def test_a_missing_process_module_does_not_stop_the_preview(self):
        """後始末の部品がないだけで、プレビューまで出なくなることはない。"""
        self.exits_at = 999.0
        self.replace_module("win32process", None)
        self.preview_excel()
        self.assertEqual(self.killed, [])

    def test_a_process_that_cannot_be_terminated_does_not_stop_the_preview(self):
        """止める直前に自分で終わったときなど、止められなくても絵は出す。"""
        self.exits_at = 999.0
        self.patch(preview.os, "kill", side_effect=PermissionError("アクセスが拒否されました"))
        self.preview_excel()


class ZoomTest(PreviewTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.modes: list[str] = []
        self.percents: list[int] = []
        self.panel.zoom_mode_changed.connect(self.modes.append)
        self.panel.zoom_percent_changed.connect(self.percents.append)

    def zoom(self) -> tuple[str, int, bool]:
        return self.panel.zoom_mode(), self.panel.zoom_percent(), self.panel.zoom_spin.isEnabled()

    def test_saved_zoom_settings_are_brought_into_range(self):
        """壊れた設定ファイルのせいで、カードが画面より大きくなったり、見えないほど小さくなったりしない。"""
        for mode, percent, expected in (
            ("custom", 150, ("custom", 150, True)),
            ("fit", 150, ("fit", 150, False)),
            ("custom", 24, ("custom", 25, True)),
            ("custom", 401, ("custom", 400, True)),
            ("custom", "大きく", ("custom", 100, True)),
            ("custom", None, ("custom", 100, True)),
            ("stretch", 100, ("fit", 100, False)),
        ):
            with self.subTest(mode=mode, percent=percent):
                self.panel.set_zoom(mode, percent)
                self.assertEqual(self.zoom(), expected)
                self.assertEqual(
                    self.new_panel(preview_zoom_mode=mode, preview_zoom_percent=percent).zoom_mode(), expected[0]
                )
        # 設定を読み込んだだけで「変わった」と言うと、読み込みのたびに保存し直してしまう。
        self.assertEqual((self.modes, self.percents), ([], []))

    def test_a_change_by_the_user_is_announced_so_that_it_can_be_saved(self):
        """選んだ倍率が、次に起動したときに元に戻ってしまう。"""
        self.panel.mode_combo.setCurrentIndex(self.panel.mode_combo.findData("custom"))
        self.assertEqual(self.zoom(), ("custom", 100, True))
        self.panel.zoom_spin.setValue(180)
        self.panel.mode_combo.setCurrentIndex(self.panel.mode_combo.findData("fit"))
        self.assertEqual(self.zoom(), ("fit", 180, False))
        self.assertEqual((self.modes, self.percents), (["custom", "fit"], [180]))

    def test_the_percentage_changes_the_size_of_the_cards(self):
        """倍率を上げても大きくならないと、小さな文字を確かめられない。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.panel.set_zoom("custom", 100)
        normal = self.panel.preview_list.iconSize()
        self.panel.zoom_spin.setValue(200)
        wait_until(lambda: self.panel.preview_list.iconSize() != normal)
        large = self.panel.preview_list.iconSize()
        self.assertEqual(large.width(), normal.width() * 2)
        self.assertAlmostEqual(large.height() / large.width(), normal.height() / normal.width(), delta=0.01)
        self.assertEqual(self.card(job).size(), large)
        self.assertEqual(self.colour(job), "cyan")
        self.assertGreater(self.panel.preview_list.item(0).sizeHint().height(), large.height())

    def test_an_enlarged_page_is_drawn_again_in_that_size(self):
        """小さい絵を引き伸ばすだけだと、金額を確かめようと拡大するほど、字がぼやけて読めない。"""
        job = self.pdf("a.pdf", "cyan", size=A5)
        self.show_jobs(job)
        for percent in (200, 240, 300, 400, 100):
            self.panel.set_zoom("custom", percent)
            self.settle()
            with self.subTest(percent=percent):
                needed = self.panel.preview_list.iconSize().height() - 8  # 8 は、カードの内側の余白
                self.assertGreaterEqual(self.panel._images_by_job[job.id].height(), needed)
        # 倍率を変えるたびに描き直すと、Word のファイルでは、そのたびに何秒も待たされる。
        self.assertEqual(self.renders, [("a.pdf", 640), ("a.pdf", 1179)])
        self.assertEqual(self.colour(job), "cyan")

    def test_the_same_files_again_keep_their_sharp_pictures(self):
        """倍率・部数・印のどれを変えても、本体は、同じ行を渡し直してくる。そのたびに、大きく見ている字がぼやける。"""
        job, broken = self.pdf("a.pdf", "cyan", size=A5), self.pdf("broken.pdf", "red")
        Path(broken.file_path).write_bytes(CORRUPT_PDF)
        self.panel.set_zoom("custom", 400)
        self.show_jobs(job, broken)
        drawn = list(self.renders)
        for percent in (390, 400):
            self.panel.set_zoom("custom", percent)
            self.panel.set_jobs([job, broken])
            self.assert_loading(False)
            self.assertGreater(self.panel._images_by_job[job.id].height(), 1000)
            self.settle()
        self.assertEqual(self.renders, drawn, "開けないファイルも、開こうとし直さない（Word だと、そのたびに起動する）")
        self.assertIn(t("preview_failed"), self.panel.preview_list.item(1).text())

    def test_a_number_of_pages_that_comes_later_is_written_on_the_card(self):
        """数え終わるのは、並べたあと。並べ直すと、大きく見ている絵がぼやけて、描き直しに Excel をもう一度起こす。"""
        job, broken = self.pdf("a.pdf", "cyan", size=A5), self.pdf("broken.pdf", "red")
        Path(broken.file_path).write_bytes(CORRUPT_PDF)
        self.panel.set_zoom("custom", 400)
        self.show_jobs(job, broken)
        drawn, view = list(self.renders), self.panel.preview_list
        told = {
            "数え終わった": lambda: [self.panel.refresh_text(each.id) for each in (job, broken)],
            "渡し直された": lambda: self.panel.set_jobs([job, broken]),
        }
        for how, tell in told.items():
            for pages in (3, None, 4):
                with self.subTest(how=how, pages=pages):
                    job.page_count = broken.page_count = pages
                    tell()
                    said = t("preview_pages_fmt", kind=t("label_pdf"), count=pages) if pages else t("label_pdf")
                    self.assertEqual(view.item(0).text(), f"a.pdf\n{said}")
                    self.assertIn(t("preview_failed"), view.item(1).text(), "開けないことまで、消えた")
                    self.assertGreater(self.panel._images_by_job[job.id].height(), 1000)
        self.settle()
        self.assertEqual(self.renders, drawn)
        self.panel.refresh_text("一覧に無いもの")

    def test_a_file_that_opens_the_second_time_no_longer_says_that_it_cannot(self):
        """まだ写している途中のファイルは、開けない。写し終わってから大きくすると、中身と「表示できません」が並ぶ。"""
        job = self.pdf("a.pdf", "red")
        Path(job.file_path).write_bytes(CORRUPT_PDF)
        self.show_jobs(job)
        self.assertIn(t("preview_failed"), self.panel.preview_list.item(0).text())
        self.pdf("a.pdf", "cyan")
        self.panel.set_zoom("custom", 400)
        self.settle()
        self.assertEqual(self.colour(job), "cyan")
        self.assertNotIn(t("preview_failed"), self.panel.preview_list.item(0).text())

    def test_a_file_chosen_again_does_not_say_that_it_cannot_before_it_was_tried(self):
        """Word を開くには何秒もかかる。その間、前の「表示できません」が残っていると、直したファイルなのに、諦める。"""
        job = self.pdf("a.pdf", "red")
        Path(job.file_path).write_bytes(CORRUPT_PDF)
        self.show_jobs(job)
        self.pdf("a.pdf", "cyan")
        self.panel.set_jobs([job])
        self.assertNotIn(t("preview_failed"), self.panel.preview_list.item(0).text())

    def test_the_same_file_with_something_new_is_shown_anew(self):
        """中身を直して保存したあと、選んでいるものを渡し直せば、新しいほうが出る。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.pdf("a.pdf", "yellow", "yellow")
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "yellow")

    def test_the_count_follows_the_selection_beyond_the_cards(self):
        """9 件目からはカードに出ない。何件選んでいるかまで止まると、選べていないと思う。"""
        jobs = [self.job(f"C:/{number}.pdf", FileType.PDF) for number in range(10)]
        for chosen in (jobs[:9], jobs):
            self.panel.set_jobs(chosen)
            self.assertEqual(self.panel.summary_label.text(), f"{len(chosen)} 件選択 / 8 件表示")
        for language, texts in TRANSLATIONS.items():
            self.assertRegex(
                texts["usage_body"], r"\b8 ?(件まで|at a time|개까지|项)", f"{language} の使い方にも書いてある"
            )

    def test_an_enlarged_page_uses_every_pixel_of_a_fine_display(self):
        """画面の拡大率が 200% のノート PC では、同じ倍率でも、2 倍の細かさが要る。"""
        self.patch(DocumentPreviewPanel, "devicePixelRatioF", lambda _panel: 2.0)
        self.panel.set_zoom("custom", 100)
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        self.panel.set_zoom("custom", 150)
        self.settle()
        self.assertEqual(self.renders, [("a.pdf", 640), ("a.pdf", 2358)])

    def test_the_small_picture_stays_until_the_large_one_is_ready(self):
        """Word のファイルを大きく描くには何秒もかかる。そのあいだ、カードが空やアイコンに戻らない。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        held = self.hold("a.pdf")
        self.panel.set_zoom("custom", 400)
        self.assertTrue(held.started.wait(10))
        self.assertEqual(self.colour(job), "cyan")
        self.assert_loading(True)
        held.go.set()
        self.settle()
        self.assert_loading(False)

    def test_zooming_in_and_out_while_drawing_leaves_no_card_behind(self):
        """描いている途中で倍率を上げ下げすると、まだ描いていなかったファイルが、アイコンのまま止まる。"""
        slow, other = self.pdf("slow.pdf", "cyan"), self.pdf("b.pdf", "yellow")
        held = self.hold("slow.pdf")
        self.panel.set_jobs([slow, other])
        self.assertTrue(held.started.wait(10))
        self.panel.set_zoom("custom", 400)
        self.panel.set_zoom("custom", 100)
        held.go.set()
        self.settle()
        self.assertEqual([self.colour(slow), self.colour(other)], ["cyan", "yellow"])
        self.assertEqual(self.renders, [("slow.pdf", 640), ("b.pdf", 640)])

    def test_a_file_that_vanished_keeps_the_picture_it_has(self):
        """拡大したときには、もうファイルが無くても、見えている絵の下に「表示できません」と出さない。"""
        job, broken = self.pdf("a.pdf", "cyan"), self.pdf("broken.pdf", "red")
        Path(broken.file_path).write_bytes(CORRUPT_PDF)
        self.show_jobs(job, broken)
        os.remove(job.file_path)
        self.panel.set_zoom("custom", 400)
        self.settle()
        said = [t("preview_failed") in self.panel.preview_list.item(row).text() for row in range(2)]
        self.assertEqual(said, [False, True])
        self.assertEqual(self.colour(job), "cyan")
        self.panel.set_zoom("custom", 390)
        self.settle()
        self.assertEqual(len(self.renders), 4, "描けないファイルを、倍率を変えるたびに描こうとしない")

    def test_fit_follows_the_width_of_the_window(self):
        """窓を広げたら何枚も並び、狭めてもカードの端は切れない（横には動かせないので、切れると見えない）。"""
        self.show_jobs(*(self.pdf(f"{number}.pdf", "cyan") for number in range(8)))
        self.panel.show()
        view = self.panel.preview_list
        in_first_row = []
        for width in (500, 1000, 1700):
            with self.subTest(width=width):
                self.panel.resize(width, 600)
                wait_until(lambda: view.iconSize() == self.panel._resolve_icon_size())
                boxes = [view.visualItemRect(view.item(row)) for row in range(view.count())]
                self.assertGreaterEqual(min(box.left() for box in boxes), 0)
                self.assertLessEqual(max(box.right() for box in boxes), view.viewport().width())
                in_first_row.append(sum(box.top() == boxes[0].top() for box in boxes))
        self.assertEqual(in_first_row, sorted(set(in_first_row)))
        self.assertGreaterEqual(in_first_row[-1], 5)

    def test_fit_uses_the_whole_width(self):
        """「幅に合わせる」なのに、はじめの窓の大きさでは右の 3 割が空いたままで、並ぶ枚数も 1 枚少ない。"""
        self.panel.show()
        view = self.panel.preview_list
        self.show_jobs(*(self.pdf(f"{number}.pdf", "cyan") for number in range(8)))
        for width in (600, 700, 860, 1000, 1200, 1700):
            with self.subTest(width=width):
                self.panel.resize(width, 640)
                wait_until(lambda: view.iconSize() == self.panel._resolve_icon_size())
                self.app.processEvents()
                boxes = [view.visualItemRect(view.item(row)) for row in range(view.count())]
                right = max(box.right() for box in boxes)
                self.assertLess(view.viewport().width() - right, boxes[0].width() / 3)

    def test_every_percentage_that_can_be_chosen_has_an_effect(self):
        """25〜400% を選べるのに、68% より下と 236% より上は、数字が変わるだけでカードの大きさが変わらない。"""
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        widths, heights = [], []
        for percent in (25, 50, 100, 200, 300, 400):
            self.panel.set_zoom("custom", percent)
            widths.append(self.panel.preview_list.iconSize().width())
            heights.append(self.panel.preview_list.iconSize().height())
        self.assertEqual(widths, sorted(set(widths)))
        self.assertEqual(heights, sorted(set(heights)))
        self.assertAlmostEqual(widths[-1] / widths[2], 4, delta=0.05)

    def test_a_card_wider_than_the_window_can_be_scrolled_sideways(self):
        """拡大すると、窓からはみ出した右側（金額の欄）を見る方法がない。"""
        self.panel.show()
        self.panel.resize(450, 500)
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        self.panel.set_zoom("custom", 400)
        bar = self.panel.preview_list.horizontalScrollBar()
        wait_until(lambda: bar.maximum() > 0)
        self.app.processEvents()  # バーを出すのは、範囲が決まったあとの、もう 1 回り先
        self.assertTrue(bar.isVisible())

    def test_a_card_uses_every_pixel_of_a_display_set_to_200_percent(self):
        """ノート PC の画面は 150〜200% が普通。拡大率を見ないと、引き伸ばされてぼやけ、小さな文字を確かめられない。"""
        job = self.pdf("a.pdf", "cyan")
        self.patch(DocumentPreviewPanel, "devicePixelRatioF", lambda _panel: 2.0)
        self.show_jobs(job)
        size = self.panel.preview_list.iconSize()
        picture = self.panel.preview_list.item(0).icon().pixmap(size, 2.0)
        self.assertEqual(picture.size(), size * 2)
        self.assertEqual(picture.deviceIndependentSize().toSize(), size)
        self.assertEqual(middle_colour(picture.toImage()), "cyan")
        left, top, right, bottom = marks_box(picture.toImage())
        self.assertAlmostEqual((right - left) / (bottom - top), CARD[0] / CARD[1], delta=0.1)

    def test_moving_the_window_to_a_finer_display_draws_the_cards_again(self):
        """ノート PC の画面から外の画面へ窓を動かすと、前の画面の細かさの絵が引き伸ばされ、ぼやけたまま残る。"""
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        self.patch(DocumentPreviewPanel, "devicePixelRatioF", lambda _panel: 2.0)
        self.panel.set_zoom("fit", 100)  # 窓の大きさが変わったときと同じ、並べ直し
        size = self.panel.preview_list.iconSize()
        self.assertEqual(self.panel.preview_list.item(0).icon().pixmap(size, 2.0).size(), size * 2)
        self.settle()
        self.assertEqual(self.renders, [("a.pdf", 640)], "窓の大きさが変わっただけで、Word を起こして描き直さない")

    def test_the_hint_does_not_move_while_a_file_is_read(self):
        """行を選び直すたびに、右上の案内が左右に動くと、ちらついて見える。"""
        self.panel.resize(700, 400)
        self.panel.show()
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        self.app.processEvents()
        still = self.panel.interaction_hint_label.geometry()
        self.assertGreater(still.right(), 680)
        self.panel.loading_label.setText(t("preview_loading"))
        self.app.processEvents()
        self.assertEqual(self.panel.interaction_hint_label.geometry(), still)
        self.assertFalse(self.panel.loading_label.geometry().intersects(still))


class LanguageTest(PreviewTestCase):
    def test_switching_the_language_keeps_the_zoom_and_the_selection(self):
        """言語を変えたら倍率が勝手に戻り、しかもそれが保存されてしまう。"""
        self.show_jobs(self.pdf("a.pdf", "cyan"))
        self.panel.set_zoom("custom", 150)
        changes: list[object] = []
        self.panel.zoom_mode_changed.connect(changes.append)
        self.panel.zoom_percent_changed.connect(changes.append)
        set_language("en")
        self.panel.retranslate()
        self.assertEqual(self.panel.title_label.text(), "Preview")
        self.assertEqual(self.panel.summary_label.text(), "1 selected / 1 shown")
        self.assertEqual(self.panel.empty_label.text(), "Select rows to show a preview.")
        self.assertEqual([self.panel.mode_combo.itemText(row) for row in range(2)], ["Fit", "Custom"])
        self.assertEqual((self.panel.zoom_mode(), self.panel.zoom_percent()), ("custom", 150))
        self.assertEqual(changes, [])

    def test_a_file_that_cannot_be_shown_says_so_in_the_new_language(self):
        """画面は全部変わったのに、カードの下の「表示できません」だけが、前の言葉で残る。"""
        broken = self.pdf("broken.pdf", "red")
        Path(broken.file_path).write_bytes(CORRUPT_PDF)
        for language in ("en", "ko"):  # この 2 つは、種類の名前（PDF）が同じ
            set_language(language)
            self.panel.retranslate()
            self.show_jobs(broken)
            self.assertIn(TRANSLATIONS[language]["preview_failed"], self.panel.preview_list.item(0).text())


class ClosingTest(PreviewTestCase):
    def test_closing_the_panel_stops_the_drawing(self):
        """閉じたあとも裏で描き続けると、アプリが終わらないか、終わるときに落ちる。"""
        held = self.hold("slow.pdf", until_cancelled=True)
        self.panel.set_jobs([self.pdf("slow.pdf", "red"), self.pdf("next.pdf", "red")])
        self.assertTrue(held.started.wait(10))
        [worker] = self.panel._workers
        self.panel.close()
        self.assertTrue(worker.isFinished())
        self.assertEqual(self.rendered(), ["slow.pdf"])
        self.assertFalse(self.panel._workers)
        self.assert_loading(False)

    def test_results_that_arrive_after_closing_are_dropped(self):
        """閉じる直前に描き終わった絵や、順番待ちの選択が、閉じたあとの画面を触らない。"""
        held = self.hold("slow.pdf", until_cancelled=True)
        job = self.pdf("slow.pdf", "red")
        self.panel.set_jobs([job])
        self.assertTrue(held.started.wait(10))
        self.panel.set_jobs([self.pdf("queued.pdf", "red")])
        self.panel.release_cached_previews()
        self.panel.set_zoom("fit", 100)  # 窓の色が変わったときなどの、並べ直し
        for _ in range(5):
            self.app.processEvents()
        self.assertEqual(self.rendered(), ["slow.pdf"])
        self.assertFalse(self.panel._images_by_job)
        self.assert_loading(False)

    def test_closing_at_the_very_moment_the_drawing_finishes_is_safe(self):
        """描き終わった知らせが届く前に閉じても、落ちず、閉じたあとの画面に絵を戻さない。"""
        self.panel.set_jobs([self.pdf("a.pdf", "cyan")])
        [worker] = self.panel._workers
        self.assertTrue(worker.wait(10000))
        self.panel.release_cached_previews()
        for _ in range(5):
            self.app.processEvents()
        self.assertFalse(self.panel._images_by_job)
        self.assert_loading(False)

    def test_closing_the_panel_closes_the_full_screen_preview(self):
        """本体を閉じたのに、全画面のプレビューだけが画面をふさいだまま残る。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.panel._open_fullscreen_preview(job.id)
        dialog = self.panel._fullscreen_dialog
        closed = []
        dialog.finished.connect(closed.append)
        self.panel.release_cached_previews()
        self.assertEqual(len(closed), 1)
        self.assertIsNone(self.panel._fullscreen_dialog)
        self.assertIsNone(self.panel._fullscreen_worker)

    def test_the_panel_can_be_used_again_after_it_was_closed(self):
        """プレビューの窓を閉じて、また開くと何も出ない。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.panel.close()
        self.show_jobs(job)
        self.assertEqual(self.colour(job), "cyan")

    def test_closing_waits_for_the_export_that_is_still_running(self):
        """Word の書き出しは途中で止められない。待たずに終わると、アプリが落ち、見えない Word と一時ファイルが残る。"""
        # 待ち時間だけ、10 倍の速さで流す。
        for worker_class in (preview.PdfPreviewWorker, preview.SinglePdfPreviewWorker):
            self.patch(worker_class, "wait", lambda worker, ms: QtCore.QThread.wait(worker, ms // 10))
        job = self.pdf("a.pdf", "cyan")
        for full_screen in (False, True):
            with self.subTest(full_screen=full_screen):
                if full_screen:
                    self.show_jobs(job)
                held = self.hold("a.pdf")
                if full_screen:
                    self.panel._open_fullscreen_preview(job.id)
                else:
                    self.panel.set_jobs([job])
                self.assertTrue(held.started.wait(10))
                worker = self.panel._fullscreen_worker or next(iter(self.panel._workers))
                threading.Timer(0.5, held.go.set).start()
                self.panel.release_cached_previews()
                finished = worker.isFinished()
                worker.wait(100_000)  # 落ちるときも、動いているスレッドをテストの外に残さない
                self.assertTrue(finished, "the thread was let go while it was still running")

    def test_a_drawing_that_does_not_end_in_time_is_kept_until_it_does(self):
        """待ち切れなかったスレッドを手放すと、Qt がアプリごと落とす。持っていれば、終わったときに片付く。"""
        self.patch(preview, "_CLOSING_WAIT_MS", 1)
        held = self.hold("a.pdf")
        self.panel.set_jobs([self.pdf("a.pdf", "cyan")])
        self.assertTrue(held.started.wait(10))
        [worker] = self.panel._workers
        self.panel.release_cached_previews()
        kept = set(self.panel._workers)
        held.go.set()
        self.assertTrue(worker.wait(10_000))  # 落ちるときも、動いているスレッドをテストの外に残さない
        self.assertEqual(kept, {worker})
        wait_until(lambda: not self.panel._workers)


class FullscreenTest(PreviewTestCase):
    def open(self, job: PrintJob) -> preview.FullscreenPreviewDialog:
        """カードをダブルクリックして、開いた全画面のプレビューを返す。"""
        view = self.panel.preview_list
        [item] = [view.item(row) for row in range(view.count()) if view.item(row).data(QtCore.Qt.UserRole) == job.id]
        view.itemDoubleClicked.emit(item)
        return self.panel._fullscreen_dialog

    def finish(self) -> None:
        wait_until(lambda: self.panel._fullscreen_worker is None)

    def test_double_clicking_a_card_shows_that_file_in_high_resolution(self):
        """小さなカードでは読めない金額を、拡大して確かめる。ぼやけたままだと、確かめたことにならない。"""
        other, job = self.pdf("a.pdf", "yellow"), self.pdf("b.pdf", "cyan")
        self.show_jobs(other, job)
        held = self.hold("b.pdf")
        dialog = self.open(job)
        self.assertEqual((dialog.title_label.text(), dialog.subtitle_label.text()), ("b.pdf", job.file_path))
        self.assertEqual(dialog.hint_label.text(), t("preview_fullscreen_click_close"))
        # 待っている間は、もう描いてある小さい絵を出しておく。
        self.assertEqual(dialog.status_label.text(), t("preview_fullscreen_loading"))
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "cyan")
        self.assertEqual(dialog._source_pixmap.width(), 640)
        held.go.set()
        self.finish()
        self.assertEqual(dialog.status_label.text(), "")
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "cyan")
        self.assertGreater(dialog._source_pixmap.width(), 640)
        name, edge = self.renders[-1]
        self.assertEqual(name, "b.pdf")
        self.assertGreaterEqual(edge, 1400)

    def test_a_long_name_keeps_its_end_on_the_full_screen(self):
        """日付や版は、名前の後ろに付く。画面の両端で切れると、開いたのがどの版なのか分からない。"""
        job = self.pdf("とても長い名前の見積書" * 8 + "_第3版.pdf", "cyan")
        self.show_jobs(job)
        dialog = self.open(job)
        self.finish()
        dialog.resize(700, 500)
        self.app.processEvents()
        shown = dialog.title_label.shown_text()
        self.assertTrue(shown.startswith("とても") and "…" in shown and shown.endswith("_第3版.pdf"), shown)

    def test_the_picture_fills_the_screen_without_being_distorted(self):
        """全画面なのに小さいまま、または縦横の比が崩れて出る。"""
        job = self.pdf("a.pdf", "cyan", size=A4)
        self.show_jobs(job)
        dialog = self.open(job)
        self.finish()
        for size in ((700, 500), (400, 900)):
            with self.subTest(size=size):
                dialog.resize(*size)
                self.app.processEvents()
                area, shown = dialog.preview_label.size(), dialog.preview_label.pixmap().size()
                self.assertAlmostEqual(shown.width() / shown.height(), A4[0] / A4[1], delta=0.02)
                self.assertTrue(abs(shown.width() - area.width()) <= 1 or abs(shown.height() - area.height()) <= 1)
                self.assertTrue(shown.width() <= area.width() and shown.height() <= area.height())

    def test_a_click_or_a_key_closes_it(self):
        """枠も閉じるボタンもない全画面なので、閉じ方が効かないと、アプリごと操作できなくなる。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        keys = (QtCore.Qt.Key_Escape, QtCore.Qt.Key_Return, QtCore.Qt.Key_Enter, QtCore.Qt.Key_Space)
        for key in keys:
            with self.subTest(key=key):
                dialog = self.open(job)
                QtTest.QTest.keyClick(dialog, key)
                self.assertIsNone(self.panel._fullscreen_dialog)
        dialog = self.open(job)
        QtTest.QTest.keyClick(dialog, QtCore.Qt.Key_A)
        self.assertIs(self.panel._fullscreen_dialog, dialog)
        QtTest.QTest.mouseClick(dialog, QtCore.Qt.LeftButton)
        self.assertIsNone(self.panel._fullscreen_dialog)

    def test_opening_it_again_does_not_draw_again(self):
        """見比べるために何度も開くたびに、待たされない。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.open(job)
        self.finish()
        drawn = len(self.renders)
        dialog = self.open(job)
        self.assertEqual(dialog.status_label.text(), "")
        self.assertGreater(dialog._source_pixmap.width(), 640)
        self.assertEqual(len(self.renders), drawn)

    def test_an_overwritten_file_is_drawn_again(self):
        """直して保存した書類を開き直したら、直す前の中身が大きく出る。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.open(job).close()
        os.utime(self.pdf("a.pdf", "magenta").file_path, ns=(1, 1))
        dialog = self.open(job)
        self.finish()
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "magenta")

    def test_the_result_for_a_file_that_was_closed_does_not_replace_the_next_one(self):
        """題名は B なのに中身は A、という全画面が出る。"""
        first, second = self.pdf("a.pdf", "yellow"), self.pdf("b.pdf", "cyan")
        self.show_jobs(first, second)
        held = self.hold("a.pdf", until_cancelled=True)
        old = self.open(first)
        closed = []
        old.finished.connect(closed.append)
        self.assertTrue(held.started.wait(10))
        dialog = self.open(second)
        self.assertEqual(len(closed), 1)
        self.finish()
        for _ in range(5):
            self.app.processEvents()
        self.assertIs(self.panel._fullscreen_dialog, dialog)
        self.assertEqual(dialog.title_label.text(), "b.pdf")
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "cyan")
        self.assertEqual(dialog.status_label.text(), "")

    def test_a_file_that_cannot_be_drawn_keeps_its_icon_and_stops_the_loading_message(self):
        """壊れたファイルで、いつまでも「読み込み中」のまま待たせない。"""
        self.panel._icon_provider = SimpleNamespace(icon=lambda _info: solid_icon("yellow"))
        job = self.pdf("a.pdf", "cyan")
        Path(job.file_path).write_bytes(CORRUPT_PDF)
        self.show_jobs(job)
        dialog = self.open(job)
        self.assertEqual(dialog.status_label.text(), t("preview_fullscreen_loading"))
        self.finish()
        # いまは何も言わない。「表示できない」と言うように直しても通るように、空であることは確かめない。
        self.assertNotEqual(dialog.status_label.text(), t("preview_fullscreen_loading"))
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "yellow")

    def test_a_missing_pdf_library_also_stops_the_loading_message(self):
        """部品が欠けたインストールでも、「読み込み中」のまま止まらない。小さい絵は出ているので、何も言わない。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        self.replace_module("pymupdf", None)
        dialog = self.open(job)
        self.finish()
        self.assertEqual(dialog.status_label.text(), "")
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "cyan")

    def test_a_kind_without_preview_opens_with_its_icon_and_no_loading_message(self):
        """プレビューできない種類を開いても、待たせるだけの表示を出さない。"""
        for icon in (solid_icon("yellow"), QtGui.QIcon()):
            with self.subTest(null=icon.isNull()):
                self.panel._icon_provider = SimpleNamespace(icon=lambda _info: icon)
                job = self.job(str(self.folder / "写真.xyz"), FileType.UNKNOWN)
                self.show_jobs(job)
                dialog = self.open(job)
                self.assertEqual(dialog.status_label.text(), "")
                self.assertFalse(dialog.preview_label.pixmap().isNull())
        self.assertEqual(self.renders, [])

    def test_a_card_whose_file_has_left_the_list_opens_nothing(self):
        """一覧から消した直後のダブルクリックで落ちない。"""
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        item = self.panel.preview_list.item(0)
        self.panel._jobs_by_id.clear()
        self.panel._on_item_double_clicked(item)
        self.assertIsNone(self.panel._fullscreen_dialog)
        item.setData(QtCore.Qt.UserRole, None)
        self.panel._on_item_double_clicked(item)
        self.assertIsNone(self.panel._fullscreen_dialog)

    def test_opening_another_file_while_a_slow_one_is_drawn_neither_freezes_nor_gets_stuck(self):
        """Office の書き出しを待つ間、画面が 4 秒固まり、次に開いたファイルは「読み込み中」の粗い絵のまま止まる。"""
        slow, job = self.pdf("slow.pdf", "yellow"), self.pdf("b.pdf", "cyan")
        self.show_jobs(slow, job)
        held = self.hold("slow.pdf")
        self.open(slow)
        self.assertTrue(held.started.wait(10))
        clock = QtCore.QElapsedTimer()
        clock.start()
        dialog = self.open(job)
        self.assertLess(clock.elapsed(), 1000)
        held.go.set()
        wait_until(lambda: dialog.status_label.text() == "")
        self.assertGreater(dialog._source_pixmap.width(), 640)
        self.assertEqual(middle_colour(dialog.preview_label.pixmap().toImage()), "cyan")

    def test_the_full_screen_uses_every_pixel_of_a_display_set_to_200_percent(self):
        """全画面は、小さな文字を確かめるために開くのに、画面の半分の細かさの絵が引き伸ばされて出る。"""
        job = self.pdf("a.pdf", "cyan", size=A4)
        self.show_jobs(job)
        self.patch(preview.FullscreenPreviewDialog, "devicePixelRatioF", lambda _dialog: 2.0)
        screen = SimpleNamespace(size=lambda: QtCore.QSize(1920, 1080), devicePixelRatio=lambda: 2.0)
        self.patch(preview.FullscreenPreviewDialog, "screen", lambda _dialog: screen)
        dialog = self.open(job)
        self.finish()
        self.assertGreaterEqual(self.renders[-1][1], 1920 * 2)
        label, shown = dialog.preview_label, []
        label.setPixmap = shown.append  # label.pixmap() は、テストの画面（100%）に合わせて縮めた絵を返す
        dialog.resize(700, 500)
        self.app.processEvents()
        self.assertAlmostEqual(shown[-1].height(), label.height() * 2, delta=2)
        self.assertAlmostEqual(shown[-1].deviceIndependentSize().height(), label.height(), delta=1)
        self.assertEqual(middle_colour(shown[-1].toImage()), "cyan")


class MemoryTest(PreviewTestCase):
    """1 日中開きっぱなしで何百件も見る使い方で、メモリーを食いつぶさない。"""

    def test_drawn_pages_are_kept_only_up_to_the_limit(self):
        """古いものから手放す。手放しても、もう一度選べばまた出る。"""
        self.patch(preview, "_IMAGE_CACHE_LIMIT", 2)
        self.patch(preview, "_FULLSCREEN_CACHE_LIMIT", 2)
        jobs = [self.pdf(f"{number}.pdf", colour) for number, colour in enumerate(("cyan", "yellow", "magenta"))]
        self.show_jobs(*jobs)
        for job in jobs:
            self.panel._open_fullscreen_preview(job.id)
            wait_until(lambda: self.panel._fullscreen_worker is None)
        self.assertEqual([Path(key[0]).name for key in self.panel._image_cache], ["1.pdf", "2.pdf"])
        self.assertEqual([Path(key[0]).name for key in self.panel._fullscreen_cache], ["1.pdf", "2.pdf"])
        self.show_jobs(jobs[0])
        self.assertEqual(self.colour(jobs[0]), "cyan")

    def test_large_pictures_are_not_kept_for_files_that_are_not_shown(self):
        """拡大したまま何十件も見ていくと、大きい絵がたまり、1 GB を超える。戻ったときに出す分は、小さくてよい。"""
        self.panel.set_zoom("custom", 400)
        first, second = self.pdf("a.pdf", "cyan", size=A5), self.pdf("b.pdf", "yellow", size=A5)
        self.show_jobs(first)
        self.show_jobs(second)
        sizes = [max(image.width(), image.height()) for image in self.panel._image_cache.values()]
        self.assertEqual(sizes, [640, 640])
        self.panel.set_jobs([first])
        self.assertEqual(self.colour(first), "cyan", "待たずに出る")
        self.settle()
        self.assertGreater(self.panel._images_by_job[first.id].height(), 1000)

    def test_resized_cards_are_kept_only_up_to_the_limit(self):
        """窓の大きさを変えるたびに、全部の大きさの絵が溜まっていく。"""
        self.patch(preview, "_SCALED_ICON_CACHE_LIMIT", 3)
        job = self.pdf("a.pdf", "cyan")
        self.show_jobs(job)
        for percent in (100, 120, 140, 160, 180):
            self.panel.set_zoom("custom", percent)
        self.assertEqual(len(self.panel._scaled_icon_cache), 3)
        self.assertEqual(self.colour(job), "cyan")

    def store(self, cache, name: str, colour: str, edge: int = 640, side: int = 8) -> None:
        image = QtGui.QImage(side, side, QtGui.QImage.Format_RGB888)
        image.fill(QtGui.QColor(colour))
        cache.store_image((name, 1, 1), edge, image)

    def stored(self, cache, *names: str, edge: int = 640) -> list[str | None]:
        images = [cache.load_image((name, 1, 1), edge) for name in names]
        return [middle_colour(image) if image else None for image in images]

    def test_the_least_recently_used_page_is_forgotten_first(self):
        """いつも見ているファイルのほうを忘れると、そのたびに Office が起動して待たされる。"""
        self.patch(preview, "_BLOB_CACHE_LIMIT_ITEMS", 2)
        cache = preview._FirstPageBlobCache()
        self.store(cache, "a", "red")
        self.store(cache, "b", "blue")
        self.assertEqual(self.stored(cache, "a"), ["red"])
        self.store(cache, "c", "cyan")
        self.assertEqual(self.stored(cache, "a", "b", "c"), ["red", None, "cyan"])

    def test_the_total_size_is_limited_too(self):
        """件数は少なくても、大きな絵ばかりなら手放す。描き直した分を二重に数えて、早く忘れすぎない。"""
        measure = preview._FirstPageBlobCache()
        self.store(measure, "a", "red")
        self.patch(preview, "_BLOB_CACHE_LIMIT_BYTES", int(measure._total_bytes * 2.5))
        cache = preview._FirstPageBlobCache()
        for _ in range(5):
            self.store(cache, "a", "red")
        self.store(cache, "b", "blue")
        self.assertEqual(self.stored(cache, "a", "b"), ["red", "blue"])
        self.store(cache, "c", "cyan")
        self.assertEqual(self.stored(cache, "a", "b", "c"), [None, "blue", "cyan"])
        cache.clear()
        self.assertEqual(self.stored(cache, "b", "c"), [None, None])
        self.store(cache, "b", "blue")
        self.store(cache, "c", "cyan")
        self.assertEqual(self.stored(cache, "b", "c"), ["blue", "cyan"])

    def test_the_small_picture_is_never_used_for_the_full_screen(self):
        """全画面に、カード用の小さい絵が引き伸ばされて出る。"""
        cache = preview._FirstPageBlobCache()
        self.store(cache, "a", "red", edge=640)
        self.assertEqual(self.stored(cache, "a", edge=1600), [None])
        self.assertEqual(self.stored(cache, "a", edge=650), ["red"])

    def test_things_that_cannot_be_kept_are_ignored(self):
        """空の絵や壊れた控えを返すと、カードが真っ白になり、描き直しもされない。"""
        cache = preview._FirstPageBlobCache()
        cache.store_image(("a", 1, 1), 640, QtGui.QImage())
        cache.store_image(("a", 1, 1), 640, None)
        self.assertIsNone(cache.load_image(("a", 1, 1), 640))
        self.assertIsNone(cache.load_image(None, 640))
        self.store(cache, "a", "red")
        [key] = cache._cache
        cache._cache[key] = b"broken"
        self.assertIsNone(cache.load_image(("a", 1, 1), 640))
        self.assertEqual(cache._cache, {})

    def test_pictures_for_a_4k_screen_do_not_fill_the_memory(self):
        """全画面で 1 件ずつ確かめていくと、4K の画面では 48 枚で 1.7 GB になり、同じ PC の Excel まで遅くなる。"""
        page = QtGui.QImage(3122, 4416, QtGui.QImage.Format_RGB888)  # A4 を、4K の画面で頼まれる大きさに描いたもの
        for number in range(100):
            self.panel._remember_fullscreen_cache((f"{number}.pdf", 1, 1), page)
        self.assertLess(len(self.panel._fullscreen_cache) * page.sizeInBytes(), 500_000_000)
        self.assertIn(("99.pdf", 1, 1), self.panel._fullscreen_cache)

    def test_enlarged_cards_do_not_fill_the_memory(self):
        """8 件を並べて、拡大率を 100% から 400% まで上げていくだけで、2 GB になる（画面の表示が 150% の PC で）。"""
        self.patch(self.panel, "devicePixelRatioF", lambda: 2.0)
        self.panel.set_zoom("custom", 400)
        job = self.pdf("a.pdf", "cyan")
        size = self.panel._resolve_icon_size()
        card = self.panel._build_card_icon(job, None, size)
        for number in range(600):
            self.panel._remember_scaled_icon((job.id, *size.toTuple(), number), card)
        pixels = card.availableSizes()[0]
        kept = len(self.panel._scaled_icon_cache)
        self.assertLess(kept * pixels.width() * pixels.height() * 4, 500_000_000)
        self.assertGreaterEqual(kept, 8, "並んでいる 8 件の分も無いと、窓の大きさを変えるたびに作り直す")


if __name__ == "__main__":
    unittest.main()
