"""PDF の印刷を、Windows の印刷の仕組み（GDI・スプーラー）の端から端まで通す。

RAKUPRINT_EXE があれば、その exe（インストーラーで入れたもの）を印刷の係として使う。無ければソースのまま動かす。
"""

from __future__ import annotations

import os
import sys
import time
import unittest
from pathlib import Path
from unittest import mock

import pymupdf  # type: ignore

from app.backend.pdf_backend import PdfBackend
from app.controller.job_executor import JobExecutor
from app.controller.job_manager import JobManager
from app.model.print_job import DuplexMode, FileType, JobStatus, PrintJob
from tests.support import AppTestCase, wait_until

A4 = (595, 842)
COLORS = [(1, 0, 0), (0, 0.6, 0), (0, 0, 1), (1, 0, 1), (0, 0.7, 0.7), (0.6, 0.4, 0)]


class RealPrintingTest(AppTestCase):
    def setUp(self) -> None:
        # 無ければ KeyError で落ちる（飛ばさない）。
        self.printer = os.environ["RAKUPRINT_E2E_PRINTER"]
        self.output = Path(os.environ["RAKUPRINT_E2E_OUTPUT"])
        super().setUp()
        self.output.unlink(missing_ok=True)
        # 印刷の係のプロセスは、本物の画面のプラグインで動かす（テストの offscreen を引き継がせない）。引き継がれるのは
        # Windows が持つ環境変数なので、os.environ を別の辞書に差し替えても、消えない。
        environment = mock.patch.dict(os.environ)
        environment.start()
        self.addCleanup(environment.stop)
        os.environ.pop("QT_QPA_PLATFORM", None)
        exe = os.environ.get("RAKUPRINT_EXE")
        if exe:
            self.assertTrue(Path(exe).is_file(), exe)
            self.patch(sys, "frozen", True, create=True)
            self.patch(sys, "executable", exe)

    def source(self, pages: int, size: tuple[int, int] = A4) -> Path:
        """ページごとに色の違う四角を、左上に 1 つと、真ん中に 1 つ描いた PDF。"""
        path = self.folder / "日本語 の名前.pdf"
        with pymupdf.open() as doc:
            for number in range(pages):
                page = doc.new_page(width=size[0], height=size[1])
                color = COLORS[number % len(COLORS)]
                page.draw_rect(pymupdf.Rect(60, 60, 160, 160), color=color, fill=color)
                middle = pymupdf.Rect(size[0] / 2 - 40, size[1] / 2 - 40, size[0] / 2 + 40, size[1] / 2 + 40)
                page.draw_rect(middle, color=color, fill=color)
            doc.save(path)
        return path

    def job(self, path: Path, **changes) -> PrintJob:
        fields = {"copies": 1, "duplex": DuplexMode.OFF, "paper_size": "A4", "page_count": None, **changes}
        return PrintJob(file_path=str(path), file_type=FileType.PDF, printer_name=self.printer, **fields)

    def printed(self, pages: int) -> pymupdf.Document:
        """スプーラーが書き終わるのを待って、出てきた PDF を開く。

        長いファイルは、いくつかに分けて、同じファイルに出る。その途中を拾わないように、枚数がそろうまで待つ。
        """
        deadline = time.monotonic() + 120
        size, found = -1, 0
        while time.monotonic() < deadline:
            now = self.output.stat().st_size if self.output.exists() else 0
            if now > 0 and now == size:
                try:
                    doc = pymupdf.open(stream=self.output.read_bytes(), filetype="pdf")
                except (OSError, RuntimeError):
                    doc = None  # まだ書いている途中
                if doc is not None:
                    self.addCleanup(doc.close)
                    found = doc.page_count
                    if found == pages:
                        return doc
            size = now
            time.sleep(0.5)
        self.fail(f"{self.output} has {found} pages, expected {pages}")

    def assert_color(self, page: pymupdf.Page, x: float, y: float, color: tuple[float, float, float]) -> None:
        """紙の上の割合（0〜1）で指した場所の色。圧縮と補間で少しずれるので、近ければよい。"""
        pix = page.get_pixmap(alpha=False)
        actual = pix.pixel(int(pix.width * x), int(pix.height * y))
        wanted = tuple(int(part * 255) for part in color)
        self.assertTrue(all(abs(a - w) <= 40 for a, w in zip(actual, wanted)), f"at {x},{y}: {actual}, want {wanted}")

    def test_every_page_reaches_the_paper_in_order_and_in_place(self):
        """ページの抜け・順番違い・位置ずれ・裏返しは、紙に出るまで気づけない。"""
        PdfBackend(self.context).print(self.job(self.source(3)))
        doc = self.printed(3)
        for number in range(3):
            page = doc.load_page(number)
            self.assertAlmostEqual(page.rect.width, A4[0], delta=5)
            self.assertAlmostEqual(page.rect.height, A4[1], delta=5)
            self.assert_color(page, 110 / A4[0], 110 / A4[1], COLORS[number])
            self.assert_color(page, 0.5, 0.5, COLORS[number])
            self.assert_color(page, 0.9, 0.9, (1, 1, 1))

    def test_a_landscape_page_is_turned_to_fit_the_paper(self):
        """横向きの車検証などが、縮んだり切れたりせず、紙いっぱいに出ること。"""
        PdfBackend(self.context).print(self.job(self.source(1, (842, 595)), pdf_auto_rotate=True))
        page = self.printed(1).load_page(0)
        self.assert_color(page, 0.5, 0.5, COLORS[0])
        # 回さずに縮めて置くと、紙の上と下が大きく白く残る。左上の四角は、回ると紙の右上か左下の隅に来る。
        pix = page.get_pixmap(alpha=False)
        corners = [(1 - 110 / 595, 110 / 842), (110 / 595, 1 - 110 / 842)]
        hits = [pix.pixel(int(pix.width * x), int(pix.height * y)) for x, y in corners]
        self.assertTrue(any(red > 200 and green < 80 and blue < 80 for red, green, blue in hits), hits)

    def test_a_long_file_is_printed_to_the_last_page(self):
        """10 ページごとに分けて出すので、分け目のあとが落ちないこと。プリンターの出力先は 1 つのファイルなので、
        残るのは最後のまとまり（11・12 ページ目）になる。"""
        PdfBackend(self.context).print(self.job(self.source(12)))
        doc = self.printed(2)
        self.assert_color(doc.load_page(0), 0.5, 0.5, COLORS[10 % len(COLORS)])
        self.assert_color(doc.load_page(1), 0.5, 0.5, COLORS[11 % len(COLORS)])

    def test_the_queue_prints_the_good_file_and_reports_the_broken_one(self):
        """1 つ壊れていても、残りは印刷され、どれが失敗したかが分かること。"""
        broken = self.folder / "壊れた.pdf"
        broken.write_bytes(b"%PDF-1.7 broken")
        jobs = [self.job(broken), self.job(self.source(2))]
        executor = JobExecutor(self.context, JobManager(self.context), jobs)
        last: dict[str, tuple[JobStatus, str]] = {}
        done: list[bool] = []
        executor.job_status.connect(lambda job_id, status, message: last.update({job_id: (status, message)}))
        executor.finished_all.connect(done.append)
        self.addCleanup(executor.wait, 10000)
        executor.start()
        wait_until(lambda: bool(done), timeout=180)
        self.assertEqual([last[job.id][0] for job in jobs], [JobStatus.FAILED, JobStatus.SUCCESS])
        self.assertTrue(last[jobs[0].id][1])
        self.printed(2)


if __name__ == "__main__":
    unittest.main()
