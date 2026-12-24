"""PDF の拡大・回転・中央寄せの決め方（app/backend/pdf_options.py）。

ファイルごとの指定 → プリンターごとの倍率 → 全体の設定、の順に効く。順番が崩れると、伝票の位置合わせがずれる。
"""

import unittest

from app.app_context import UserSettings
from app.backend.pdf_options import PdfPrintOptions, resolve_pdf_options
from app.model.print_job import DuplexMode, FileType, PrintJob


def make_job(printer: str = "伝票", **kwargs) -> PrintJob:
    return PrintJob("C:/a.pdf", FileType.PDF, printer, 1, DuplexMode.OFF, **kwargs)


class ResolvePdfOptionsTest(unittest.TestCase):
    def test_a_job_without_its_own_options_follows_the_settings(self):
        """右の設定で決めたことが、何も指定していないファイルにそのまま効く。"""
        settings = UserSettings(pdf_scale_mode="none", pdf_scale_percent=95, pdf_auto_rotate=False, pdf_center=False)
        self.assertEqual(resolve_pdf_options(make_job(), settings), PdfPrintOptions("none", 95, False, False))
        settings = UserSettings(pdf_scale_mode="fit", pdf_scale_percent=95, pdf_auto_rotate=True, pdf_center=True)
        self.assertEqual(resolve_pdf_options(make_job(), settings), PdfPrintOptions("fit", 95, True, True))

    def test_the_options_of_the_job_win_over_the_settings(self):
        """このファイルだけ「回転しない」にした指定が、全体の「回転する」に負けてはいけない。"""
        settings = UserSettings(
            pdf_scale_mode="fit",
            pdf_scale_percent=95,
            pdf_auto_rotate=True,
            pdf_center=True,
            pdf_printer_scale={"伝票": 90},
        )
        job = make_job(pdf_scale_mode="shrink", pdf_scale_percent=120, pdf_auto_rotate=False, pdf_center=False)
        self.assertEqual(resolve_pdf_options(job, settings), PdfPrintOptions("shrink", 120, False, False))
        settings.pdf_auto_rotate = settings.pdf_center = False
        job.pdf_auto_rotate = job.pdf_center = True
        self.assertEqual(resolve_pdf_options(job, settings), PdfPrintOptions("shrink", 120, True, True))

    def test_the_scale_tuned_for_a_printer_is_used_only_on_that_printer(self):
        """伝票プリンターの 90% が、ほかのプリンターの書類まで縮めてはいけない。"""
        settings = UserSettings(pdf_scale_percent=100, pdf_printer_scale={"伝票": 90, "既定": 80})
        self.assertEqual(resolve_pdf_options(make_job("伝票"), settings).scale_percent, 90)
        self.assertEqual(resolve_pdf_options(make_job("カラー機"), settings).scale_percent, 100)
        self.assertEqual(resolve_pdf_options(make_job(""), settings).scale_percent, 100)

    def test_the_printer_that_will_really_print_decides_the_scale(self):
        """プリンター「自動」のファイルは、実際に出る既定のプリンターの倍率で出す。"""
        settings = UserSettings(pdf_scale_percent=100, pdf_printer_scale={"伝票": 90, "既定": 80})
        self.assertEqual(resolve_pdf_options(make_job(""), settings, "既定").scale_percent, 80)
        self.assertEqual(resolve_pdf_options(make_job("伝票"), settings, "既定").scale_percent, 80)
        self.assertEqual(resolve_pdf_options(make_job("伝票"), settings, "").scale_percent, 100)

    def test_the_scale_stays_between_10_and_200_percent(self):
        """0% では何も出ず、極端に大きいとメモリーを使い切って止まる。"""
        for value, expected in ((0, 10), (9, 10), (10, 10), (200, 200), (201, 200), (5000, 200)):
            with self.subTest(value=value):
                job = make_job(pdf_scale_percent=value)
                self.assertEqual(resolve_pdf_options(job, UserSettings()).scale_percent, expected)
                by_settings = UserSettings(pdf_scale_percent=value)
                self.assertEqual(resolve_pdf_options(make_job(), by_settings).scale_percent, expected)

    def test_an_unknown_way_of_scaling_becomes_automatic(self):
        """設定ファイルに知らない言葉が入っていても、紙からはみ出させない。"""
        for mode in ("auto", "fit", "shrink", "none"):
            self.assertEqual(resolve_pdf_options(make_job(pdf_scale_mode=mode), UserSettings()).scale_mode, mode)
        for mode in ("", "FIT", "変な値"):
            with self.subTest(mode=mode):
                self.assertEqual(resolve_pdf_options(make_job(), UserSettings(pdf_scale_mode=mode)).scale_mode, "auto")


if __name__ == "__main__":
    unittest.main()
