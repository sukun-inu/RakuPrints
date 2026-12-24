"""印刷する 1 件ぶんの情報（app/model/print_job.py）と、その結果の入れ物（app/model/job_result.py）。"""

import unittest

from app.model.job_result import JobResult
from app.model.print_job import DuplexMode, FileType, JobStatus, PrintJob


def make_job(path: str = "C:/書類/見積書.pdf", file_type: FileType = FileType.PDF, **kwargs) -> PrintJob:
    return PrintJob(file_path=path, file_type=file_type, printer_name="伝票", copies=1, duplex=DuplexMode.OFF, **kwargs)


class PrintJobTest(unittest.TestCase):
    def test_a_new_job_is_ready_to_print_and_asks_for_nothing_special(self):
        """足しただけの行は「待機」で、チェックが入り、PDF の細かい指定は全体の設定に従う。"""
        job = make_job()
        self.assertTrue(job.enabled)
        self.assertFalse(job.manual_printer)
        self.assertEqual(job.status, JobStatus.WAITING)
        self.assertEqual((job.message, job.summary, job.paper_size), ("", "", ""))
        self.assertIsNone(job.page_count)
        self.assertFalse(job.page_count_failed)
        self.assertFalse(job.excel_auto_orientation)
        self.assertEqual((job.pdf_scale_mode, job.pdf_scale_percent, job.pdf_auto_rotate, job.pdf_center), (None,) * 4)

    def test_two_jobs_never_share_an_id_or_a_sheet_list(self):
        """同じ番号だと、1 件の失敗が別の行に付く。シートの一覧を共有すると、選んでいない表まで絞られる。"""
        first, second = make_job(), make_job()
        self.assertNotEqual(first.id, second.id)
        first.excel_sheets.append("4月")
        self.assertEqual(second.excel_sheets, [])

    def test_the_file_name_and_extension_come_from_the_path(self):
        """一覧の表示と、拡張子ごとのルールは、どちらもここから取る。"""
        job = make_job("C:/書類/第1.2版/SCAN 001.PDF")
        self.assertEqual(job.file_name, "SCAN 001.PDF")
        self.assertEqual(job.extension, ".pdf")
        self.assertEqual(make_job("C:/書類/拡張子なし").extension, "")

    def test_the_label_tells_the_kind_of_document(self):
        """種類の札が違うと、どの行が何の書類か見分けられない。"""
        for name, expected in (
            ("a.pdf", "PDF資料"),
            ("a.doc", "Word文書"),
            ("a.docx", "Word文書"),
            ("a.xls", "Excel表"),
            ("a.xlsx", "Excel表"),
            ("a.xlsm", "Excel表"),
            ("a.ppt", "PowerPoint資料"),
            ("a.PPTX", "PowerPoint資料"),
            ("a.txt", "不明"),
        ):
            with self.subTest(name=name):
                self.assertEqual(make_job(name).auto_label(), expected)

    def test_a_job_without_a_printer_is_shown_as_automatic(self):
        """空欄だと、設定し忘れに見える。"""
        job = make_job()
        self.assertEqual(job.display_printer(), "伝票")
        job.printer_name = ""
        self.assertEqual(job.display_printer(), "自動")

    def test_the_sheets_column_says_which_sheets_will_be_printed(self):
        """何も選んでいない Excel は全シートが出る。それが分からないと、思わぬ枚数が出る。"""
        excel = make_job("a.xlsx", FileType.EXCEL)
        self.assertEqual(excel.display_sheets(), "全シート")
        excel.excel_sheets = ["4月", "5月"]
        self.assertEqual(excel.display_sheets(), "4月, 5月")
        self.assertEqual(make_job(excel_sheets=["4月"]).display_sheets(), "")

    def test_a_long_list_of_sheets_is_cut_to_fit_the_column(self):
        """20 文字までは全部見せ、超えたら続きがあることを「...」で示す。"""
        job = make_job("a.xlsx", FileType.EXCEL, excel_sheets=["a" * 20])
        self.assertEqual(job.display_sheets(), "a" * 20)
        job.excel_sheets = ["a" * 21]
        self.assertEqual(job.display_sheets(), "a" * 17 + "...")

    def test_the_duplex_values_are_the_ones_saved_and_sent_to_the_pdf_worker(self):
        """設定ファイルにも、PDF を印刷する別プロセスへの指示にも、この文字がそのまま入る。変えると両面が片面になる。"""
        self.assertEqual([mode.value for mode in DuplexMode], ["しない", "長辺とじ", "短辺とじ"])

    def test_a_result_has_no_error_detail_unless_one_is_given(self):
        """うまくいった結果に、前の失敗の説明が付かないように。"""
        self.assertEqual(JobResult("id", True, "完了").error_detail, "")
        self.assertEqual(JobResult("id", False, "失敗", "紙がありません").error_detail, "紙がありません")


if __name__ == "__main__":
    unittest.main()
