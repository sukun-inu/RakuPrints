"""Qt のプリンターに、出す先と用紙を伝える（app/backend/qt_print_utils.py）。"""

import unittest
from types import SimpleNamespace

from PySide6 import QtCore, QtGui, QtPrintSupport

from app.backend import qt_print_utils
from app.backend.qt_print_utils import apply_qt_paper_size, select_printer
from tests.support import AppTestCase


class QtPrintUtilsTest(AppTestCase):
    def printer(self) -> QtPrintSupport.QPrinter:
        """PDF に書き出す QPrinter（Windows のプリンターには触らない）。はじめは封筒の大きさにしておく。"""
        printer = QtPrintSupport.QPrinter()
        printer.setOutputFormat(QtPrintSupport.QPrinter.PdfFormat)
        printer.setOutputFileName(str(self.folder / "試し.pdf"))
        printer.setPageSize(QtGui.QPageSize(QtGui.QPageSize.EnvelopeC5))
        return printer

    def millimetres(self, printer: QtPrintSupport.QPrinter) -> tuple[float, float]:
        size: QtCore.QSizeF = printer.pageLayout().pageSize().size(QtGui.QPageSize.Millimeter)
        return round(size.width()), round(size.height())

    def assert_papers(self, papers: dict[str, tuple[int, int]]) -> None:
        for name, expected in papers.items():
            with self.subTest(name=name):
                printer = self.printer()
                self.assertTrue(apply_qt_paper_size(printer, name))
                self.assertEqual(self.millimetres(printer), expected)

    def assert_refused(self, *names: str) -> None:
        for name in names:
            with self.subTest(name=name):
                printer = self.printer()
                before = self.millimetres(printer)
                self.assertFalse(apply_qt_paper_size(printer, name))
                self.assertEqual(self.millimetres(printer), before)

    def test_the_chosen_paper_is_given_to_the_printer(self):
        """用紙の名前はプリンターごとに違う。別の大きさを伝えると、縮んだり切れたりして出る。"""
        self.assert_papers(
            {
                "A3": (297, 420),
                "A4": (210, 297),
                "a4": (210, 297),
                "A4 210 x 297 mm": (210, 297),
                "A-5": (148, 210),
                "Letter": (216, 279),
                "Legal": (216, 356),
            }
        )

    def test_nothing_changes_when_no_paper_is_chosen(self):
        """用紙を選んでいなければ、プリンターに入っている設定（封筒など）のまま出す。"""
        printer = self.printer()
        before = self.millimetres(printer)
        for name in ("", None):
            self.assertTrue(apply_qt_paper_size(printer, name))
            self.assertEqual(self.millimetres(printer), before)

    def test_a_paper_nobody_knows_is_refused_and_not_replaced(self):
        """ハガキや長形3号の無いプリンターで、当てずっぽうの用紙に刷ると、宛名がずれ、束がまるごと刷り直しになる。"""
        self.assert_refused("ハガキ", "長形3号", "ユーザー定義サイズ")

    def test_a_paper_with_a_similar_name_is_not_taken_for_a_standard_one(self):
        """SRA3 や A3ノビは、A3 より大きい別の紙。A3 として刷ると、トンボの位置がずれる。"""
        self.assert_refused("SRA3", "A3ノビ", "封筒 B5")

    def test_b4_and_b5_are_the_japanese_sizes(self):
        """日本の B4・B5 は JIS（B5 は 182x257 mm）。ISO の B5 を伝えると、縮んで出るか、その紙が入るまで止まる。"""
        self.assert_papers({"B4": (257, 364), "B5": (182, 257), "B5 (JIS)": (182, 257)})

    def test_a_paper_that_only_the_printer_knows_is_used(self):
        """プリンターが「はがき」や「A4 縮小」と名乗る用紙は、その大きさのまま使う。A4 と読み替えると、余白が狂う。"""
        unit, exact = QtGui.QPageSize.Millimeter, QtGui.QPageSize.ExactMatch
        papers = {"はがき": (100, 148), "A4 縮小": (200, 280)}
        sizes = [QtGui.QPageSize(QtCore.QSizeF(*size), unit, f"{name} ", exact) for name, size in papers.items()]
        info = SimpleNamespace(supportedPageSizes=lambda: sizes)
        self.patch(qt_print_utils, "QtPrintSupport", SimpleNamespace(QPrinterInfo=lambda _printer: info))
        self.assert_papers(papers)

    def test_a_printer_that_is_gone_is_noticed(self):
        """Qt は知らない名前を黙って無視し、いつものプリンターのまま進む。気づかないと、社外秘が別の部屋に出る。"""
        self.assertFalse(select_printer(self.printer(), "取り外したプリンター"))

    def test_a_printer_that_is_there_is_chosen(self):
        """名前を渡したのに「無い」と言うと、1 枚も刷れない。"""
        printer = SimpleNamespace(name="いつもの複合機")
        printer.setPrinterName = lambda name: setattr(printer, "name", name)
        printer.printerName = lambda: printer.name
        self.assertTrue(select_printer(printer, "伝票プリンター"))
        self.assertEqual(printer.name, "伝票プリンター")


if __name__ == "__main__":
    unittest.main()
