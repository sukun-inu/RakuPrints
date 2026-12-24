from __future__ import annotations

from PySide6 import QtGui, QtPrintSupport

from app.backend.paper_utils import normalize_name

_STANDARD_SIZES = {
    "A3": QtGui.QPageSize.A3,
    "A4": QtGui.QPageSize.A4,
    "A5": QtGui.QPageSize.A5,
    "B4": QtGui.QPageSize.JisB4,  # QPageSize.B4・B5 は ISO（B5 なら 176x250 mm）で、日本の B 判ではない
    "B5": QtGui.QPageSize.JisB5,
    "LETTER": QtGui.QPageSize.Letter,
    "LEGAL": QtGui.QPageSize.Legal,
}


def select_printer(printer: QtPrintSupport.QPrinter, name: str) -> bool:
    """`name` のプリンターにする。無ければ False（そのときは、刷ってはいけない）。

    知らない名前を渡しても、Qt は何も言わずに「いつもの」プリンターのまま進み、違うところに出る。
    """
    printer.setPrinterName(name)
    return printer.printerName() == name


def apply_qt_paper_size(printer: QtPrintSupport.QPrinter, name: str) -> bool:
    """`name` の用紙にする。そのプリンターに無ければ False（黙って別の紙に刷ると、束がまるごと刷り直しになる）。"""
    if not name:
        return True
    # 画面の一覧は、プリンターが名乗る用紙の名前。まずそのまま探す（はがき・封筒・「A4 縮小」は、上の表には無い）。
    info = QtPrintSupport.QPrinterInfo(printer)
    sizes = [size for size in info.supportedPageSizes() if size.name().strip() == name.strip()]
    standard = _STANDARD_SIZES.get(normalize_name(name))
    if standard is not None:
        sizes.append(QtGui.QPageSize(standard))
    return any(printer.setPageSize(size) for size in sizes)
