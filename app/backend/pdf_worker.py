from __future__ import annotations

import json
import sys
from pathlib import Path

from PySide6 import QtCore, QtGui, QtPrintSupport, QtWidgets

from app.backend.pdf_draw import draw_for_print, first_lost_page
from app.backend.qt_print_utils import apply_qt_paper_size, select_printer


class Refusal(Exception):
    """刷るのを断る理由。`key` は app/i18n.py の項目の名前で、画面の言葉にするのは PdfBackend。英語はログに残る。"""

    def __init__(self, key: str, detail: str, page: int = 0) -> None:
        super().__init__(f"[{key} {page}] {detail}")


def _scale_factor(mode: str, source_w: int, source_h: int, target_w: int, target_h: int) -> float:
    if source_w <= 0 or source_h <= 0 or target_w <= 0 or target_h <= 0:
        return 1.0
    fit = min(target_w / source_w, target_h / source_h)
    if mode == "fit":
        return fit
    if mode in ("shrink", "auto"):
        return min(1.0, fit)
    return 1.0


def _next_sheet(printer: QtPrintSupport.QPrinter, number: int) -> None:
    # newPage は、断られても例外を出さない。見ないで進むと、このページのないまま「完了」になる。
    if not printer.newPage():
        raise Refusal("pdf_refused_page", f"The printer refused page {number}", number)


def _draw_page(pymupdf, page, matrix, factor: float, width: int, height: int) -> QtGui.QImage:
    """ページを width x height に描く。

    縮めて刷るページは、はじめから縮めて描く。原寸で描くと、A1 の図面 1 枚で 3 GB を超え、A0 は描けない。
    """
    shrink = min(1.0, factor)
    try:
        pix = draw_for_print(pymupdf, page, matrix * pymupdf.Matrix(shrink, shrink))
        image = QtGui.QImage(pix.samples, pix.width, pix.height, pix.stride, QtGui.QImage.Format_RGB888).copy()
        # 縮めたページは、もう刷る大きさで描けている（端数のぶん、1 点大きいことがある）。その 1 点を合わせ直すと、
        # ページ全体の細い線と字が、ぼける。
        if factor > 1.0:
            image = image.scaled(width, height, QtCore.Qt.IgnoreAspectRatio, QtCore.Qt.SmoothTransformation)
        # メモリーが足りないと、Qt は何も言わずに空の画像を返す。そのまま刷ると白紙になる。
        if image.isNull():
            raise MemoryError(f"{width} x {height}")
    except MemoryError as exc:
        number = page.number + 1
        raise Refusal("pdf_refused_memory", f"Not enough memory to draw page {number}: {exc}", number) from exc
    return image


# 名前（キー）は、足すだけにして、変えない。更新のあいだ開いたままだった前の版の窓が、新しい版のこれを始めることがある。
def _read_payload() -> dict:
    raw = sys.stdin.read()
    if not raw:
        return {}
    return json.loads(raw)


def main() -> int:
    payload = _read_payload()
    file_path = payload.get("file_path", "")
    printer_name = payload.get("printer_name", "")
    copies = int(payload.get("copies", 1))
    duplex = payload.get("duplex", "")
    paper_size = payload.get("paper_size", "")
    page_start = int(payload.get("page_start", 0) or 0)
    page_end_raw = payload.get("page_end", None)
    pdf_scale_mode = str(payload.get("pdf_scale_mode", "fit") or "fit")
    try:
        pdf_scale_percent = int(payload.get("pdf_scale_percent", 100))
    except (TypeError, ValueError):
        pdf_scale_percent = 100
    pdf_auto_rotate = bool(payload.get("pdf_auto_rotate", False))
    pdf_center = bool(payload.get("pdf_center", True))

    if not file_path:
        print("File path is required", file=sys.stderr)
        return 2
    if not Path(file_path).exists():
        print("File not found", file=sys.stderr)
        return 2

    try:
        import pymupdf  # type: ignore
    except Exception:
        print("PyMuPDF is required", file=sys.stderr)
        return 3

    # 変数に持っておかないと QApplication がすぐ片付けられ、このあとの QPrinter・QPainter が使えなくなる。
    app = QtWidgets.QApplication([])  # noqa: F841
    doc = None
    painter = QtGui.QPainter()
    try:
        doc = pymupdf.open(file_path)
        if doc.page_count == 0:
            print("No pages in PDF", file=sys.stderr)
            return 4
        lost = first_lost_page(doc)
        if lost:
            raise Refusal("pdf_refused_damaged", f"The PDF is damaged: page {lost} is missing", lost)

        if page_end_raw is None:
            page_end = doc.page_count - 1
        else:
            page_end = int(page_end_raw)

        if page_start < 0:
            page_start = 0
        if page_end < 0:
            page_end = 0
        if page_end >= doc.page_count:
            page_end = doc.page_count - 1
        if page_start > page_end:
            print("Invalid page range", file=sys.stderr)
            return 6

        printer = QtPrintSupport.QPrinter(QtPrintSupport.QPrinter.HighResolution)
        printer.setDocName(Path(file_path).name)
        if printer_name and not select_printer(printer, printer_name):
            raise Refusal("pdf_refused_printer", f"Printer not found: {printer_name}")
        if copies > 0:
            printer.setCopyCount(copies)
        if duplex == "長辺とじ":
            printer.setDuplex(QtPrintSupport.QPrinter.DuplexLongSide)
        elif duplex == "短辺とじ":
            printer.setDuplex(QtPrintSupport.QPrinter.DuplexShortSide)
        else:
            printer.setDuplex(QtPrintSupport.QPrinter.DuplexNone)
        if not apply_qt_paper_size(printer, paper_size):
            raise Refusal("pdf_refused_paper", f"Paper size not available: {paper_size}")

        # Capture printable area in non-full-page mode (driver margins reflected).
        printer.setFullPage(False)
        printable_rect = printer.pageLayout().paintRectPixels(printer.resolution())
        if printable_rect.isNull():
            printable_rect = printer.pageRect(QtPrintSupport.QPrinter.DevicePixel)
        paper_rect = printer.paperRect(QtPrintSupport.QPrinter.DevicePixel)
        if printable_rect.isNull():
            printable_rect = paper_rect
        if paper_rect.isNull():
            paper_rect = printable_rect

        # Draw in full-page coordinates to avoid origin differences across drivers.
        printer.setFullPage(True)
        if not painter.begin(printer):
            raise Refusal("pdf_refused_start", f"Failed to initialize printer {printer_name}")

        dpi_raw = payload.get("dpi", None)
        try:
            target_dpi = int(dpi_raw) if dpi_raw is not None else 0
        except (TypeError, ValueError):
            target_dpi = 0
        if target_dpi <= 0:
            try:
                target_dpi = int(getattr(printer, "resolution")() or 0)
            except Exception:
                target_dpi = 0
        if target_dpi <= 0:
            target_dpi = 600
        scale = target_dpi / 72.0
        if pdf_scale_percent < 10:
            pdf_scale_percent = 10
        if pdf_scale_percent > 200:
            pdf_scale_percent = 200
        scale_percent = pdf_scale_percent / 100.0
        if pdf_scale_mode not in ("auto", "fit", "shrink", "none"):
            pdf_scale_mode = "auto"
        use_paper_rect = bool(payload.get("pdf_use_paper_rect", False))
        paper_rect = printer.paperRect(QtPrintSupport.QPrinter.DevicePixel)
        if paper_rect.isNull():
            paper_rect = printable_rect
        scale_rect = paper_rect if use_paper_rect else printable_rect
        safe_scale_rect = scale_rect
        if safe_scale_rect.width() > 2 and safe_scale_rect.height() > 2:
            safe_scale_rect = safe_scale_rect.adjusted(1, 1, -1, -1)
        for page_index in range(page_start, page_end + 1):
            if page_index > page_start:
                _next_sheet(printer, page_index + 1)
            page = doc.load_page(page_index)
            rotate = False
            if pdf_auto_rotate:
                page_rect = page.rect
                page_landscape = page_rect.width > page_rect.height
                target_landscape = safe_scale_rect.width() > safe_scale_rect.height()
                rotate = page_landscape != target_landscape
            matrix = pymupdf.Matrix(scale, scale)
            if rotate:
                matrix = matrix.prerotate(90)
            full_size = (page.rect * matrix).irect
            max_width = int(max(1, safe_scale_rect.width()))
            max_height = int(max(1, safe_scale_rect.height()))
            if pdf_center and paper_rect != scale_rect:
                center = paper_rect.center()
                left_space = center.x() - safe_scale_rect.left()
                right_space = safe_scale_rect.right() - center.x()
                top_space = center.y() - safe_scale_rect.top()
                bottom_space = safe_scale_rect.bottom() - center.y()
                if left_space > 0 and right_space > 0:
                    max_width = min(max_width, int(2 * min(left_space, right_space)))
                if top_space > 0 and bottom_space > 0:
                    max_height = min(max_height, int(2 * min(top_space, bottom_space)))
                if max_width <= 0:
                    max_width = int(max(1, safe_scale_rect.width()))
                if max_height <= 0:
                    max_height = int(max(1, safe_scale_rect.height()))
            base_factor = _scale_factor(pdf_scale_mode, full_size.width, full_size.height, max_width, max_height)
            final_factor = base_factor * scale_percent
            if pdf_scale_mode == "auto":
                max_factor = _scale_factor("fit", full_size.width, full_size.height, max_width, max_height)
                if final_factor > max_factor:
                    final_factor = max_factor
            scaled_w = max(1, int(full_size.width * final_factor))
            scaled_h = max(1, int(full_size.height * final_factor))
            scaled = _draw_page(pymupdf, page, matrix, final_factor, scaled_w, scaled_h)
            if pdf_center:
                if paper_rect != scale_rect:
                    center = paper_rect.center()
                    x = center.x() - (scaled.width() // 2)
                    y = center.y() - (scaled.height() // 2)
                else:
                    x = safe_scale_rect.x() + (safe_scale_rect.width() - scaled.width()) // 2
                    y = safe_scale_rect.y() + (safe_scale_rect.height() - scaled.height()) // 2
            else:
                x = safe_scale_rect.x()
                y = safe_scale_rect.y()
            painter.drawImage(QtCore.QPoint(x, y), scaled)
    except Exception as exc:
        print(str(exc) or "PDF print failed", file=sys.stderr)
        return 10
    finally:
        if painter.isActive():
            painter.end()
        if doc is not None:
            doc.close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
