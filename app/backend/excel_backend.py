from __future__ import annotations

import contextlib
import gc
import time

from app.app_context import AppContext
from app.backend.office_utils import quit_office
from app.backend.paper_utils import is_supported_name, normalize_name
from app.backend.printer_utils import (
    default_printer_lent_to,
    get_default_printer_name,
    list_paper_sizes,
    resolve_excel_printer_name,
    set_default_printer,
)
from app.i18n import t
from app.model.print_job import PrintJob


def _resolve_printer_name(job: PrintJob) -> str:
    if job.printer_name:
        return job.printer_name
    try:
        return get_default_printer_name()
    except Exception:
        return ""


def _assert_printer_paper_supported(printer_name: str, paper_size: str) -> None:
    if not printer_name or not paper_size:
        return
    try:
        sizes = list_paper_sizes(printer_name)
    except Exception:
        return
    if sizes and not is_supported_name(paper_size, sizes):
        raise RuntimeError(t("error_paper_unsupported"))


class ExcelBackend:
    def __init__(self, context: AppContext) -> None:
        self._context = context

    def list_sheets(self, file_path: str) -> list[str]:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="Excel", part="pywin32")) from exc

        pythoncom.CoInitialize()
        app = None
        workbook = None
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            workbook = app.Workbooks.Open(file_path, ReadOnly=True)
            # 隠したシートは出さない（-1 は xlSheetVisible）。選ぶ画面では、はじめから全部にチェックが付く。
            sheets = [sheet.Name for sheet in workbook.Worksheets if sheet.Visible == -1]
            return sheets
        finally:
            if workbook is not None:
                try:
                    workbook.Close(False)
                except Exception:
                    pass
            if app is not None:
                quit_office(app, patience=2)  # このあいだ、画面が止まる
            if workbook is not None:
                del workbook
            if app is not None:
                del app
            gc.collect()
            pythoncom.CoUninitialize()

    def print(self, job: PrintJob) -> None:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="Excel", part="pywin32")) from exc

        pythoncom.CoInitialize()
        app = None
        workbook = None
        default_printer = contextlib.ExitStack()
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            workbook = app.Workbooks.Open(job.file_path, ReadOnly=True)
            printer_for_check = _resolve_printer_name(job)
            _assert_printer_paper_supported(printer_for_check, job.paper_size)
            # Excel は、名前を断ることがある。既定のプリンターでよければ、名指しせずに済ませる。
            use_default = self._context.settings.use_default_printer
            if job.printer_name and not (use_default and job.printer_name == get_default_printer_name()):
                if not _choose_printer(app, job.printer_name):
                    default_printer.enter_context(default_printer_lent_to(job.printer_name))
                    if not set_default_printer(job.printer_name):
                        raise RuntimeError(t("pdf_refused_printer", printer=job.printer_name))
            paper_const = _excel_paper_constant(job.paper_size)
            _assert_excel_paper_matches(workbook, job.excel_sheets, paper_const)
            auto_mode = self._context.settings.excel_orientation_mode
            auto_orientation = auto_mode == "auto" or (auto_mode == "ask" and job.excel_auto_orientation)
            if job.excel_sheets:
                # 先に全部そろえる。印刷しながら探すと、無いシートに着く前の分だけ紙に出て、やり直すと二重になる。
                sheets = [_find_sheet(workbook, name) for name in job.excel_sheets]
                for sheet in sheets:
                    if paper_const is not None:
                        sheet.PageSetup.PaperSize = paper_const
                    if auto_orientation:
                        sheet.PageSetup.Orientation = _suggest_sheet_orientation(sheet, win32com.client.constants)
                    _apply_sheet_centering(sheet)
                    sheet.PrintOut(Copies=job.copies)
            else:
                for sheet in workbook.Worksheets:
                    if paper_const is not None:
                        sheet.PageSetup.PaperSize = paper_const
                    if auto_orientation:
                        sheet.PageSetup.Orientation = _suggest_sheet_orientation(sheet, win32com.client.constants)
                    _apply_sheet_centering(sheet)
                workbook.PrintOut(Copies=job.copies)
            _wait_for_print_queue(app)
        finally:
            default_printer.close()
            # 閉じるときのエラーで、出た印刷を「失敗」にしたり、見えない Excel を残したりしない。
            if workbook is not None:
                try:
                    workbook.Close(False)
                except Exception:
                    pass
            if app is not None and not quit_office(app):
                # 利用者に渡した Excel に、この印刷のプリンターを残さない。
                _choose_printer(app, get_default_printer_name())
            if workbook is not None:
                del workbook
            if app is not None:
                del app
            gc.collect()
            pythoncom.CoUninitialize()


def _choose_printer(app, printer_name: str) -> bool:
    """出す先を、Excel に名前で伝える。「名前 on ポート」の形しか受け取らないことも、名前だけがよいこともある。"""
    for name in (resolve_excel_printer_name(printer_name), printer_name):
        with contextlib.suppress(Exception):
            app.ActivePrinter = name
            return True
    return False


def _wait_for_print_queue(app) -> None:
    if hasattr(app, "BackgroundPrintingStatus"):
        for _ in range(300):
            if app.BackgroundPrintingStatus == 0:
                break
            time.sleep(0.1)


def _find_sheet(workbook, name: str):
    try:
        return workbook.Worksheets(name)
    except Exception as exc:
        raise RuntimeError(t("error_sheet_missing", sheet=name)) from exc


def _assert_excel_paper_matches(workbook, sheet_names: list[str], paper_const: int | None) -> None:
    if paper_const is None:
        return
    # 隠したシートは紙に出ない。その用紙が違うと断られても、利用者には見えず、直しようがない。
    sheets = sheet_names or [sheet.Name for sheet in workbook.Worksheets if sheet.Visible == -1]
    for name in sheets:
        sheet = _find_sheet(workbook, name)
        try:
            current = int(sheet.PageSetup.PaperSize)
        except Exception as exc:
            raise RuntimeError(t("error_excel_paper")) from exc
        if current != paper_const:
            raise RuntimeError(f"{t('error_paper_mismatch', app='Excel')} {t('error_at_sheet', sheet=name)}")


def _excel_paper_constant(name: str) -> int | None:
    # XlPaperSize の番号。win32com.client.constants から名前（xlPaperA4 など）で引けるのは、makepy を動かした PC だけ。
    numbers = {"A3": 8, "A4": 9, "A5": 11, "B4": 12, "B5": 13, "LETTER": 1, "LEGAL": 5}
    return numbers.get(normalize_name(name))


def _apply_sheet_centering(sheet) -> None:
    try:
        sheet.PageSetup.CenterHorizontally = True
    except Exception:
        pass
    try:
        sheet.PageSetup.CenterVertically = True
    except Exception:
        pass


def printed_range(sheet):
    """紙に出る範囲。印刷範囲が決めてあれば、そこだけ。"""
    try:
        area = sheet.PageSetup.PrintArea
        if area:
            return sheet.Range(area)
    except Exception:
        pass
    return sheet.UsedRange


def _suggest_sheet_orientation(sheet, constants) -> int:
    used = printed_range(sheet)
    width = float(used.Width)
    height = float(used.Height)
    if width > height * 1.05:
        return getattr(constants, "xlLandscape", 2)
    return getattr(constants, "xlPortrait", 1)
