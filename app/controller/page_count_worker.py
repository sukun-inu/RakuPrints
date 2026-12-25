from __future__ import annotations

import gc
from dataclasses import dataclass

from PySide6 import QtCore

from app.backend.excel_backend import pages_in_front, turn_sideways_if_better
from app.backend.office_utils import hand_over, quit_office
from app.backend.pdf_draw import one_at_a_time
from app.backend.ppt_backend import open_slides, quit_powerpoint, start_powerpoint
from app.model.print_job import FileType


@dataclass(frozen=True)
class PageCountRequest:
    job_id: str
    file_path: str
    file_type: FileType
    excel_sheets: list[str]
    revision: int
    turn_sheets: bool = False  # 「Excelの向き」が「自動で調整」


class PageCountWorker(QtCore.QThread):
    page_count_ready = QtCore.Signal(str, int, int)
    page_count_failed = QtCore.Signal(str, int)

    def __init__(self, requests: list[PageCountRequest]) -> None:
        super().__init__()
        self._requests = list(requests)

    def run(self) -> None:
        com_needed = any(req.file_type in (FileType.WORD, FileType.EXCEL, FileType.PPT) for req in self._requests)
        com_ready = False
        pythoncom = None
        win32 = None
        constants = None
        if com_needed:
            try:
                import pythoncom  # type: ignore
                import win32com.client  # type: ignore

                com_ready = True
            except Exception:
                com_ready = False

        if com_ready:
            pythoncom.CoInitialize()

        word_app = None
        excel_app = None
        ppt_app = None
        try:
            if com_ready:
                win32 = win32com.client
                constants = win32com.client.constants

            for req in self._requests:
                if self.isInterruptionRequested():
                    break
                try:
                    if req.file_type == FileType.PDF:
                        count = _count_pdf(req.file_path)
                    elif req.file_type == FileType.WORD:
                        if not com_ready:
                            raise RuntimeError("pywin32 is required.")
                        if word_app is None:
                            word_app = win32.DispatchEx("Word.Application")
                            word_app.Visible = False
                            if hasattr(word_app, "DisplayAlerts"):
                                word_app.DisplayAlerts = False
                        count = _count_word(req.file_path, word_app, constants)
                    elif req.file_type == FileType.EXCEL:
                        if not com_ready:
                            raise RuntimeError("pywin32 is required.")
                        if excel_app is None:
                            excel_app = win32.DispatchEx("Excel.Application")
                            excel_app.Visible = False
                            if hasattr(excel_app, "DisplayAlerts"):
                                excel_app.DisplayAlerts = False
                        count = _count_excel(req.file_path, excel_app, req.excel_sheets, req.turn_sheets)
                    elif req.file_type == FileType.PPT:
                        if not com_ready:
                            raise RuntimeError("pywin32 is required.")
                        if ppt_app is None:
                            ppt_app, ppt_alerts = start_powerpoint(win32)
                        count = _count_ppt(req.file_path, ppt_app)
                    else:
                        raise RuntimeError("Unsupported file type.")
                except Exception:
                    self.page_count_failed.emit(req.job_id, req.revision)
                else:
                    self.page_count_ready.emit(req.job_id, count, req.revision)
                # 落ちた Office に聞き続けると、残りが全部「-」になる。利用者の書類が入ってきたものは、すぐに渡す。
                # どちらも、次の 1 件は、起こし直して数える。
                word_app, excel_app = map(_if_ours, (word_app, excel_app))
                ppt_app = _if_alive(ppt_app)
        finally:
            if word_app is not None:
                quit_office(word_app)
                del word_app
            if excel_app is not None:
                quit_office(excel_app)
                del excel_app
            if ppt_app is not None:
                quit_powerpoint(ppt_app, ppt_alerts)
                try:
                    del ppt_app
                except Exception:
                    pass
            gc.collect()
            if com_ready:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass


def _if_alive(app):
    """まだ動いている Office なら、それを返す。落ちたものは、何を聞いてもエラーになる。"""
    try:
        if app is not None:
            app.Visible
    except Exception:
        return None
    return app


def _if_ours(app):
    """まだ動いていて、利用者の書類も入ってきていない Word か Excel なら、それを返す。"""
    try:
        if app is not None and not hand_over(app):
            return app
    except Exception:
        pass
    return None


@one_at_a_time
def _count_pdf(file_path: str) -> int:
    try:
        import pymupdf  # type: ignore
    except Exception as exc:
        raise RuntimeError("PyMuPDF is required.") from exc

    doc = None
    try:
        doc = pymupdf.open(file_path)
        page_count = int(getattr(doc, "page_count", 0) or 0)
    except Exception as exc:
        raise RuntimeError("Failed to read PDF.") from exc
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
    if page_count <= 0:
        raise RuntimeError("No pages found.")
    return page_count


def _count_word(file_path: str, app, constants) -> int:
    doc = None
    try:
        doc = app.Documents.Open(file_path, ReadOnly=True)
        statistic = getattr(constants, "wdStatisticPages", 2)
        count = int(doc.ComputeStatistics(statistic))
    except Exception as exc:
        raise RuntimeError("Failed to read Word document.") from exc
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
    if count <= 0:
        raise RuntimeError("No pages found.")
    return count


def _count_excel(file_path: str, app, sheet_names: list[str], turn_sheets: bool) -> int:
    workbook = None
    try:
        workbook = app.Workbooks.Open(file_path, ReadOnly=True)
        if sheet_names:
            sheets, total = sheet_names, 0
        else:
            # ブックまるごとの印刷で、紙に出るもの。隠したシートは出ない（-1 は xlSheetVisible）。グラフだけのシートは、
            # Worksheets には入っていないが、1 枚ずつ出る。
            sheets = [sheet.Name for sheet in workbook.Worksheets if sheet.Visible == -1]
            total = int(workbook.Charts.Count)
        for name in sheets:
            # アプリが閉じられた。シートの多いブックは、数え終えるまで待ってもらえず、Excel が残る。
            if QtCore.QThread.currentThread().isInterruptionRequested():
                raise RuntimeError("Stopped.")
            sheet = workbook.Worksheets(name)
            if turn_sheets:
                turn_sideways_if_better(sheet)
            count = _excel_sheet_pages(sheet)
            if count is None:
                raise RuntimeError("Failed to read Excel pages.")
            total += count
    except Exception as exc:
        raise RuntimeError("Failed to read Excel workbook.") from exc
    finally:
        if workbook is not None:
            try:
                workbook.Close(False)
            except Exception:
                pass
    if total <= 0:
        raise RuntimeError("No pages found.")
    return total


def _excel_sheet_pages(sheet) -> int | None:
    """紙に出る枚数。何も書いていないシートは 0（紙に出ない）。分からなければ None。"""
    try:
        sheet.DisplayPageBreaks = True
    except Exception:
        pass
    try:
        count = int(sheet.PageSetup.Pages.Count)
    except Exception:
        count = None  # 古い Excel。改ページの数から出す
    try:
        if count is None:
            return (int(sheet.HPageBreaks.Count) + 1) * (int(sheet.VPageBreaks.Count) + 1)
        # 0 のときの改ページの数は、でたらめ（5 枚のブックが、2 千万枚になる）。
        return count or pages_in_front(sheet)
    except Exception:
        return None


def _count_ppt(file_path: str, app) -> int:
    try:
        with open_slides(app, file_path) as presentation:
            count = int(presentation.Slides.Count)
    except Exception as exc:
        raise RuntimeError("Failed to read PowerPoint.") from exc
    if count <= 0:
        raise RuntimeError("No pages found.")
    return count
