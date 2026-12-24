from __future__ import annotations

import contextlib
import gc
import time

from app.app_context import AppContext
from app.backend.office_utils import quit_office
from app.backend.paper_utils import is_supported_name, normalize_name
from app.backend.printer_utils import default_printer_lent_to, get_default_printer_name, list_paper_sizes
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


class WordBackend:
    def __init__(self, context: AppContext) -> None:
        self._context = context

    def print(self, job: PrintJob) -> None:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="Word", part="pywin32")) from exc

        pythoncom.CoInitialize()
        app = None
        doc = None
        default_printer = contextlib.ExitStack()
        try:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            doc = app.Documents.Open(job.file_path, ReadOnly=True)
            printer_name = _resolve_printer_name(job)
            _assert_printer_paper_supported(printer_name, job.paper_size)
            if job.printer_name:
                # Word でプリンターを選ぶと、Windows の既定のプリンターまで、それに変わる。
                default_printer.enter_context(default_printer_lent_to(job.printer_name))
                app.ActivePrinter = job.printer_name
            paper_const = _word_paper_constant(job.paper_size)
            if paper_const is not None:
                doc_const = doc.PageSetup.PaperSize
                if doc_const != paper_const:
                    raise RuntimeError(t("error_paper_mismatch", app="Word"))
                doc.PageSetup.PaperSize = paper_const
            _apply_word_centering(doc)
            doc.PrintOut(Copies=job.copies, Background=False)
            _wait_for_print_queue(app)
        finally:
            default_printer.close()
            # 閉じるときのエラーで、出た印刷を「失敗」にしたり、見えない Word を残したりしない。
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if app is not None and not quit_office(app):
                # 利用者に渡した Word に、この印刷のプリンターを残さない。
                with contextlib.suppress(Exception):
                    app.ActivePrinter = get_default_printer_name()
            if doc is not None:
                del doc
            if app is not None:
                del app
            gc.collect()
            pythoncom.CoUninitialize()


def _wait_for_print_queue(app) -> None:
    if hasattr(app, "BackgroundPrintingStatus"):
        for _ in range(300):
            if app.BackgroundPrintingStatus == 0:
                break
            time.sleep(0.1)


def _word_paper_constant(name: str) -> int | None:
    # WdPaperSize の番号。win32com.client.constants から名前（wdPaperA4 など）で引けるのは、makepy を動かした PC だけ。
    numbers = {"A3": 6, "A4": 7, "A5": 9, "B4": 10, "B5": 11, "LETTER": 2, "LEGAL": 4}
    return numbers.get(normalize_name(name))


def _apply_word_centering(doc) -> None:
    try:
        page_setup = doc.PageSetup
    except Exception:
        return

    try:
        page_setup.MirrorMargins = False
    except Exception:
        pass

    try:
        left = float(page_setup.LeftMargin)
        right = float(page_setup.RightMargin)
    except Exception:
        return

    if abs(left - right) < 0.01:
        return

    avg = (left + right) / 2
    try:
        page_setup.LeftMargin = avg
        page_setup.RightMargin = avg
    except Exception:
        pass
