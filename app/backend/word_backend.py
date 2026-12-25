from __future__ import annotations

import gc
import time

from app.app_context import AppContext
from app.backend.office_utils import quit_office
from app.backend.paper_utils import (
    is_supported_name,
    normalize_name,
    size_key_from_points,
    size_text_from_points,
)
from app.backend.printer_utils import (
    default_printer_lent_to,
    get_default_printer_name,
    list_paper_sizes,
    put_default_printer_back,
    remember_usual_printer,
)
from app.i18n import t
from app.model.print_job import PrintJob


def _resolve_printer_name(job: PrintJob) -> str:
    return job.printer_name or _usual_printer()


def _usual_printer() -> str:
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
        with default_printer_lent_to(job.printer_name):  # Word で選ぶと、Windows の既定のプリンターまで変わる
            self._print(job)

    def _print(self, job: PrintJob) -> None:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="Word", part="pywin32")) from exc

        pythoncom.CoInitialize()
        app = None
        doc = None
        try:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            doc = app.Documents.Open(job.file_path, ReadOnly=True)
            printer_name = _resolve_printer_name(job)
            _assert_printer_paper_supported(printer_name, job.paper_size)
            if job.printer_name:
                remember_usual_printer()
                app.ActivePrinter = job.printer_name
            _assert_word_paper_matches(doc, job.paper_size)
            _apply_word_centering(doc)
            doc.PrintOut(Copies=job.copies, Background=False)
            _wait_for_print_queue(app)
        finally:
            put_default_printer_back()  # 閉じるところで止まっても、ほかのアプリの印刷は、いつものプリンターへ出る
            # 閉じるときのエラーで、出た印刷を「失敗」にしたり、見えない Word を残したりしない。
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
            if app is not None:
                quit_office(app, printer=_usual_printer())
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


def _assert_word_paper_matches(doc, name: str) -> None:
    """選んだ用紙と大きさの違う書類は、刷らずに断る。

    Word の番号（PageSetup.PaperSize）では比べない。日本の B4（257 x 364 mm）の書類を、Word は B4 ではなく
    「ユーザー設定」と答える（国の様式で確かめた）ので、B4 を選んだ人の、B4 の書類を断ってしまう。
    """
    wanted = normalize_name(name)
    if not wanted:
        return

    def size_of(part) -> tuple[float, float]:
        page = part.PageSetup
        return page.PageWidth, page.PageHeight

    # 先に、書類まるごとに聞く。差し込み印刷でまとめた書類には、何百も章がある。1 章に 30 ミリ秒ほどかかるので、
    # 1 章ずつ聞くと、何秒も待たせる。縦のページと横のページが交ざっていると、まるごとでは、答えてくれない。
    if size_key_from_points(*size_of(doc)) == wanted:
        return
    for size in map(size_of, doc.Sections):
        if size_key_from_points(*size) != wanted:
            # 見つけた大きさも言う。レターで作った書類は、画面では A4 と見分けがつかない。
            place = t("error_paper_found", found=size_text_from_points(*size), chosen=wanted)
            raise RuntimeError(f"{t('error_paper_mismatch', app='Word')} {place}")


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
