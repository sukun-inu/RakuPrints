from __future__ import annotations

import gc

from app.app_context import AppContext
from app.backend.paper_utils import is_supported_name, normalize_name, size_key_from_points
from app.backend.printer_utils import get_default_printer_name, list_paper_sizes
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


def start_powerpoint(client):
    """PowerPoint を使い始める。(app, 元の DisplayAlerts) を返す。使い終わったら quit_powerpoint へ。

    PowerPoint は 1 つしか起動しないので、利用者が使っていれば、それを借りることになる。Visible には触らない。自分で
    起こしたものは、はじめから窓を出さない。利用者の窓は、隠してはいけない（隠そうとすると、断られることもある）。
    """
    app = client.DispatchEx("PowerPoint.Application")
    alerts = app.DisplayAlerts
    app.DisplayAlerts = 1  # ppAlertsNone（PowerPoint だけは True / False ではない）
    return app, alerts


def quit_powerpoint(app, alerts) -> bool:
    """使い終わった PowerPoint を終わらせる。窓か資料があれば利用者のものなので、元に戻すだけにして、False を返す。"""
    try:
        if app.Presentations.Count == 0 and not app.Visible:
            app.Quit()
            return True
        app.DisplayAlerts = alerts
    except Exception:
        pass
    return False


class PptBackend:
    def __init__(self, context: AppContext) -> None:
        self._context = context

    def print(self, job: PrintJob) -> None:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="PowerPoint", part="pywin32")) from exc

        pythoncom.CoInitialize()
        app = None
        presentation = None
        try:
            app, alerts = start_powerpoint(win32com.client)
            presentation = app.Presentations.Open(job.file_path, ReadOnly=True, WithWindow=False)
            printer_name = _resolve_printer_name(job)
            _assert_printer_paper_supported(printer_name, job.paper_size)
            if job.paper_size:
                target_key = normalize_name(job.paper_size)
                if target_key:
                    width_pt = float(presentation.PageSetup.SlideWidth)
                    height_pt = float(presentation.PageSetup.SlideHeight)
                    slide_key = size_key_from_points(width_pt, height_pt)
                    if slide_key and slide_key != target_key:
                        raise RuntimeError(t("error_paper_mismatch", app="PowerPoint"))
            # PowerPoint の app.ActivePrinter は読み取り専用。出る先は、資料の側の PrintOptions で選ぶ。
            if job.printer_name:
                presentation.PrintOptions.ActivePrinter = job.printer_name
            # 印刷が終わったかを聞く口も無い。裏で印刷させると、送り終わる前に Quit してしまう。
            presentation.PrintOptions.PrintInBackground = False
            presentation.PrintOut(Copies=job.copies)
        finally:
            # 閉じるときのエラーで、出た印刷を「失敗」にしたり、PowerPoint を残したりしない。
            if presentation is not None:
                try:
                    presentation.Close()
                except Exception:
                    pass
            if app is not None:
                quit_powerpoint(app, alerts)
            if presentation is not None:
                del presentation
            if app is not None:
                del app
            gc.collect()
            pythoncom.CoUninitialize()
