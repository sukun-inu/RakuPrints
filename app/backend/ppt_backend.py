from __future__ import annotations

import contextlib
import gc
import logging
import shutil
import tempfile
import threading

from app.app_context import AppContext
from app.backend.paper_utils import is_supported_name, normalize_name, size_key_from_points
from app.backend.printer_utils import get_default_printer_name, list_paper_sizes
from app.i18n import t
from app.model.print_job import PrintJob

_LOG = logging.getLogger(__name__)
_in_use = threading.RLock()

# 資料には、前に刷ったときの選び方が残っている。配布資料や一部のスライドだけで出ると、一覧の枚数ともプレビューとも違う。
# 用紙に合わせないと、16:9 のスライドは、A4 の左右が 2 センチずつ切れる（PowerPoint の画面では、もともと合わせてある）。
_PRINT_OPTIONS = {
    "OutputType": 1,  # ppPrintOutputSlides
    "RangeType": 1,  # ppPrintAll
    "PrintHiddenSlides": True,  # 一覧の枚数にも入れている。PowerPoint の画面から刷っても、ふつうは出る
    "FitToPage": True,
}


def _has_comments(presentation) -> bool:
    try:
        return any(slide.Comments.Count for slide in presentation.Slides)
    except Exception:
        return True  # 分からないときは、出さないほうへ。配ったあとでは、取り返せない


def _print_options(presentation) -> dict:
    """スライドだけを、1 枚に 1 つずつ、全部出す頼み方。

    コメントの付いた資料は、何も言わないと、コメントだけの紙も出る。社内のメモが、客に配る束に混ざる。
    付いていない資料では、この設定に触らない。古い PowerPoint では、手書きの線まで消えるおそれがある。
    """
    return {**_PRINT_OPTIONS, "PrintComments": False} if _has_comments(presentation) else _PRINT_OPTIONS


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


@contextlib.contextmanager
def open_slides(app, file_path: str):
    """資料を、窓を出さずに開いて貸す。終わったら閉じる。

    Microsoft 365 の PowerPoint は、開いてある資料をもう一度開くと、2 つ目ではなく、その資料をそのまま渡してくる。
    閉じると、利用者の打ちかけが、保存するかも聞かれずに消える。窓のあるもの（利用者のもの）には触らず、保存してある
    中身の写しを開く。このアプリの別の仕事（ページ数やプレビュー）が開いているものも、同じように渡される。使っている
    あいだに閉じられないように、1 つずつ開く。
    """
    with _in_use, contextlib.ExitStack() as afterwards:
        ours = None
        try:
            presentation = app.Presentations.Open(file_path, ReadOnly=True, WithWindow=False)
            if presentation.Windows.Count > 0:
                folder = tempfile.TemporaryDirectory(prefix="raku_slides_", ignore_cleanup_errors=True)
                copy = shutil.copy(file_path, afterwards.enter_context(folder))
                presentation = app.Presentations.Open(copy, ReadOnly=True, WithWindow=False)
            ours = presentation
            yield ours
        finally:
            # 閉じるときのエラーで、出た印刷を「失敗」にしたり、PowerPoint を残したりしない。
            if ours is not None:
                with contextlib.suppress(Exception):
                    ours.Close()
            ours = presentation = app = None  # COM を片付ける前に、手を放しておく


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
        try:
            app, alerts = start_powerpoint(win32com.client)
            with open_slides(app, job.file_path) as presentation:
                printer_name = _resolve_printer_name(job)
                _assert_printer_paper_supported(printer_name, job.paper_size)
                if job.paper_size:
                    target_key = normalize_name(job.paper_size)
                    if target_key:
                        width_pt = float(presentation.PageSetup.SlideWidth)
                        height_pt = float(presentation.PageSetup.SlideHeight)
                        slide_key = size_key_from_points(width_pt, height_pt)
                        if slide_key and slide_key != target_key:
                            place = t("error_paper_found", found=slide_key, chosen=target_key)
                            raise RuntimeError(f"{t('error_paper_mismatch', app='PowerPoint')} {place}")
                # PowerPoint の app.ActivePrinter は読み取り専用。出る先は、資料の側の PrintOptions で選ぶ。
                if job.printer_name:
                    presentation.PrintOptions.ActivePrinter = job.printer_name
                for name, value in _print_options(presentation).items():
                    try:
                        setattr(presentation.PrintOptions, name, value)
                    except Exception as exc:  # 1 つ断られても、刷るのはやめない
                        _LOG.warning("PowerPoint refused %s: %s", name, exc)
                # 印刷が終わったかを聞く口も無い。裏で印刷させると、送り終わる前に Quit してしまう。
                presentation.PrintOptions.PrintInBackground = False
                presentation.PrintOut(Copies=job.copies)
        finally:
            if app is not None:
                quit_powerpoint(app, alerts)
            presentation = app = None
            gc.collect()
            pythoncom.CoUninitialize()
