from __future__ import annotations

import contextlib
import gc
import logging
import time

from app.app_context import AppContext
from app.backend.office_utils import quit_office
from app.backend.paper_utils import is_supported_name, normalize_name
from app.backend.printer_utils import (
    default_printer_lent_to,
    excel_printer_names,
    get_default_printer_name,
    list_paper_sizes,
    put_default_printer_back,
    remember_usual_printer,
    set_default_printer,
)
from app.i18n import t
from app.model.print_job import PrintJob

_LOG = logging.getLogger(__name__)
_PORTRAIT, _LANDSCAPE = 1, 2  # XlPageOrientation
# XlPaperSize の番号。win32com.client.constants から名前（xlPaperA4 など）で引けるのは、makepy を動かした PC だけ。
_PAPER_NUMBERS = {"A3": 8, "A4": 9, "A5": 11, "B4": 12, "B5": 13, "LETTER": 1, "LEGAL": 5}
# 用紙の番号のうち、どの紙のことか決まっているのは、ここまで（Windows の DMPAPER_LAST）。先は、プリンターごとに違う。
_LAST_KNOWN_PAPER = 118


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
        with default_printer_lent_to(job.printer_name):
            self._print(job)

    def _print(self, job: PrintJob) -> None:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="Excel", part="pywin32")) from exc

        pythoncom.CoInitialize()
        app = None
        workbook = None
        chosen_before = ""
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            workbook = app.Workbooks.Open(job.file_path, ReadOnly=True)
            printer_for_check = _resolve_printer_name(job)
            _assert_printer_paper_supported(printer_for_check, job.paper_size)
            with contextlib.suppress(Exception):
                chosen_before = app.ActivePrinter
            if job.printer_name and not _choose_printer(app, job.printer_name, chosen_before):
                # どう書いても断られた。名指ししないで印刷すると、Windows の既定のプリンターへ出る。
                _LOG.warning("Excel refused the printer %s (its own is %r)", job.printer_name, chosen_before)
                remember_usual_printer()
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
                    with _front_sheet_kept(workbook):
                        _apply_sheet_paper(sheet, paper_const)
                        if auto_orientation:
                            turn_sideways_if_better(sheet)
                        _apply_sheet_centering(sheet)
                    sheet.PrintOut(Copies=job.copies)
            else:
                with _front_sheet_kept(workbook):
                    for sheet in workbook.Worksheets:
                        _apply_sheet_paper(sheet, paper_const)
                        if auto_orientation:
                            turn_sideways_if_better(sheet)
                        _apply_sheet_centering(sheet)
                workbook.PrintOut(Copies=job.copies)
            _wait_for_print_queue(app)
        finally:
            put_default_printer_back()  # 閉じるところで止まっても、ほかのアプリの印刷は、いつものプリンターへ出る
            # 閉じるときのエラーで、出た印刷を「失敗」にしたり、見えない Excel を残したりしない。
            if workbook is not None:
                try:
                    workbook.Close(False)
                except Exception:
                    pass
            if app is not None:
                quit_office(app, printer=chosen_before)
            if workbook is not None:
                del workbook
            if app is not None:
                del app
            gc.collect()
            pythoncom.CoUninitialize()


def _choose_printer(app, printer_name: str, chosen_now: str) -> bool:
    """出す先を、Excel に伝える。どう書いても断られたら、False。"""
    for name in excel_printer_names(printer_name):
        if name == chosen_now:
            return True  # 選び直さない。そのたびに、Excel がプリンターへ聞きに行く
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
        # A4 の様式を、256（ユーザー設定）で保存する複合機がある（国の様式にもあった）。本当の大きさは、Excel からは
        # 聞けない。断ると、正しい書類が出せなくなるので、選んだ用紙で刷る。
        if current == paper_const or not 0 < current <= _LAST_KNOWN_PAPER:
            continue
        with _front_sheet_kept(workbook):
            blank = _gives_no_paper(sheet)
        if not blank:
            place = t("error_at_sheet", sheet=name)
            names = {number: paper for paper, number in _PAPER_NUMBERS.items()}
            if current in names:  # はがきなど、名前を知らない紙もある
                place += " " + t("error_paper_found", found=names[current], chosen=names[paper_const])
            raise RuntimeError(f"{t('error_paper_mismatch', app='Excel')} {place}")


def _gives_no_paper(sheet) -> bool:
    """何も書いていなくて、紙に出ないシートか。分からなければ、出るとみなす。

    昔の Excel で作ったブックには、使っていない Sheet2・Sheet3 が付いている。A3 の表のブックでも、それは A4 のまま。
    """
    with contextlib.suppress(Exception):
        return not (int(sheet.PageSetup.Pages.Count) or pages_in_front(sheet))
    return False


def _excel_paper_constant(name: str) -> int | None:
    return _PAPER_NUMBERS.get(normalize_name(name))


def _apply_sheet_paper(sheet, paper_const: int | None) -> None:
    if paper_const is None:
        return
    try:
        sheet.PageSetup.PaperSize = paper_const
    except Exception as exc:
        # A4 を自分の番号で持つプリンターだと、Excel は 9 番を断る。シートの用紙は確かめてあるので、そのまま刷る。
        _LOG.warning("Excel refused the paper %s: %s", paper_const, exc)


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
            cells = sheet.Range(area)
            # 列ごと（A:N など）か、行ごと（1:300 など）選んである。出るのは、書いてあるところまで。
            if cells.Rows.Count == sheet.Rows.Count or cells.Columns.Count == sheet.Columns.Count:
                cells = sheet.Application.Intersect(cells, sheet.UsedRange) or cells
            return cells
    except Exception:
        pass
    return sheet.UsedRange


def turn_sideways_if_better(sheet) -> bool:
    """縦向きのままだと右の列が別の紙に分かれる、横長の表だけを、横向きにする。したら True。

    ほかは、ファイルの向きのまま。形だけを見て決めると、縦向きに作ってある様式が、横向きの紙の上のほうに小さく出る。
    印刷・印刷の前の確認・一覧の枚数が、同じこの関数で決める。違うと、見せたものと違う紙が出る。（確認と一覧は、
    Windows の既定のプリンターで数える。用紙の種類が違うプリンターへ刷るときは、まれに違う）
    """
    try:
        setup, area = sheet.PageSetup, printed_range(sheet)
        if setup.Orientation != _PORTRAIT or float(area.Width) <= float(area.Height) * 1.05:
            return False
        pages, across = _spread(sheet)
        if pages < 2:  # 1 枚に入っているか、数えられなかった。変えて数え直すと、1 シートに 1 秒近くかかる
            return False
        setup.Orientation = _LANDSCAPE
        pages_sideways, across_sideways = _spread(sheet)
        # 枚数が減るか、同じ枚数でも、分かれる列が減るとき。
        if 0 < pages_sideways < pages or (pages_sideways == pages and 0 < across_sideways < across):
            return True
        setup.Orientation = _PORTRAIT
    except Exception:
        pass  # 設定を読ませない・変えさせないシートも、ファイルの向きで印刷する
    return False


def _spread(sheet) -> tuple[int, int]:
    """いまの向きで何枚になり、横に何枚並ぶか。分からないものは 0（Excel が、でたらめな数を答えることがある）。"""
    pages = across = 0
    with contextlib.suppress(Exception):
        pages = int(sheet.PageSetup.Pages.Count) or pages_in_front(sheet)
        across = int(sheet.VPageBreaks.Count) + 1
    return pages, across if across <= pages else 0


def pages_in_front(sheet) -> int:
    """0 枚と答えたシートを前に出して、もう 1 度聞く。何も書いていないシートなら、0 のまま。

    「ページ レイアウト」の表示で保存したブックは、前に出ていないシートを、書いてあっても 0 枚と答える。
    """
    _bring_to_front(sheet)
    return int(sheet.PageSetup.Pages.Count)


def _bring_to_front(sheet) -> None:
    app = sheet.Application
    events = app.EnableEvents
    app.EnableEvents = False  # 前に出すと動くマクロが窓を出すと、見えないまま返事を待って、止まる
    try:
        sheet.Activate()
    finally:
        app.EnableEvents = events


@contextlib.contextmanager
def _front_sheet_kept(workbook):
    """数えるために前に出したシートを、元に戻す。

    印刷の前に動くマクロには、「いま前に出ているシート」へ日付などを書くものがある。空のシートが前に残っていると、そこへ
    書いて、様式のほうは空欄のまま出る。
    """
    front = None
    with contextlib.suppress(Exception):
        front = workbook.ActiveSheet
    yield
    if front is None:
        return
    # 動いていなければ、触らない。同じ Excel で別のブックを使っている人の前へ、印刷中のブックが出かねない。
    with contextlib.suppress(Exception):
        if workbook.ActiveSheet.Name != front.Name:
            _bring_to_front(front)
