from __future__ import annotations

from typing import Iterator, List

import contextlib
import json
import os
from pathlib import Path
import subprocess
import sys
import time

import pywintypes
import win32event

from app.i18n import t


def _require_win32print():
    try:
        import win32print  # type: ignore
    except Exception as exc:
        raise RuntimeError(t("error_needs_part", app="Windows", part="pywin32")) from exc
    return win32print


_CACHE_TTL_SECONDS = 60 * 60
_CACHE_FILE_NAME = "printer_paper_cache.json"
_DC_PAPERNAMES = 16  # win32con.DC_PAPERNAMES（win32print には無い）
_LENT_MUTEX = "RakuPrintDefaultPrinter"  # 既定のプリンターを借りているあいだ、立てておく目印
_LENT_WAIT_MS = 60_000  # もう 1 つのらーく印刷が、1 件を終えるのを待つ長さ。止まった Word を、いつまでも待たない


def _get_cache_path() -> Path:
    if getattr(sys, "frozen", False):
        base = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local")) / "RakuPrint"
    else:
        base = Path(__file__).resolve().parents[1]
    config_dir = base / "config"
    config_dir.mkdir(parents=True, exist_ok=True)
    return config_dir / _CACHE_FILE_NAME


def _load_paper_cache() -> dict:
    path = _get_cache_path()
    if not path.exists():
        return {}
    try:
        with path.open("r", encoding="utf-8") as handle:
            data = json.loads(handle.read())
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_paper_cache(data: dict) -> None:
    path = _get_cache_path()
    try:
        with path.open("w", encoding="utf-8") as handle:
            handle.write(json.dumps(data, indent=2))
    except Exception:
        return


def list_printers() -> List[str]:
    win32print = _require_win32print()
    flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
    printers = win32print.EnumPrinters(flags)
    names = [printer[2] for printer in printers]
    return sorted(names)


def get_default_printer_name() -> str:
    win32print = _require_win32print()
    try:
        return win32print.GetDefaultPrinter()
    except Exception:
        return ""


def open_printer_properties(printer_name: str) -> None:
    if not printer_name:
        raise RuntimeError(t("error_printer_missing"))
    cmd = ["rundll32.exe", "printui.dll,PrintUIEntry", "/p", "/n", printer_name]
    creationflags = 0
    if hasattr(subprocess, "CREATE_NO_WINDOW"):
        creationflags = subprocess.CREATE_NO_WINDOW
    subprocess.Popen(cmd, creationflags=creationflags)


def list_paper_sizes(printer_name: str) -> list[str]:
    if not printer_name:
        return []
    cache = _load_paper_cache()
    entry = cache.get(printer_name) if isinstance(cache, dict) else None
    cached_sizes = None
    cached_ts = None
    if isinstance(entry, dict):
        cached_sizes = entry.get("sizes")
        cached_ts = entry.get("timestamp")
    now = time.time()
    if isinstance(cached_sizes, list) and isinstance(cached_ts, (int, float)):
        if now - cached_ts < _CACHE_TTL_SECONDS:
            return cached_sizes

    try:
        win32print = _require_win32print()
        # ポートに None を渡すと pywin32 が断る。空なら、プリンターの名前だけで Windows が探す。
        names = win32print.DeviceCapabilities(printer_name, "", _DC_PAPERNAMES)
        if not names:
            return cached_sizes or []
        cleaned = [name.strip() for name in names if name and str(name).strip()]
        sizes = sorted(set(cleaned))
        cache[printer_name] = {"timestamp": now, "sizes": sizes}
        _save_paper_cache(cache)
        return sizes
    except Exception:
        return cached_sizes or []


def resolve_excel_printer_name(printer_name: str) -> str:
    if not printer_name:
        return ""
    if " on " in printer_name:
        return printer_name
    win32print = _require_win32print()
    handle = None
    try:
        handle = win32print.OpenPrinter(printer_name)
        info = win32print.GetPrinter(handle, 2)
        port = info.get("pPortName", "") if info else ""
        if port:
            port = port.split(",")[0].strip()
            return f"{printer_name} on {port}"
    except Exception:
        return printer_name
    finally:
        if handle:
            win32print.ClosePrinter(handle)
    return printer_name


def set_default_printer(printer_name: str) -> bool:
    if not printer_name:
        return False
    win32print = _require_win32print()
    try:
        win32print.SetDefaultPrinter(printer_name)
        return True
    except Exception:
        if " on " in printer_name:
            base = printer_name.split(" on ")[0].strip()
            if base:
                try:
                    win32print.SetDefaultPrinter(base)
                    return True
                except Exception:
                    return False
        return False


@contextlib.contextmanager
def default_printer_lent_to(printer_name: str) -> Iterator[None]:
    """Windows の既定のプリンターが、しばらく `printer_name` になる。出るときに、元のものへ戻す。

    戻さないと、このあと足すファイルも、ほかのアプリの印刷も、そちらへ出る。別のものになっていたら、だれかが決めたので、
    触らない。
    """
    with _one_borrower_at_a_time():
        before = get_default_printer_name()
        try:
            yield
        finally:
            now = get_default_printer_name()
            if now != before and now in (printer_name, printer_name.split(" on ")[0]):
                set_default_printer(before)


@contextlib.contextmanager
def _one_borrower_at_a_time() -> Iterator[None]:
    """らーく印刷を 2 つ開いて同時に印刷すると、相手が借りているものを「元のもの」と覚えて、それに戻してしまう。"""
    mine = False
    with contextlib.suppress(pywintypes.error):  # 相手が管理者の権限で動いていると、触らせてもらえない
        turn = win32event.CreateMutex(None, False, _LENT_MUTEX)
        mine = win32event.WaitForSingleObject(turn, _LENT_WAIT_MS) != win32event.WAIT_TIMEOUT
    try:
        yield
    finally:
        if mine:
            win32event.ReleaseMutex(turn)
