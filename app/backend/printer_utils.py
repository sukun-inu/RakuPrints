from __future__ import annotations

from typing import Iterator, List

import contextlib
import json
import mmap
import os
from pathlib import Path
import subprocess
import sys
import time
import uuid

import pywintypes
import win32api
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
_DC_COPIES, _DC_COLLATE = 18, 22  # 1 件で頼める部数と、1 部ずつそろえられるか

# Word と Excel の印刷のために、Windows の既定のプリンターを借りる（default_printer_lent_to）。
_LENT_MUTEX = "RakuPrintDefaultPrinter"  # 順番。らーく印刷を 2 つ開いていても、借りるのは 1 件ずつ
_LENT_NOTE = "RakuPrintDefaultPrinterNote"  # もう 1 つの窓からも見える控え。借りた窓が消えれば、これも消える
_LENT_NOTE_BYTES = 4096
_LENT_WAIT_MS = 60_000  # もう 1 つの窓が、1 件を終えるのを待つ長さ。止まった Word を、いつまでも待たない
_given_up = None  # 待ち切れなかった 1 件の印
_loan = ("", "")  # この窓が借りているあいだの、（元のプリンター, 選んだプリンター）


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
    """利用者の、いつものプリンター。らーく印刷が借りているあいだは、いまの既定ではなく、元のもの。"""
    _, usual, lent = _read_note()  # 先に読む。借りるときは、控えを書いてから変え、戻してから消す
    now = _windows_default_printer()
    return usual if any(_is_same(now, name) for name in lent) else now


def _windows_default_printer() -> str:
    """Windows の、いまの既定。末尾に W の付く関数は 300 倍遅く、ファイルを何千も足すと、そのあいだ固まる。"""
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


def sorts_copies(printer_name: str, copies: int) -> bool:
    """その部数を 1 件で頼んで、1 部ずつそろえて出してもらえるか。分からないプリンターには、任せない。"""
    with contextlib.suppress(Exception):
        ask = _require_win32print().DeviceCapabilities
        return ask(printer_name, "", _DC_COLLATE) == 1 and ask(printer_name, "", _DC_COPIES) >= copies
    return False


def excel_printer_names(printer_name: str) -> Iterator[str]:
    """Excel に伝えるときの、プリンターの書き方。受け取ってもらえそうな順に。

    たいていは「名前 on Ne01:」しか受け取らない。番号は、Windows が利用者ごとに付けていて、プリンターを足すと変わる。
    """
    number = win32api.GetProfileVal("Devices", printer_name, "").rpartition(",")[2]
    if number:
        yield f"{printer_name} on {number}"
    port = _real_port(printer_name)  # USB001 など。聞きに行くので、共有プリンターだと、何秒もかかる
    if port:
        yield f"{printer_name} on {port}"
    yield printer_name


def _real_port(printer_name: str) -> str:
    win32print = _require_win32print()
    handle = None
    try:
        handle = win32print.OpenPrinter(printer_name)
        return win32print.GetPrinter(handle, 2)["pPortName"].split(",")[0].strip()
    except Exception:
        return ""
    finally:
        if handle:
            win32print.ClosePrinter(handle)


def set_default_printer(printer_name: str) -> bool:
    """Windows の既定のプリンターを変える。そうなったと確かめられたときだけ、True を返す。"""
    if not printer_name:
        return False
    win32print = _require_win32print()
    if not _is_same(printer_name, _windows_default_printer()):  # 決め直すと、開いている窓の全部に、知らせが行く
        with contextlib.suppress(Exception):
            win32print.SetDefaultPrinter(printer_name)
    return _is_same(printer_name, _windows_default_printer())


@contextlib.contextmanager
def default_printer_lent_to(printer_name: str) -> Iterator[None]:
    """この中では、Windows の既定のプリンターを `printer_name` に変えてよい。出るときに、元のものへ戻す。

    戻さないと、このあと足すファイルも、ほかのアプリの印刷も、そちらへ出る。
    """
    global _loan
    with contextlib.ExitStack() as held:
        mine = held.enter_context(_my_turn())
        with contextlib.suppress(OSError):
            held.enter_context(mmap.mmap(-1, _LENT_NOTE_BYTES, _LENT_NOTE))  # 開いているあいだだけ、控えが残る
        turn, _, lent = _read_note()
        _loan = get_default_printer_name(), printer_name
        _write_note(uuid.uuid4().hex if mine else turn, _loan[0], [*lent, printer_name])
        try:
            yield
        finally:
            put_default_printer_back()
            _loan = ("", "")
            turn, usual, lent = _read_note()  # 待ち切れずに借りたときは、もう 1 つの窓が、まだ使っている
            with contextlib.suppress(ValueError):
                lent.remove(printer_name)
            _write_note(turn, usual, lent)


def remember_usual_printer() -> None:
    """借りたまま、変える直前にも呼ぶ。Word が起きるのを待つあいだに、利用者が、既定を選び直していることがある。"""
    global _loan
    turn, _, lent = _read_note()
    _loan = get_default_printer_name(), _loan[1]
    _write_note(turn, _loan[0], lent)


def put_default_printer_back() -> None:
    """借りていたら、元のものへ戻す。別のものになっていたら、だれかが決めたので、触らない。"""
    usual, chosen = _loan
    if _is_same(_windows_default_printer(), chosen):
        set_default_printer(_read_note()[1] or usual)  # もう 1 つの窓のほうが、新しいことを知っている


def _is_same(one: str, other: str) -> bool:
    return one.casefold() == other.casefold()  # Windows は、名前の大文字と小文字を区別しない


def _read_note() -> tuple[str, str, list[str]]:
    """（順番を持っている 1 件の印, 元のプリンター, いま借りているもの）。だれも借りていなければ、空。"""
    with contextlib.suppress(OSError, ValueError), mmap.mmap(-1, _LENT_NOTE_BYTES, _LENT_NOTE) as note:
        turn, usual, lent = json.loads(note[:].partition(b"\0")[0])
        return turn, usual, lent
    return "", "", []


def _write_note(turn: str, usual: str, lent: list[str]) -> None:
    # もう 1 つの窓が管理者の権限で動いていたり（OSError）、書ききれなかったり（ValueError）しても、印刷は止めない。
    with contextlib.suppress(OSError, ValueError), mmap.mmap(-1, _LENT_NOTE_BYTES, _LENT_NOTE) as note:
        note.write(json.dumps([turn, usual, lent]).encode() + b"\0")


@contextlib.contextmanager
def _my_turn() -> Iterator[bool]:
    """もう 1 つの窓の 1 件が終わるのを待つ。同時に借りると、どちらの書類も、あとから選んだプリンターへ出かねない。

    待ち切れなければ、順番が来ないまま（False）で進む。止まっているのかもしれない同じ 1 件を、2 度は待たない。
    """
    global _given_up
    mine = False
    with contextlib.suppress(pywintypes.error):  # 相手が管理者の権限で動いていると、触らせてもらえない
        turn = win32event.CreateMutex(None, False, _LENT_MUTEX)
        holder = _read_note()[0]
        wait_ms = 0 if holder == _given_up else _LENT_WAIT_MS
        mine = win32event.WaitForSingleObject(turn, wait_ms) != win32event.WAIT_TIMEOUT
        _given_up = None if mine else holder
    try:
        yield mine
    finally:
        if mine:
            win32event.ReleaseMutex(turn)
