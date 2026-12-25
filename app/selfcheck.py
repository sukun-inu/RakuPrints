"""インストールした exe が、このパソコンで動くかを自分で確かめる（`RakuPrint.exe --self-check 結果.json`）。

**なぜ要るか。** PyInstaller で固めた exe は、ソースから動かすと通るのに、固めたときだけ壊れることがある（部品の
入れ忘れ・DLL や Qt のプラグインの欠け）。画面だけの exe（console=False）は、そのとき何も出さずに終わるか、エラーの
窓を出したまま止まるので、外からは理由が分からない。ここで、部品を 1 つずつ使ってみて、結果を JSON に書く。

CI（.github/workflows/build.yml → scripts/smoke-test.ps1）が、本物のインストーラーで入れた exe に対して毎回動かす。
利用者のパソコンで「起動しない」と言われたときにも、同じコマンドで原因を絞れる。

利用者の設定・ログには触らない（書き込み先を、一時フォルダーへ移してから始める）。印刷もしない。
"""

from __future__ import annotations

import importlib
import json
import os
import pkgutil
import platform
import re
import sys
import tempfile
import traceback
from pathlib import Path
from typing import Callable

from app.version import __version__


def check_modules() -> str:
    """app の下の全部のモジュールが読み込めること（部品の入れ忘れは、まずここで出る）。"""
    import app

    names = [info.name for info in pkgutil.walk_packages(app.__path__, prefix="app.")]
    # 固めた exe の中を数えられていないと、0 個のまま「全部読めた」になる。
    if len(names) < 20:
        raise RuntimeError(f"only {len(names)} modules found under app")
    for name in names:
        importlib.import_module(name)
    return f"{len(names)} modules"


def check_pdf_engine() -> str:
    """PyMuPDF で PDF を作って描けること。"""
    import pymupdf  # type: ignore

    with pymupdf.open() as doc:
        doc.new_page(width=200, height=200).draw_rect(pymupdf.Rect(50, 50, 150, 150), fill=(0, 0, 0))
        data = doc.tobytes()
    with pymupdf.open(stream=data, filetype="pdf") as doc:
        pix = doc.load_page(0).get_pixmap(alpha=False)
    if pix.pixel(100, 100) != (0, 0, 0) or pix.pixel(5, 5) != (255, 255, 255):
        raise RuntimeError("the rendered page does not look like the source")
    return f"PyMuPDF {pymupdf.VersionBind}"


def check_printing_api() -> str:
    """Windows の印刷の窓口（win32print）に聞けること。プリンターが 1 台も無いのは異常ではない。"""
    from app.backend.printer_utils import list_printers

    return f"{len(list_printers())} printers"


def check_office_automation() -> str:
    """Office を呼び出す部品（COM）が使えること。Office が入っているかは見ない。"""
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    pythoncom.CoInitialize()
    try:
        # どの Windows にもある COM の部品で、呼び出しの道が通っていることを確かめる。
        shell = win32com.client.Dispatch("WScript.Shell")
        if not shell.ExpandEnvironmentStrings("%SystemRoot%"):
            raise RuntimeError("COM returned nothing")
        del shell
    finally:
        pythoncom.CoUninitialize()
    return "COM is available"


def check_updates() -> str:
    """更新の通信に使う Windows の部品（WinHTTP）を呼べて、偽の更新の情報を断ること。

    ここが壊れた版を配ると、その版を入れた人には、直した版をもう届けられない。
    """
    from app import update_keys, updates
    from app.net import winhttp
    from app.net.client import AGENT, Client
    from app.update_problem import UpdateProblem
    from app.update_signature import seal

    class Forged(updates.GitHubSource):
        def manifest(self, client: Client) -> bytes:
            return seal(b"{}", bytes(512))

    winhttp.Session(AGENT, winhttp.WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY).close()
    try:
        updates.published_update(Forged(), Client())
    except UpdateProblem as problem:
        if problem.kind != "untrusted":
            raise
    else:
        raise RuntimeError("a forged update was accepted")
    return f"{len(update_keys.PUBLIC_KEYS)} public keys"


def check_release_notes() -> str:
    """同梱のリリースノートに、この版のものがあること。"""
    from app.ui.release_notes_dialog import load_notes

    versions = [note.version for note in load_notes()]
    if __version__ not in versions:
        raise RuntimeError(f"no release notes for {__version__}")
    return f"{len(versions)} versions"


def check_licenses() -> str:
    """部品の全部に、ライセンスの文が付いていること。文を付けて渡すのが、どの部品でも、配ってよい条件になっている。"""
    from app import licenses

    parts = licenses.load()
    for part in parts:
        part.version()
        for name in part.texts:
            licenses.read_text(name)
    return f"{len(parts)} parts"


def _picture_is_drawn(name: str) -> bool:
    from PySide6 import QtGui

    image = QtGui.QIcon(name).pixmap(12, 12).toImage()
    return any(image.pixelColor(x, y).alpha() > 128 for x in range(image.width()) for y in range(image.height()))


def check_window() -> str:
    """メイン画面を本当に組み立てて、描けること（Qt のプラグインの欠けはここで出る）。"""
    from PySide6 import QtWidgets

    from app.app_context import AppContext
    from app.controller.job_manager import JobManager
    from app.i18n import LANGUAGES, set_language
    from app.main import _apply_window_icon
    from app.ui import qt_texts
    from app.ui.main_window import MainWindow
    from app.ui.theme import apply_theme

    application = QtWidgets.QApplication.instance() or QtWidgets.QApplication([])
    _apply_window_icon(application)
    if application.windowIcon().isNull():
        raise RuntimeError("the application icon is missing")
    context = AppContext()
    # 更新の確認（ネットワーク）を始めさせない。
    context.settings.update_check_enabled = False
    for theme in ("light", "dark"):
        for language in LANGUAGES:
            set_language(language)
            if not qt_texts.follow_language():
                raise RuntimeError(f"the texts of Qt are missing ({language})")
            apply_theme(application, theme)
            # 絵が無くても、Qt は何も言わずに、矢印やチェックの印の無い画面を出す。
            for name in re.findall(r"url\((.+?)\)", application.styleSheet()):
                if not _picture_is_drawn(name):
                    raise RuntimeError(f"cannot draw {name}")
            window = MainWindow(context, JobManager(context))
            window.show()
            application.processEvents()
            if window.grab().isNull():
                raise RuntimeError(f"the main window did not draw ({language}, {theme})")
            window.close()
    return f"platform plugin: {application.platformName()}"


CHECKS: dict[str, Callable[[], str]] = {
    "modules": check_modules,
    "pdf_engine": check_pdf_engine,
    "printing_api": check_printing_api,
    "office_automation": check_office_automation,
    "updates": check_updates,
    "release_notes": check_release_notes,
    "licenses": check_licenses,
    "window": check_window,
}


def run_checks(checks: dict[str, Callable[[], str]]) -> dict:
    """順に全部動かす。1 つ落ちても止めない（1 回で全部の理由を知るため）。"""
    results: dict[str, dict] = {}
    for name, check in checks.items():
        try:
            results[name] = {"ok": True, "detail": check()}
        except BaseException as exc:  # noqa: B902 - SystemExit で終わる部品があっても、結果は必ず書く
            results[name] = {"ok": False, "detail": f"{type(exc).__name__}: {exc}", "trace": traceback.format_exc()}
    return {
        "version": __version__,
        "frozen": bool(getattr(sys, "frozen", False)),
        "python": platform.python_version(),
        "windows": platform.version(),
        "ok": all(item["ok"] for item in results.values()),
        "checks": results,
    }


def _use_temporary_data_dir(folder: str) -> None:
    """設定・ログ・用紙サイズの控えの置き場を、一時フォルダーへ移す。"""
    from app import app_context
    from app.backend import printer_utils

    os.environ["LOCALAPPDATA"] = folder
    app_context._get_app_data_dir = lambda: Path(folder) / "RakuPrint"
    printer_utils._get_cache_path = lambda: Path(folder) / "printer_paper_cache.json"


def main(argv: list[str]) -> int:
    if len(argv) != 1:
        return 2
    output = Path(argv[0])
    with tempfile.TemporaryDirectory(prefix="rakuprint_selfcheck_", ignore_cleanup_errors=True) as folder:
        _use_temporary_data_dir(folder)
        report = run_checks(CHECKS)
    output.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if report["ok"] else 1
