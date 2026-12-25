"""テストの共通の補助。

ここにあるものを使えば、テストは次の 3 つに触らない:

- 利用者（と開発者）の設定ファイル（AppContext の置き場を一時フォルダーに移す）
- 本物のプリンターと Office（呼び出し口を偽物に差し替えるのは、それぞれのテストで行う）
- ネットワーク（通信を始めたら、その場で落とす。通信そのもののテストは tests/company_network.py の模型を使う）
"""

from __future__ import annotations

import tempfile
import time
import unittest
from pathlib import Path
from typing import Callable
from unittest import mock

from PySide6 import QtCore, QtGui, QtWidgets

from app import app_context
from app.app_context import AppContext
from app.backend import printer_utils
from app.i18n import set_language
from app.net import winhttp
from app.ui.theme import apply_theme

ROOT = Path(__file__).resolve().parents[1]


def qt_app() -> QtWidgets.QApplication:
    """QApplication を 1 つだけ作って使い回す（2 つ作ると Qt が落ちる）。"""
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


def wait_until(condition: Callable[[], bool], timeout: float = 10.0) -> None:
    """別スレッドの結果がシグナルで届くまで、イベントを回しながら待つ。来なければ落とす。"""
    deadline = time.monotonic() + timeout
    while not condition():
        if time.monotonic() > deadline:
            raise AssertionError(f"timed out after {timeout} seconds")
        qt_app().processEvents()
        time.sleep(0.005)


class WindowsShown(QtCore.QObject):
    """窓として見えたものを、順に覚える。親のない部品を見せると、それだけで 1 つの窓になる。"""

    def __init__(self, app: QtWidgets.QApplication) -> None:
        super().__init__(app)
        self.seen: list[QtWidgets.QWidget] = []
        app.installEventFilter(self)

    def eventFilter(self, watched, event) -> bool:
        if event.type() == QtCore.QEvent.Show and isinstance(watched, QtWidgets.QWidget) and watched.isWindow():
            self.seen.append(watched)
        return False

    def stop(self) -> None:
        self.parent().removeEventFilter(self)
        self.setParent(None)


class AppTestCase(unittest.TestCase):
    """一時フォルダーに置いた設定と、日本語の画面で始まるテストの土台。

    `self.context` が AppContext、`self.folder` が使い捨てのフォルダー。
    """

    def setUp(self) -> None:
        self.app = qt_app()
        holder = tempfile.TemporaryDirectory(prefix="rakuprint_test_", ignore_cleanup_errors=True)
        self.addCleanup(holder.cleanup)
        # GitHub の runner では、一時フォルダーが短い名前（C:\Users\RUNNER~1\…）で来る。本当の名前にそろえる。
        self.folder = Path(holder.name).resolve()
        self.patch(app_context, "_get_app_data_dir", lambda: self.folder / "data")
        self.patch(printer_utils, "_get_cache_path", lambda: self.folder / "printer_paper_cache.json")
        self.patch(winhttp, "Request", side_effect=AssertionError("a test tried to use the network"))
        set_language("ja")
        self.addCleanup(set_language, "ja")
        self.context = AppContext()
        self.context.settings.update_check_enabled = False

    def undress_later(self) -> None:
        """アプリの見た目（色・字・スタイルシート）を、テストが終わったら元に戻す。"""
        self.addCleanup(self.app.setFont, self.app.font())
        self.addCleanup(self.app.setPalette, QtGui.QPalette(self.app.palette()))
        self.addCleanup(self.app.setStyle, self.app.style().name())
        self.addCleanup(self.app.setStyleSheet, self.app.styleSheet())

    def dress(self, mode: str = "light") -> None:
        """本物と同じ見た目にする。ふだんのテストは、速く終わるように、Qt の素の見た目のままで動かす。"""
        self.undress_later()
        apply_theme(self.app, mode)

    def patch(self, target, *args, **kwargs):
        """差し替えて、テストが終わったら戻す。`patch("a.b.c", ...)` と `patch(物, "名前", ...)` のどちらでも。"""
        patcher = (
            mock.patch(target, *args, **kwargs)
            if isinstance(target, str)
            else mock.patch.object(target, *args, **kwargs)
        )
        value = patcher.start()
        self.addCleanup(patcher.stop)
        return value
