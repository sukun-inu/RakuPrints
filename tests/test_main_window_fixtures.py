"""画面のテストの土台（ここ自体にテストは無い。test_main_window*.py と test_file_list_view.py などが使う）。

本物の MainWindow を、画面を出さずに動かす。偽物にするのは、このパソコンの外へ出ていく口だけ:

- プリンターの一覧・既定・用紙（win32print）と、印刷そのもの（4 つの backend）
- ページ数を数える処理（Office のファイルだと、本物の Office を起動してしまう）
- 人の返事を待って止まるもの（ダイアログ・メッセージ・ファイル選び・右クリックのメニュー）

ダイアログは本物を作り、`self.answer(種類, 操作)` に渡した操作で、人の代わりにボタンを押す。
"""

from __future__ import annotations

import logging
import sys
import threading
from dataclasses import dataclass
from typing import Callable

import shiboken6
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.backend import printer_utils
from app.backend.pdf_options import resolve_pdf_options
from app.controller import job_executor, job_manager
from app.controller.job_executor import JobExecutor
from app.controller.job_manager import JobManager
from app.model.print_job import FileType, JobStatus, PrintJob
from app.ui import main_window
from app.ui.main_window import MainWindow
from tests.support import AppTestCase, wait_until

DEFAULT = "複合機"
SLIPS = "伝票プリンター"
COLOR = "カラー機"

Button = QtWidgets.QDialogButtonBox
Yes = QtWidgets.QMessageBox.Yes
No = QtWidgets.QMessageBox.No


class FakeWin32Print:
    """プリンターが 3 台あるパソコン。既定のプリンターは、誰にも変えさせない。"""

    PRINTER_ENUM_LOCAL = 2
    PRINTER_ENUM_CONNECTIONS = 4
    DC_PAPERNAMES = 16

    def __init__(self) -> None:
        self.printers = [DEFAULT, SLIPS, COLOR]
        self.default = DEFAULT
        self.papers = {DEFAULT: ["A4", "A3", "B5"], SLIPS: ["A5"], COLOR: ["A4 210 x 297 mm", "A3"]}

    def EnumPrinters(self, flags):
        return [(flags, "", name, "") for name in self.printers]

    def GetDefaultPrinter(self):
        return self.default

    def DeviceCapabilities(self, printer, _port, _capability):
        return self.papers.get(printer, [])

    def SetDefaultPrinter(self, name):
        raise AssertionError(f"the default printer must not be changed (to {name})")


class FakePageCountWorker(QtCore.QObject):
    """ページ数を数えない PageCountWorker。数えた結果は、テストがシグナルで送る。"""

    page_count_ready = QtCore.Signal(str, int, int)
    page_count_failed = QtCore.Signal(str, int)
    finished = QtCore.Signal()

    def __init__(self, requests) -> None:
        super().__init__()
        self.requests = requests

    def start(self) -> None:
        pass

    def isRunning(self) -> bool:
        return False


@dataclass(frozen=True)
class Printed:
    """backend に渡った 1 件（渡った瞬間の値）。"""

    file: str
    backend: str
    printer: str
    copies: int
    duplex: str
    paper: str


class FakeBackends:
    """4 つの backend の代わり。何がどのプリンターへ渡ったかを、渡った順に残す。"""

    def __init__(self) -> None:
        self.printed: list[Printed] = []
        self.jobs: list[PrintJob] = []
        self.pdf_options: dict[str, object] = {}
        self.failures: dict[str, str] = {}
        self.block_on = ""
        self.blocked = threading.Event()
        self.release = threading.Event()

    def named(self, name: str):
        """本物の backend のクラスの代わり（context を渡すと、print(job) を持つものが返る）。"""
        outer = self

        class Backend:
            def __init__(self, context) -> None:
                self._context = context

            def print(self, job: PrintJob) -> None:
                outer.take(name, self._context, job)

        return Backend

    def take(self, backend: str, context, job: PrintJob) -> None:
        if job.file_name == self.block_on:
            self.blocked.set()
            if not self.release.wait(10):
                raise AssertionError("the test never released the printer")
        if job.file_name in self.failures:
            raise RuntimeError(self.failures[job.file_name])
        if job.file_type == FileType.PDF:
            self.pdf_options[job.file_name] = resolve_pdf_options(job, context.settings, job.printer_name)
        self.jobs.append(job)
        self.printed.append(
            Printed(job.file_name, backend, job.printer_name, job.copies, job.duplex.value, job.paper_size)
        )

    def files(self) -> list[str]:
        return [one.file for one in self.printed]


def drop(view: QtWidgets.QAbstractItemView, data: QtCore.QMimeData, where: QtCore.QPoint, action) -> bool:
    """エクスプローラーなどからのドラッグを、入る・動く・落とすの順に送る。落とせたかどうかを返す。"""
    button, keys = QtCore.Qt.LeftButton, QtCore.Qt.NoModifier
    accepted = False
    for event in (
        QtGui.QDragEnterEvent(where, action, data, button, keys),
        QtGui.QDragMoveEvent(where, action, data, button, keys),
        QtGui.QDropEvent(QtCore.QPointF(where), action, data, button, keys),
    ):
        event.setAccepted(False)
        QtWidgets.QApplication.sendEvent(view.viewport(), event)
        accepted = event.isAccepted()
        if not accepted:
            break
    return accepted


def file_urls(*paths: str) -> QtCore.QMimeData:
    data = QtCore.QMimeData()
    data.setUrls([QtCore.QUrl.fromLocalFile(path) for path in paths])
    return data


class UiTestCase(AppTestCase):
    """プリンターとダイアログを偽物にした土台。窓は作らない。"""

    def setUp(self) -> None:
        super().setUp()
        # シグナルから呼ばれた関数の例外は、Qt の中で握りつぶされて表示されるだけになる。テストは落とす（tearDown）。
        self.errors: list[BaseException] = []
        self.patch(sys, "excepthook", lambda _type, error, _trace: self.errors.append(error))

        self.win32print = FakeWin32Print()
        self.patch(printer_utils, "_require_win32print", lambda: self.win32print)
        self.patch(job_manager, "PageCountWorker", FakePageCountWorker)
        self.manager = JobManager(self.context)

        # 「600 ミリ秒あとに」のような待ちを、次のイベントの回で済ませる。
        later = QtCore.QTimer.singleShot
        self.patch(QtCore.QTimer, "singleShot", staticmethod(lambda _ms, action: later(0, action)))

        self.messages: list[tuple[str, str]] = []
        self.reply = Yes
        for kind in ("information", "warning", "question", "critical"):
            self.patch(QtWidgets.QMessageBox, kind, self._message(kind))
        self._answers: dict[type, Callable] = {}
        self.asked: list[QtWidgets.QDialog] = []
        self.patch(QtWidgets.QDialog, "exec", lambda dialog: self._exec(dialog))

    def tearDown(self) -> None:
        self.assertEqual(self.errors, [])
        super().tearDown()

    def process_events(self) -> None:
        for _ in range(3):
            self.app.processEvents()

    def discard(self, widget: QtWidgets.QWidget) -> None:
        """窓を閉じて捨てる。次のテストに、前のテストの窓を残さない。

        先にイベントを回す。`QTimer.singleShot(0, 窓の関数)` が残ったまま窓を消すと、PySide6 がアクセス違反で落ちる。
        """
        widget.close()
        self.process_events()
        widget.deleteLater()
        QtCore.QCoreApplication.sendPostedEvents(None, QtCore.QEvent.DeferredDelete)

    def _message(self, kind: str):
        def show(_parent, _title, text, *_buttons):
            self.messages.append((kind, text))
            return self.reply

        return staticmethod(show)

    def _exec(self, dialog: QtWidgets.QDialog) -> int:
        action = self._answers.get(type(dialog))
        if action is None:
            raise AssertionError(f"nobody answers {type(dialog).__name__}; it would wait forever")
        self.asked.append(dialog)
        action(dialog)
        return dialog.result()

    def answer(self, kind: type[QtWidgets.QDialog], action: Callable) -> None:
        """この種類のダイアログが開いたら、`action(dialog)` を人の代わりに行う。"""
        self._answers[kind] = action

    @staticmethod
    def press(dialog: QtWidgets.QDialog, button) -> None:
        """OK・キャンセルのボタンを、本当に押す。"""
        dialog.findChild(Button).button(button).click()

    def choose_printer(self, name: str | None) -> Callable:
        """プリンター選びの画面への返事。None はキャンセル。"""

        def action(dialog) -> None:
            if name is None:
                self.press(dialog, Button.Cancel)
                return
            [item] = dialog.printer_list.findItems(name, QtCore.Qt.MatchExactly)
            dialog.printer_list.setCurrentItem(item)
            self.press(dialog, Button.Ok)

        return action

    def job(self, file_name: str) -> PrintJob:
        [found] = [job for job in self.manager.jobs() if job.file_name == file_name]
        return found

    def file_names(self) -> list[str]:
        return [job.file_name for job in self.manager.jobs()]

    def printers(self) -> dict[str, str]:
        return {job.file_name: job.printer_name for job in self.manager.jobs()}


class MainWindowTestCase(UiTestCase):
    """本物の MainWindow を開いたテストの土台。"""

    def setUp(self) -> None:
        super().setUp()
        self.backends = FakeBackends()
        for name in ("PdfBackend", "WordBackend", "ExcelBackend", "PptBackend"):
            self.patch(job_executor, name, self.backends.named(name))
        # 起動時の更新の確認は、通信を始める。support.py で切ってあっても、設定を読み直したテストでは「する」に戻る。
        self.patch(main_window.UpdateManager, "check_on_startup")
        # わざと失敗させた印刷の記録で、テストの出力を埋めない（assertLogs は、これがあっても効く）。
        self.log = logging.getLogger(job_executor.__name__)
        silence = logging.NullHandler()
        self.log.addHandler(silence)
        self.addCleanup(self.log.removeHandler, silence)
        # MainWindow は「全部終わった」の合図で JobExecutor を手放す。スレッドがまだ戻り切っていないと、Qt は
        # プロセスごと落とす（QThread: Destroyed while thread is still running）ので、テストの間はここで持っておく。
        self.executors: list[JobExecutor] = []
        self.patch(main_window, "JobExecutor", self._make_executor)
        self.addCleanup(self._stop_printing)

    def _make_executor(self, *args) -> JobExecutor:
        executor = JobExecutor(*args)
        self.executors.append(executor)
        return executor

    def _stop_printing(self) -> None:
        self.backends.release.set()
        for executor in self.executors:
            executor.wait(10_000)
        self.process_events()

    def open_window(self) -> MainWindow:
        window = MainWindow(self.context, self.manager)
        self.addCleanup(self._discard_window, window)
        window.show()
        self.process_events()
        self.window = window
        self.files = window.file_list
        self.panel = window.settings_panel
        return window

    def _discard_window(self, window: MainWindow) -> None:
        self._stop_printing()
        preview = window.preview_panel
        self.discard(window)
        # 一度も開かなかったプレビューは、どの窓の子でもないので残る。溜まると、あとのテストほど遅くなる。
        if shiboken6.isValid(preview):
            self.discard(preview)

    def select(self, *file_names: str) -> None:
        """一覧の行を、クリックで選ぶ（ほかの選択は外す）。"""
        self.files.clearSelection()
        for name in file_names:
            self.click(name)

    def click(self, file_name: str) -> None:
        """使う人と同じように、行を 1 回クリックする（前の選択が残っていれば、そこへ足される）。"""
        row = self.file_names().index(file_name)
        where = self.files.visualRect(self.files.model().index(row, 1)).center()
        QtTest.QTest.mouseClick(
            self.files.viewport(), QtCore.Qt.LeftButton, QtCore.Qt.KeyboardModifier.NoModifier, where
        )

    def selected(self) -> list[str]:
        return sorted(job.file_name for job in self.files.selected_jobs())

    @staticmethod
    def pick(combo: QtWidgets.QComboBox, value: str) -> None:
        """ドロップダウンから、その値の行を選ぶ。"""
        index = combo.findData(value)
        if index < 0:
            raise AssertionError(f"{value!r} is not offered")
        combo.setCurrentIndex(index)

    def wait_for_printing(self) -> None:
        """始まった印刷が終わって、画面がまた使えるようになるまで待つ。"""
        if not self.executors:
            raise AssertionError("printing never started")
        wait_until(lambda: self.window._executor is None)

    def statuses(self) -> dict[str, JobStatus]:
        return {job.file_name: job.status for job in self.manager.jobs()}
