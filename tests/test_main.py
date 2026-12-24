"""起動の入り口（app/main.py）。1 つの exe が、引数によって別の仕事もする。"""

import logging
import os
import shutil
import subprocess
import sys
import time
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from PySide6 import QtWidgets

from app import main, selfcheck, update_check, update_setup
from app.app_context import AppContext
from app.backend import pdf_worker
from app.i18n import current_language
from app.model.print_job import DuplexMode
from tests.company_network import CompanyProxy, FakeGitHub
from tests.support import ROOT, AppTestCase


class MainTestCase(AppTestCase):
    def run_main(self, *arguments: str) -> int:
        with mock.patch.object(sys, "argv", ["RakuPrint.exe", *arguments]):
            return main.main()


class DispatchTest(MainTestCase):
    """画面を出さない仕事。間違えて画面を作ると、PDF を 1 つ印刷するたびに、もう 1 つアプリが開く。"""

    def setUp(self):
        super().setUp()
        no_window = AssertionError("a window was opened")
        self.patch(main.QtWidgets, "QApplication", side_effect=no_window)
        self.patch(main, "MainWindow", side_effect=no_window)

    def test_the_pdf_worker_prints_and_returns_its_result(self):
        """終了コードが 0 に化けると、出ていない PDF が「完了」になる。"""
        worker = self.patch(pdf_worker, "main", return_value=5)
        self.assertEqual(self.run_main("--pdf-worker"), 5)
        worker.assert_called_once_with()

    def test_the_update_check_gets_only_the_arguments_that_follow_it(self):
        """社内のネットワークの担当者が使う。画面の開く前に終わる。"""
        check = self.patch(update_check, "main", return_value=3)
        self.assertEqual(self.run_main("--check-update", "C:/result.json", "--download"), 3)
        check.assert_called_once_with(["C:/result.json", "--download"])

    def test_the_self_check_gets_the_place_to_write_the_result(self):
        """「起動しない」と言われたときの調べ方。ここが動かないと、理由を知る手段が無くなる。"""
        check = self.patch(selfcheck, "main", return_value=1)
        self.assertEqual(self.run_main("--self-check", "C:/result.json"), 1)
        check.assert_called_once_with(["C:/result.json"])


class StartTest(MainTestCase):
    """普通の起動。"""

    def setUp(self):
        super().setUp()
        root = logging.getLogger()
        self.addCleanup(root.setLevel, root.level)
        self.addCleanup(self.remove_new_handlers, list(root.handlers))
        self.steps: list[tuple] = []
        application = SimpleNamespace(exec=lambda: self.steps.append(("動かす",)) or 7)
        self.patch(main.QtWidgets, "QApplication", return_value=application)
        self.patch(main, "_apply_window_icon", side_effect=lambda app: self.steps.append(("アイコン", app)))
        self.patch(main, "apply_theme", side_effect=lambda app, mode: self.steps.append(("テーマ", app, mode)))
        self.application = application
        steps = self.steps

        class Window:
            def __init__(self, context, job_manager):
                steps.append(("窓", current_language()))
                self.context, self.job_manager = context, job_manager
                steps.append(("設定", context.settings.selected_printer, job_manager._context is context))

            def show(self):
                steps.append(("見せる",))
                logging.getLogger("app.test").info("起動しました")

        self.patch(main, "MainWindow", Window)

    @staticmethod
    def remove_new_handlers(before: list[logging.Handler]) -> None:
        root = logging.getLogger()
        for handler in [handler for handler in root.handlers if handler not in before]:
            root.removeHandler(handler)
            handler.close()

    def test_the_window_opens_with_the_saved_language_theme_and_settings(self):
        """言語は、窓を作る前に決まっていないと、作り終えた部品だけ日本語のまま残る。"""
        self.context.update_setting(
            language_mode="en", theme_mode="dark", selected_printer="伝票", duplex=DuplexMode.LONG_EDGE
        )
        self.assertEqual(self.run_main(), 7)
        self.assertEqual(
            self.steps,
            [
                ("アイコン", self.application),
                ("テーマ", self.application, "dark"),
                ("窓", "en"),
                ("設定", "伝票", True),
                ("見せる",),
                ("動かす",),
            ],
        )

    def test_the_mark_of_the_running_app_stands_until_it_ends(self):
        """インストーラーとアンインストーラーが、これが消えるのを待つ。無いと、使っているファイルを入れ替え始める。"""
        name = self.marks()[0]
        seen: list[bool] = []
        self.application.exec = lambda: seen.append(update_setup.is_running(name)) or 0
        self.assertEqual(self.run_main(), 0)
        self.assertEqual((seen, update_setup.is_running(name)), ([True], False))

    def marks(self) -> tuple[str, str]:
        """同じパソコンで動いている本物と取り違えない、アプリとインストーラーの目印。"""
        names = f"RakuPrintTestApp{os.getpid()}", f"RakuPrintTestSetup{os.getpid()}"
        self.patch(update_setup, "APP_MUTEX", names[0])
        self.patch(update_setup, "SETUP_MUTEX", names[1])
        return names

    def test_the_app_stays_closed_while_it_is_being_replaced(self):
        """待ちきれずに開くと、前の版が開いて、更新したのに古いまま使い続ける。"""
        said = self.patch(QtWidgets.QMessageBox, "information")
        setup = update_setup.hold(self.marks()[1])
        self.addCleanup(setup.Close)
        for expected, arguments, opens in (
            ("9.9.9", [], False),
            # インストーラーが開いたもの。
            ("9.9.9", ["--after-update"], True),
            # 手で開いたインストーラーが、まだ何も始めていない。
            ("", [], True),
        ):
            with self.subTest(expected=expected, arguments=arguments):
                self.steps.clear()
                said.reset_mock()
                self.context.update_setting(installing_update=expected)
                self.assertEqual(self.run_main(*arguments), 7 if opens else 0)
                self.assertEqual(("見せる",) in self.steps, opens)
                self.assertEqual(said.called, not opens)
        # 途中で止まったままになっても、また開ける。
        setup.Close()
        self.context.update_setting(installing_update="9.9.9")
        self.assertEqual(self.run_main(), 7)

    def test_what_happens_in_the_app_is_written_to_the_log_file(self):
        """「印刷されなかった」と言われたとき、手がかりはこのファイルだけ。日本語のファイル名も読める形で残す。"""
        self.run_main()
        logging.getLogger("app.controller").debug("細かい記録")
        logging.getLogger("app.controller").error("印刷に失敗: 見積書.pdf")
        lines = AppContext().log_path.read_text(encoding="utf-8").splitlines()
        self.assertEqual(len(lines), 2)
        self.assertRegex(lines[0], r"^\d{4}-\d\d-\d\d .* \[INFO\] app\.test: 起動しました$")
        self.assertRegex(lines[1], r"^\d{4}-\d\d-\d\d .* \[ERROR\] app\.controller: 印刷に失敗: 見積書\.pdf$")

    def test_the_log_of_the_previous_run_is_kept(self):
        """困って起動し直した人のログから、困ったときの記録が消えてはいけない。"""
        self.context.log_path.write_text("前回の記録\n", encoding="utf-8")
        self.run_main()
        self.assertTrue(self.context.log_path.read_text(encoding="utf-8").startswith("前回の記録\n"))


# 別のプロセスで本物のアプリを開き、裏の仕事の途中で窓を閉じる。{work} に、その仕事を書く。
#
# AppTestCase の差し替えは別のプロセスには届かない。ソースから動かすアプリは app/config に書くので、置き場はここでも
# 一時フォルダーへ移し、プリンターの窓口（win32print）も無いことにする。
CLOSING = """
import os, sys, time
from pathlib import Path
sys.modules["win32print"] = None
from PySide6 import QtCore
from app import app_context, main
from app.backend import printer_utils
from app.controller.update_manager import UpdateManager
from app.net import client, winhttp

data = Path(os.environ["LOCALAPPDATA"])
app_context._get_app_data_dir = lambda: data / "child"
printer_utils._get_cache_path = lambda: data / "child_paper_cache.json"
main.CLOSING_SECONDS = {closing_seconds}
sys.argv = ["RakuPrint.exe"]
{work}
raise SystemExit(main.main())
"""
SLOW_WORK = """
class Slow(QtCore.QThread):
    def run(self):
        time.sleep({seconds})
        print("the work ended", flush=True)

class Window(main.MainWindow):
    def __init__(self, *arguments):
        super().__init__(*arguments)
        self.slow = Slow(self)
        self.slow.start()
        QtCore.QTimer.singleShot(0, self.close)

UpdateManager.check_on_startup = lambda self: None
main.MainWindow = Window
"""
# 本物の通信。相手は、つながるのに何も言わないプロキシ。どの道を選んでも、そこへ行く。
UPDATE_CHECK = """
proxy = "{proxy}"
client.WINDOWS_ROUTE = client.DIRECT_ROUTE = client.WINDOWS_ROUTE._replace(access_type=3, proxy=proxy)

class Request(winhttp.Request):
    def send(self, *arguments):
        QtCore.QMetaObject.invokeMethod(window, "close", QtCore.Qt.QueuedConnection)
        print("the check began", flush=True)
        return super().send(*arguments)

class Window(main.MainWindow):
    def __init__(self, *arguments):
        global window
        super().__init__(*arguments)
        window = self

winhttp.Request = Request
main.MainWindow = Window
"""


class ClosingTest(AppTestCase):
    """v0.3.3 までは、起動してすぐ閉じると異常終了し、画面の無いプロセスが残ることがあった。"""

    def close_during(self, work: str, closing_seconds: int) -> tuple[str, float]:
        """アプリが終わるまでに出した文と、かかった秒数。"""
        code = CLOSING.format(work=work, closing_seconds=closing_seconds)
        started = time.monotonic()
        result = subprocess.run(
            [sys.executable, "-c", code],
            cwd=ROOT,
            env={**os.environ, "LOCALAPPDATA": str(self.folder)},
            capture_output=True,
            text=True,
            timeout=60,
        )
        self.assertEqual((result.returncode, result.stderr), (0, ""))
        # 一時フォルダーのほうに書いたこと（＝ app/config の、開発者の設定に触っていないこと）。
        self.assertTrue(list((self.folder / "child").rglob("app.log")))
        return result.stdout, time.monotonic() - started

    def test_work_that_ends_soon_is_waited_for(self):
        """Word や Excel を開いている仕事を置き去りにすると、見えない Office が残り、ファイルが開いたままになる。"""
        output, _ = self.close_during(SLOW_WORK.format(seconds=1), closing_seconds=30)
        self.assertEqual(output, "the work ended\n")

    def test_work_that_never_ends_does_not_keep_the_app_alive(self):
        output, seconds = self.close_during(SLOW_WORK.format(seconds=50), closing_seconds=1)
        self.assertEqual(output, "")
        self.assertLess(seconds, 40)

    def test_an_update_check_without_an_answer_is_given_up_at_once(self):
        """会社のプロキシが黙っているあいだに閉じても、待たせない（打ち切れなければ、ここでは 50 秒かかる）。"""
        with FakeGitHub() as github, CompanyProxy(github, deaf=True) as proxy:
            output, seconds = self.close_during(UPDATE_CHECK.format(proxy=proxy.address), closing_seconds=50)
        self.assertEqual(output, "the check began\n")
        self.assertLess(seconds, 40)


class WindowIconTest(AppTestCase):
    """アイコンが無いと、タスクバーでどれがこのアプリか分からない。"""

    def setUp(self):
        super().setUp()
        self.root = self.folder / "install"
        (self.root / "app").mkdir(parents=True)
        self.shipped = Path(main.__file__).resolve().parent.parent
        self.patch(main, "__file__", str(self.root / "app" / "main.py"))
        self.icons: list = []

    def apply(self) -> None:
        main._apply_window_icon(SimpleNamespace(setWindowIcon=self.icons.append))

    def test_the_icon_files_beside_the_app_are_used(self):
        """.ico があればそれ、無ければ .png。"""
        opened = self.patch(main.QtGui, "QIcon", wraps=main.QtGui.QIcon)
        for name in ("icon.png", "icon.ico"):
            shutil.copy(self.shipped / name, self.root / name)
            self.apply()
            self.assertEqual(opened.call_args.args, (str(self.root / name),))
            self.assertFalse(self.icons[-1].isNull())
        self.assertEqual(len(self.icons), 2)

    def test_the_icon_inside_the_program_is_used_when_no_file_is_there(self):
        """ファイルを入れ忘れたインストーラーでも、アイコンは出る。"""
        self.apply()
        self.assertEqual(len(self.icons), 1)
        self.assertFalse(self.icons[0].isNull())
        self.assertTrue(self.icons[0].availableSizes())

    def test_an_unreadable_icon_does_not_stop_the_app(self):
        """飾りのために、起動できなくなってはいけない。"""
        for data in ("bm90IGFuIGltYWdl", "日本語"):
            with self.subTest(data=data), mock.patch.object(main, "ICON_PNG_BASE64", data):
                self.apply()
        self.assertEqual(self.icons, [])


if __name__ == "__main__":
    unittest.main()
