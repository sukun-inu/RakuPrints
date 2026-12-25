"""インストールした exe が自分で動作を確かめる機能（app/selfcheck.py。`RakuPrint.exe --self-check 結果.json`）。

本物のプリンターにも Office にも聞かない（窓口を偽物に差し替える）。固めた exe に対する本物の確かめは、
scripts/smoke-test.ps1 が受け持つ。
"""

import gc
import importlib
import json
import os
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from PySide6 import QtCore, QtGui

from app import i18n, licenses, selfcheck, updates
from app import main as app_main
from app.app_context import AppContext
from app.backend import printer_utils
from app.net import winhttp
from app.ui import main_window, qt_texts, release_notes_dialog, theme
from app.update_problem import UpdateProblem
from app.version import __version__
from tests.support import AppTestCase

PRINTERS = SimpleNamespace(
    PRINTER_ENUM_LOCAL=2,
    PRINTER_ENUM_CONNECTIONS=4,
    DC_PAPERNAMES=16,
    EnumPrinters=lambda flags: [(0, "", "伝票", ""), (0, "", "事務所", "")],
    GetDefaultPrinter=lambda: "事務所",
    DeviceCapabilities=lambda *args: ["A4", "A3"],
)


class SelfCheckTestCase(AppTestCase):
    def setUp(self):
        super().setUp()
        # selfcheck は 1 回きりのプロセスで動く前提で、環境変数・テーマ・言語を変えたままにする。ここで元に戻す。
        environment = mock.patch.dict(os.environ)
        environment.start()
        self.addCleanup(environment.stop)
        self.addCleanup(self.app.setStyle, self.app.style().objectName())
        self.addCleanup(self.app.setPalette, QtGui.QPalette(self.app.palette()))
        self.addCleanup(self.app.setFont, QtGui.QFont(self.app.font()))
        self.addCleanup(self.app.setStyleSheet, self.app.styleSheet())
        self.addCleanup(self.app.setWindowIcon, QtGui.QIcon(self.app.windowIcon()))

        modules = mock.patch.dict(sys.modules, {"win32print": PRINTERS})
        modules.start()
        self.addCleanup(modules.stop)
        self.com: list[str] = []
        self.system_root = "C:\\Windows"
        self.fake_com()

    def fake_com(self) -> None:
        def dispatch(name):
            self.com.append(f"Dispatch {name}")
            return SimpleNamespace(ExpandEnvironmentStrings=lambda text: self.system_root)

        self.patch("pythoncom.CoInitialize", side_effect=lambda: self.com.append("CoInitialize"))
        self.patch("pythoncom.CoUninitialize", side_effect=lambda: self.com.append("CoUninitialize"))
        self.patch("win32com.client.Dispatch", side_effect=dispatch)


class ReportTest(SelfCheckTestCase):
    def run_main(self, checks: dict) -> tuple[int, dict]:
        output = self.folder / "結果.json"
        with mock.patch.object(selfcheck, "CHECKS", checks):
            code = selfcheck.main([str(output)])
        return code, json.loads(output.read_text(encoding="utf-8"))

    def test_the_report_says_which_version_ran_where_and_that_all_is_well(self):
        """サポートに送ってもらうファイル。どの版の、どの Windows の結果かが分からないと、使えない。"""
        code, report = self.run_main({"一つ目": lambda: "よし", "二つ目": lambda: "これもよし"})
        self.assertEqual(code, 0)
        self.assertIs(report["ok"], True)
        self.assertEqual(report["version"], __version__)
        self.assertIs(report["frozen"], False)
        self.assertEqual(report["python"], ".".join(str(part) for part in sys.version_info[:3]))
        self.assertTrue(report["windows"])
        self.assertEqual(
            report["checks"],
            {"一つ目": {"ok": True, "detail": "よし"}, "二つ目": {"ok": True, "detail": "これもよし"}},
        )

    def test_a_failure_is_reported_with_its_reason_and_the_rest_still_runs(self):
        """1 つ落ちたところで止まると、直すたびに 1 つずつしか原因が分からない。終了コードも 0 にしない。"""

        def broken():
            raise RuntimeError("DLL がありません")

        def quits():
            raise SystemExit(0)

        code, report = self.run_main({"部品": broken, "終了": quits, "最後": lambda: "よし"})
        self.assertEqual(code, 1)
        self.assertIs(report["ok"], False)
        checks = report["checks"]
        self.assertEqual([checks[name]["ok"] for name in ("部品", "終了", "最後")], [False, False, True])
        self.assertEqual(checks["部品"]["detail"], "RuntimeError: DLL がありません")
        self.assertIn("in broken", checks["部品"]["trace"])
        self.assertTrue(checks["終了"]["detail"].startswith("SystemExit"))

    def test_an_installed_exe_is_reported_as_such(self):
        """ソースから動かした結果を、exe の結果と取り違えて安心しないように。"""
        with mock.patch.object(sys, "frozen", True, create=True):
            self.assertIs(selfcheck.run_checks({})["frozen"], True)

    def test_the_output_file_must_be_given(self):
        """書く先が無いのに 0 で終わると、確かめたつもりになる。"""
        with mock.patch.object(selfcheck, "CHECKS", {"動かない": mock.Mock(side_effect=AssertionError)}) as checks:
            self.assertEqual(selfcheck.main([]), 2)
            self.assertEqual(selfcheck.main(["a.json", "b.json"]), 2)
            checks["動かない"].assert_not_called()

    def test_the_users_settings_and_logs_are_never_touched(self):
        """困っている人の PC で動かしてもらうもの。調べたせいで設定が消えたら、もっと困らせる。"""
        self.context.update_setting(selected_printer="伝票", copies=3)
        self.context.log_path.write_text("昨日の記録", encoding="utf-8")
        printer_utils._get_cache_path().write_text("{}", encoding="utf-8")
        before = self.snapshot()
        used = []

        def write_everything():
            context = AppContext()
            context.update_setting(copies=9)
            context.update_rule(".pdf", "別のプリンター")
            context.log_path.write_text("調べた記録", encoding="utf-8")
            printer_utils._save_paper_cache({"x": 1})
            used.extend([context.data_dir, printer_utils._get_cache_path(), Path(os.environ["LOCALAPPDATA"])])
            return "書いた"

        code, _ = self.run_main({"書く": write_everything})
        self.assertEqual(code, 0)
        self.assertEqual(self.snapshot(), before)
        data_dir, cache, local = used
        self.assertEqual((data_dir.parent, cache.parent), (local, local))
        self.assertNotIn(self.folder, data_dir.parents)
        # 使った一時フォルダーは残さない。
        self.assertFalse(local.exists())

    def snapshot(self) -> dict[Path, bytes]:
        files = (path for path in self.folder.rglob("*") if path.is_file() and path.name != "結果.json")
        return {path: path.read_bytes() for path in files}


class EachCheckTest(SelfCheckTestCase):
    def test_every_part_of_the_app_is_checked(self):
        """配る前の確かめ（smoke-test.ps1）は、この一覧を順に動かすだけ。抜けた部品は、壊れたまま配られる。"""
        expected = {"modules", "pdf_engine", "printing_api", "office_automation", "updates", "window"}
        self.assertEqual(set(selfcheck.CHECKS), expected | {"release_notes", "licenses"})

    def test_all_the_checks_pass_on_a_healthy_app(self):
        """本物の画面と PDF の部品で、通しで動かす。壊れていないのに失敗すると、リリースが止まる。"""
        # 言語とテーマの全部の組み合わせは、下の check_window のテストが見る。
        self.patch(i18n, "LANGUAGES", {"ja": i18n.LANGUAGES["ja"]})
        # 作った画面は、ここ（画面のスレッド）で片づける。残すと、ほかのテストの別スレッドの途中で捨てられる。
        self.addCleanup(gc.collect)
        output = self.folder / "result.json"
        self.assertEqual(selfcheck.main([str(output)]), 0, output.read_text(encoding="utf-8"))
        report = json.loads(output.read_text(encoding="utf-8"))
        self.assertEqual({name for name, item in report["checks"].items() if item["ok"]}, set(selfcheck.CHECKS))
        self.assertEqual(report["checks"]["printing_api"]["detail"], "2 printers")
        self.assertIn("offscreen", report["checks"]["window"]["detail"])

    def test_a_module_that_cannot_be_loaded_is_found(self):
        """exe への部品の入れ忘れ。その画面を開いた人のところで、初めて落ちる。"""
        real = importlib.import_module

        def load(name, *args):
            if name == "app.ui.usage_dialog":
                raise ImportError("not bundled")
            return real(name, *args)

        with mock.patch.object(importlib, "import_module", side_effect=load):
            with self.assertRaisesRegex(ImportError, "not bundled"):
                selfcheck.check_modules()

    def test_finding_almost_no_modules_is_a_failure(self):
        """固めた exe の中を数えられず、0 個を「全部読めた」と報告しない。"""
        import app

        with mock.patch.object(app, "__path__", [str(self.folder)]):
            with self.assertRaisesRegex(RuntimeError, "only 0 modules"):
                selfcheck.check_modules()

    def test_a_pdf_engine_that_draws_the_wrong_picture_is_found(self):
        """読み込めても、真っ白や真っ黒な絵しか描けないなら、白紙が何十枚も出る。"""
        import pymupdf

        for color in ((0, 0, 0), (255, 255, 255)):
            blank = SimpleNamespace(pixel=lambda x, y, color=color: color)
            with self.subTest(color=color), mock.patch.object(pymupdf.Page, "get_pixmap", return_value=blank):
                with self.assertRaisesRegex(RuntimeError, "does not look like the source"):
                    selfcheck.check_pdf_engine()

    def test_a_pc_without_any_printer_is_not_a_failure(self):
        """入れたばかりの PC や CI の runner には、プリンターが 1 台も無い。"""
        with mock.patch.object(PRINTERS, "EnumPrinters", return_value=[]):
            self.assertEqual(selfcheck.check_printing_api(), "0 printers")

    def test_office_automation_is_closed_properly_whether_it_works_or_not(self):
        """COM の片づけを忘れると、あとの確かめが、別の理由で落ちたように見える。"""
        steps = ["CoInitialize", "Dispatch WScript.Shell", "CoUninitialize"]
        self.assertEqual(selfcheck.check_office_automation(), "COM is available")
        self.assertEqual(self.com, steps)
        self.com.clear()
        self.system_root = ""
        with self.assertRaisesRegex(RuntimeError, "COM returned nothing"):
            selfcheck.check_office_automation()
        self.assertEqual(self.com, steps)

    def test_an_app_that_could_not_update_itself_is_found(self):
        """これが壊れた版を配ると、入れた人には、直した版をもう届けられない。"""
        self.assertRegex(selfcheck.check_updates(), r"^\d public keys$")
        with mock.patch.object(winhttp, "Session", side_effect=OSError("winhttp.dll")):
            with self.assertRaisesRegex(OSError, "winhttp.dll"):
                selfcheck.check_updates()
        # 偽物を通してしまう・確かめる前に別の理由で止まる。
        with mock.patch.object(updates, "published_update"), self.assertRaisesRegex(RuntimeError, "forged"):
            selfcheck.check_updates()
        other = UpdateProblem("unexpected", "確かめられなかった")
        with mock.patch.object(updates, "published_update", side_effect=other), self.assertRaises(UpdateProblem):
            selfcheck.check_updates()

    def test_missing_release_notes_are_found(self):
        self.assertRegex(selfcheck.check_release_notes(), r"^\d+ versions$")
        with mock.patch.object(release_notes_dialog, "load_notes", return_value=[]):
            with self.assertRaisesRegex(RuntimeError, f"no release notes for {__version__}"):
                selfcheck.check_release_notes()

    def test_a_missing_licence_text_is_found(self):
        """文を付けずに配ると、その部品を配ってよい条件を満たさない。"""
        self.assertEqual(selfcheck.check_licenses(), f"{len(licenses.load())} parts")
        with mock.patch.object(licenses, "read_text", side_effect=FileNotFoundError("pywin32.txt")):
            with self.assertRaisesRegex(FileNotFoundError, "pywin32.txt"):
                selfcheck.check_licenses()
        with mock.patch.object(licenses.Part, "version", side_effect=ImportError("not bundled")):
            with self.assertRaisesRegex(ImportError, "not bundled"):
                selfcheck.check_licenses()


class WindowCheckTest(SelfCheckTestCase):
    """画面の確かめの、手順だけを見る（画面そのものは偽物。本物は上の通しのテスト）。"""

    def setUp(self):
        super().setUp()
        self.opened: list[tuple] = []
        self.closed = 0
        self.broken_for = ()
        self.mode = ""
        self.patch(theme, "apply_theme", side_effect=self.remember_theme)
        test = self

        class Window:
            def __init__(self, context, job_manager):
                self.key = (test.mode, i18n.current_language())
                test.opened.append(self.key)
                test.update_check = context.settings.update_check_enabled

            def show(self):
                self.shown = True

            def grab(self):
                return SimpleNamespace(isNull=lambda: not self.shown or self.key in test.broken_for)

            def close(self):
                test.closed += 1

        self.patch(main_window, "MainWindow", Window)

    def remember_theme(self, _app, mode):
        self.mode = mode

    def test_the_window_is_drawn_in_every_language_and_theme(self):
        """1 つの言語だけで落ちる画面は、その言語の人が起動するまで分からない。更新の確認は始めない。"""
        selfcheck.check_window()
        expected = {(mode, lang) for mode in ("light", "dark") for lang in ("ja", "en", "ko", "zh")}
        self.assertEqual(set(self.opened), expected)
        self.assertEqual(self.closed, len(self.opened))
        self.assertIs(self.update_check, False)

    def test_a_window_that_does_not_draw_is_reported_with_its_language_and_theme(self):
        """どの組み合わせで落ちたかが分かれば、手元で同じ画面を開ける。"""
        self.broken_for = (("dark", "ko"),)
        with self.assertRaisesRegex(RuntimeError, r"did not draw \(ko, dark\)"):
            selfcheck.check_window()

    def test_missing_texts_of_qt_are_a_failure(self):
        """訳のファイルの入れ忘れは、エラーにならずに、「はい」が「Yes」のまま配られる。"""
        self.patch(qt_texts, "follow_language", lambda: i18n.current_language() != "zh")
        with self.assertRaisesRegex(RuntimeError, r"texts of Qt are missing \(zh\)"):
            selfcheck.check_window()

    def test_a_missing_picture_is_a_failure(self):
        """矢印とチェックの絵の入れ忘れは、エラーにならずに、印の見えないチェックの枠として配られる。"""
        self.undress_later()
        QtCore.QDir.setSearchPaths("rakuicons", [str(theme.ICONS_FOLDER)])
        self.app.setStyleSheet("QCheckBox::indicator { image: url(rakuicons:check-white.svg); }")
        selfcheck.check_window()
        self.app.setStyleSheet("QCheckBox::indicator { image: url(rakuicons:forgotten.svg); }")
        with self.assertRaisesRegex(RuntimeError, "cannot draw rakuicons:forgotten.svg"):
            selfcheck.check_window()

    def test_a_missing_icon_is_a_failure(self):
        """アイコンの入れ忘れは、エラーにならずに、ただの白い四角として配られる。"""
        self.app.setWindowIcon(QtGui.QIcon())
        self.patch(app_main, "_apply_window_icon")
        with self.assertRaisesRegex(RuntimeError, "icon is missing"):
            selfcheck.check_window()
        self.assertEqual(self.opened, [])


if __name__ == "__main__":
    unittest.main()
