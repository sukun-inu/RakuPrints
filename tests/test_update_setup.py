"""更新のインストーラーを始めるところ（app/update_setup.py）。

本物のインストーラーは動かさない（通しで動かすのは e2e/test_in_app_update.py）。ここでは、始める前の確かめと、断られた・
止められた・途中で落ちたときに、アプリを閉じてしまわないことを見る。
"""

import _winapi
import ctypes
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import uuid
import winreg
from pathlib import Path
from unittest import mock

import pywintypes
import win32event

from app import update_setup
from app.i18n import TRANSLATIONS
from app.net.client import Cancelled
from app.ui import document_preview_panel
from app.update_problem import UpdateProblem
from app.update_setup import AFTER_UPDATE, FOR_EVERYONE, FOR_ME
from tests.support import ROOT
from tests.update_samples import make_update

INSTALLER = b"MZ installer" * 1000
REAL_POPEN = subprocess.Popen

# 本物と同じ形の、プロセスの親子。外側の exe は、本体を別のプロセスで始めて、終わるのを待つだけ。
OUTER = "import subprocess, sys; subprocess.call([sys.executable, '-c', *sys.argv[1:]])"
# 本体は、もう動いているインストーラーの目印があれば、何もせずに終わる。無ければ、アプリを閉じて入れ替える。
INNER = """
import sys, time
from app.update_setup import is_running
print("started", flush=True)
for _ in range(100):
    if is_running(sys.argv[1]):
        sys.exit()
    time.sleep(0.05)
print("closes the app")
"""


def dll_folder() -> str:
    """いま、部品（DLL）を余分に探しに行く場所。"""
    folder = ctypes.create_unicode_buffer(32768)
    ctypes.windll.kernel32.GetDllDirectoryW(len(folder), folder)
    return folder.value


class FakeSetup:
    """始められたインストーラー。`answers` は、終わったかを聞かれるたびの返事（None は、まだ動いている）。"""

    answers: list[int | None] = []
    log = ""
    ready_after = 1000

    def __init__(self, command: list[str], env: dict[str, str]) -> None:
        self.command = command
        self.environment = env
        self.dll_folder = dll_folder()
        self.asked = 0
        self.returncode: int | None = None
        self.mutex = None
        place = next(switch.removeprefix("/LOG=") for switch in command if switch.startswith("/LOG="))
        if self.log:
            Path(place).write_text(self.log, encoding="utf-8-sig")
        # 確かめたあとで差し替えられないか、始まるところで試す。
        self.attacks = [self.try_to(action, Path(command[0])) for action in (self.overwrite, self.swap, self.move)]

    @staticmethod
    def try_to(action, path: Path) -> str:
        try:
            action(path)
        except PermissionError:
            return "refused"
        return "done"

    @staticmethod
    def overwrite(path: Path) -> None:
        path.write_bytes(b"MZ fake")

    @staticmethod
    def swap(path: Path) -> None:
        path.rename(path.with_name("real.exe"))
        path.write_bytes(b"MZ fake")

    @staticmethod
    def move(path: Path) -> None:
        path.parent.rename(path.parent.with_name("moved"))

    def poll(self) -> int | None:
        self.asked += 1
        if self.asked >= self.ready_after and self.mutex is None:
            self.mutex = update_setup.hold(update_setup.SETUP_MUTEX)
        if self.answers:
            self.returncode = self.answers.pop(0)
        return self.returncode


class SetupTestCase(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(prefix="rakuprint 山田 ")
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name).resolve()
        self.installer = self.folder / "9.9.9" / "RakuPrint_Setup_9.9.9.exe"
        self.installer.parent.mkdir()
        self.installer.write_bytes(INSTALLER)
        self.update = make_update(INSTALLER)
        self.log = self.folder / "logging" / "setup.log"
        # 同じパソコンで動いている本物や、並べて回しているほかのテストと、取り違えない。
        self.patch(update_setup, "SETUP_MUTEX", f"RakuPrintTest{uuid.uuid4().hex}")
        self.patch(update_setup, "installed_for", lambda: FOR_ME)
        self.patch(update_setup.time, "sleep")
        self.setups: list[FakeSetup] = []
        self.patch(subprocess, "Popen", self.launch)
        self.failure: Exception | None = None
        self.behave(ready_after=3)

    def patch(self, target, name: str, *args, **kwargs):
        patcher = mock.patch.object(target, name, *args, **kwargs)
        self.addCleanup(patcher.stop)
        return patcher.start()

    def behave(self, **how) -> None:
        """これから始まるインストーラーの、ふるまい。"""
        self.how = {"answers": [], "log": "", "ready_after": 1000, **how}

    def launch(self, command, env):
        if self.failure:
            raise self.failure
        setup = type("Setup", (FakeSetup,), self.how)(command, env)
        self.setups.append(setup)
        self.addCleanup(lambda: setup.mutex and setup.mutex.Close())
        return setup

    def start(self, stop_if_cancelled=lambda: None) -> bool:
        return update_setup.start(self.update, self.installer, self.log, stop_if_cancelled)

    def problem(self) -> UpdateProblem:
        with self.assertRaises(UpdateProblem) as raised:
            self.start()
        return raised.exception


class StartTest(SetupTestCase):
    def test_the_app_may_close_only_when_the_installer_is_ready(self):
        """先に閉じると、許可を断られたときに、画面に何も残らない。"""
        self.assertTrue(self.start())
        [setup] = self.setups
        self.assertEqual(setup.asked, 3)
        self.assertEqual(setup.command[0], str(self.installer))

    def test_the_installer_is_told_everything_it_must_not_ask(self):
        """聞かれても答えられる人はいない。だれ用かを言わないと、2 つ目が別の場所に入ってしまうことがある。"""
        always = ["/SILENT", "/SUPPRESSMSGBOXES", "/NOCANCEL", "/NORESTART"]
        after = ["/InAppUpdate=1", f"/LOG={self.log}"]
        for who, expected in (
            (FOR_ME, [*always, "/CURRENTUSER", *after, "/NOREDIRECTIONGUARD"]),
            # みんな用では、管理者の権限で動く。守りを外してはいけない。
            (FOR_EVERYONE, [*always, "/ALLUSERS", *after]),
        ):
            with self.subTest(who=who):
                self.patch(update_setup, "installed_for", lambda who=who: who)
                self.start()
                self.setups[-1].mutex.Close()
                self.assertEqual(self.setups[-1].command[1:], expected)

    def test_a_refused_permission_is_not_a_failure(self):
        """利用者が、Windows の画面で「いいえ」を選んだ。"""
        self.behave(answers=[None, None, 2])
        self.assertFalse(self.start())

    def test_an_installer_that_stops_early_is_explained_by_its_own_log(self):
        """理由は、インストーラーの記録にしか残らない。"""
        lines = [f"2027-01-10 09:00:00.000   {number} 行目" for number in range(40)]
        self.behave(answers=[None, 1], log="\n".join([*lines, "A newer version is already installed: 10.0.0"]))
        problem = self.problem()
        self.assertEqual(problem.kind, "setup")
        self.assertTrue(problem.detail.startswith("the installer ended with exit code 1\n"), problem.detail)
        self.assertTrue(problem.detail.endswith("39 行目\nA newer version is already installed: 10.0.0"))
        self.assertNotIn("10 行目", problem.detail)
        # 短ければ、全部。
        self.behave(answers=[1], log="Another Setup is running")
        self.assertEqual(self.problem().detail, "the installer ended with exit code 1\nAnother Setup is running")

    def test_the_log_of_an_earlier_try_is_not_mistaken_for_this_one(self):
        self.log.parent.mkdir()
        self.log.write_text("前の回の記録", encoding="utf-8")
        self.behave(answers=[5])
        problem = self.problem()
        self.assertIn("no log of the installer", problem.detail)
        self.assertNotIn("前の回の記録", problem.detail)

    def test_a_blocked_start_is_told_as_a_block(self):
        """1260 は会社の決まり、225 はウイルス対策。どちらも、このパソコンの中の話。"""
        for code in (5, 225, 1260, 4551):
            with self.subTest(code=code):
                self.failure = OSError(None, "止められました", None, code)
                problem = self.problem()
                self.assertEqual(problem.kind, "blocked_here")
                self.assertIn(f"[WinError {code}]", problem.detail)

    def test_a_second_installer_is_not_started(self):
        """手で開いたインストーラーが待っているところに、もう 1 つ重ねない。"""
        with mock.patch.object(update_setup, "is_running", return_value=True):
            self.assertEqual(self.problem().kind, "setup")
        self.assertEqual(self.setups, [])

    def test_a_full_drive_is_noticed_before_the_app_closes(self):
        """アプリを入れたドライブは、落としたファイルを置くドライブとは、別のことがある。"""
        with mock.patch.object(shutil, "disk_usage") as usage:
            usage.return_value.free = update_setup.ROOM_BYTES - 1
            self.assertEqual(self.problem().kind, "disk")
            usage.assert_called_once_with(Path(sys.executable).parent)
            self.assertEqual(self.setups, [])
            usage.return_value.free += 1
            self.assertTrue(self.start())

    def test_giving_up_ends_the_whole_installer(self):
        """外側の exe だけを止めると、残った本体が、やめたはずのあとで、アプリを閉じて入れ替えてしまう。"""
        command = [sys.executable, "-c", OUTER, INNER, update_setup.SETUP_MUTEX]
        setup = REAL_POPEN(command, cwd=ROOT, stdout=subprocess.PIPE, text=True)
        self.addCleanup(setup.communicate)
        self.patch(subprocess, "Popen", lambda _command, env: setup)

        def give_up() -> None:
            self.assertEqual(setup.stdout.readline(), "started\n")
            raise Cancelled

        with self.assertRaises(Cancelled):
            self.start(give_up)
        # 本体が終わるまで読む。
        self.assertEqual(setup.stdout.read(), "")
        # もう一度頼んだときに、「もう開いている」と言われないように。
        self.assertFalse(update_setup.is_running(update_setup.SETUP_MUTEX))


class SafetyTest(SetupTestCase):
    """確かめたものだけを、確かめたまま始める。"""

    def test_a_file_changed_after_the_download_is_never_started(self):
        """落としてから、利用者が「はい」と答えるまでに、何日もあくことがある。"""
        for content in (INSTALLER.replace(b"MZ", b"XX", 1), INSTALLER + b"!", b""):
            with self.subTest(size=len(content)):
                self.installer.write_bytes(content)
                self.assertEqual(self.problem().kind, "damaged")
        # ウイルス対策のソフトが、あとから消すこともある。
        self.installer.unlink()
        problem = self.problem()
        self.assertEqual(problem.kind, "blocked_here")
        self.assertIn("[WinError 2]", problem.detail)
        self.assertEqual(self.setups, [])

    def test_nobody_can_exchange_the_file_while_it_starts(self):
        """管理者の許可を待つあいだに中身を差し替えられると、その偽物が、管理者の権限で動いてしまう。"""
        self.start()
        self.assertEqual(self.setups[0].attacks, ["refused"] * 3)
        self.assertEqual(self.installer.read_bytes(), INSTALLER)
        # 始まり切ったら、手を放す（片づけられるように）。
        shutil.rmtree(self.installer.parent)

    def test_the_real_place_is_started_even_behind_a_shortcut(self):
        """途中のフォルダーが近道だと、行き先を変えるだけで、確かめたものとは別のものを始めさせられる。"""
        link = self.folder / "updates"
        _winapi.CreateJunction(str(self.folder), str(link))
        self.addCleanup(link.rmdir)
        update_setup.start(self.update, link / "9.9.9" / self.installer.name, self.log, lambda: None)
        self.assertEqual(self.setups[0].command[0], str(self.installer))

    def test_a_place_on_the_network_keeps_its_ordinary_name(self):
        """プロファイルを、社内のサーバーに置いている会社がある。"""
        for real, expected in (
            (r"\\?\UNC\server\home\taro\setup.exe", r"\\server\home\taro\setup.exe"),
            (r"\\?\D:\setup.exe", r"D:\setup.exe"),
        ):
            with (
                self.subTest(real=real),
                mock.patch.object(update_setup.win32file, "GetFinalPathNameByHandle", return_value=real),
                update_setup._locked(self.installer) as (file, place),
            ):
                self.assertEqual((file.read(), place), (INSTALLER, expected))


class EnvironmentTest(SetupTestCase):
    """新しい版のアプリは、インストーラーから始まる。前の版のために足したものを、持ち込まない。"""

    def test_what_belongs_to_the_old_version_is_not_handed_on(self):
        ours = r"C:\Apps\RakuPrint\app-0.3.4"
        self.patch(sys, "_MEIPASS", ours, create=True)
        before = {
            "PATH": rf"{ours};{ours}\PySide6;C:\Windows\System32;D:\道具",
            "_PYI_ARCHIVE_FILE": r"C:\Apps\RakuPrint\RakuPrint.exe",
            "QT_PLUGIN_PATH": rf"{ours}\PySide6\plugins",
            "QML2_IMPORT_PATH": rf"{ours}\PySide6\qml",
            "LOCALAPPDATA": r"C:\Users\山田\AppData\Local",
        }
        with mock.patch.dict(os.environ, before, clear=True):
            self.start()
            # このアプリは、断られたら、まだ動き続ける。
            self.assertEqual(dict(os.environ), before)
        self.assertEqual(
            self.setups[0].environment,
            {"PATH": r"C:\Windows\System32;D:\道具", "LOCALAPPDATA": r"C:\Users\山田\AppData\Local"},
        )

    def test_the_place_for_parts_is_taken_back_only_for_the_installer(self):
        ours = str(self.folder)
        kernel32 = ctypes.windll.kernel32
        self.addCleanup(kernel32.SetDllDirectoryW, dll_folder() or None)
        for failure in (None, OSError("止められた")):
            with self.subTest(failure=failure):
                self.failure = failure
                kernel32.SetDllDirectoryW(ours)
                if failure:
                    self.problem()
                else:
                    self.start()
                    self.setups[0].mutex.Close()
                self.assertEqual(dll_folder(), ours)
        self.assertEqual(self.setups[0].dll_folder, "")


class InstalledForTest(unittest.TestCase):
    """だれ用に入れてあるか。取り違えると、同じアプリが 2 つ入る。"""

    def installed(self, places: dict[int, str], running: str = r"C:\Apps\RakuPrint\RakuPrint.exe") -> str:
        """`places` は、Windows の登録（自分用・みんな用）に書いてある、入れた場所。"""

        def open_key(root, name, access):
            self.assertEqual(
                name,
                r"Software\Microsoft\Windows\CurrentVersion\Uninstall" r"\{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}_is1",
            )
            self.assertEqual(access, winreg.KEY_READ | winreg.KEY_WOW64_32KEY)
            if root not in places:
                raise FileNotFoundError(name)
            key = mock.MagicMock()
            key.__enter__.return_value = root
            return key

        with (
            mock.patch.object(winreg, "OpenKey", open_key),
            mock.patch.object(winreg, "QueryValueEx", lambda key, name: (places[key], winreg.REG_SZ)),
            mock.patch.object(sys, "executable", running),
        ):
            return update_setup.installed_for()

    def test_the_registration_of_the_running_copy_decides(self):
        mine, everyone = winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE
        here, elsewhere = "C:\\Apps\\RakuPrint\\", "C:\\Users\\taro\\AppData\\Local\\Programs\\RakuPrint\\"
        for places, expected in (
            ({mine: here}, FOR_ME),
            ({everyone: here}, FOR_EVERYONE),
            # 両方入っているパソコンでは、動いているほうを更新する。
            ({mine: elsewhere, everyone: here}, FOR_EVERYONE),
            ({mine: here, everyone: elsewhere}, FOR_ME),
            # 大文字と小文字は、Windows では同じ場所。
            ({everyone: here.upper()}, FOR_EVERYONE),
            # フォルダーごと写したもの。
            ({everyone: elsewhere}, ""),
            ({}, ""),
        ):
            with self.subTest(places=places):
                self.assertEqual(self.installed(places), expected)


class MutexTest(unittest.TestCase):
    """動いているあいだだけ立っている目印。"""

    def test_a_mark_is_seen_until_it_is_taken_down(self):
        name = f"RakuPrintTest{uuid.uuid4().hex}"
        self.assertFalse(update_setup.is_running(name))
        mark = update_setup.hold(name)
        self.assertTrue(update_setup.is_running(name))
        mark.Close()
        self.assertFalse(update_setup.is_running(name))

    def test_a_mark_that_may_not_be_opened_still_counts(self):
        """管理者の権限で動くインストーラーの目印。無いと思うと、アプリがいつまでも閉じず、更新が始まらない。"""
        for code, expected in ((5, True), (2, False)):
            refused = pywintypes.error(code, "OpenMutex", "")
            with self.subTest(code=code), mock.patch.object(win32event, "OpenMutex", side_effect=refused):
                self.assertEqual(update_setup.is_running("RakuPrintSetup"), expected)


class AgreementTest(unittest.TestCase):
    """アプリとインストーラーの申し合わせ。片方だけ変えると、更新のときに、お互いを見つけられない。"""

    def setUp(self):
        self.script = (ROOT / "installer.iss").read_text(encoding="utf-8")

    def define(self, name: str) -> str:
        return re.search(rf'#define {name} "(.*)"', self.script).group(1)

    def test_both_sides_use_the_same_names(self):
        self.assertEqual(self.define("MyAppId"), "{" + update_setup.APP_ID)
        self.assertEqual(self.define("AppMutexName"), update_setup.APP_MUTEX)
        self.assertEqual(self.define("SetupMutexName"), update_setup.SETUP_MUTEX)
        # 新しい版を開くときと、うまくいかずに前の版を開くとき。
        self.assertEqual(self.script.count(f"--{AFTER_UPDATE.lstrip('-')}"), 2)

    def test_the_installer_speaks_every_language_of_the_app(self):
        """アプリより先に目に入る画面。抜けている言葉の人には英語で出て、「前へ」も「次へ」も読めない。"""
        files = {"ja": "Japanese", "en": "Default", "ko": "Korean", "zh": "ChineseSimplified"}
        self.assertEqual(set(files), set(TRANSLATIONS))
        chosen = dict(
            re.findall(r'^Name: "(\w+)"; MessagesFile: "compiler:(?:Languages\\)?(\w+)\.isl"', self.script, re.M)
        )
        self.assertCountEqual(chosen.values(), files.values())
        own = re.findall(r"^(\w+)\.NewerInstalled=(?=.*%1)(?=.*%2)", self.script, re.M)
        self.assertCountEqual(own, chosen)

    def test_the_installer_waits_longer_than_the_app_needs_to_close(self):
        """プレビューを書き出している途中で閉じると、アプリはしばらく残る。待ち切れないと、更新をやめることになる。"""
        waits = re.search(r"for I := 1 to (\d+) do\s+if IsInAppUpdate and .*\s+Sleep\((\d+)\)", self.script)
        self.assertGreater(int(waits[1]) * int(waits[2]), document_preview_panel._CLOSING_WAIT_MS)

    def test_the_release_guide_starts_the_installer_like_the_app(self):
        """公開の前に実機で試すのは、使う人が「今すぐ更新」を押したときと、同じ道でなければならない。"""
        with mock.patch.object(update_setup, "installed_for", lambda: update_setup.FOR_EVERYONE):
            switches = " ".join(update_setup._switches(Path("log"))[:-1])
        self.assertIn(f".exe {switches}\n", (ROOT / "docs/RELEASE.ja.md").read_text(encoding="utf-8"))

    def test_the_new_version_is_put_beside_the_old_one(self):
        """中身を上書きすると、途中で止まったときに新旧が混ざり、開かなくなる。"""
        self.assertIn("contents_directory=f'app-{VERSION}',", (ROOT / "RakuPrint.spec").read_text(encoding="utf-8"))
        self.assertIn('#define MyAppContents "app-" + MyAppVersion', self.script)
        contents = self.script.index(r'Source: "dist\RakuPrint\{#MyAppContents}\*"')
        # exe は最後。入れ替わったところで、新しい版になる。
        self.assertLess(contents, self.script.index(r'Source: "dist\RakuPrint\{#MyAppExeName}"'))

    def test_a_window_left_open_does_not_read_from_the_new_exe(self):
        """ほかの人の画面で開いたままの窓は、入れ替えのあとで PDF や Office の部品を読みに行く。exe の中に入れておくと、
        新しい版の exe を読んでしまい、開き直すまで、何を足しても「PyMuPDF が必要です」と言われて印刷できない。"""
        self.assertIn("    noarchive=True,\n", (ROOT / "RakuPrint.spec").read_text(encoding="utf-8"))

    def test_the_installer_asks_for_the_rights_by_itself(self):
        """アプリが「管理者として」始めることはしない。要るときだけ、インストーラーが Windows に頼む。"""
        self.assertIn("PrivilegesRequired=lowest", self.script)
        self.assertNotIn("runas", (ROOT / "app" / "update_setup.py").read_text(encoding="utf-8"))
        # 更新のあとのアプリを、管理者の権限のまま開かない。
        [line] = [line for line in self.script.splitlines() if "Check: IsInAppUpdate" in line]
        self.assertIn("runasoriginaluser", line)


if __name__ == "__main__":
    unittest.main()
