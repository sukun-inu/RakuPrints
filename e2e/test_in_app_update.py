"""アプリの中からの更新を、会社のプロキシ越しに、端から端まで通す。

使い捨ての版（e2e/trial.py）を本物のインストーラーで入れ、画面のボタンを押して、新しい版が開くところまで見る。
GitHub と会社のプロキシは模型（tests/company_network.py）で、外へは何も出ない。

    python -m e2e.trial <置き場> --trust-unknown-ca
    $env:RAKUPRINT_TRIAL = "<置き場>"; python -m unittest e2e.test_in_app_update -v

手元で回すと、「らーく印刷」の窓が 2 分ほど出る（マウスには触らない。入っている本物とは、別のものとして入れて、消す）。
Windows のプロキシの設定と証明書を変えるテストは、CI の使い捨ての Windows でだけ動く。
"""

from __future__ import annotations

import contextlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
import winreg
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Callable, Iterator, NamedTuple

import pymupdf
import pywintypes
import win32api
import win32com.client
import win32con
import win32gui
import win32process

from app.net import proxy_login
from app.net.proxy_login import Login
from app.update_assets import MANIFEST_NAME, installer_name
from app.update_setup import AFTER_UPDATE, FOR_EVERYONE, FOR_ME, hold
from e2e.trial import APP_ID, NEW, OLD, SETUP_MUTEX
from tests.company_network import REALM, CompanyProxy, FakeGitHub, PacServer, block_page, company_ca, pac_script
from tests.support import ROOT

ON_RUNNER = os.environ.get("GITHUB_ACTIONS") == "true"
# 更新のファイルがある、2 つの行き先。
HOSTS = ("github.com", "release-assets.githubusercontent.com")
# だれ用に入れて試すか。
WHO = {"me": FOR_ME, "everyone": FOR_EVERYONE}[os.environ.get("RAKUPRINT_TRIAL_FOR", "me")]


def company_proxy(github: FakeGitHub, **login) -> CompanyProxy:
    """HOSTS だけを通す。CI では Windows の設定そのものになるので、Windows やほかのプログラムの通信も、ここに来る。"""
    proxy = CompanyProxy(github, **login)
    for host in HOSTS:
        proxy.on_connect(host)
    proxy.on_connect("*", answer=block_page(403))
    return proxy


class Running(NamedTuple):
    pid: int
    command: str


def run_to_end(*command: str | Path, **options) -> int:
    return subprocess.run([str(item) for item in command], timeout=300, **options).returncode


def write_pdf(path: Path, pages: int) -> Path:
    with pymupdf.open() as document:
        for _ in range(pages):
            document.new_page()
        document.save(path)
    return path


class TrialTestCase(unittest.TestCase):
    """使い捨ての前の版が、日本語と空白の入ったフォルダーに入っているところから始める。"""

    def setUp(self) -> None:
        self.trial = Path(os.environ["RAKUPRINT_TRIAL"])
        self.work = Path(tempfile.mkdtemp(prefix="rakuprint trial ")).resolve()
        self.addCleanup(shutil.rmtree, self.work, ignore_errors=True)
        self.folder = self.work / "らーく 印刷"
        self.exe = self.folder / "RakuPrint.exe"
        # 設定とログの置き場。
        self.data = self.work / "local" / "RakuPrint"
        (self.data / "config").mkdir(parents=True)
        self.settings_path = self.data / "config" / "user_settings.json"
        self.settings_path.write_text(json.dumps({"language_mode": "ja", "copies": 7}), encoding="utf-8")
        self.environment = {**os.environ, "LOCALAPPDATA": str(self.work / "local")}
        # テストは画面なし（offscreen）で回すことがある。アプリには、本物の画面で動いてもらう。
        self.environment.pop("QT_QPA_PLATFORM", None)
        self.addCleanup(self.remove)
        self.assertEqual(self.registered(), None, "a trial version is already installed")
        self.assertEqual(self.install(OLD), 0, "the old version could not be installed")
        self.assertEqual(self.registered(), OLD)

    def install(self, version: str, *more: str) -> int:
        """会社の配布ソフトと同じに、何も見せずに入れる。"""
        quiet = ("/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/NOICONS", WHO, *more)
        log = self.data / f"install-{version}.log"
        return run_to_end(self.trial / installer_name(version), *quiet, f"/DIR={self.folder}", f"/LOG={log}")

    def remove(self) -> None:
        """途中で落ちても、何も残さない。"""
        for process in self.running():
            with contextlib.suppress(OSError):
                os.kill(process.pid, 9)
        self.wait(lambda: not self.running(), "the app to end")
        if (self.folder / "unins000.exe").exists():
            run_to_end(self.folder / "unins000.exe", "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART")

    def wait(self, condition: Callable[[], object], what: str, seconds: float = 60) -> object:
        deadline = time.monotonic() + seconds
        while not (result := condition()):
            if time.monotonic() > deadline:
                raise AssertionError(f"timed out while waiting for {what}\n{self.scene()}")
            time.sleep(0.2)
        return result

    @staticmethod
    def registered() -> str | None:
        """Windows の「インストールされているアプリ」に出ている版。"""
        root = winreg.HKEY_LOCAL_MACHINE if WHO == FOR_EVERYONE else winreg.HKEY_CURRENT_USER
        name = rf"Software\Microsoft\Windows\CurrentVersion\Uninstall\{APP_ID}_is1"
        try:
            with winreg.OpenKey(root, name, access=winreg.KEY_READ | winreg.KEY_WOW64_32KEY) as key:
                return winreg.QueryValueEx(key, "DisplayVersion")[0]
        except FileNotFoundError:
            return None

    def scene(self) -> str:
        """落ちたときに読む、いまの画面と、アプリとインストーラーの記録。CI では、これしか手がかりが無い。"""
        shown = []
        for process in self.running():
            with contextlib.suppress(AssertionError, subprocess.TimeoutExpired):
                shown.append(f"-- the windows of {process.pid} say:\n{self.texts(process.pid)}")
        for path in sorted(self.data.rglob("*.log")):
            shown.append(f"-- {path.name}\n{path.read_text('utf-8', 'replace')[-3000:]}")
        return "\n".join(shown)

    def running(self) -> list[Running]:
        """動いている、このテストのアプリ（このパソコンに入っている本物は、数えない）。"""
        query = "select ProcessId, CommandLine, ExecutablePath from Win32_Process where Name = 'RakuPrint.exe'"
        found = win32com.client.GetObject("winmgmts:").ExecQuery(query)
        return [
            Running(item.ProcessId, item.CommandLine or "")
            for item in found
            if (item.ExecutablePath or "").lower() == str(self.exe).lower()
        ]

    def window(self, pid: int, *arguments: str) -> str:
        script = ROOT / "e2e" / "window.ps1"
        command = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, "-ProcessId", pid]
        done = subprocess.run([str(item) for item in (*command, *arguments)], capture_output=True, timeout=120)
        output, errors = done.stdout.decode("utf-8", "replace"), done.stderr.decode("utf-8", "replace")
        if done.returncode:
            # 読めなかったときに、もう一度読みに行かない（終わらなくなる）。
            raise AssertionError(f"{errors}\n{self.scene() if arguments else ''}")
        return output

    def texts(self, pid: int) -> str:
        return self.window(pid)

    def press(self, pid: int, button: str) -> None:
        self.window(pid, "-Press", button)

    def add_file(self, pid: int, path: Path) -> None:
        """「ファイル追加」を押して、Windows の「開く」の窓で選ぶ。"""

        def dialog() -> int:
            if pressed.done():
                pressed.result()
            return next((window for window in self.windows(pid) if win32gui.GetClassName(window) == "#32770"), 0)

        def chosen() -> bool:
            # 窓は、見つけたあとで閉じることがある。
            with contextlib.suppress(pywintypes.error):
                if not (window := dialog()):
                    return True
                # 名前を入れるところの番号は、Windows の言葉によらない。
                win32gui.SendMessage(win32gui.GetDlgItem(window, 1148), win32con.WM_SETTEXT, 0, str(path))
                win32gui.PostMessage(window, win32con.WM_COMMAND, win32con.IDOK, 0)
            return False

        # 押したほうがいつ戻ってくるかは、決まっていない。「開く」の窓が出る前のことも、選び終わったあとのこともある。
        with ThreadPoolExecutor() as pool:
            pressed = pool.submit(self.press, pid, "ファイル追加")
            self.wait(dialog, "the window to choose a file")
            self.wait(chosen, "the file to be chosen")

    def wait_for_text(self, pid: int, text: str) -> None:
        self.wait(lambda: text in self.texts(pid), f"{text!r} in the window")

    @staticmethod
    def windows(pid: int) -> list[int]:
        found: list[int] = []
        win32gui.EnumWindows(lambda window, _extra: found.append(window) or True, None)
        return [
            window
            for window in found
            if win32process.GetWindowThreadProcessId(window)[1] == pid and win32gui.IsWindowVisible(window)
        ]

    def close(self, pid: int) -> None:
        """利用者が × で閉じるのと同じ。"""
        for window in self.windows(pid):
            win32gui.PostMessage(window, win32con.WM_CLOSE, 0, 0)

    def product_version(self) -> str:
        info = win32api.GetFileVersionInfo(str(self.exe), "\\")
        high, low = info["ProductVersionMS"], info["ProductVersionLS"]
        return f"{high >> 16}.{high & 0xFFFF}.{low >> 16}"

    def in_the_folder(self) -> list[str]:
        """アプリの場所にあるもの（アンインストーラーのほか）。"""
        return sorted(path.name for path in self.folder.iterdir() if not path.name.startswith("unins000."))

    def open_app(self, **settings: object) -> subprocess.Popen:
        """更新の確認をしない設定で開く。"""
        # 列を細くしておく。CI の Windows は画面が狭く、枠の外に出た列は、読み上げソフトからも見えない。
        fixed = {"language_mode": "ja", "update_check_enabled": False, "file_list_column_widths": [50] * 9}
        self.settings_path.write_text(json.dumps(fixed | settings), encoding="utf-8")
        window = subprocess.Popen([str(self.exe)], env=self.environment)
        self.wait_for_text(window.pid, "ファイル追加")
        return window

    def wait_for_cell(self, pid: int, text: str, seconds: float = 60) -> None:
        """一覧の升目に、ちょうどこの文が出るまで待つ。"""
        self.wait(lambda: text in self.texts(pid).splitlines(), f"{text!r} in the list", seconds)


class InstallerTest(TrialTestCase):
    """アプリの知らないところで始まった・終わらせたいインストーラー。"""

    def test_a_window_that_nobody_could_close_goes_on_working(self):
        """ほかの人の画面で開いている窓は、閉じられない。その下で exe だけが入れ替わっても、前の版のまま使えること。"""
        window = self.open_app()
        # もう 1 人は、その前の版を開いたまま。
        older = (self.folder / "RakuPrint.exe.old1").open("w")
        self.addCleanup(older.close)
        self.assertEqual(self.install(NEW, "/NOCLOSEAPPLICATIONS"), 0)
        self.assertEqual((self.registered(), self.product_version()), (NEW, NEW))
        self.assertIsNone(window.poll())
        # PDF を開く部品は、ここで初めて読む。
        self.add_file(window.pid, write_pdf(self.work / "書類.pdf", 37))
        self.wait_for_cell(window.pid, "37")
        self.close(window.pid)
        self.assertEqual(window.wait(60), 0)
        older.close()
        # 前の版のものは、使われているあいだ残り、次に入れたときに消える。
        self.assertIn(f"app-{OLD}", self.in_the_folder())
        self.assertEqual(self.install(NEW), 0)
        self.assertEqual(self.in_the_folder(), ["RakuPrint.exe", f"app-{NEW}"])

    def test_an_installer_that_is_no_longer_wanted_ends_without_changing_anything(self):
        """「やめる」を押されたアプリは、もう 1 つ動いているように見せて、自分でやめるのを待つ（update_setup.py）。"""
        with contextlib.closing(hold(SETUP_MUTEX)):
            self.assertNotEqual(self.install(NEW), 0)
        self.assertEqual((self.registered(), self.product_version()), (OLD, OLD))
        self.assertEqual(self.in_the_folder(), ["RakuPrint.exe", f"app-{OLD}"])


class InstallFromTheCompanyTest(TrialTestCase):
    """会社の配布ソフトは、アプリが開いているかも、印刷しているかも知らずに、新しい版を入れに来る。"""

    def test_an_open_window_is_closed_and_the_new_version_goes_in(self):
        """閉じるのを断り続けると、いつまでも新しくならない。"""
        window = self.open_app()
        self.assertEqual(self.install(NEW), 0)
        self.assertEqual(window.wait(60), 0)
        self.assertEqual((self.registered(), self.product_version()), (NEW, NEW))
        self.assertEqual(self.in_the_folder(), ["RakuPrint.exe", f"app-{NEW}"])
        self.assertEqual(self.running(), [])

    def silent_word(self) -> None:
        """呼んでも、返事をしないまま消える Word を置く。Windows は、1 分待って、あきらめる。

        Word を待っているあいだ、動いているのはアプリだけなので、Windows の「閉じてよいか」は、アプリに届く。PDF を送る
        あいだは、印刷の係のプロセスもいる。Windows は、窓の無いそれを見ただけで、アプリには聞かずにあきらめる。
        """
        classes, number = r"Software\Classes", "{6B2C0C4E-5B0D-4E0B-9C39-6F1D2A7E8F10}"
        command = subprocess.list2cmdline([sys.executable, "-c", "import time; time.sleep(10)"])
        for key, name, value in (
            (rf"{classes}\Word.Application", "CLSID", number),
            (rf"{classes}\CLSID\{number}", "LocalServer32", command),
        ):
            winreg.SetValue(winreg.HKEY_LOCAL_MACHINE, rf"{key}\{name}", winreg.REG_SZ, value)
            self.addCleanup(winreg.DeleteKey, winreg.HKEY_LOCAL_MACHINE, key)
            self.addCleanup(winreg.DeleteKey, winreg.HKEY_LOCAL_MACHINE, rf"{key}\{name}")

    @unittest.skipUnless(ON_RUNNER, "prints, and pretends to be the Word of this computer")
    def test_nothing_is_installed_until_the_result_has_been_read(self):
        """途中で閉じたり、［キャンセル］と同じに扱ったりすると、残りの紙が出ないまま、だれも気づかない。"""

        def refused() -> None:
            self.assertNotEqual(self.install(NEW), 0)
            self.assertEqual((self.registered(), self.product_version()), (OLD, OLD))
            self.assertEqual(self.in_the_folder(), ["RakuPrint.exe", f"app-{OLD}"])

        self.silent_word()
        letter = self.work / "手紙.docx"
        letter.touch()
        window = self.open_app(use_default_printer=False, selected_printer=os.environ["RAKUPRINT_E2E_PRINTER"])
        for path in (letter, write_pdf(self.work / "書類.pdf", 1)):
            self.add_file(window.pid, path)
        self.press(window.pid, "印刷開始")
        self.wait_for_text(window.pid, "印刷中: 手紙.docx")
        refused()
        self.assertIn("印刷中: 手紙.docx", self.texts(window.pid).splitlines())
        self.wait_for_cell(window.pid, "完了", 180)  # 手紙はあきらめて、次の書類が出た
        # 手紙が出なかったことを知らせる窓が、まだ開いている。
        refused()
        self.press(window.pid, "閉じる")
        # 断ったあと、断り続けない。
        self.assertEqual(self.install(NEW), 0)
        self.assertEqual(window.wait(60), 0)
        self.assertEqual((self.registered(), self.product_version()), (NEW, NEW))


class InAppUpdateTest(TrialTestCase):
    def setUp(self) -> None:
        super().setUp()
        self.github = self.enterContext(FakeGitHub())
        self.proxy = self.enterContext(company_proxy(self.github))
        names = (MANIFEST_NAME, installer_name(NEW))
        self.github.publish(NEW, {name: (self.trial / name).read_bytes() for name in names})
        if ON_RUNNER:
            trust_the_company(self)
            self.enterContext(windows_proxy(server=self.proxy.address))
        else:
            self.environment["HTTPS_PROXY"] = f"http://{self.proxy.address}"

    def update_from(self, pid: int) -> Running:
        """「今すぐ更新」から、インストーラーが開いたアプリまで。"""
        self.press(pid, "今すぐ更新")
        self.press(pid, "はい(Y)")
        self.wait(lambda: pid not in [process.pid for process in self.running()], "the app to close")
        return self.wait(lambda: next(iter(self.running()), None), "the app to open again", 120)

    def test_the_new_version_opens_after_two_clicks_even_if_the_first_try_fails(self):
        # 1 回目は、入れ替えの途中でつまずかせる（新しい版のフォルダーを作る場所に、同じ名前のファイルがある）。
        obstacle = self.folder / f"app-{NEW}"
        obstacle.write_text("", encoding="utf-8")
        first = subprocess.Popen([str(self.exe)], env=self.environment)
        old = self.update_from(first.pid)
        first.wait()
        self.assertIn(AFTER_UPDATE, old.command)
        # 前の版が、壊れずに、もう一度開いて、わけを話す。
        self.wait_for_text(old.pid, "更新を入れられませんでした")
        self.assertEqual((self.registered(), self.product_version()), (OLD, OLD))

        obstacle.unlink()
        self.press(old.pid, "もう一度")
        new = self.update_from(old.pid)
        self.assertIn(AFTER_UPDATE, new.command)
        self.wait_for_text(new.pid, f"バージョン {NEW} に更新しました")
        self.assertEqual((self.registered(), self.product_version()), (NEW, NEW))
        # 前の版のものは、残っていない。
        self.assertEqual(self.in_the_folder(), ["RakuPrint.exe", f"app-{NEW}"])
        # 設定は、そのまま。
        settings = json.loads(self.settings_path.read_text(encoding="utf-8"))
        self.assertEqual((settings["copies"], settings["installing_update"]), (7, ""))
        self.check_the_way()

        self.close(new.pid)
        self.wait(lambda: not self.running(), "the new version to close")
        run_to_end(self.folder / "unins000.exe", "/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART")
        self.wait(lambda: not self.folder.exists(), "the uninstaller to remove everything")
        self.assertIsNone(self.registered())

    def check_the_way(self) -> None:
        """全部が、会社のプロキシを通っていること。インストーラーを落とすのは、1 回だけであること。"""
        hosts = {request.line.split()[1] for request in self.proxy.requests}
        self.assertLessEqual({f"{host}:443" for host in HOSTS}, hosts)
        asked = [request.path.rpartition("/")[2] for request in self.github.requests if request.host == "github.com"]
        self.assertEqual(asked.count(installer_name(NEW)), 1, asked)
        self.assertEqual(set(asked), {MANIFEST_NAME, installer_name(NEW)})


# ---- ここから下は、Windows の設定を変えるので、CI の使い捨ての Windows だけ ------------------------------------------


def trust_the_company(test: unittest.TestCase) -> None:
    """会社の証明書を、担当者が配ったときと同じに、パソコンに入れる。"""
    certificate = str(company_ca().certificate)
    test.assertEqual(run_to_end("certutil", "-addstore", "Root", certificate, stdout=subprocess.DEVNULL), 0)


@contextlib.contextmanager
def windows_proxy(server: str = "", script: str = "") -> Iterator[None]:
    """「設定 → ネットワークとインターネット → プロキシ」を、この値にする。"""
    if not ON_RUNNER:
        raise RuntimeError("this changes the proxy settings of Windows; it only runs on a CI runner")
    run = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ROOT / "e2e" / "set-proxy.ps1")]
    subprocess.run([*run, "-Server", server, "-Script", script], check=True, timeout=60)
    try:
        yield
    finally:
        subprocess.run(run, check=True, timeout=60)


@unittest.skipUnless(ON_RUNNER, "changes the proxy settings and the certificates of Windows")
class WindowsSettingsTest(TrialTestCase):
    """入れたアプリが、Windows の設定だけを頼りに、更新のファイルまで届くこと（`--check-update --download`）。"""

    def setUp(self) -> None:
        super().setUp()
        trust_the_company(self)
        self.github = self.enterContext(FakeGitHub())
        names = (MANIFEST_NAME, installer_name(NEW))
        self.github.publish(NEW, {name: (self.trial / name).read_bytes() for name in names})

    def check(self) -> dict:
        report = self.work / "report.json"
        report.unlink(missing_ok=True)
        code = run_to_end(self.exe, "--check-update", report, "--download", env=self.environment)
        result = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(code, 0 if result["ok"] else 1)
        return result

    def test_a_proxy_in_the_settings_is_used(self):
        proxy = self.enterContext(company_proxy(self.github))
        with windows_proxy(server=proxy.address):
            result = self.check()
        self.assertEqual((result["ok"], result["latest"]), (True, NEW), result)
        self.assertTrue(proxy.requests)

    def test_a_script_that_names_the_proxy_is_used(self):
        """大きな会社に多い、自動構成スクリプト（PAC）。"""
        proxy = self.enterContext(company_proxy(self.github))
        server = self.enterContext(PacServer(pac_script(f"PROXY {proxy.address}")))
        with windows_proxy(script=server.url):
            result = self.check()
        self.assertTrue(result["ok"], result)
        self.assertTrue(proxy.requests)

    def test_a_remembered_password_opens_the_proxy(self):
        """アプリで「記憶する」を選んだあと。まだのあいだは、パスワードが要ると言って、止まる。"""
        login = Login("taro", "himitsu")
        proxy = self.enterContext(company_proxy(self.github, login="basic", user=login.user, password=login.password))
        with windows_proxy(server=proxy.address):
            result = self.check()
            self.assertEqual((result["ok"], result["problem"]), (False, "proxy_login"), result)
            name = re.search(r"\bproxy=([^,)]+)", result["detail"]).group(1)
            proxy_login.remember(name, login, True)
            proxy_login.accept(name, f"Basic {REALM}", login)
            self.addCleanup(proxy_login.refuse, name, f"Basic {REALM}", login)
            result = self.check()
        self.assertTrue(result["ok"], result)


if __name__ == "__main__":
    unittest.main()
