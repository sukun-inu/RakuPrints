"""更新のインストーラーを始めて、アプリを閉じてよいところまで見届ける。

新しい版が入るまで:

1. 落としたインストーラーを確かめ直して、始める（`start`）。みんな用に入れてあれば、ここで Windows が管理者の許可を聞く
2. インストーラーの用意ができたら（`SETUP_MUTEX`）、アプリは自分で終わる。許可を断られたら、そのまま使い続けられる
3. インストーラーが中身を入れ替えて、新しい版を `AFTER_UPDATE` を付けて開く。だめなら、前の版を同じように開く
4. 開いたアプリが、入ったかどうかを確かめて知らせる（controller/update_manager.py。設定の `installing_update` を見る）

**アプリは、管理者の権限を頼まない。** 要るかどうかはインストーラーが決めて、Windows の画面で聞く。

名前と引数は、installer.iss と申し合わせてある（tests/test_update_setup.py が見比べる）。
"""

from __future__ import annotations

import contextlib
import ctypes
import hashlib
import msvcrt
import os
import shutil
import subprocess
import sys
import time
import winreg
from pathlib import Path
from typing import BinaryIO, Callable, Iterator

import pywintypes
import win32con
import win32event
import win32file
import winerror

from app.net.client import Cancelled
from app.update_assets import Update
from app.update_problem import UpdateProblem

APP_ID = "{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}"
# 動いているあいだ、アプリとインストーラーが、それぞれ立てておく目印。
APP_MUTEX = "RakuPrintApp"
SETUP_MUTEX = "RakuPrintSetup"
AFTER_UPDATE = "--after-update"

# だれ用に入れてあるか。インストーラーには、必ずどちらかを言う。言わないと、2 つ目を別の場所に入れてしまうことがある。
FOR_ME = "/CURRENTUSER"
FOR_EVERYONE = "/ALLUSERS"

# 新しい版は、前の版の横に置く（入れ替わるまで、両方の分が要る）。
# アプリを入れてあるドライブに、これだけは空いていること。
ROOM_BYTES = 300 * 1024 * 1024

# 管理者の許可を、利用者が断った（Inno Setup の終了コード）。
_REFUSED = 2


def installed_for() -> str:
    """動いているこのアプリが、だれ用に入れてあるか。インストーラーで入れたものでなければ、空。"""
    here = Path(sys.executable).resolve().parent
    # インストーラーは 32 ビットなので、そちらの置き場に書く。
    access = winreg.KEY_READ | winreg.KEY_WOW64_32KEY
    name = rf"Software\Microsoft\Windows\CurrentVersion\Uninstall\{APP_ID}_is1"
    for root, who in ((winreg.HKEY_CURRENT_USER, FOR_ME), (winreg.HKEY_LOCAL_MACHINE, FOR_EVERYONE)):
        with contextlib.suppress(OSError), winreg.OpenKey(root, name, access=access) as key:
            # 自分用とみんな用が、並んで入っていることもある。
            if Path(winreg.QueryValueEx(key, "InstallLocation")[0]).resolve() == here:
                return who
    return ""


def hold(mutex: str) -> pywintypes.HANDLEType:
    """目印を立てる。返したものを閉じるか、このアプリが終わると、消える。"""
    return win32event.CreateMutex(None, False, mutex)


def is_running(mutex: str) -> bool:
    try:
        win32event.OpenMutex(win32con.SYNCHRONIZE, False, mutex).Close()
    except pywintypes.error as error:
        # 管理者の権限で動いているものの目印は、あっても開かせてもらえないことがある。
        return error.winerror == winerror.ERROR_ACCESS_DENIED
    return True


def start(update: Update, installer: Path, log: Path, stop_if_cancelled: Callable[[], None]) -> bool:
    """インストーラーを始めて、用意ができるまで待つ。管理者の許可を断られたら False。

    アプリを閉じるのは、これが True を返してから。先に閉じると、許可を断られたときや、会社の決まりで止められたときに、
    画面に何も残らない。待つ時間は切らない（許可を聞く画面を開いたまま、担当者を呼びに行くこともある）。
    """
    if is_running(SETUP_MUTEX):
        raise UpdateProblem("setup", "another installer of this app is already open")
    try:
        # 何も聞かない入れ方では、インストーラーは空きを確かめない。
        free = shutil.disk_usage(Path(sys.executable).parent).free
        if free < ROOM_BYTES:
            raise UpdateProblem("disk", f"{free} bytes free for the app, {ROOM_BYTES} needed")
        # 確かめたものと、始まるものが、同じであること。始まり切るまで、だれにも触らせない。
        with _locked(installer) as (file, path):
            same = os.fstat(file.fileno()).st_size == update.size
            if not same or hashlib.file_digest(file, "sha256").hexdigest() != update.sha256:
                raise UpdateProblem("damaged", f"{installer.name} has changed since it was downloaded")
            log.parent.mkdir(parents=True, exist_ok=True)
            log.unlink(missing_ok=True)
            process = _launch([path, *_switches(log)])
            while process.poll() is None:
                if is_running(SETUP_MUTEX):
                    return True
                try:
                    stop_if_cancelled()
                except Cancelled:
                    # 止められるのは外側の exe だけで、別のプロセスの本体は、あとでアプリを閉じて入れ替えてしまう。
                    # もう 1 つ動いているように見せて、本体に自分でやめてもらう。
                    with contextlib.closing(hold(SETUP_MUTEX)):
                        process.wait()
                    raise
                time.sleep(0.1)
    except OSError as error:
        # 確かめるまでは読めていたので、このパソコンの中の何か（ウイルス対策や、会社の決まり）が止めている。
        raise UpdateProblem("blocked_here", str(error)) from error
    if process.returncode == _REFUSED:
        return False
    raise UpdateProblem("setup", f"the installer ended with exit code {process.returncode}\n{last_lines(log)}")


def _switches(log: Path) -> list[str]:
    who = installed_for()
    switches = [
        # 進み具合だけを見せる（/VERYSILENT だと、アプリが消えて、何も起きていないように見える）。
        "/SILENT",
        "/SUPPRESSMSGBOXES",
        # 途中でやめるかを聞く画面は、上の指定でも止められない。
        "/NOCANCEL",
        "/NORESTART",
        who,
        "/InAppUpdate=1",
        f"/LOG={log}",
    ]
    if who == FOR_ME:
        # 付けないと、インストーラーの守りが新しい版のアプリまで届き、近道（ジャンクション）の先にある書類が、次に開き
        # 直すまで読めない。みんな用のときは、管理者の権限で動くインストーラーを守るものなので、外さない。
        switches.append("/NOREDIRECTIONGUARD")
    return switches


@contextlib.contextmanager
def _locked(path: Path) -> Iterator[tuple[BinaryIO, str]]:
    """開いているあいだ、書き換えも、差し替えもさせない。返すのは、中身と、本当の場所。

    場所は、開いたものから聞き直す。教わった場所の途中に近道（ジャンクション）があると、その行き先を変えるだけで、
    確かめたものとは別のものを始めさせることができる。
    """
    try:
        handle = win32file.CreateFile(
            str(path), win32con.GENERIC_READ, win32con.FILE_SHARE_READ, None, win32con.OPEN_EXISTING, 0, None
        )
        place = win32file.GetFinalPathNameByHandle(handle, 0)
    except pywintypes.error as error:
        raise OSError(None, error.strerror, str(path), error.winerror) from error
    with open(msvcrt.open_osfhandle(handle.Detach(), os.O_RDONLY), "rb") as file:
        yield file, place.replace("\\\\?\\UNC\\", "\\\\").replace("\\\\?\\", "")


def _launch(command: list[str]) -> subprocess.Popen:
    """PyInstaller がこの版のために足したものを、外してから始める。

    そのまま渡すと、インストーラーを通って新しい版のアプリまで届き、もう無い前の版の部品を探しに行く。
    """
    environment = {name: value for name, value in os.environ.items() if not name.startswith("_PYI_")}
    ours = getattr(sys, "_MEIPASS", None)
    if ours:
        environment.pop("QT_PLUGIN_PATH", None)
        environment.pop("QML2_IMPORT_PATH", None)
        folders = environment.get("PATH", "").split(os.pathsep)
        environment["PATH"] = os.pathsep.join(folder for folder in folders if not folder.startswith(ours))
    kernel32 = ctypes.windll.kernel32
    before = ctypes.create_unicode_buffer(32768)
    kernel32.GetDllDirectoryW(len(before), before)
    kernel32.SetDllDirectoryW(None)
    try:
        return subprocess.Popen(command, env=environment)
    finally:
        # 断られたら、このアプリはまだ動き続ける。
        kernel32.SetDllDirectoryW(before.value or None)


def last_lines(log: Path) -> str:
    """インストーラーの記録の終わり（うまくいかなかった理由は、ここにしか残らない）。"""
    try:
        return "\n".join(log.read_text("utf-8-sig", "replace").splitlines()[-25:])
    except OSError as error:
        return f"no log of the installer ({error})"
