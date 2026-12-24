"""会社のプロキシのユーザー名とパスワード。聞くのも、しまうのも、Windows に任せる。

使うのは、Windows のログオン情報では通れないプロキシのときだけ（client.py）。

**聞くのは「Windows セキュリティ」の画面。** アプリの中に自前の入力欄を作ると、何のパスワードを欲しがっているのか
分からない、怪しい画面に見える（本物の怪しい画面と、見分けも付かない）。

**しまうのは「資格情報マネージャー」。** このアプリの設定ファイルには書かない。Windows がその利用者のものとして
暗号化し、利用者はコントロール パネルから、いつでも見て、消せる。

**黙って使うのは、前に通ったときと同じ聞き方をされたときだけ**（`find`）。ノート PC を持って出た先には、会社のプロキシと
同じ名前を名乗る偽物がいるかもしれない。「暗号化しないで送って」と言われるまま、覚えているパスワードを渡さない。

**断られたものは、その場で消し、二度と送らない**（`refuse`）。会社のパスワードは定期的に変わる。古いパスワードを黙って
送り続けると、会社のアカウントのほうがロックされ、更新どころか仕事が止まる。
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
from typing import NamedTuple

import pywintypes  # type: ignore
import win32cred  # type: ignore
import win32net  # type: ignore

# 保存したもの（書いた日時が付いている）を読むと、pywin32 が中からこれを読み込む。ここに書いておかないと、固めた exe に
# 入らず、「保存する」を選んだ人だけ、次から更新が必ず失敗する。
import win32timezone  # type: ignore  # noqa: F401

_ERROR_CANCELLED = 1223
_ERROR_LOGON_FAILURE = 1326
_GENERIC = 0x1
_CHECKBOX = 0x2
_PACK_GENERIC = 0x4
_LONGEST_NAME = 514
_LONGEST_PASSWORD = 257
# 資格情報マネージャーの「コメント」に書ける長さ（CRED_MAX_STRING_LENGTH）。
_LONGEST_COMMENT = 256
_JOINED_TO_DOMAIN = 3

_TARGET = "RakuPrint:proxy:{proxy}"


class Login(NamedTuple):
    user: str
    password: str

    def __repr__(self) -> str:
        # ログや例外の文面に、パスワードが混ざらないように。
        return f"Login(user={self.user!r})"


# どの入れ物も、プロキシの名前（小文字）で引く。「聞き方」は、認証の種類とプロキシの名乗り（`Basic Kaisha Proxy`）。
# 入力してもらって、まだ試していないものと、「このパソコンに保存する」が選ばれたか。
_typed: dict[str, tuple[Login, bool]] = {}
# 通ったものと、そのときの聞き方。アプリを閉じるまで覚えておく。
_accepted: dict[str, tuple[Login, str]] = {}
# 断られたもの（プロキシ・聞き方・入れたもの）。
_refused: set[tuple[str, str, Login]] = set()


def in_a_domain() -> bool:
    """このパソコンが、会社のドメインに入っているか。"""
    try:
        return win32net.NetGetJoinInformation()[1] == _JOINED_TO_DOMAIN
    except pywintypes.error:
        return False


def typed(proxy: str) -> Login | None:
    """入力してもらって、まだ試していないもの。"""
    return _typed[proxy][0] if proxy in _typed else None


def forget(proxy: str) -> None:
    """入力してもらったものを、送らずに捨てる。"""
    _typed.pop(proxy, None)


def find(proxy: str, asked: str) -> Login | None:
    """前に、この聞き方で通ったもの。無ければ None。"""
    login, before = _accepted.get(proxy) or _saved(proxy)
    return login if before == asked[:_LONGEST_COMMENT] else None


def _saved(proxy: str) -> tuple[Login | None, str]:
    try:
        entry = win32cred.CredRead(_TARGET.format(proxy=proxy), win32cred.CRED_TYPE_GENERIC)
    except pywintypes.error:
        return None, ""
    password = bytes(entry["CredentialBlob"] or b"").decode("utf-16-le", "replace")
    return Login(str(entry["UserName"] or ""), password), str(entry["Comment"] or "")


def remember(proxy: str, login: Login, save: bool) -> None:
    """入力してもらったもの。次に、このプロキシに試す。`save` なら、通ったあとで、このパソコンに保存する。"""
    _typed[proxy] = login, save


def accept(proxy: str, asked: str, login: Login) -> None:
    """通ったので、覚える。"""
    _refused.discard((proxy, asked, login))
    _accepted[proxy] = login, asked[:_LONGEST_COMMENT]
    _login, save = _typed.pop(proxy, (login, False))
    if not save:
        return
    entry = {
        "Type": win32cred.CRED_TYPE_GENERIC,
        "TargetName": _TARGET.format(proxy=proxy),
        "UserName": login.user,
        "CredentialBlob": login.password,
        "Persist": win32cred.CRED_PERSIST_LOCAL_MACHINE,
        "Comment": asked[:_LONGEST_COMMENT],
    }
    try:
        win32cred.CredWrite(entry, 0)
    except pywintypes.error:
        # 会社の決まりで、保存を禁じていることがある。このアプリを閉じるまでは、上で覚えたものが使える。
        pass


def refuse(proxy: str, asked: str, login: Login) -> None:
    """断られたので、消す。もう一度入力してもらうまで、同じものは送らない。"""
    _refused.add((proxy, asked, login))
    if typed(proxy) == login:
        del _typed[proxy]
    if _accepted.get(proxy, (None, ""))[0] == login:
        del _accepted[proxy]
    if _saved(proxy)[0] == login:
        win32cred.CredDelete(_TARGET.format(proxy=proxy), win32cred.CRED_TYPE_GENERIC, 0)


def was_refused(proxy: str, asked: str, login: Login) -> bool:
    return (proxy, asked, login) in _refused


# ---- 聞く ----


class _UiInfo(ctypes.Structure):
    _fields_ = [
        ("size", wintypes.DWORD),
        ("parent", wintypes.HWND),
        ("message", wintypes.LPCWSTR),
        ("caption", wintypes.LPCWSTR),
        ("banner", wintypes.HANDLE),
    ]


_credui = ctypes.WinDLL("credui.dll", use_last_error=True, winmode=0x800)
_prompt = _credui.CredUIPromptForWindowsCredentialsW
_prompt.argtypes = [
    ctypes.POINTER(_UiInfo),
    wintypes.DWORD,
    ctypes.POINTER(wintypes.ULONG),
    ctypes.c_void_p,
    wintypes.ULONG,
    ctypes.POINTER(ctypes.c_void_p),
    ctypes.POINTER(wintypes.ULONG),
    ctypes.POINTER(wintypes.BOOL),
    wintypes.DWORD,
]
_prompt.restype = wintypes.DWORD
_pack = _credui.CredPackAuthenticationBufferW
_pack.argtypes = [wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD)]
_pack.restype = wintypes.BOOL
_unpack = _credui.CredUnPackAuthenticationBufferW
_unpack.argtypes = [
    wintypes.DWORD,
    ctypes.c_void_p,
    wintypes.DWORD,
    wintypes.LPWSTR,
    ctypes.POINTER(wintypes.DWORD),
    wintypes.LPWSTR,
    ctypes.POINTER(wintypes.DWORD),
    wintypes.LPWSTR,
    ctypes.POINTER(wintypes.DWORD),
]
_unpack.restype = wintypes.BOOL
_free = ctypes.WinDLL("ole32.dll", winmode=0x800).CoTaskMemFree
_free.argtypes = [ctypes.c_void_p]
_free.restype = None


def _packed(user: str) -> ctypes.Array:
    """画面に、はじめから入れておくユーザー名。"""
    size = wintypes.DWORD()
    _pack(_PACK_GENERIC, user, "", None, size)
    buffer = ctypes.create_string_buffer(size.value)
    if not _pack(_PACK_GENERIC, user, "", buffer, size):
        raise ctypes.WinError(ctypes.get_last_error())
    return buffer


def _unpacked(address: int, size: int) -> Login:
    user = ctypes.create_unicode_buffer(_LONGEST_NAME)
    password = ctypes.create_unicode_buffer(_LONGEST_PASSWORD)
    no_domain = wintypes.DWORD()
    lengths = wintypes.DWORD(len(user)), wintypes.DWORD(len(password))
    try:
        if not _unpack(0, address, size, user, lengths[0], None, no_domain, password, lengths[1]):
            raise ctypes.WinError(ctypes.get_last_error())
        return Login(user.value.strip(), password.value)
    finally:
        ctypes.memset(password, 0, ctypes.sizeof(password))


def ask(caption: str, message: str, refused: Login | None, window: int) -> tuple[Login, bool] | None:
    """「Windows セキュリティ」の画面で聞く。返すのは、入力されたものと、「記憶する」が選ばれたか。やめたら None。

    `refused` は、さっき入れて断られたもの。Windows が「ユーザー名またはパスワードが正しくありません」と添える。
    """
    info = _UiInfo(ctypes.sizeof(_UiInfo), window, message, caption, None)
    before = _packed(refused.user) if refused else None
    package, address, size, save = wintypes.ULONG(), ctypes.c_void_p(), wintypes.ULONG(), wintypes.BOOL()
    result = _prompt(
        info,
        _ERROR_LOGON_FAILURE if refused else 0,
        package,
        before,
        len(before) if before else 0,
        address,
        size,
        save,
        _GENERIC | _CHECKBOX,
    )
    if result == _ERROR_CANCELLED:
        return None
    if result:
        raise ctypes.WinError(result)
    try:
        return _unpacked(address.value, size.value), bool(save.value)
    finally:
        # 受け取った側が、消してから返す決まり。
        ctypes.memset(address, 0, size.value)
        _free(address)
