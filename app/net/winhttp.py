"""Windows の HTTP 通信（WinHTTP）の、薄い包み。

**なぜ Python の urllib を使わないか。** 会社のネットワークで、Edge と同じようにつなぐため。プロキシの自動設定
（PAC・WPAD）、Windows のログオン情報でのプロキシ認証（Kerberos・NTLM）、Windows に入れてある会社の証明書を、
WinHTTP は Windows 自身のやり方で扱う。urllib と Python の ssl では、どれも無いか、足りない。

ここに置くのは「WinHTTP をどう呼ぶか」だけ。どの道を試すか・何回やり直すか・どう言い換えるかは client.py が決める。

**なぜ非同期で使うか。** 同期のままでは、返事を待っているハンドルを別のスレッドから閉じてはいけない（Microsoft が
禁じている。競合する）。非同期なら、閉じればその場で打ち切れるので、プロキシが黙っていても、「中止」を押したときや
アプリを閉じたときに待たされない。
https://learn.microsoft.com/windows/win32/api/winhttp/nf-winhttp-winhttpclosehandle
"""

from __future__ import annotations

import ctypes
import itertools
import queue
import re
import sys
import time
from ctypes import wintypes
from typing import Any, Callable, NamedTuple
from urllib.parse import urlsplit

# 使う定数だけ（名前は winhttp.h のまま）。
WINHTTP_ACCESS_TYPE_NO_PROXY = 1
WINHTTP_ACCESS_TYPE_NAMED_PROXY = 3
WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY = 4

WINHTTP_AUTH_TARGET_PROXY = 1
WINHTTP_AUTH_SCHEME_BASIC = 0x01
WINHTTP_AUTH_SCHEME_NTLM = 0x02
WINHTTP_AUTH_SCHEME_DIGEST = 0x08
WINHTTP_AUTH_SCHEME_NEGOTIATE = 0x10

ERROR_WINHTTP_TIMEOUT = 12002
ERROR_WINHTTP_NAME_NOT_RESOLVED = 12007
ERROR_WINHTTP_LOGIN_FAILURE = 12015
ERROR_WINHTTP_CANNOT_CONNECT = 12029
ERROR_WINHTTP_CONNECTION_ERROR = 12030
ERROR_WINHTTP_RESEND_REQUEST = 12032
ERROR_WINHTTP_CLIENT_AUTH_CERT_NEEDED = 12044
ERROR_WINHTTP_HEADER_NOT_FOUND = 12150
ERROR_WINHTTP_INVALID_SERVER_RESPONSE = 12152
ERROR_WINHTTP_BAD_AUTO_PROXY_SCRIPT = 12166
ERROR_WINHTTP_UNABLE_TO_DOWNLOAD_SCRIPT = 12167
ERROR_WINHTTP_SECURE_FAILURE = 12175
ERROR_WINHTTP_UNHANDLED_SCRIPT_TYPE = 12176
ERROR_WINHTTP_SCRIPT_EXECUTION_ERROR = 12177
ERROR_WINHTTP_AUTO_PROXY_SERVICE_ERROR = 12178
ERROR_WINHTTP_AUTODETECTION_FAILED = 12180
ERROR_WINHTTP_SECURE_FAILURE_PROXY = 12188

# 証明書のどこが悪かったか（WINHTTP_CALLBACK_STATUS_SECURE_FAILURE に付いてくる）。
CERTIFICATE_PROBLEMS = {
    0x01: "CERT_REV_FAILED",
    0x02: "INVALID_CERT",
    0x04: "CERT_REVOKED",
    0x08: "INVALID_CA",
    0x10: "CERT_CN_INVALID",
    0x20: "CERT_DATE_INVALID",
    0x40: "CERT_WRONG_USAGE",
    0x80000000: "SECURITY_CHANNEL_ERROR",
}

_FLAG_ASYNC = 0x10000000
_FLAG_SECURE = 0x00800000
_FLAG_REFRESH = 0x00000100

_OPTION_CONTEXT_VALUE = 45
_OPTION_CLIENT_CERT_CONTEXT = 47
_OPTION_AUTOLOGON_POLICY = 77
_OPTION_SERVER_CERT_CONTEXT = 78
_OPTION_SECURE_PROTOCOLS = 84
_OPTION_REDIRECT_POLICY = 88
_OPTION_RECEIVE_RESPONSE_TIMEOUT = 7
_OPTION_RECEIVE_PROXY_CONNECT_RESPONSE = 103
_OPTION_IS_PROXY_CONNECT_RESPONSE = 104
_OPTION_IPV6_FAST_FALLBACK = 140

_AUTOLOGON_MEDIUM = 0
_AUTOLOGON_HIGH = 2
_AUTOLOGON_PROXY_ONLY = 3
_REDIRECT_NEVER = 0
_TLS_1_2 = 0x0800
_TLS_1_3 = 0x2000

_QUERY_STATUS_CODE_AS_NUMBER = 19 | 0x20000000
_QUERY_CUSTOM = 65535

_STATUS_RESOLVING_NAME = 0x00000001
_STATUS_CONNECTED = 0x00000008
_STATUS_REQUEST_SENT = 0x00000020
_STATUS_HANDLE_CLOSING = 0x00000800
_STATUS_SECURE_FAILURE = 0x00010000
_STATUS_HEADERS_AVAILABLE = 0x00020000
_STATUS_DATA_AVAILABLE = 0x00040000
_STATUS_READ_COMPLETE = 0x00080000
_STATUS_REQUEST_ERROR = 0x00200000
_STATUS_SENDREQUEST_COMPLETE = 0x00400000
_WATCHED = (
    _STATUS_RESOLVING_NAME
    | _STATUS_CONNECTED
    | _STATUS_REQUEST_SENT
    | _STATUS_HANDLE_CLOSING
    | _STATUS_SECURE_FAILURE
    | _STATUS_HEADERS_AVAILABLE
    | _STATUS_DATA_AVAILABLE
    | _STATUS_READ_COMPLETE
    | _STATUS_REQUEST_ERROR
    | _STATUS_SENDREQUEST_COMPLETE
)
_INVALID_CALLBACK = ctypes.c_void_p(-1).value

_READ_SIZE = 64 * 1024
# 中止されていないかを見る間隔。
_POLL_SECONDS = 0.1
# 1 つの番地につながるまで待つ長さ。
_CONNECT_SECONDS = 10.0
# 打ち切ったあと、WinHTTP が手を離すのを待つ長さ（ふだんは 0.01 秒もかからない）。
_CLOSING_SECONDS = 2.0


class WinHttpError(Exception):
    """WinHTTP の失敗。`code` は winhttp.h の ERROR_WINHTTP_*、`certificate` は証明書のどこが悪かったか。

    証明書が悪かったときは、`owner` がその証明書の持ち主、`issuer` が発行したところ。どの機器が割り込んだのかが分かる。
    """

    def __init__(self, function: str, code: int, certificate: int = 0, owner: str = "", issuer: str = "") -> None:
        problems = [name for bit, name in CERTIFICATE_PROBLEMS.items() if certificate & bit]
        if owner or issuer:
            problems.append(f'certificate of "{owner}" issued by "{issuer}"')
        super().__init__(f"{function} failed with {code}" + (f" ({', '.join(problems)})" if problems else ""))
        self.function = function
        self.code = code
        self.certificate = certificate
        self.issuer = issuer
        # 頼みごとが相手に届いてからの失敗か（Request.sent）。
        self.sent = False


class Cancelled(Exception):
    """利用者（かアプリの終了）が、途中でやめた。"""


class _AsyncResult(ctypes.Structure):
    _fields_ = [("result", ctypes.c_size_t), ("error", wintypes.DWORD)]


class _UserProxyConfig(ctypes.Structure):
    # 文字列は GlobalFree で返す決まりなので、c_wchar_p（Python が写しだけを持ち、元の番地を失う）にしない。
    _fields_ = [
        ("auto_detect", wintypes.BOOL),
        ("pac_url", ctypes.c_void_p),
        ("proxy", ctypes.c_void_p),
        ("bypass", ctypes.c_void_p),
    ]


class _ProxyInfo(ctypes.Structure):
    _fields_ = [("access_type", wintypes.DWORD), ("proxy", ctypes.c_void_p), ("bypass", ctypes.c_void_p)]


class _AutoProxyOptions(ctypes.Structure):
    _fields_ = [
        ("flags", wintypes.DWORD),
        ("auto_detect_flags", wintypes.DWORD),
        ("pac_url", wintypes.LPCWSTR),
        ("reserved_pointer", ctypes.c_void_p),
        ("reserved", wintypes.DWORD),
        ("auto_logon", wintypes.BOOL),
    ]


# System32 のものだけを読む（exe の隣に置かれた、同じ名前の別物を拾わない）。
_dll = ctypes.WinDLL("winhttp.dll", use_last_error=True, winmode=0x800)
_CALLBACK_TYPE = ctypes.WINFUNCTYPE(
    None, ctypes.c_void_p, ctypes.c_size_t, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD
)


def _api(name: str, *arguments: Any, result: Any = wintypes.BOOL) -> Any:
    """失敗したら WinHttpError になる関数にして返す。"""
    function = getattr(_dll, name)
    function.argtypes = arguments
    function.restype = result

    def check(value: Any, _function: Any, _arguments: Any) -> Any:
        if not value:
            raise WinHttpError(name, ctypes.get_last_error())
        return value

    function.errcheck = check
    return function


_DWORD_OUT = ctypes.POINTER(wintypes.DWORD)
_open = _api(
    "WinHttpOpen",
    wintypes.LPCWSTR,
    wintypes.DWORD,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    wintypes.DWORD,
    result=ctypes.c_void_p,
)
_connect = _api(
    "WinHttpConnect", ctypes.c_void_p, wintypes.LPCWSTR, wintypes.WORD, wintypes.DWORD, result=ctypes.c_void_p
)
_open_request = _api(
    "WinHttpOpenRequest",
    ctypes.c_void_p,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    ctypes.c_void_p,
    wintypes.DWORD,
    result=ctypes.c_void_p,
)
_set_timeouts = _api("WinHttpSetTimeouts", ctypes.c_void_p, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int)
_set_option = _api("WinHttpSetOption", ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD)
_query_option = _api("WinHttpQueryOption", ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p, _DWORD_OUT)
_send_request = _api(
    "WinHttpSendRequest",
    ctypes.c_void_p,
    wintypes.LPCWSTR,
    wintypes.DWORD,
    ctypes.c_void_p,
    wintypes.DWORD,
    wintypes.DWORD,
    ctypes.c_size_t,
)
_receive_response = _api("WinHttpReceiveResponse", ctypes.c_void_p, ctypes.c_void_p)
_query_headers = _api(
    "WinHttpQueryHeaders",
    ctypes.c_void_p,
    wintypes.DWORD,
    wintypes.LPCWSTR,
    ctypes.c_void_p,
    _DWORD_OUT,
    _DWORD_OUT,
)
_query_auth_schemes = _api("WinHttpQueryAuthSchemes", ctypes.c_void_p, _DWORD_OUT, _DWORD_OUT, _DWORD_OUT)
_set_credentials = _api(
    "WinHttpSetCredentials",
    ctypes.c_void_p,
    wintypes.DWORD,
    wintypes.DWORD,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    ctypes.c_void_p,
)
_query_data_available = _api("WinHttpQueryDataAvailable", ctypes.c_void_p, ctypes.c_void_p)
_read_data = _api("WinHttpReadData", ctypes.c_void_p, ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p)
_close_handle = _api("WinHttpCloseHandle", ctypes.c_void_p)
_get_user_proxy = _api("WinHttpGetIEProxyConfigForCurrentUser", ctypes.POINTER(_UserProxyConfig))
_get_machine_proxy = _api("WinHttpGetDefaultProxyConfiguration", ctypes.POINTER(_ProxyInfo))
_get_proxy_for_url = _api(
    "WinHttpGetProxyForUrl",
    ctypes.c_void_p,
    wintypes.LPCWSTR,
    ctypes.POINTER(_AutoProxyOptions),
    ctypes.POINTER(_ProxyInfo),
)
_set_status_callback = _dll.WinHttpSetStatusCallback
_set_status_callback.argtypes = [ctypes.c_void_p, _CALLBACK_TYPE, wintypes.DWORD, ctypes.c_size_t]
_set_status_callback.restype = ctypes.c_void_p
_global_free = ctypes.WinDLL("kernel32.dll", winmode=0x800).GlobalFree
_global_free.argtypes = [ctypes.c_void_p]
_global_free.restype = ctypes.c_void_p

_CERT_NAME_SIMPLE_DISPLAY_TYPE = 4
_CERT_NAME_ISSUER_FLAG = 1
_crypt32 = ctypes.WinDLL("crypt32.dll", winmode=0x800)
_get_certificate_name = _crypt32.CertGetNameStringW
_get_certificate_name.argtypes = [
    ctypes.c_void_p,
    wintypes.DWORD,
    wintypes.DWORD,
    ctypes.c_void_p,
    wintypes.LPWSTR,
    wintypes.DWORD,
]
_get_certificate_name.restype = wintypes.DWORD
_free_certificate = _crypt32.CertFreeCertificateContext
_free_certificate.argtypes = [ctypes.c_void_p]
_free_certificate.restype = wintypes.BOOL


# 番号 → まだ閉じ切っていない Request。WinHTTP が「閉じた」と知らせてくるまで持ち続ける。持っていないと、
# 打ち切った直後に、もう無いバッファーへ WinHTTP が書き込むことになる。
_alive: dict[int, Request] = {}
_numbers = itertools.count(1)


@_CALLBACK_TYPE
def _on_status(_handle: int, number: int, status: int, information: int, length: int) -> None:
    """WinHTTP が、自分のスレッドから呼ぶ。することは、知らせを列に入れるだけ。"""
    request = _alive.get(number)
    if request is None:
        return
    detail: Any = None
    if status == _STATUS_REQUEST_ERROR:
        detail = ctypes.cast(information, ctypes.POINTER(_AsyncResult)).contents.error
    elif status in (_STATUS_SECURE_FAILURE, _STATUS_DATA_AVAILABLE):
        detail = ctypes.cast(information, ctypes.POINTER(wintypes.DWORD)).contents.value
    elif status == _STATUS_RESOLVING_NAME:
        detail = ctypes.wstring_at(information) if information else ""
    elif status == _STATUS_READ_COMPLETE:
        detail = length
    elif status == _STATUS_HANDLE_CLOSING:
        _alive.pop(number, None)
    request._events.put((status, detail))


def _tls_versions(build: int) -> int:
    """Windows 10 は TLS 1.3 に対応していないのに、使うように頼めてしまう。対応は Windows 11 と Server 2022 から。

    https://learn.microsoft.com/windows/win32/secauthn/protocols-in-tls-ssl--schannel-ssp-
    """
    return _TLS_1_2 | (_TLS_1_3 if build >= 20348 else 0)


def _set_number(handle: int, option: int, value: int) -> None:
    number = wintypes.DWORD(value)
    _set_option(handle, option, ctypes.byref(number), ctypes.sizeof(number))


def _milliseconds(seconds: float) -> int:
    return int(seconds * 1000)


class Session:
    """外へ出る 1 本の道（プロキシの決め方）。with で使う。"""

    def __init__(self, agent: str, access_type: int, proxy: str | None = None, bypass: str | None = None) -> None:
        self.handle: int | None = _open(agent, access_type, proxy, bypass, _FLAG_ASYNC)
        _set_number(self.handle, _OPTION_SECURE_PROTOCOLS, _tls_versions(sys.getwindowsversion().build))
        try:
            _set_number(self.handle, _OPTION_IPV6_FAST_FALLBACK, 1)
        except WinHttpError:
            # 古い Windows 10 には無い。無くてもつながる（IPv6 が途切れているところで、少し待つだけ）。
            pass

    def __enter__(self) -> Session:
        return self

    def __exit__(self, *_error: object) -> None:
        self.close()

    def close(self) -> None:
        if self.handle is not None:
            handle, self.handle = self.handle, None
            _close_handle(handle)


class Request:
    """1 つの https の URL への GET。with で使い、抜けるときに必ず打ち切る。

    `cancelled` が True を返したら、どこで待っていても、すぐに Cancelled で抜ける。
    """

    def __init__(self, session: Session, url: str, headers: dict[str, str], cancelled: Callable[[], bool]) -> None:
        parts = urlsplit(url)
        if parts.scheme != "https" or not parts.hostname:
            raise ValueError("only https URLs can be requested")
        # つなぎに行った先の名前（プロキシを通るなら、そのプロキシの名前）を、行った順に。どこを通ったかが分かる。
        # WinHTTP が前の接続を使い回したときは、増えない。
        self.contacted: list[str] = []
        # 誰か（プロキシか、サーバー）につながったか。そのあとの失敗なら、線は生きていて、途中で切られたということ。
        self.connected = False
        # 頼みごとが、相手（プロキシを通るなら、その向こうのサーバー）に届いたか。
        self.sent = False
        # いまの返事のステータス（まだなら 0）。
        self.status = 0
        self._cancelled = cancelled
        self._headers = "".join(f"{name}: {value}\r\n" for name, value in headers.items())
        self._events: queue.SimpleQueue[tuple[int, Any]] = queue.SimpleQueue()
        self._buffer = ctypes.create_string_buffer(_READ_SIZE)
        self._certificate = 0
        self._number = next(_numbers)
        self._connection: int | None = _connect(session.handle, parts.hostname, parts.port or 443, 0)
        self._handle: int | None = None
        try:
            target = (parts.path or "/") + (f"?{parts.query}" if parts.query else "")
            self._handle = _open_request(
                self._connection, "GET", target, None, None, None, _FLAG_SECURE | _FLAG_REFRESH
            )
            _set_number(self._handle, _OPTION_REDIRECT_POLICY, _REDIRECT_NEVER)
            # Windows のログオン情報は、誰に頼まれても自動では渡さない。渡すのは、相手がプロキシだと確かめて、
            # use_windows_login を呼んだときだけ。
            _set_number(self._handle, _OPTION_AUTOLOGON_POLICY, _AUTOLOGON_HIGH)
            # プロキシが断ったとき、その説明のページも読めるようにする。
            _set_number(self._handle, _OPTION_RECEIVE_PROXY_CONNECT_RESPONSE, 1)
            # 「そちらの証明書も、あれば見せて」と言う機器がある。「無い」と先に決めておかないと、WinHTTP は、こちらに
            # 聞きに戻ってきて（ERROR_WINHTTP_CLIENT_AUTH_CERT_NEEDED）、そこで止まる。ブラウザーは通れている。
            _set_option(self._handle, _OPTION_CLIENT_CERT_CONTEXT, None, 0)
            context = ctypes.c_size_t(self._number)
            _set_option(self._handle, _OPTION_CONTEXT_VALUE, ctypes.byref(context), ctypes.sizeof(context))
            _alive[self._number] = self
            if _set_status_callback(self._handle, _on_status, _WATCHED, 0) == _INVALID_CALLBACK:
                _alive.pop(self._number, None)
                raise WinHttpError("WinHttpSetStatusCallback", ctypes.get_last_error())
        except BaseException:
            self.close()
            raise

    def __enter__(self) -> Request:
        return self

    def __exit__(self, *_error: object) -> None:
        self.close()

    def close(self) -> None:
        """打ち切って、WinHTTP が手を離すまで待つ。

        待たないと、アプリを閉じるところと重なったときに、終わりかけの Python を WinHTTP が呼び、プロセスごと落ちる
        ことがある（実測で、500 回に 1〜6 回）。
        """
        for name in ("_handle", "_connection"):
            handle = getattr(self, name)
            if handle is not None:
                setattr(self, name, None)
                _close_handle(handle)
        deadline = time.monotonic() + _CLOSING_SECONDS
        while self._number in _alive:
            try:
                self._events.get(timeout=max(deadline - time.monotonic(), 0.001))
            except queue.Empty:
                break

    def _whose_certificate(self) -> tuple[str, str]:
        """相手が見せた証明書の、持ち主と、発行したところ。読めなければ空。"""
        certificate = ctypes.c_void_p()
        try:
            size = wintypes.DWORD(ctypes.sizeof(certificate))
            _query_option(self._handle, _OPTION_SERVER_CERT_CONTEXT, ctypes.byref(certificate), size)
        except WinHttpError:
            return "", ""
        names = []
        for flag in (0, _CERT_NAME_ISSUER_FLAG):
            # 相手が決める文字なので、長すぎるものは切る。
            name = ctypes.create_unicode_buffer(100)
            _get_certificate_name(certificate, _CERT_NAME_SIMPLE_DISPLAY_TYPE, flag, None, name, len(name))
            names.append(name.value)
        _free_certificate(certificate)
        return names[0], names[1]

    def _wait(self, wanted: int, seconds: float) -> tuple[int, Any]:
        """`wanted` のどれかの知らせを待つ。失敗の知らせ・時間切れ・中止は、例外にする。"""
        deadline = time.monotonic() + seconds
        while True:
            if self._cancelled():
                raise Cancelled()
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                raise WinHttpError("waiting for an answer", ERROR_WINHTTP_TIMEOUT)
            try:
                status, detail = self._events.get(timeout=min(_POLL_SECONDS, remaining))
            except queue.Empty:
                continue
            if status & wanted:
                return status, detail
            if status == _STATUS_REQUEST_ERROR:
                names = self._whose_certificate() if self._certificate else ()
                raise WinHttpError("the request", detail, self._certificate, *names)
            if status == _STATUS_SECURE_FAILURE:
                self._certificate |= detail
            elif status == _STATUS_CONNECTED:
                self.connected = True
            elif status == _STATUS_RESOLVING_NAME:
                # IPv6 の番地は、[ ] に入ってくる。
                self.contacted.append(detail.lower().strip("[]"))

    def send(self, reach_seconds: float, answer_seconds: float) -> int:
        """送って、返事の先頭（ステータス）まで受け取る。

        `reach_seconds` は相手に届くまで（プロキシ探し・接続・暗号化の準備の合計）、`answer_seconds` は届いてから
        返事が始まるまでの、待つ長さの上限。
        """
        # 1 つの番地に長く待ちすぎると、次の番地（予備のプロキシなど）を試す時間が残らない。
        connect = _milliseconds(min(reach_seconds, _CONNECT_SECONDS))
        answer = _milliseconds(answer_seconds)
        _set_timeouts(self._handle, connect, connect, answer, answer)
        _set_number(self._handle, _OPTION_RECEIVE_RESPONSE_TIMEOUT, answer)
        # 認証は何往復かかかることがある。終わらない相手に付き合わないよう、回数を切る。
        for _attempt in range(10):
            # 前の返事（プロキシの 407）のときの True が残っていると、まだ届いていないのに「届いた」ことになる。
            self.sent = False
            try:
                _send_request(self._handle, self._headers, len(self._headers), None, 0, 0, self._number)
                # SENDREQUEST_COMPLETE が来るのは、送り終わったときではなく、返事が始まったとき（実測）。それだけを
                # 待つと、届いたあとで黙っている相手（ウイルスを調べているプロキシ）を、「届かない」と取り違える。
                status, _ = self._wait(_STATUS_REQUEST_SENT | _STATUS_SENDREQUEST_COMPLETE, reach_seconds)
                # 前の接続を使い回したときは、「つながった」とは知らせてこない。
                self.sent = self.connected = True
                if status == _STATUS_REQUEST_SENT:
                    self._wait(_STATUS_SENDREQUEST_COMPLETE, answer_seconds)
                _receive_response(self._handle, None)
                self._wait(_STATUS_HEADERS_AVAILABLE, answer_seconds)
            except WinHttpError as error:
                if error.code != ERROR_WINHTTP_RESEND_REQUEST:
                    error.sent = self.sent
                    raise
                continue
            number = wintypes.DWORD()
            size = wintypes.DWORD(ctypes.sizeof(number))
            _query_headers(self._handle, _QUERY_STATUS_CODE_AS_NUMBER, None, ctypes.byref(number), size, None)
            self.status = number.value
            return self.status
        raise WinHttpError("the login", ERROR_WINHTTP_LOGIN_FAILURE)

    def headers(self, name: str) -> list[str]:
        """返事のヘッダー。同じ名前のものが並んでいれば、その全部。"""
        values: list[str] = []
        index = wintypes.DWORD()
        while True:
            # WinHTTP が受け取るヘッダーは、全部で 64 KB まで。どれだけ長くても、入り切る大きさにする。
            size = wintypes.DWORD(2 * 64 * 1024)
            buffer = ctypes.create_unicode_buffer(size.value // 2)
            try:
                _query_headers(self._handle, _QUERY_CUSTOM, name, buffer, size, index)
            except WinHttpError as error:
                if error.code == ERROR_WINHTTP_HEADER_NOT_FOUND:
                    return values
                raise
            values.append(buffer.value)

    def header(self, name: str) -> str:
        """返事のヘッダー。無ければ空。"""
        return next(iter(self.headers(name)), "")

    def read(self, seconds: float) -> bytes:
        """本文の続きを、届いた分だけ返す。終わりなら空。`seconds` は、何も届かないまま待つ長さ。"""
        # WinHttpReadData は、頼んだ大きさが埋まるまで戻らない（実測）。先に、届いている分を聞く。聞かないと、ウイルスを
        # 調べるあいだ、少しずつ渡してくるプロキシが、黙り込んだように見える。
        _query_data_available(self._handle, None)
        _, size = self._wait(_STATUS_DATA_AVAILABLE, seconds)
        # 0 でも読む。終わりかどうかを言えるのは、WinHttpReadData だけ（Microsoft の文書）。
        _read_data(self._handle, self._buffer, min(size or _READ_SIZE, _READ_SIZE), None)
        _, size = self._wait(_STATUS_READ_COMPLETE, seconds)
        return self._buffer.raw[:size]

    def asks_for_login(self) -> bool:
        """プロキシが、ユーザー名とパスワードを求めているか。

        **行き先のサーバーが 407 を返しても、False。** プロキシのふりをして、会社のパスワードを引き出そうとするもの。
        """
        return self.status == 407 and self.answered_by_proxy()

    def login_schemes(self) -> int:
        """相手が受け付ける認証の種類（WINHTTP_AUTH_SCHEME_* の和）。何も言ってこなければ 0。"""
        supported, first, target = wintypes.DWORD(), wintypes.DWORD(), wintypes.DWORD()
        try:
            _query_auth_schemes(self._handle, supported, first, target)
        except WinHttpError:
            return 0
        return supported.value

    def answered_by_proxy(self) -> bool:
        """いまの返事が、目当てのサーバーではなく、手前のプロキシのものか（つないでくれなかったときの返事）。"""
        number = wintypes.DWORD()
        size = wintypes.DWORD(ctypes.sizeof(number))
        _query_option(self._handle, _OPTION_IS_PROXY_CONNECT_RESPONSE, ctypes.byref(number), size)
        return bool(number.value)

    def use_windows_login(self, scheme: int) -> None:
        """次の send で、プロキシに、いまの Windows のログオン情報を使う（Negotiate と NTLM だけ）。

        WinHTTP の自動ログオンに任せないのは、任せると、最初の 407 のあとに接続を切るプロキシで失敗するため
        （ERROR_WINHTTP_INVALID_SERVER_RESPONSE）。407 を受け取ってから頼めば、どちらの型でも通る。
        """
        try:
            _set_number(self._handle, _OPTION_AUTOLOGON_POLICY, _AUTOLOGON_PROXY_ONLY)
        except WinHttpError:
            # PROXY_ONLY を知らない Windows 10。
            _set_number(self._handle, _OPTION_AUTOLOGON_POLICY, _AUTOLOGON_MEDIUM)
        _set_credentials(self._handle, WINHTTP_AUTH_TARGET_PROXY, scheme, None, None, None)

    def use_login(self, scheme: int, user: str, password: str) -> None:
        """次の send で、プロキシにこのユーザー名とパスワードを使う（1 回だけ使われ、WinHTTP は覚えない）。

        **1 つの Request に、1 回だけ。** 同じユーザー名とパスワードのまま、認証の種類だけを変えて頼み直しても、
        WinHTTP は黙って前の種類で送る（実測）。種類を変えるときは、Request から作り直す。
        """
        if scheme in (WINHTTP_AUTH_SCHEME_NEGOTIATE, WINHTTP_AUTH_SCHEME_NTLM) and not re.search(r"[\\@]", user):
            # ドメインの書いていない名前を、WinHTTP は「.」（プロキシの機械の中だけのアカウント）として送る。Edge は空の
            # まま送り、プロキシが自分のドメインを補う。Edge に合わせる（どちらも実測）。
            user = f"\\{user}"
        _set_credentials(self._handle, WINHTTP_AUTH_TARGET_PROXY, scheme, user, password, None)


class ProxySettings(NamedTuple):
    """Windows の「プロキシ」の設定を、そのまま読んだもの。"""

    auto_detect: bool
    pac_url: str
    proxy: str
    bypass: str


def _take_text(pointer: int | None) -> str:
    """WinHTTP が確保した文字列を写し取って、返す（解放は、受け取った側の決まり）。"""
    if not pointer:
        return ""
    try:
        return ctypes.wstring_at(pointer)
    finally:
        _global_free(pointer)


def user_proxy_settings() -> ProxySettings:
    """Windows の設定の「プロキシ」（インターネット オプション）。"""
    config = _UserProxyConfig()
    _get_user_proxy(config)
    return ProxySettings(
        bool(config.auto_detect), _take_text(config.pac_url), _take_text(config.proxy), _take_text(config.bypass)
    )


def machine_proxy_settings() -> ProxySettings:
    """このパソコン全体のプロキシ（`netsh winhttp set proxy` で決めるもの）。"""
    info = _ProxyInfo()
    _get_machine_proxy(info)
    return ProxySettings(False, "", _take_text(info.proxy), _take_text(info.bypass))


def proxy_from_script(session: Session, pac_url: str, url: str) -> str:
    """自動構成スクリプト（PAC）を、このプログラムの中で動かして、その URL に使うプロキシを得る。直接なら空。

    ふだんは Windows のサービス（WinHttpAutoProxySvc）が動かす。そのサービスが止めてあるパソコンのための予備。
    """
    options = _AutoProxyOptions(flags=0x00000002 | 0x00010000, pac_url=pac_url, auto_logon=True)
    info = _ProxyInfo()
    _get_proxy_for_url(session.handle, url, options, info)
    _take_text(info.bypass)
    return _take_text(info.proxy)
