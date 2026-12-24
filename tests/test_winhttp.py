"""WinHTTP の呼び方（app/net/winhttp.py）のうち、会社のネットワークの模型（test_net_client.py）からは見えないところ。

通信の相手は、どれもこの PC の中。WinHTTP が何をするつもりかは、本物の WinHTTP に聞いて確かめる。
"""

import ctypes
import math
import socket
import struct
import subprocess
import sys
import tempfile
import threading
import time
import types
import unittest
from ctypes import wintypes
from pathlib import Path
from unittest import mock

from app.net import winhttp
from app.net.winhttp import Cancelled, ProxySettings, Request, Session, WinHttpError
from tests.company_client import DEAD, TrustingRequest
from tests.company_network import Answer, FakeGitHub

ROOT = Path(__file__).resolve().parents[1]
TLS_1_2, TLS_1_3 = 0x0303, 0x0304
# 開いていない（もう閉じた）番号を渡したときの、Windows の答え。
ERROR_INVALID_HANDLE = 6


class WinHttpTestCase(unittest.TestCase):
    def setUp(self):
        self.github = self.enterContext(FakeGitHub())
        self.github.answer("127.0.0.1", "/", Answer(200, {"X-Login": ["NTLM", "Basic"]}, b"hello"))

    def patch(self, target, name, value):
        patcher = mock.patch.object(target, name, value)
        patcher.start()
        self.addCleanup(patcher.stop)
        return value

    def session(self) -> Session:
        return self.enterContext(Session("RakuPrint/test", winhttp.WINHTTP_ACCESS_TYPE_NO_PROXY))

    def request(self) -> Request:
        """この PC の中のサーバーへの、まだ送っていない頼みごと。"""
        return self.enterContext(TrustingRequest(self.session(), f"https://{self.github.address}/", {}, lambda: False))

    @staticmethod
    def number(request: Request, option: int) -> int:
        """その設定を、WinHTTP 自身が、いま、いくつだと思っているか。"""
        value = wintypes.DWORD()
        winhttp._query_option(request._handle, option, ctypes.byref(value), wintypes.DWORD(ctypes.sizeof(value)))
        return value.value


class AddressTest(WinHttpTestCase):
    def test_nothing_is_ever_asked_for_without_encryption(self):
        """途中の誰でも、中身を読めて、すり替えられる。"""
        session = self.enterContext(Session("RakuPrint/test", winhttp.WINHTTP_ACCESS_TYPE_NAMED_PROXY, DEAD))
        for url in ("http://github.com/x", "ftp://github.com/x", "github.com/x", "https:///x", ""):
            with self.subTest(url=url), self.assertRaises(ValueError):
                Request(session, url, {}, lambda: False).close()

    def test_an_address_without_a_path_is_the_front_page(self):
        """会社の「お知らせ」のページへの転送は、よく、最後の / を省いて書いてある。"""
        for rest in ("", "?reason=1"):
            with self.subTest(rest=rest):
                url = f"https://{self.github.address}{rest}"
                with TrustingRequest(self.session(), url, {}, lambda: False) as request:
                    request.send(20, 20)
                self.assertEqual(self.github.requests[-1].path, f"/{rest}")


class ErrorTest(unittest.TestCase):
    """担当者が見るのは、この 1 行だけのことがある。"""

    def test_every_fault_of_a_certificate_is_named(self):
        """番号は、winhttp.h の WINHTTP_CALLBACK_STATUS_FLAG_*。"""
        for flag, name in {
            0x01: "CERT_REV_FAILED",
            0x02: "INVALID_CERT",
            0x04: "CERT_REVOKED",
            0x08: "INVALID_CA",
            0x10: "CERT_CN_INVALID",
            0x20: "CERT_DATE_INVALID",
            0x40: "CERT_WRONG_USAGE",
            0x80000000: "SECURITY_CHANNEL_ERROR",
        }.items():
            with self.subTest(name):
                self.assertEqual(str(WinHttpError("it", 12175, flag)), f"it failed with 12175 ({name})")

    def test_only_what_is_known_about_a_certificate_is_said(self):
        for certificate, owner, issuer, words in (
            (0, "", "", ""),
            (0x18, "", "", " (INVALID_CA, CERT_CN_INVALID)"),
            (0x08, "a", "b", ' (INVALID_CA, certificate of "a" issued by "b")'),
            (0, "a", "", ' (certificate of "a" issued by "")'),
            (0, "", "b", ' (certificate of "" issued by "b")'),
        ):
            with self.subTest(words):
                self.assertEqual(
                    str(WinHttpError("it", 12175, certificate, owner, issuer)), f"it failed with 12175{words}"
                )


class EncryptionTest(WinHttpTestCase):
    def offered(self) -> set[int]:
        """最初の挨拶（ClientHello）に書いてある、使ってよい暗号化の版。相手は、この中から選ぶ。"""
        hellos: list[bytes] = []
        with socket.create_server(("127.0.0.1", 0)) as listener:
            # 誰も来なければ、失敗にする（いつまでも待つと、CI が時間切れになり、理由が分からない）。
            listener.settimeout(10)

            def listen() -> None:
                with listener.accept()[0] as sock, sock.makefile("rb") as reader:
                    head = reader.read(5)
                    hellos.append(reader.read(struct.unpack(">H", head[3:])[0]))

            thread = threading.Thread(target=listen)
            thread.start()
            url = f"https://127.0.0.1:{listener.getsockname()[1]}/"
            # 挨拶が届いたら、もう用は無い（切られたと分かるのと、中止するのと、どちらが先でもよい）。
            with Request(self.session(), url, {}, lambda: bool(hellos)) as request:
                with self.assertRaises((Cancelled, WinHttpError)):
                    request.send(10, 10)
            thread.join()
        return versions_in(hellos[0])

    def test_the_newest_encryption_is_offered_where_windows_has_it(self):
        """古い版（TLS 1.1 まで）は、破り方が知られている。1 つでも混ぜると、途中の機器が、それを選ばせられる。"""
        has_it = sys.getwindowsversion().build >= 20348  # Windows 11 と Server 2022 から
        self.assertEqual(self.offered(), {TLS_1_2, TLS_1_3} if has_it else {TLS_1_2})

    def test_windows_10_is_not_asked_for_what_it_cannot_do(self):
        """TLS 1.3 はまだ無いのに、使うように頼めてしまう。頼むと、GitHub につながらなくなる。"""
        self.patch(winhttp.sys, "getwindowsversion", lambda: types.SimpleNamespace(build=19045))
        self.assertEqual(self.offered(), {TLS_1_2})

    def test_every_windows_that_has_the_newest_encryption_uses_it(self):
        """Server 2022（ちょうど 20348）は、リモート デスクトップで、大勢がいっしょに使っている。

        頼む値そのものも見る。古い版を混ぜても、それを自分で切っている Windows（GitHub の runner）の挨拶には出てこない。
        """
        for build, versions in ((19045, 0x0800), (20347, 0x0800), (20348, 0x2800), (22000, 0x2800)):
            with self.subTest(build=build):
                self.assertEqual(winhttp._tls_versions(build), versions)


def versions_in(hello: bytes) -> set[int]:
    """ClientHello の supported_versions（TLS 1.3 で増えた欄）。無ければ、昔からある欄の版。"""
    at = 4 + 2 + 32  # 種類と長さ・版・乱数
    at += 1 + hello[at]  # セッション
    at += 2 + struct.unpack_from(">H", hello, at)[0]  # 暗号の種類
    at += 1 + hello[at]  # 圧縮
    end = at + 2 + struct.unpack_from(">H", hello, at)[0]
    at += 2
    while at < end:
        kind, size = struct.unpack_from(">HH", hello, at)
        if kind == 43:
            return set(struct.unpack_from(f">{hello[at + 4] // 2}H", hello, at + 5))
        at += 4 + size
    return {struct.unpack_from(">H", hello, 4)[0]}


class SendingTest(WinHttpTestCase):
    def test_every_line_of_a_header_is_read(self):
        """プロキシは、受け付ける認証を、1 行に 1 つずつ並べてくる。最初の行だけ見ると、使えるものを見落とす。"""
        request = self.request()
        self.assertEqual(request.send(20, 20), 200)
        self.assertEqual(request.headers("x-login"), ["NTLM", "Basic"])
        self.assertEqual(request.header("X-Login"), "NTLM")
        self.assertEqual((request.headers("X-Nothing"), request.header("X-Nothing")), ([], ""))

    def test_a_very_long_line_of_a_header_is_read(self):
        """転送の行き先には、長い署名が付いてくる。読めないと、インストーラーが届かない。"""
        place = "https://example.com/?" + "x" * 20_000
        self.github.answer("127.0.0.1", "/", Answer(302, {"Location": place}, b""))
        request = self.request()
        self.assertEqual(request.send(20, 20), 302)
        self.assertEqual(request.header("Location"), place)

    def test_a_header_that_cannot_be_read_is_not_taken_for_a_missing_one(self):
        """「無い」とみなすと、転送の行き先が空になり、「転送が多すぎます」という、見当違いの説明になる。"""
        request = self.request()
        request.send(20, 20)

        def broken(*_arguments):
            raise WinHttpError("WinHttpQueryHeaders", 14)

        self.patch(winhttp, "_query_headers", broken)
        with self.assertRaises(WinHttpError) as raised:
            request.header("Location")
        self.assertEqual(raised.exception.code, 14)

    def test_the_answer_is_only_asked_for_when_everything_has_left(self):
        """WinHTTP のマニュアルの決まり。この Windows は破っても動くが、ほかの版でも動くとは限らない。"""
        news, wait, receive = [], Request._wait, winhttp._receive_response

        def waited(request, *arguments):
            news.append(wait(request, *arguments))
            return news[-1]

        def received(*arguments):
            self.assertIn(winhttp._STATUS_SENDREQUEST_COMPLETE, [status for status, _detail in news])
            receive(*arguments)

        self.patch(Request, "_wait", waited)
        self.patch(winhttp, "_receive_response", received)
        self.assertEqual(self.request().send(20, 20), 200)

    def test_windows_waits_for_an_answer_as_long_as_the_app_wants(self):
        """WinHTTP がはじめから決めている長さ（30 秒と 90 秒）では、ウイルスを調べるプロキシを待ち切れない。"""
        request = self.request()
        request.send(45, 600)
        for name, option in (("send", 5), ("receive", 6), ("start of the answer", 7)):
            with self.subTest(name):
                self.assertEqual(self.number(request, option), 600_000)

    def test_one_silent_address_does_not_use_up_all_the_time(self):
        """全部を 1 つ目に使うと、2 つ目の番地（予備のプロキシなど）を試す時間が残らない。"""
        for reach, longest in ((45, 15_000), (2, 2_000)):
            request = self.request()
            request.send(reach, 600)
            for name, option in (("name", 2), ("connect", 3)):
                with self.subTest(name, reach=reach):
                    # 0 は「いつまでも待つ」。
                    self.assertIn(self.number(request, option), range(1, longest + 1))

    def ask_again(self, request: Request, times: float) -> list[int]:
        """認証の途中の WinHTTP のように、`times` 回まで「もう一度送って」と言う。返すのは、送られた回数の記録。"""
        real, sent = winhttp._send_request, []

        def send(*arguments):
            sent.append(len(sent))
            self.assertLess(len(sent), 50, "it never gives up")
            if len(sent) <= times:
                request._events.put((winhttp._STATUS_REQUEST_ERROR, winhttp.ERROR_WINHTTP_RESEND_REQUEST))
            else:
                real(*arguments)

        self.patch(winhttp, "_send_request", send)
        return sent

    def test_a_login_in_several_steps_is_carried_through(self):
        request = self.request()
        sent = self.ask_again(request, 3)
        self.assertEqual((request.send(20, 20), len(sent)), (200, 4))

    def test_a_login_that_never_ends_is_given_up(self):
        request = self.request()
        self.ask_again(request, math.inf)
        with self.assertRaises(WinHttpError) as raised:
            request.send(20, 20)
        self.assertEqual(raised.exception.code, winhttp.ERROR_WINHTTP_LOGIN_FAILURE)

    def test_the_name_of_a_proxy_can_be_compared_with_the_settings(self):
        """設定には、大文字で書いてあることがある。見比べられないと、会社のプロキシを「よそのもの」と言ってしまう。"""
        request = self.request()
        name = ctypes.create_unicode_buffer("Proxy.KAISHA.example")
        winhttp._on_status(None, request._number, winhttp._STATUS_RESOLVING_NAME, ctypes.addressof(name), 0)
        # 名前の無い知らせが来ても、WinHTTP のスレッドの中で例外にしない（誰にも届かず、ログにも出ない）。
        winhttp._on_status(None, request._number, winhttp._STATUS_RESOLVING_NAME, None, 0)
        request.send(20, 20)
        self.assertEqual(request.contacted[:2], ["proxy.kaisha.example", ""])

    def test_an_older_windows_10_connects_too(self):
        """IPv6 と IPv4 を並べて試す設定を、まだ知らない。"""
        real = winhttp._set_number

        def set_number(handle, option, value):
            if option == 140:
                raise WinHttpError("WinHttpSetOption", 12009)
            real(handle, option, value)

        self.patch(winhttp, "_set_number", set_number)
        self.assertEqual(self.request().send(20, 20), 200)

    def test_a_long_name_on_a_certificate_is_cut(self):
        """相手が好きに決められる文字。説明の画面を、それで埋めさせない。"""

        def fill(_certificate, _kind, _flag, _nothing, name, size):
            name.value = "x" * (size - 1)
            return size

        self.patch(winhttp, "_get_certificate_name", fill)
        with Request(self.session(), f"https://{self.github.address}/", {}, lambda: False) as request:
            with self.assertRaises(WinHttpError) as raised:
                request.send(20, 20)
        self.assertTrue(raised.exception.issuer)
        self.assertLessEqual(len(str(raised.exception)), 500)

    def test_a_certificate_that_was_looked_at_is_given_back(self):
        """会社の証明書が無いパソコンでは、確かめるたびに 1 つ借りる。返さないと、開いているあいだ、増え続ける。"""
        free, returned = winhttp._free_certificate, []
        self.patch(winhttp, "_free_certificate", lambda certificate: returned.append(free(certificate)))
        with Request(self.session(), f"https://{self.github.address}/", {}, lambda: False) as request:
            with self.assertRaises(WinHttpError):
                request.send(20, 20)
        self.assertEqual(len(returned), 1)


class LettingGoTest(WinHttpTestCase):
    """打ち切ったあとも、WinHTTP は、自分のスレッドから、書き込んだり知らせたりしてくる。"""

    def test_closing_waits_until_windows_has_let_go(self):
        """待たないと、アプリが終わるところと重なったときに、プロセスごと落ちることがある。"""
        request = self.request()
        real, handles = winhttp._close_handle, []
        self.patch(winhttp, "_close_handle", handles.append)
        slow = threading.Timer(0.3, lambda: [real(handle) for handle in handles])
        slow.start()
        self.addCleanup(slow.join)
        request.close()
        self.assertNotIn(request._number, winhttp._alive)

    def test_what_windows_still_holds_stays_in_memory(self):
        """いつまでも離さないものは、待つのだけをやめる。捨てると、もう無いところへ書き込まれて、落ちる。"""
        requests, real = [self.request(), self.request()], winhttp._close_handle
        handles: list[int] = []
        surprises: list[BaseException] = []

        def let_go() -> None:
            while handles:
                real(handles.pop(0))

        def close(request: Request) -> None:
            try:
                request.close()
            except BaseException as error:
                surprises.append(error)

        self.addCleanup(let_go)
        self.patch(winhttp, "_close_handle", handles.append)
        # -1 は、待ちはじめたときに、もう時間が過ぎているとき。
        for request, seconds in zip(requests, (0.2, -1)):
            with self.subTest(seconds=seconds):
                self.patch(winhttp, "_CLOSING_SECONDS", seconds)
                closing = threading.Thread(target=close, args=(request,), daemon=True)
                closing.start()
                closing.join(5)
                self.assertFalse(closing.is_alive())
                self.assertEqual(surprises, [])
                self.assertIs(winhttp._alive.get(request._number), request)
        let_go()
        deadline = time.monotonic() + 10
        numbers = {request._number for request in requests}
        while numbers & set(winhttp._alive) and time.monotonic() < deadline:
            time.sleep(0.01)
        self.assertEqual(numbers & set(winhttp._alive), set())

    def test_a_request_that_could_not_be_made_leaves_nothing_behind(self):
        """残ると、「閉じた」という知らせを、いつまでも待つ。つなぎっぱなしの線も、確かめるたびに増える。"""
        before, session = dict(winhttp._alive), self.session()
        opened: list[int] = []
        closed: list[int] = []
        for name in ("_connect", "_open_request"):
            real = getattr(winhttp, name)
            self.patch(winhttp, name, lambda *arguments, real=real: opened.append(real(*arguments)) or opened[-1])
        close = winhttp._close_handle
        self.patch(winhttp, "_close_handle", lambda handle: closed.append(handle) or close(handle))

        def refused(*_arguments):
            raise WinHttpError("WinHttpOpenRequest", 12005)

        for name, answer, words in (
            ("_open_request", refused, "WinHttpOpenRequest failed with 12005"),
            ("_set_status_callback", lambda *_arguments: winhttp._INVALID_CALLBACK, "WinHttpSetStatusCallback failed"),
        ):
            with self.subTest(name), mock.patch.object(winhttp, name, answer):
                opened.clear()
                closed.clear()
                with self.assertRaisesRegex(WinHttpError, words):
                    Request(session, f"https://{self.github.address}/", {}, lambda: False)
                self.assertTrue(opened)
                self.assertEqual(sorted(closed), sorted(opened))
                self.assertEqual(winhttp._alive, before)

    def test_late_news_about_something_gone_is_ignored(self):
        """WinHTTP のスレッドの中の例外は、誰にも届かない。ログにも出ないまま、知らせを取りこぼす。"""
        surprises: list[object] = []
        self.patch(sys, "unraisablehook", surprises.append)
        winhttp._on_status(None, 10**9, winhttp._STATUS_CONNECTED, None, 0)
        self.assertEqual(surprises, [])

    def test_everything_that_was_opened_is_closed(self):
        """何日も開いたままのアプリで、更新を確かめるたびに、つなぎっぱなしの線が増えていかないように。"""
        with Session("RakuPrint/test", winhttp.WINHTTP_ACCESS_TYPE_NO_PROXY) as session:
            with Request(session, f"https://{self.github.address}/", {}, lambda: False) as request:
                handles = {"request": request._handle, "connection": request._connection, "session": session.handle}
        for name, handle in handles.items():
            with self.subTest(name), self.assertRaises(WinHttpError) as raised:
                winhttp._query_option(handle, 3, ctypes.byref(wintypes.DWORD()), wintypes.DWORD(4))
            self.assertEqual(raised.exception.code, ERROR_INVALID_HANDLE)
        # もう一度閉じても、同じ番号を閉じに行かない。そのときには、ほかのもので使われていることがある。
        self.patch(winhttp, "_close_handle", lambda handle: self.fail(f"{handle} is closed again"))
        request.close()
        session.close()


class WindowsLoginTest(WinHttpTestCase):
    def test_the_windows_login_is_for_proxies_only(self):
        """WinHTTP は、はじめのままだと、社内だと思ったサーバーに、求められるだけで Windows のログオン情報を渡す。"""
        policy, nobody, proxies_only, intranet = 77, 2, 3, 0
        request = self.request()
        self.assertEqual(self.number(request, policy), nobody)
        try:
            winhttp._set_number(request._handle, policy, proxies_only)
            expected = proxies_only
        except WinHttpError:
            # 少し前の Windows 10。渡すのは「社内」までで、外のサーバーには渡らない。
            expected = intranet
        request = self.request()
        request.use_windows_login(winhttp.WINHTTP_AUTH_SCHEME_NTLM)
        self.assertEqual(self.number(request, policy), expected)

    def test_a_name_is_given_to_windows_as_it_was_typed(self):
        """taro@kaisha の形は、Kerberos が、そのとおりの名前を探す（模型には、Kerberos のサーバーが無い）。"""
        given = []
        self.patch(winhttp, "_set_credentials", lambda *arguments: given.append(arguments[1:]))
        request = self.request()
        for scheme in (winhttp.WINHTTP_AUTH_SCHEME_NEGOTIATE, winhttp.WINHTTP_AUTH_SCHEME_NTLM):
            for name in ("taro@kaisha.example", "KAISHA\\taro"):
                with self.subTest(scheme=scheme, name=name):
                    request.use_login(scheme, name, "pw")
                    self.assertEqual(given.pop(), (winhttp.WINHTTP_AUTH_TARGET_PROXY, scheme, name, "pw", None))
            # ドメインを書かないと、WinHTTP は「プロキシの機械の中だけの taro」として送り、正しくても断られる。
            request.use_login(scheme, "taro", "pw")
            self.assertEqual(given.pop()[2], "\\taro")


class SettingsTest(unittest.TestCase):
    """Windows の設定を読むところ。この PC の本物の設定は使わない。"""

    def setUp(self):
        self.given: list[int] = []
        self.freed: list[int] = []
        free = winhttp._global_free
        self.patch("_global_free", lambda pointer: self.freed.append(pointer) or free(pointer))

    def patch(self, name, value):
        patcher = mock.patch.object(winhttp, name, value)
        patcher.start()
        self.addCleanup(patcher.stop)

    def text(self, value: str) -> int:
        """WinHTTP と同じように確保した文字列（使い終わったら返すのが、受け取った側の決まり）。"""
        allocate = ctypes.WinDLL("kernel32.dll").GlobalAlloc
        allocate.argtypes, allocate.restype = [wintypes.UINT, ctypes.c_size_t], ctypes.c_void_p
        raw = value.encode("utf-16-le") + b"\0\0"
        pointer = allocate(0, len(raw))
        ctypes.memmove(pointer, raw, len(raw))
        self.given.append(pointer)
        return pointer

    def assert_everything_was_returned(self) -> None:
        """アプリを開いているあいだ、確かめるたびに読む。返し忘れると、たまっていく。"""
        self.assertTrue(self.given)
        self.assertEqual(sorted(self.freed), sorted(self.given))

    def test_the_settings_of_the_user_are_read(self):
        def fill(config):
            config.auto_detect = True
            config.pac_url, config.proxy = self.text("http://kaisha/自動.pac"), self.text("proxy.example:8080")
            config.bypass = self.text("<local>;*.kaisha")

        self.patch("_get_user_proxy", fill)
        expected = ProxySettings(True, "http://kaisha/自動.pac", "proxy.example:8080", "<local>;*.kaisha")
        self.assertEqual(winhttp.user_proxy_settings(), expected)
        self.assert_everything_was_returned()

    def test_nothing_set_is_nothing(self):
        for name in ("_get_user_proxy", "_get_machine_proxy"):
            self.patch(name, lambda _config: None)
        nothing = ProxySettings(False, "", "", "")
        self.assertEqual((winhttp.user_proxy_settings(), winhttp.machine_proxy_settings()), (nothing, nothing))
        self.assertEqual(self.freed, [])

    def test_the_settings_of_the_whole_computer_are_read(self):
        def fill(info):
            info.proxy, info.bypass = self.text("proxy.example:8080"), self.text("*.kaisha")

        self.patch("_get_machine_proxy", fill)
        self.assertEqual(winhttp.machine_proxy_settings(), ProxySettings(False, "", "proxy.example:8080", "*.kaisha"))
        self.assert_everything_was_returned()

    def test_a_script_is_run_without_the_windows_service(self):
        """これを使うのは、そのサービスが止めてあるパソコン。頼むと、また「見つからない」と言われるだけ。"""
        asked = []

        def answer(_session, url, options, info):
            asked.append((url, options.pac_url, bool(options.auto_logon), options.flags))
            info.proxy, info.bypass = self.text("proxy.example:8080"), self.text("*.kaisha")

        self.patch("_get_proxy_for_url", answer)
        session = mock.Mock(handle=1)
        proxy = winhttp.proxy_from_script(session, "http://kaisha/proxy.pac", "https://github.com/")
        self.assertEqual(proxy, "proxy.example:8080")
        # 0x2 = スクリプトの場所はこちらで渡す、0x10000 = サービスに頼まず、この中で動かす。
        self.assertEqual(asked, [("https://github.com/", "http://kaisha/proxy.pac", True, 0x10002)])
        self.assert_everything_was_returned()


class DllTest(unittest.TestCase):
    def load(self, folder: str, script: str) -> subprocess.CompletedProcess:
        code = f"import os, sys; os.add_dll_directory(sys.argv[1]); {script}"
        return subprocess.run([sys.executable, "-c", code, folder], cwd=ROOT, capture_output=True)

    def test_a_fake_winhttp_beside_the_app_is_not_loaded(self):
        """同じ名前の別物をアプリの隣に置けば、更新の通信を全部すり替えられる。使うのは、System32 のものだけ。"""
        with tempfile.TemporaryDirectory() as folder:
            Path(folder, "winhttp.dll").write_bytes(b"this is not a dll")
            # ふつうの読み方だと、置いたほうを拾う（この確かめ方が効いていること）。
            self.assertNotEqual(self.load(folder, "import ctypes; ctypes.WinDLL('winhttp.dll')").returncode, 0)
            done = self.load(folder, "import app.net.winhttp")
            self.assertEqual(done.returncode, 0, done.stderr.decode(errors="replace"))


if __name__ == "__main__":
    unittest.main()
