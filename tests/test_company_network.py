"""会社のネットワークの模型（tests/company_network.py）そのもののテスト。

模型が本物と違うふるまいをすると、更新のテストが通っても、会社では動かない。ここでは、アプリの通信部品を使わずに、
Python の標準の部品と Windows の認証（sspi）を相手にして確かめる。
"""

import base64
import contextlib
import http.client
import select
import socket
import ssl
import subprocess
import sys
import tempfile
import threading
import time
import unittest
import urllib.error
import urllib.request
from pathlib import Path
from unittest import mock
from urllib.parse import urlsplit

import sspi
import win32api

from tests import company_network
from tests.company_network import (
    AFTER_407,
    FOREVER,
    GITHUB,
    REPOSITORY,
    STORAGE,
    Answer,
    CompanyProxy,
    FakeGitHub,
    PacServer,
    block_page,
    company_ca,
    dead_address,
    pac_script,
)

ROOT = Path(__file__).resolve().parent.parent
LATEST = f"https://{GITHUB}/{REPOSITORY}/releases/latest/download/"
INSTALLER = "RakuPrint_Setup_0.4.0.exe"
CONTENT = bytes(range(256)) * 1000


class NetworkTestCase(unittest.TestCase):
    """0.4.0 が公開されている GitHub と、好きなプロキシ。"""

    def setUp(self):
        self.github = self.enterContext(FakeGitHub())
        self.files = self.github.publish("0.4.0", {"update.json": b'{"version": "0.4.0"}', INSTALLER: CONTENT})

    def start_proxy(self, **options) -> CompanyProxy:
        self.proxy = self.enterContext(CompanyProxy(self.github, **options))
        return self.proxy

    def tunnel(self, host: str = GITHUB, login: str = "") -> http.client.HTTPSConnection:
        """プロキシ越しの接続。会社の証明書だけを信頼し、名前と期限も確かめる。"""
        trusted = ssl.create_default_context(cafile=str(company_ca().certificate))
        connection = http.client.HTTPSConnection("127.0.0.1", self.proxy.port, context=trusted, timeout=20)
        self.addCleanup(connection.close)
        connection.set_tunnel(host, 443, {"Proxy-Authorization": login} if login else {})
        return connection

    def get(self, url: str, **headers: str) -> http.client.HTTPResponse:
        parts = urlsplit(url)
        connection = self.tunnel(parts.hostname)
        target = parts.path + (f"?{parts.query}" if parts.query else "")
        connection.request("GET", target, headers={name.replace("_", "-"): value for name, value in headers.items()})
        return connection.getresponse()

    def installer_url(self) -> str:
        """転送をたどった先の、署名の付いた URL。"""
        return self.get(self.get(LATEST + INSTALLER).headers["Location"]).headers["Location"]


class CertificateTest(NetworkTestCase):
    def test_a_pc_that_trusts_the_company_gets_through(self):
        self.start_proxy()
        self.assertEqual(self.get(LATEST + "update.json").status, 302)

    def test_every_bad_certificate_is_bad_for_its_own_reason(self):
        """「期限切れ」のつもりが別の理由でも断られるようでは、期限を確かめないアプリを見つけられない。"""
        reasons = {
            "expired": "certificate has expired",
            "wrong_host": "Hostname mismatch",
            "unknown_authority": "unable to get local issuer certificate",
        }
        self.start_proxy()
        for kind, reason in reasons.items():
            with self.subTest(kind=kind):
                self.proxy.on_connect(GITHUB, certificate=kind, times=1)
                with self.assertRaisesRegex(ssl.SSLCertVerificationError, reason):
                    self.get(LATEST + "update.json")
        self.assertEqual(self.github.requests, [])
        self.assertEqual(self.get(LATEST + "update.json").status, 302)

    def test_the_keys_disappear_with_the_process(self):
        """この鍵で作った証明書を、どこかの PC が信頼しているかもしれない（CI の runner）。鍵を残さない。"""
        script = "from tests.company_network import company_ca; print(company_ca().certificate)"
        done = subprocess.run([sys.executable, "-c", script], cwd=ROOT, capture_output=True, text=True, check=True)
        certificate = Path(done.stdout.strip())
        self.assertEqual(certificate.name, "ca.crt")
        self.assertFalse(certificate.parent.exists())
        self.assertNotEqual(certificate, company_ca().certificate)

    def test_a_missing_openssl_is_said_plainly(self):
        with (
            tempfile.TemporaryDirectory() as empty,
            mock.patch.dict("os.environ", {"PATH": empty, "ProgramFiles": empty}),
        ):
            with self.assertRaisesRegex(FileNotFoundError, "openssl"):
                company_network.find_openssl()


class FakeGitHubTest(NetworkTestCase):
    def test_a_release_is_reached_in_three_steps_like_the_real_one(self):
        self.start_proxy()
        url, steps = LATEST + INSTALLER, []
        while (answer := self.get(url)).status == 302:
            url = answer.headers["Location"]
            steps.append(url.partition("?")[0])
        self.assertEqual(
            steps,
            [f"https://{GITHUB}/{REPOSITORY}/releases/download/v0.4.0/{INSTALLER}", f"https://{self.files[INSTALLER]}"],
        )
        self.assertEqual((answer.status, answer.read()), (200, CONTENT))
        self.assertEqual(answer.headers["Content-Length"], str(len(CONTENT)))
        self.assertEqual([request.host for request in self.github.requests], [GITHUB, GITHUB, STORAGE])
        self.assertEqual(self.github.requests[-1].url, url)

    def test_what_is_not_published_is_not_found(self):
        """latest は、ファイルが無くても最新の版へ送る。無いと分かるのは、その先（本物で確かめた）。"""
        self.start_proxy()
        moved = self.get(LATEST + "nothing.txt")
        self.assertEqual(moved.status, 302)
        self.assertTrue(moved.headers["Location"].endswith("/releases/download/v0.4.0/nothing.txt"))
        self.assertEqual(self.get(moved.headers["Location"]).status, 404)
        self.assertEqual(self.get("https://example.invalid/").status, 404)

    def test_a_url_with_a_broken_signature_is_refused(self):
        """? から後ろを書き直してしまう通信部品を、ここで見つける。"""
        self.start_proxy()
        url = self.installer_url()
        self.assertIn("+filename%3D", url)
        self.assertEqual(self.get(url).status, 200)
        for wrong in (url.replace("+", "%20"), url.partition("?")[0]):
            self.assertEqual(self.get(wrong).status, 403)

    def test_a_part_of_a_file_can_be_asked_for(self):
        """本物の置き場に聞いて確かめた答え方（206・416・If-Range）。"""
        self.start_proxy()
        url, size = self.installer_url(), len(CONTENT)
        tag = self.get(url).headers["ETag"]
        for asked, status, content_range, body in (
            ({"Range": "bytes=1000-"}, 206, f"bytes 1000-{size - 1}/{size}", CONTENT[1000:]),
            ({"Range": "bytes=5-9"}, 206, f"bytes 5-9/{size}", CONTENT[5:10]),
            ({"Range": "bytes=-3"}, 206, f"bytes {size - 3}-{size - 1}/{size}", CONTENT[-3:]),
            ({"Range": "bytes=1000-", "If_Range": tag}, 206, f"bytes 1000-{size - 1}/{size}", CONTENT[1000:]),
            ({"Range": "bytes=1000-", "If_Range": '"another"'}, 200, None, CONTENT),
            ({"Range": f"bytes={size}-"}, 416, f"bytes */{size}", b""),
        ):
            with self.subTest(asked=asked):
                answer = self.get(url, **asked)
                self.assertEqual((answer.status, answer.headers["Content-Range"]), (status, content_range))
                self.assertEqual(answer.read(), body)

    def test_an_older_release_stays_where_it_was(self):
        """0.4.0 を見つけたあとで 0.4.1 が出ても、0.4.0 のファイルは同じ URL にある。"""
        self.start_proxy()
        self.github.publish("0.3.9", {"update.json": b"older"}, latest=False)
        for version, body in (("0.4.0", b'{"version": "0.4.0"}'), ("0.3.9", b"older")):
            tagged = f"https://{GITHUB}/{REPOSITORY}/releases/download/v{version}/update.json"
            self.assertEqual(self.get(self.get(tagged).headers["Location"]).read(), body)
        self.assertIn("/v0.4.0/", self.get(LATEST + "update.json").headers["Location"])
        self.github.publish("0.4.1", {"update.json": b"newer"})
        self.assertIn("/v0.4.1/", self.get(LATEST + "update.json").headers["Location"])

    def test_it_can_be_reached_without_a_proxy(self):
        self.github.answer("127.0.0.1", "/update.json", Answer(200, {}, b"direct"))
        trusted = ssl.create_default_context(cafile=str(company_ca().certificate))
        connection = http.client.HTTPSConnection("127.0.0.1", self.github.port, context=trusted, timeout=20)
        self.addCleanup(connection.close)
        for _again in range(2):
            connection.request("GET", "/update.json")
            self.assertEqual(connection.getresponse().read(), b"direct")


class BehaviourTest(NetworkTestCase):
    def setUp(self):
        super().setUp()
        self.start_proxy()

    def test_a_refused_connect_brings_the_page_of_the_company(self):
        for status in (403, 502, 504):
            self.proxy.on_connect(GITHUB, answer=block_page(status), times=1)
            with self.subTest(status=status), socket.create_connection(("127.0.0.1", self.proxy.port), 20) as sock:
                answer = connect(sock)
                self.assertEqual((answer.status, answer.read()), (status, block_page(status).body))
        self.assertEqual(self.get(LATEST + INSTALLER).status, 302)
        self.assertEqual([request.status for request in self.proxy.requests], [403, 502, 504, 200])
        self.assertEqual(self.proxy.requests[0].line, "CONNECT github.com:443 HTTP/1.1")

    def test_a_connect_can_be_dropped_without_a_word(self):
        self.proxy.on_connect(STORAGE, drop=True)
        self.assertEqual(self.get(LATEST + INSTALLER).status, 302)
        with self.assertRaises(http.client.RemoteDisconnected):
            self.get(f"https://{STORAGE}/")
        self.assertEqual([request.status for request in self.proxy.requests], [200, 0])

    def test_a_virus_scan_ends_when_the_test_says_so(self):
        """合図が来るまでは、1 バイトも出さない。"""
        url, scanned = self.installer_url(), threading.Event()
        self.proxy.on_download(self.files[INSTALLER], hold=scanned)
        connection = self.tunnel(STORAGE)
        connection.request("GET", url.removeprefix(f"https://{STORAGE}"))
        connection.sock.settimeout(0.2)
        with self.assertRaises(TimeoutError):
            connection.sock.recv(1)
        connection.sock.settimeout(20)
        scanned.set()
        self.assertEqual(connection.getresponse().read(), CONTENT)

    def test_silence_does_not_keep_the_test_from_ending(self):
        """答えないプロキシを相手にしたテストが、終わるときに待たされたり、スレッドを残したりしない。"""
        with CompanyProxy(self.github, deaf=True) as deaf, CompanyProxy(self.github) as proxy:
            proxy.on_connect(GITHUB, hold=FOREVER)
            clients = [socket.create_connection(("127.0.0.1", port), 20) for port in (deaf.port, proxy.port)]
            for sock in clients:
                self.addCleanup(sock.close)
                sock.sendall(b"CONNECT github.com:443 HTTP/1.1\r\n\r\n")
            self.assertEqual(select.select(clients, [], [], 0.5)[0], [])
            started = time.monotonic()
        self.assertLess(time.monotonic() - started, 5)
        self.assertEqual((deaf.requests, [request.status for request in proxy.requests]), ([], [0]))
        mine = {*deaf._threads, *proxy._threads}
        self.assertEqual(len(mine), 4)
        self.assertEqual(mine & set(threading.enumerate()), set())

    def test_other_content_can_come_instead_of_the_file(self):
        url = self.installer_url()
        for rule, status, kind in (
            ({"answer": block_page()}, 200, "text/html; charset=utf-8"),
            ({"answer": block_page(403)}, 403, "text/html; charset=utf-8"),
            ({"tamper": True}, 200, "application/octet-stream"),
        ):
            with self.subTest(rule=rule):
                self.proxy.on_download(self.files[INSTALLER], times=1, **rule)
                answer = self.get(url)
                self.assertEqual((answer.status, answer.headers["Content-Type"]), (status, kind))
                body = answer.read()
                self.assertNotEqual(body, CONTENT)
                self.assertEqual(len(body) == len(CONTENT), "tamper" in rule)
        self.assertEqual(self.get(url).read(), CONTENT)

    def test_a_connection_can_break_in_the_middle(self):
        """届いた分のちょうど続きから頼み直した、と確かめられるように、切れる場所はいつも同じ。"""
        url = self.installer_url()
        self.proxy.on_download(STORAGE, cut_after=1000, times=1)
        with self.assertRaises(http.client.IncompleteRead) as broken:
            self.get(url).read()
        self.assertEqual(broken.exception.partial, CONTENT[:1000])
        self.assertEqual(self.get(url, Range="bytes=1000-").read(), CONTENT[1000:])

    def test_a_connection_can_be_reset(self):
        """静かに切れるのと、エラーで切れるのとでは、Windows の通信部品の答えが違う。"""
        url = self.installer_url()
        self.proxy.on_download(STORAGE, cut_after=1000, reset=True, times=1)
        self.proxy.on_download(STORAGE, drop=True, times=1)
        with self.assertRaises(ConnectionError):
            self.get(url).read()
        with self.assertRaises((http.client.RemoteDisconnected, ssl.SSLEOFError)):
            self.get(url)

    def test_the_length_can_be_wrong_or_missing(self):
        url = self.installer_url()
        self.proxy.on_download(STORAGE, length_off_by=7, times=1)
        with self.assertRaises(http.client.IncompleteRead) as short:
            self.get(url).read()
        self.assertEqual((short.exception.partial, short.exception.expected), (CONTENT, 7))
        self.proxy.on_download(STORAGE, length_off_by=-7, times=1)
        self.assertEqual(self.get(url).read(), CONTENT[:-7])
        self.proxy.on_download(STORAGE, chunked=True, drip=(100_000, 0.01), times=1)
        answer = self.get(url)
        self.assertEqual((answer.headers["Content-Length"], answer.read()), (None, CONTENT))

    def test_a_proxy_may_ignore_the_wish_for_a_part(self):
        url = self.installer_url()
        self.proxy.on_download(STORAGE, ignore_range=True)
        answer = self.get(url, Range="bytes=1000-")
        self.assertEqual((answer.status, answer.read()), (200, CONTENT))
        self.assertEqual(self.github.requests[-1].headers["Range"], "bytes=1000-")

    def test_rules_are_used_up_in_order_and_redirects_do_not_count(self):
        self.proxy.on_download("*", cut_after=10, times=1)
        self.proxy.on_download("*", cut_after=20, times=1)
        self.proxy.on_download(self.files["update.json"], tamper=True)
        url = self.installer_url()
        for size in (10, 20):
            with self.assertRaises(http.client.IncompleteRead) as broken:
                self.get(url).read()
            self.assertEqual(len(broken.exception.partial), size)
        self.assertEqual(self.get(url).read(), CONTENT)

    def test_what_never_happened_is_known(self):
        """先に書いた決まりに隠れて、効かないままのものがある。気付かないと、そのテストは、何も確かめずに「成功」する。"""
        self.proxy.on_download("*", cut_after=10)
        self.proxy.on_download("*", cut_after=20)
        self.assertEqual(len(self.proxy.unmet()), 2)
        with self.assertRaises(http.client.IncompleteRead):
            self.get(self.installer_url()).read()
        [hidden] = self.proxy.unmet()
        self.assertIn("cut_after=20", hidden)

    def test_a_misspelled_wish_is_not_ignored(self):
        """黙って無視すると、何も起きないプロキシを相手にしたテストが「成功」する。"""
        with self.assertRaises(TypeError):
            self.proxy.on_download("*", cut_of=10)
        with self.assertRaises(ValueError):
            self.proxy.on_connect("*", certificate="old")
        for options in (
            {"login": "kerberos"},
            {"login": "basic"},
            {"after_407": "stay"},
            {"login": "ntlm", "broken": ["negotiate"]},
        ):
            with self.subTest(options=options), self.assertRaises(ValueError):
                CompanyProxy(self.github, **options)

    def test_a_mistake_inside_the_network_reaches_the_test(self):
        """模型の中のスレッドで起きた例外を捨てると、模型の誤りがアプリの誤りに見える。"""

        def say_hello(proxy: CompanyProxy) -> None:
            with socket.create_connection(("127.0.0.1", proxy.port), 20) as sock:
                sock.sendall(b"hello\r\n")
                self.assertEqual(sock.recv(1), b"")

        with self.assertRaisesRegex(ValueError, "not an HTTP request"), CompanyProxy(self.github) as proxy:
            say_hello(proxy)
        with self.assertRaises(KeyError) as failed, CompanyProxy(self.github) as proxy:
            say_hello(proxy)
            raise KeyError("the test itself failed")
        self.assertIn("not an HTTP request", failed.exception.__notes__[0])

    def test_a_visitor_that_is_not_the_app_is_not_counted(self):
        """この PC のほかのプログラムが、開いたポートを見て、Web サーバーかどうかを確かめに来ることがある。"""
        with CompanyProxy(self.github, login="basic", user="taro", password="himitsu") as proxy:
            with socket.create_connection(("127.0.0.1", proxy.port), 20) as sock:
                sock.sendall(b"HEAD / HTTP/1.1\r\nHost: localhost\r\n\r\n")
                self.assertEqual(sock.recv(1), b"")
        self.assertEqual((proxy.requests, self.github.requests), ([], []))

    def test_a_certificate_that_cannot_be_made_is_not_a_dropped_connection(self):
        with self.assertRaisesRegex(RuntimeError, "could not make a certificate"), CompanyProxy(self.github) as proxy:
            with mock.patch.object(self.github.ca, "_run", side_effect=FileNotFoundError("openssl")):
                with socket.create_connection(("127.0.0.1", proxy.port), 20) as sock:
                    sock.sendall(b"CONNECT never-asked-before.example:443 HTTP/1.1\r\n\r\n")
                    self.assertEqual(sock.recv(1), b"")


def connect(sock: socket.socket, login: str = "", request: str = f"CONNECT {GITHUB}:443") -> http.client.HTTPResponse:
    """1 本の接続の上で、CONNECT（か、ほかの要求）を 1 回頼む。"""
    credentials = f"Proxy-Authorization: {login}\r\n" if login else ""
    sock.sendall(f"{request} HTTP/1.1\r\n{credentials}\r\n".encode())
    answer = http.client.HTTPResponse(sock)
    answer.begin()
    return answer


class LoginTest(NetworkTestCase):
    def dial(self) -> socket.socket:
        sock = socket.create_connection(("127.0.0.1", self.proxy.port), 20)
        self.addCleanup(sock.close)
        return sock

    def windows_login(self, sock: socket.socket, scheme: str, account: tuple | None = None, **request: str) -> int:
        """Windows の認証部品に、NTLM のやり取りをさせる。`account`（名前, ドメイン, パスワード）が無ければ、
        いまログオンしている人で。
        """
        client = sspi.ClientAuth(scheme, auth_info=account, targetspn="HTTP/127.0.0.1")
        token = None
        while True:
            _status, buffers = client.authorize(token)
            answer = connect(sock, f"{scheme} {base64.b64encode(buffers[0].Buffer).decode()}", **request)
            offer = answer.headers["Proxy-Authenticate"] or ""
            if answer.length is not None:  # つながった CONNECT の返事には、本文が無い（読もうとすると、ずっと待つ）
                answer.read()
            if not offer.startswith(f"{scheme} "):  # 通ったか、「最初からやり直し」と言われたか
                return answer.status
            token = base64.b64decode(offer.partition(" ")[2])

    def seen(self) -> list[tuple[str, int, int]]:
        return [(request.login, request.status, request.connection) for request in self.proxy.requests]

    def test_without_a_login_the_proxy_explains_what_it_wants(self):
        self.start_proxy(login=("negotiate", "ntlm", "digest", "basic"), user="taro", password="himitsu")
        answer = connect(self.dial())
        self.assertEqual(answer.status, 407)
        self.assertIn("ログイン", answer.read().decode())
        offers = answer.headers.get_all("Proxy-Authenticate")
        self.assertEqual([offer.partition(" ")[0] for offer in offers], ["Negotiate", "NTLM", "Digest", "Basic"])
        self.assertIn('realm="Kaisha Proxy"', offers[3])
        self.assertEqual(self.github.requests, [])

    def test_basic_checks_the_user_and_the_password(self):
        # é は、日本語の Windows の文字コードには無い。
        name = "太郎" if "太郎".encode("mbcs", "replace").decode("mbcs") == "太郎" else "José"
        self.start_proxy(login="basic", user=name, password="himitsu")
        for text, encoding, status in (
            (f"{name}:himitsu", "utf-8", 200),
            (f"{name}:himitsu", "mbcs", 200),
            (f"{name}:chigau", "utf-8", 407),
            ("hanako:himitsu", "utf-8", 407),
        ):
            with self.subTest(text=text, encoding=encoding):
                token = base64.b64encode(text.encode(encoding)).decode()
                self.assertEqual(connect(self.dial(), f"Basic {token}").status, status)
        self.assertEqual([request.user for request in self.proxy.requests], [name, name, name, "hanako"])

    def test_digest_is_the_one_everybody_uses(self):
        """計算は、Python の標準の部品にしてもらう（CONNECT には使えないので、http で）。"""
        self.start_proxy(login="digest", user="taro", password="himitsu")
        self.github.answer("intranet.example", "/a", Answer(200, {}, b"ok"))
        for password, status in (("himitsu", 200), ("chigau", 407)):
            passwords = urllib.request.HTTPPasswordMgrWithDefaultRealm()
            passwords.add_password(None, "http://intranet.example/", "taro", password)
            opener = urllib.request.build_opener(
                urllib.request.ProxyHandler({"http": f"http://{self.proxy.address}"}),
                urllib.request.ProxyDigestAuthHandler(passwords),
            )
            with self.subTest(password=password):
                with contextlib.suppress(urllib.error.HTTPError):  # 何度か試してから、あきらめる
                    opener.open("http://intranet.example/a", timeout=20).close()
                last = self.proxy.requests[-1]
                self.assertEqual((last.login, last.user, last.status), ("Digest", "taro", status))
        self.assertEqual(len(self.github.requests), 1)

    def test_the_person_at_this_pc_can_log_in(self):
        for scheme in ("NTLM", "Negotiate"):
            with self.subTest(scheme=scheme):
                self.start_proxy(login=scheme.lower())
                self.assertEqual(self.windows_login(self.dial(), scheme), 200)
                self.assertEqual(self.seen(), [(scheme, 407, 1), (scheme, 200, 1)])
                # 比べた結果だけを見る（落ちたときに、本物のアカウント名をログに出さない）。
                self.assertTrue(self.proxy.requests[-1].user.lower().endswith(f"\\{win32api.GetUserName()}".lower()))

    def test_ntlm_belongs_to_one_connection(self):
        """途中で接続を替えると、本物のプロキシは最初からやり直させる。"""
        for windows_user in (True, False):
            with self.subTest(windows_user=windows_user):
                self.start_proxy(login="ntlm", user="taro", password="himitsu", windows_user=windows_user)
                account = None if windows_user else ("taro", "KAISHA", "himitsu")
                client = sspi.ClientAuth("NTLM", auth_info=account, targetspn="HTTP/127.0.0.1")
                _status, buffers = client.authorize(None)
                challenge = connect(self.dial(), f"NTLM {base64.b64encode(buffers[0].Buffer).decode()}")
                token = base64.b64decode(challenge.headers["Proxy-Authenticate"].partition(" ")[2])
                _status, buffers = client.authorize(token)
                answer = connect(self.dial(), f"NTLM {base64.b64encode(buffers[0].Buffer).decode()}")
                self.assertEqual((answer.status, answer.headers["Proxy-Authenticate"]), (407, "NTLM"))

    def test_ntlm_is_not_asked_for_again_on_the_same_connection(self):
        """トンネルにならない http の要求なら、同じ接続の上で、ログインのあとも続けて頼める。"""
        self.start_proxy(login="ntlm")
        self.github.answer("intranet.example", "/a", Answer(200, {}, b"ok"))
        page, sock = "GET http://intranet.example/a", self.dial()
        self.assertEqual(self.windows_login(sock, "NTLM", request=page), 200)
        self.assertEqual(connect(sock, request=page).read(), b"ok")
        self.assertEqual(connect(self.dial(), request=page).status, 407)
        self.assertEqual(self.seen(), [("NTLM", 407, 1), ("NTLM", 200, 1), ("", 200, 1), ("", 407, 2)])

    def test_a_proxy_may_know_only_its_own_users(self):
        """会社のドメインに入っていない PC。ログオンしている人は断られ、会社のユーザー名とパスワードなら通る。"""
        self.start_proxy(login=("negotiate", "ntlm"), user="taro", password="himitsu", windows_user=False)
        self.assertEqual(self.windows_login(self.dial(), "NTLM"), 407)
        self.assertEqual(self.windows_login(self.dial(), "NTLM", ("taro", "KAISHA", "chigau")), 407)
        self.assertEqual(self.windows_login(self.dial(), "NTLM", ("hanako", "KAISHA", "himitsu")), 407)
        self.assertEqual(self.windows_login(self.dial(), "NTLM", ("taro", "KAISHA", "himitsu")), 200)
        self.assertEqual(self.windows_login(self.dial(), "Negotiate", ("taro", "KAISHA", "himitsu")), 200)
        self.assertEqual(self.proxy.requests[-1].user, "taro")

    def test_a_proxy_may_offer_a_login_that_never_works(self):
        self.start_proxy(login=("negotiate", "ntlm"), broken=("negotiate",))
        offers = connect(self.dial()).headers.get_all("Proxy-Authenticate")
        self.assertEqual(offers, ["Negotiate", "NTLM"])
        self.assertEqual(self.windows_login(self.dial(), "Negotiate"), 407)
        self.assertEqual(self.windows_login(self.dial(), "NTLM"), 200)

    def test_the_connection_after_the_first_407(self):
        """切ると言わずに切るプロキシもある。Windows の自動ログオンは、それだけで失敗する。"""
        for after, header, still_open in (
            ("keep", None, True),
            ("close", "close", False),
            ("close_silently", None, False),
        ):
            with self.subTest(after=after):
                self.start_proxy(login="ntlm", after_407=after)
                sock = self.dial()
                answer = connect(sock)
                answer.read()
                self.assertEqual((answer.status, answer.headers["Connection"]), (407, header))
                if still_open:
                    self.assertEqual(self.windows_login(sock, "NTLM"), 200)
                else:
                    self.assertEqual(sock.recv(1), b"")
                    self.assertEqual(self.windows_login(self.dial(), "NTLM"), 200)
        self.assertEqual(len(AFTER_407), 3)

    def test_secrets_are_not_kept(self):
        """記録は、失敗したテストの出力としてログに残る。"""
        self.start_proxy(login="basic", user="taro", password="himitsu")
        login = f"Basic {base64.b64encode(b'taro:himitsu').decode()}"
        connection = self.tunnel(login=login)
        connection.request("GET", "/", headers={"Authorization": login, "Cookie": "id=himitsu"})
        connection.getresponse().read()
        kept = f"{self.proxy.requests} {[request.headers.items() for request in self.github.requests]}"
        self.assertIn("taro", kept)
        self.assertIn("Basic (removed)", kept)
        self.assertNotIn("himitsu", kept)
        self.assertNotIn(login.partition(" ")[2], kept)


class AutomaticSettingsTest(unittest.TestCase):
    def test_the_script_is_served_as_a_proxy_script(self):
        with PacServer(pac_script("PROXY 127.0.0.1:8080; DIRECT")) as server:
            place = urlsplit(server.url)
            connection = http.client.HTTPConnection(place.hostname, place.port, timeout=20)
            self.addCleanup(connection.close)
            for script in (server.script, "これは JavaScript ではない"):
                server.script = script
                connection.request("GET", place.path)
                answer = connection.getresponse()
                self.assertEqual(answer.headers["Content-Type"], "application/x-ns-proxy-autoconfig")
                self.assertEqual(answer.read().decode(), script)
            self.assertEqual([request.url for request in server.requests], [server.url] * 2)

    def test_nobody_listens_at_a_dead_address(self):
        with dead_address() as address:
            host, _, port = address.partition(":")
            with self.assertRaises(OSError):
                socket.create_connection((host, int(port)), timeout=0.5).close()


if __name__ == "__main__":
    unittest.main()
