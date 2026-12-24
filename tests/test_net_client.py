"""更新の通信（app/net/client.py）を、会社のネットワークの模型の中で動かす。

利用者のところで起きることを、そのまま書いてある。会社のネットワークは直しに行けないので、「ここで試してある形なら届く」
と言えることが、このファイルの役目。
"""

import http.server
import io
import os
import ssl
import threading
import time
import unittest
from unittest import mock

from app.net import client, proxy_login, winhttp
from app.net.client import Cancelled, Client, Route, page_text
from app.net.proxy_login import Login
from app.net.winhttp import ProxySettings, WinHttpError
from app.update_problem import UpdateProblem
from tests.company_client import DEAD, NO_SETTINGS, ClientTestCase, LocalSession, TrustingRequest, closed_port
from tests.company_network import (
    CUT_TLS,
    FOREVER,
    GITHUB,
    LOGINS,
    REALM,
    STORAGE,
    Answer,
    CompanyProxy,
    PacServer,
    block_page,
    html_page,
    pac_script,
)

LATEST = "https://github.com/sukun-inu/RakuPrints/releases/latest/download/update.json"
SETUP = "RakuPrint_Setup_0.4.0.exe"
SETUP_URL = f"https://github.com/sukun-inu/RakuPrints/releases/download/v0.4.0/{SETUP}"
# 模型のプロキシの名前（説明と、資格情報マネージャーの見出しに出る）。
PROXY = "127.0.0.1"
MANIFEST = b'{"payload": "..."}'
INSTALLER = bytes(range(256)) * 4000  # 約 1 MB
# Basic で送れるのは、その Windows の言語の文字だけ。× は、日本語の Windows にも、英語の Windows（CI）にもある。
OLD, NEW = "furui ×", "atarashii ×"


class NetworkTestCase(ClientTestCase):
    def setUp(self):
        super().setUp()
        self.files = self.github.publish("0.4.0", {"update.json": MANIFEST, SETUP: INSTALLER})
        # 待つところを短くする（どれも、待ち切ったときのふるまいを見るため）。
        self.patch(Client, "_pause", lambda _self, _seconds: None)

    def fetch(self, url: str = LATEST) -> bytes:
        return self.client().fetch(url, 100_000)

    def problem(self, action=None) -> UpdateProblem:
        with self.assertRaises(UpdateProblem) as raised:
            (action or self.fetch)()
        return raised.exception

    def download(self, size: int = len(INSTALLER)) -> tuple[bytes, list[int]]:
        file, progress = io.BytesIO(), []
        self.client().download(SETUP_URL, file, size, progress.append)
        return file.getvalue(), progress


class ThroughTheProxyTest(NetworkTestCase):
    """何も止めない、ふつうのプロキシ。"""

    def test_a_small_file_arrives_through_all_the_redirects(self):
        proxy = self.proxy()
        self.use(proxy)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual([one.host for one in self.github.requests], [GITHUB, GITHUB, STORAGE])
        self.assertEqual({one.host for one in self.seen(proxy)}, {GITHUB, STORAGE})
        for one in self.github.requests:
            # 途中のプロキシが、古い控えを返さないように。名乗るのは、担当者が記録で見分けられるように。
            self.assertEqual(one.headers["Cache-Control"], "no-cache")
            self.assertTrue(one.headers["User-Agent"].startswith("RakuPrint/"))

    def test_a_large_file_arrives_with_its_progress(self):
        self.use(self.proxy())
        content, progress = self.download()
        self.assertEqual(content, INSTALLER)
        self.assertEqual(progress, sorted(progress))
        self.assertEqual(progress[-1], len(INSTALLER))
        # プロキシが持っている控えが壊れていると、何度落とし直しても、同じ壊れたものが来る。
        self.assertEqual({one.headers["Pragma"] for one in self.github.requests}, {"no-cache"})

    def test_every_kind_of_redirect_is_followed(self):
        """リポジトリの名前が変わると、GitHub は 301 で送る。会社の置き場なら、307 や 308 のこともある。"""
        self.use(self.proxy())
        self.github.answer(GITHUB, "/new", Answer(200, {"Content-Type": "application/json"}, MANIFEST))
        for status in (301, 302, 303, 307, 308):
            with self.subTest(status=status):
                self.github.answer(GITHUB, "/old", Answer(status, {"Location": "/new"}))
                self.assertEqual(self.fetch("https://github.com/old"), MANIFEST)

    def test_the_company_can_name_a_proxy_for_this_app_alone(self):
        """プロキシを、ブラウザーの設定だけで配っている会社がある。その設定は、ほかのアプリからは見えない。"""
        other = self.proxy()
        self.use(other)
        self.environment(other)
        for how in ("{}", "http://{}/"):
            with self.subTest(how=how):
                proxy = self.proxy()
                self.assertEqual(self.client(proxy=how.format(proxy.address)).fetch(LATEST, 1000), MANIFEST)
                self.assertTrue(proxy.requests)
        self.assertEqual(other.requests, [])
        # 持ち帰ったパソコンでは、そのプロキシに届かない。
        self.assertEqual(self.client(proxy=DEAD).fetch(LATEST, 1000), MANIFEST)

    def test_one_way_that_works_is_tried_first_the_next_time(self):
        """会社の中では、だめな道はいつもだめ。確かめるたびに、同じだけ待たせない。"""
        self.environment(DEAD)
        self.use(self.proxy())
        first, second = self.client(), self.client()
        first.fetch(LATEST, 1000)
        second.fetch(LATEST, 1000)
        self.assertTrue(any(line.startswith("environment: ") for line in first.journal), first.journal)
        self.assertFalse(any(line.startswith("environment: ") for line in second.journal), second.journal)

    def test_the_proxy_is_named_even_when_a_connection_is_used_again(self):
        """前の接続を使い回すと、WinHTTP は、どこを通ったかも、つながったことも、もう知らせてこない。"""
        proxy = self.proxy()
        self.use(proxy)
        one = self.client()
        self.assertEqual(one.fetch(LATEST, 1000), MANIFEST)
        connected = len(proxy.requests)
        self.patch(client, "ANSWER_SECONDS", 1.5)
        for how, kind in (({"answer": block_page(403)}, "blocked_page"), ({"hold": FOREVER}, "timeout")):
            with self.subTest(kind=kind):
                proxy.on_download(GITHUB, **how, times=1)
                problem = self.problem(lambda: one.fetch(LATEST, 1000))
                self.assertEqual((problem.kind, problem.proxy), (kind, PROXY))
        self.assertEqual(len(proxy.requests), connected)

    def test_only_what_the_browser_would_send_is_sent(self):
        """行き先のサーバーが認証を求めても、会社の人だと分かるものは渡さない。"""
        asks = {"WWW-Authenticate": ["NTLM", "Negotiate", 'Basic realm="GitHub"'], "Content-Type": "text/plain"}
        self.github.answer(GITHUB, "/secret", Answer(401, asks, b"who are you?"))
        self.environment(self.proxy(login="basic", user="taro", password="pw"), "taro:pw")
        problem = self.problem(lambda: self.fetch("https://github.com/secret"))
        self.assertEqual((problem.kind, problem.status), ("blocked_page", 401))
        for one in self.github.requests:
            self.assertIsNone(one.headers["Authorization"])
            self.assertIsNone(one.headers["Proxy-Authorization"])

    def test_a_mistake_in_the_proxy_of_the_company_is_written_down(self):
        """会社の決まりを配ったあと、担当者は、--check-update の記録で、効いているかを確かめる。"""
        self.use(self.proxy())
        for text in ("proxy.example:80a", "socks5://proxy.example:1080"):
            with self.subTest(text=text):
                one = self.client(proxy=text)
                self.assertEqual(one.fetch(LATEST, 1000), MANIFEST)
                self.assertTrue(any(line.startswith("policy: ") for line in one.journal), one.journal)


class LoginTest(NetworkTestCase):
    """名前とパスワードを求めるプロキシ。"""

    def logins(self, proxy) -> list[str]:
        """プロキシに届いた認証の種類。何も付いていないものと、続けて同じものは省く（NTLM は何往復かする）。"""
        kinds = [one.login for one in proxy.requests if one.login]
        return [kind for before, kind in zip([""] + kinds, kinds) if kind != before]

    def test_windows_logs_in_by_itself(self):
        """会社のパソコンでは、Windows に入っていれば、何も聞かれない（Edge と同じ）。"""
        for kind in ("ntlm", "negotiate", ("negotiate", "ntlm", "basic")):
            for after in ("keep", "close", "close_silently"):
                with self.subTest(kind=kind, after=after):
                    self.patch(Client, "_last_good", None)
                    proxy = self.proxy(login=kind, after_407=after, user="taro", password="pw")
                    self.use(proxy)
                    self.assertEqual(self.fetch(), MANIFEST)
                    self.assertTrue(proxy.requests[-1].login)
                    self.assertNotIn("Basic", self.logins(proxy))

    def test_the_windows_login_is_not_sent_again_and_again(self):
        """ドメインに入っていないパソコンでは、断られるたびに、同じ名前の会社のアカウントがロックに近づく。

        ドメインの中では、断られるのは、間違いだからではない（Kerberos しか分からない Negotiate など）。毎回、両方を
        試す。
        """
        for in_a_domain, first, next_day in (
            (False, ["Negotiate"], []),
            (True, ["Negotiate", "NTLM"], ["Negotiate", "NTLM"]),
        ):
            with self.subTest(in_a_domain=in_a_domain):
                self.patch(proxy_login, "in_a_domain", lambda: in_a_domain)
                self.patch(Client, "_strangers", set())
                proxy = self.proxy(login=("negotiate", "ntlm"), user="taro", password="pw", windows_user=False)
                self.use(proxy)
                for expected in (first, next_day):
                    proxy.requests.clear()
                    self.assertEqual(self.problem().kind, "proxy_login")
                    self.assertEqual(self.logins(proxy), expected)

    def test_a_proxy_that_is_written_down_twice_refuses_the_windows_login_only_once(self):
        """環境変数と Windows の設定に、同じプロキシ。道が 2 本でも、間違えた回数を 2 倍にしない。"""
        self.patch(proxy_login, "in_a_domain", lambda: True)
        proxy = self.proxy(login=("negotiate", "ntlm"), user="taro", password="pw", windows_user=False)
        self.environment(proxy)
        self.use(proxy)
        problem = self.problem()
        self.assertEqual(problem.kind, "proxy_login")
        self.assertIn("windows: github.com", problem.detail)
        self.assertEqual(self.logins(proxy), ["Negotiate", "NTLM"])

    def test_a_proxy_nobody_set_here_does_not_get_the_windows_login(self):
        """出先の Wi-Fi が言ってきたプロキシに、会社のログオン情報を渡さない。会社のドメインの中なら、Edge と同じ。"""
        for in_a_domain in (False, True):
            with self.subTest(in_a_domain=in_a_domain):
                self.patch(Client, "_last_good", None)
                self.patch(proxy_login, "in_a_domain", lambda: in_a_domain)
                proxy = self.proxy(login="ntlm", user="taro", password="pw")
                self.use(proxy, announced=True)
                if in_a_domain:
                    self.assertEqual(self.fetch(), MANIFEST)
                else:
                    problem = self.problem()
                    self.assertEqual((problem.kind, problem.announced), ("proxy_login", True))
                    self.assertEqual(self.logins(proxy), [])

    def test_a_proxy_that_was_set_here_gets_the_windows_login(self):
        """設定の書き方はいろいろ。どれでも、出先のネットワークが言ってきたものとは、区別できること。"""
        for how in ("capital letters", "script"):
            with self.subTest(how=how):
                self.patch(Client, "_last_good", None)
                proxy = self.proxy(login="ntlm", user="taro", password="pw")
                self.use(proxy.address.replace(PROXY, "LOCALHOST"), announced=how == "script")
                if how == "script":
                    settings = NO_SETTINGS._replace(pac_url="http://kaisha.example/proxy.pac")
                    self.patch(winhttp, "user_proxy_settings", lambda: settings)
                self.assertEqual(self.fetch(), MANIFEST)

    def test_an_older_windows_10_logs_in_too(self):
        self.pretend_older_windows()
        for kind in ("ntlm", "negotiate"):
            with self.subTest(kind=kind):
                self.patch(Client, "_last_good", None)
                self.use(self.proxy(login=kind, user="taro", password="pw"))
                self.assertEqual(self.fetch(), MANIFEST)

    def test_a_kind_of_login_that_does_not_work_is_not_tried_for_every_server(self):
        """更新 1 回で、2 つのサーバーへ行く。だめだと分かった種類を、そのたびに試して、間違えた回数を増やさない。"""
        self.patch(proxy_login, "in_a_domain", lambda: True)
        proxy = self.proxy(login=("negotiate", "ntlm"), broken=["negotiate"])
        self.use(proxy)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual({one.host for one in self.seen(proxy) if one.login == "NTLM"}, {GITHUB, STORAGE})
        self.assertEqual(self.logins(proxy), ["Negotiate", "NTLM"])

    def test_a_typed_login_is_used_for_every_kind(self):
        """会社のドメインに入っていないパソコン（持ち込み・支店）では、入力してもらう。"""
        # Digest で英数字と記号のほかを送る決まりは無い（プロキシごとに違う）。
        for kind, password in (("basic", "p×ss ±1"), ("ntlm", "秘密 1"), ("digest", 'p@s"s\\ 1')):
            for after in ("keep", "close"):
                with self.subTest(kind=kind, after=after):
                    self.patch(Client, "_last_good", None)
                    self.forget_logins()
                    proxy = self.proxy(login=kind, user="taro", password=password, windows_user=False, after_407=after)
                    self.use(proxy)
                    problem = self.problem()
                    # 暗号化しないで送る種類なら、そう断ってから聞く。
                    self.assertEqual((problem.kind, problem.plain), ("proxy_login", kind == "basic"))
                    proxy_login.remember(PROXY, Login("taro", password), False)
                    self.assertEqual(self.fetch(), MANIFEST)
                    self.assertIn("taro", {one.user for one in proxy.requests})

    def test_a_name_without_a_domain_is_sent_like_edge_does(self):
        """プロキシが、自分のドメインを補えるように、空のまま送る。書いてあれば、そのとおりに。"""
        for name, expected in (("taro", "\\taro"), ("KAISHA\\taro", "KAISHA\\taro"), ("taro@kaisha", "taro@kaisha")):
            with self.subTest(name=name):
                self.patch(Client, "_last_good", None)
                self.forget_logins()
                self.use(self.proxy(login="ntlm", user=expected, password="pw", windows_user=False))
                proxy_login.remember(PROXY, Login(name, "pw"), False)
                self.assertEqual(self.fetch(), MANIFEST)

    def test_a_login_in_the_environment_is_used(self):
        proxy = self.proxy(login="basic", user="ta:ro", password="p@s/s %")
        self.environment(proxy, "ta%3Aro:p%40s%2Fs%20%25")
        self.assertEqual(self.problem().kind, "proxy_login")
        # この環境変数を読むほかの道具と同じように、Basic があれば Basic で送る。
        for kind in ("basic", ("ntlm", "basic"), "ntlm"):
            with self.subTest(kind=kind):
                proxy = self.proxy(login=kind, user="taro", password="p@s/s %", windows_user=False)
                self.environment(proxy, "taro:p%40s%2Fs%20%25")
                self.assertEqual(self.fetch(), MANIFEST)
                self.assertEqual(self.logins(proxy), ["NTLM" if kind == "ntlm" else "Basic"])

    def test_a_question_for_a_password_names_the_proxy(self):
        self.use(self.proxy(login="basic", user="taro", password="pw"))
        problem = self.problem()
        self.assertEqual((problem.kind, problem.proxy, problem.announced), ("proxy_login", PROXY, False))
        self.assertEqual((problem.host, problem.status), (GITHUB, 407))
        self.assertIn(f"Basic {REALM}", problem.detail)

    def test_every_kind_a_proxy_offers_is_understood(self):
        """1 行に 1 つずつ並べるものも、1 行にまとめるものもある。名乗りは、暗号化しない種類のものだけを読む。"""
        digest = 'Digest realm="Kaisha, \\"Tokyo\\"", nonce="a,b", qop="auth"'
        lines = ["Negotiate YII=", "NTLM", digest.replace('\\"', ""), f'Basic charset="UTF-8", realm="{REALM}"']
        loud = [line.replace("Digest realm", "DIGEST Realm").replace("Basic", "BASIC") for line in lines]
        for asks in (lines, [", ".join(lines)], loud):
            with self.subTest(asks=asks):
                proxy = self.proxy()
                proxy.on_connect(answer=html_page(407, "?", {"Proxy-Authenticate": asks}))
                self.use(proxy)
                self.patch(proxy_login, "_refused", set())
                offered = f"; Negotiate, NTLM, Digest Kaisha, Tokyo, Basic {REALM})"
                self.assertIn(offered, self.problem().detail)

    def test_a_proxy_that_wants_a_login_is_not_walked_around(self):
        """別の道なら通る、としても、行かない。会社が決めた通り道なので。"""
        other = self.proxy()
        self.use_as_well(other)
        self.use(self.proxy(login="basic", user="taro", password="pw"))
        self.assertEqual(self.problem().kind, "proxy_login")
        self.assertEqual(other.requests, [])

    def test_no_password_is_ever_written_down(self):
        """「詳細」は、そのまま会社の担当者や開発元に送られる。"""
        self.environment(self.proxy(login="basic", user="taro", password="pw"), "taro:himitsu1")
        proxy_login.remember("localhost", Login("taro", "himitsu2"), False)
        self.use(self.proxy(login="basic", user="taro", password="pw").address.replace(PROXY, "localhost"))
        one = self.client(proxy=f"http://taro:himitsu3@{DEAD}")
        problem = self.problem(lambda: one.fetch(LATEST, 1000))
        for way in ("policy: ", "environment: ", "windows: "):
            self.assertIn(way, problem.detail)
        self.assertEqual(problem.detail.count("refused the user name and password"), 2)
        self.assertNotIn("himitsu", f"{problem!r} {problem} {problem.detail} {one.journal}")

    def test_a_password_that_was_changed_is_sent_once_and_never_again(self):
        """古いものを送り続けると、会社のアカウントのほうがロックされ、仕事が止まる。"""
        self.use(self.proxy(login="basic", user="taro", password=OLD))
        proxy_login.remember(PROXY, Login("taro", OLD), True)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual(self.vault.saved.keys(), {f"RakuPrint:proxy:{PROXY}"})
        for restarted in (True, False, False):
            if restarted:
                self.forget_logins()
                proxy = self.proxy(login="basic", user="taro", password=NEW)
                self.use(proxy)
            self.assertEqual(self.problem().kind, "proxy_login")
        self.assertEqual([one.login for one in proxy.requests].count("Basic"), 1)
        # 保存してあったほうも、消えている。
        self.assertEqual(self.vault.saved, {})

    def test_the_windows_login_is_not_sent_where_a_typed_one_was_needed(self):
        """パスワードを変えた次の朝に、古いものと Windows のもので、2 回続けて間違えたことにしない。"""
        old = {"login": ("ntlm", "basic"), "user": "taro", "password": "古い", "windows_user": False}
        self.use(self.proxy(**old))
        proxy_login.remember(PROXY, Login("taro", "古い"), True)
        self.assertEqual(self.fetch(), MANIFEST)
        self.forget_logins()
        proxy = self.proxy(**{**old, "password": "新しい"})
        self.use(proxy)
        self.assertEqual(self.problem().kind, "proxy_login")
        # NTLM の 1 回のログインは、2 つの要求でできている（名乗る・問いに答える）。
        self.assertEqual([one.login for one in proxy.requests].count("NTLM"), 2)

    def test_a_saved_password_is_only_given_when_asked_in_the_same_way(self):
        """会社のプロキシと同じ名前を名乗る偽物が、出先で「暗号化しないで送って」と言ってきても、渡さない。"""
        self.use(self.proxy(login=("ntlm", "basic"), user="taro", password="pw", windows_user=False))
        proxy_login.remember(PROXY, Login("taro", "pw"), True)
        self.assertEqual(self.fetch(), MANIFEST)
        for restarted in (False, True):
            with self.subTest(restarted=restarted):
                if restarted:
                    self.forget_logins()
                impostor = self.proxy(login="basic", user="taro", password="pw")
                self.use(impostor)
                problem = self.problem()
                self.assertEqual((problem.kind, problem.plain), ("proxy_login", True))
                self.assertEqual(self.logins(impostor), [])
        # 本物のところへ戻れば、また黙って通る。
        self.use(self.proxy(login="ntlm", user="taro", password="pw", windows_user=False))
        self.assertEqual(self.fetch(), MANIFEST)

    def test_a_proxy_with_another_name_on_its_sign_does_not_get_the_password(self):
        self.use(self.proxy(login="basic", user="taro", password="pw"))
        proxy_login.remember(PROXY, Login("taro", "pw"), True)
        self.assertEqual(self.fetch(), MANIFEST)
        impostor = self.proxy()
        impostor.on_connect(answer=html_page(407, "?", {"Proxy-Authenticate": 'Basic realm="Free Wi-Fi"'}))
        self.use(impostor)
        self.assertEqual(self.problem().kind, "proxy_login")
        self.assertEqual(self.logins(impostor), [])

    def test_a_wrong_password_in_the_environment_is_not_repeated_either(self):
        """環境変数は消せないので、断られたことを覚えておく。"""
        proxy = self.proxy(login="basic", user="taro", password=NEW)
        self.environment(proxy, "taro:furui")
        for _day in range(3):
            self.assertEqual(self.problem().kind, "proxy_login")
        self.assertEqual([one.login for one in proxy.requests].count("Basic"), 1)

    def test_a_typed_login_wins_over_the_one_in_the_environment(self):
        proxy = self.proxy(login="basic", user="taro", password=NEW)
        self.environment(proxy, "taro:furui")
        self.assertEqual(self.problem().kind, "proxy_login")
        proxy_login.remember(PROXY, Login("taro", NEW), False)
        self.assertEqual(self.fetch(), MANIFEST)

    def test_nothing_else_is_sent_after_a_typed_login(self):
        """環境変数のものと Windows のものまで続けて送ると、1 回の打ち間違いが、会社の側では 3 回に数えられる。"""
        proxy = self.proxy(login=("ntlm", "basic"), user="taro", password="tadashii", windows_user=False)
        self.environment(proxy, "taro:kankyou")
        proxy_login.remember(PROXY, Login("taro", "uchimachigai"), False)
        self.assertEqual(self.problem().kind, "proxy_login")
        self.assertEqual(self.logins(proxy), ["NTLM"])
        # NTLM の 1 回のログインは、2 つの要求でできている（名乗る・問いに答える）。
        self.assertEqual([one.login for one in proxy.requests].count("NTLM"), 2)

    def test_an_older_password_is_not_sent_after_the_current_one_was_refused(self):
        """パスワードを変えるたびに、保存してある古いものまで送ると、会社のアカウントが、倍の早さでロックされる。"""
        proxy = self.proxy(login=("digest", "basic"), user="taro", password="kyou no")
        self.use(proxy)
        for scheme, password, save in (("Basic", "ototoi no", True), ("Digest", "kinou no", False)):
            login = Login("taro", password)
            proxy_login.remember(PROXY, login, save)
            proxy_login.accept(PROXY, f"{scheme} {REALM}", login)
        self.assertEqual(self.problem().kind, "proxy_login")
        self.assertEqual(self.logins(proxy), ["Digest"])

    def test_one_typed_password_is_sent_in_one_way_only(self):
        """何種類も試すと、1 回の打ち間違いで、会社のアカウントがロックされる。同じものがまた入ったら、次の種類で。"""
        proxy = self.proxy(login=("negotiate", "ntlm", "digest", "basic"), user="x", password="y", windows_user=False)
        self.use(proxy)
        self.assertFalse(self.problem().plain)
        for expected, plain_next in (("Negotiate", False), ("NTLM", False), ("Digest", True), ("Basic", False)):
            with self.subTest(expected=expected):
                proxy.requests.clear()
                proxy_login.remember(PROXY, Login("taro", "chigau"), False)
                problem = self.problem()
                self.assertEqual((problem.kind, problem.plain), ("proxy_login", plain_next))
                self.assertEqual(self.logins(proxy), [expected])
        # ひと回りしたら、また、いちばん安全なものから。違うものを入れたときも。
        for password in ("chigau", "koremo chigau"):
            proxy.requests.clear()
            proxy_login.remember(PROXY, Login("taro", password), False)
            self.problem()
            self.assertEqual(self.logins(proxy), ["Negotiate"])

    def test_letters_that_cannot_be_sent_are_a_refusal(self):
        """Basic で送れるのは、この Windows の言語の文字だけ。"""
        proxy = self.proxy(login="basic", user="taro", password="pw")
        self.use(proxy)
        proxy_login.remember(PROXY, Login("taro", "😀"), False)
        problem = self.problem()
        self.assertEqual(problem.kind, "proxy_login")
        # 「間違い」とだけ書くと、正しいものを、何度も入れ直すことになる。
        self.assertIn("WinHttpSetCredentials failed with", problem.detail)
        self.assertEqual(len(proxy.requests), 1)

    def test_the_record_tells_which_login_was_refused(self):
        """会社のアカウントのほうか、入れてもらったものか。担当者が直すところが違う。"""
        self.use(self.proxy(login="ntlm", user="taro", password="pw", windows_user=False))
        self.assertIn("127.0.0.1 refused the Windows login (NTLM)", self.problem().detail)
        proxy_login.remember(PROXY, Login("taro", "chigau"), False)
        self.assertIn("127.0.0.1 refused the user name and password (NTLM)", self.problem().detail)

    def test_a_proxy_that_does_not_introduce_itself_is_understood(self):
        """名乗り（realm）は決まりでは要るが、付けないものもある。"""
        proxy = self.proxy()
        proxy.on_connect(answer=html_page(407, "?", {"Proxy-Authenticate": "Basic"}))
        self.use(proxy)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.plain), ("proxy_login", True))
        self.assertIn("; Basic)", problem.detail)

    def test_a_proxy_that_changes_its_mind_gets_no_password(self):
        proxy = self.proxy()
        asks = {"Proxy-Authenticate": ["NTLM", 'Basic realm="x"']}
        proxy.on_connect(answer=html_page(407, "?", asks), times=2)
        self.environment(proxy, "taro:pw")
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual(self.logins(proxy), ["Basic"])
        # もう通っているので、同じことを 2 度は頼まない（大きなファイルだと、ウイルス検査をまた待つことになる）。
        self.assertEqual([one.host for one in self.github.requests], [GITHUB, GITHUB, STORAGE])

    def test_a_server_that_pretends_to_be_a_proxy_gets_nothing(self):
        """悪いサーバーが 407 を返して、会社のパスワードを引き出そうとする。"""
        asks = {"Proxy-Authenticate": ["NTLM", 'Basic realm="Kaisha Proxy"'], "Content-Type": "text/html"}
        self.github.answer(GITHUB, "/trap", Answer(407, asks, b"<html>log in</html>"))
        proxy = self.proxy(login="basic", user="taro", password="pw")
        self.environment(proxy, "taro:pw")
        proxy_login.remember(PROXY, Login("taro", "pw"), True)
        problem = self.problem(lambda: self.fetch("https://github.com/trap"))
        self.assertEqual((problem.kind, problem.status), ("blocked_page", 407))
        self.assertEqual(len(self.github.requests), 1)
        self.assertIsNone(self.github.requests[0].headers["Proxy-Authorization"])
        self.assertIsNone(self.github.requests[0].headers["Authorization"])
        # 本物のプロキシは受け取っているので、正しいパスワード。消さない。
        self.assertEqual(proxy_login.find(PROXY, f"Basic {REALM}"), Login("taro", "pw"))
        self.assertEqual(self.fetch(), MANIFEST)

    def test_no_server_gets_the_login_that_was_meant_for_the_proxy(self):
        """いちばん危ないのは、本物のプロキシに渡した、そのすぐあと。WinHTTP は、まだそのログオン情報を持っている。

        プロキシのふりをする 407 も、ふつうの 401 も、少し前の Windows 10 でも。
        """
        offers = ["NTLM", "Negotiate", 'Digest realm="x", nonce="1", qop="auth"', f'Basic realm="{REALM}"']
        for older in (False, True):
            if older:
                self.pretend_older_windows()
            for kind in ("ntlm", "negotiate", "digest", "basic"):
                for status, header in ((401, "WWW-Authenticate"), (407, "Proxy-Authenticate")):
                    with self.subTest(older=older, kind=kind, status=status):
                        self.patch(Client, "_last_good", None)
                        self.github.requests.clear()
                        self.github.answer(GITHUB, "/trap", Answer(status, {header: offers}, b"log in"))
                        proxy = self.proxy(login=kind, user="taro", password="pw")
                        self.use(proxy)
                        if kind in ("digest", "basic"):
                            proxy_login.remember(PROXY, Login("taro", "pw"), False)
                        problem = self.problem(lambda: self.fetch("https://github.com/trap"))
                        self.assertEqual((problem.kind, problem.status), ("blocked_page", status))
                        self.assertEqual(self.logins(proxy), [LOGINS[kind]])
                        # 1 回だけ頼んで、そこでやめる。
                        [one] = self.github.requests
                        self.assertIsNone(one.headers["Authorization"])
                        self.assertIsNone(one.headers["Proxy-Authorization"])

    def test_a_kind_of_login_nobody_knows_is_a_refusal(self):
        """入力してもらっても通れないものを、聞かない。"""
        proxy = self.proxy()
        self.use(proxy)
        for asks in ({}, {"Proxy-Authenticate": 'Bearer realm="cloud"'}):
            with self.subTest(asks=asks):
                page = html_page(407, "部署の担当者に連絡してください", asks)
                proxy.on_connect(GITHUB, answer=page, times=1)
                problem = self.problem()
                self.assertEqual((problem.kind, problem.status), ("proxy_refused", 407))
                self.assertIn("担当者に連絡", problem.detail)

    def test_an_endless_question_does_not_freeze_the_app(self):
        """プロキシは、出先の誰かが作ったものかもしれない。読んでいるあいだは、画面も「中止」も動かない。"""
        proxy = self.proxy()
        self.use(proxy)
        endless = ["Basic", *["x " + "Basic " * 650] * 14]
        for asks in (endless, [*endless, 'Basic realm="deep"'], [f'Basic realm="{"x" * 3000}"']):
            with self.subTest(asks=asks[-1][:20]):
                proxy.on_connect(GITHUB, answer=html_page(407, "?", {"Proxy-Authenticate": asks}), times=1)
                started = time.monotonic()
                problem = self.problem()
                self.assertLess(time.monotonic() - started, 5)
                self.assertEqual(problem.kind, "proxy_login")
                self.assertLess(len(problem.detail), 1000)
                # 速いパソコンでは、全部を読んでも、上の 5 秒に間に合ってしまう。奥までは読まないことを、じかに見る。
                self.assertNotIn("deep", problem.detail)

    def test_a_password_can_be_typed_even_when_the_settings_cannot_be_read(self):
        """設定が読めないだけで「原因が分かりません」と終わると、入れれば通れるパスワードを、入れる場所が無い。"""
        self.use(self.proxy(login="basic", user="taro", password="pw"))

        def broken():
            raise WinHttpError("WinHttpGetIEProxyConfigForCurrentUser", 2)

        self.patch(winhttp, "user_proxy_settings", broken)
        problem = self.problem()
        # 設定してあるものかどうかは分からないので、「ネットワークが言ってきたもの」と断ってから聞く。
        self.assertEqual((problem.kind, problem.proxy, problem.announced), ("proxy_login", PROXY, True))

    def test_a_proxy_that_only_knows_passwords_does_not_spoil_the_windows_login(self):
        """1 台の機械の別々のポートに、種類の違うプロキシがある。Windows で入れるほうで、パスワードを聞かない。"""
        self.environment(self.proxy(login="basic", user="taro", password="pw"))
        for in_a_domain in (False, True):
            with self.subTest(in_a_domain=in_a_domain):
                self.patch(Client, "_last_good", None)
                self.patch(proxy_login, "in_a_domain", lambda: in_a_domain)
                self.use(self.proxy(login="ntlm"))
                self.assertEqual(self.fetch(), MANIFEST)

    def test_a_password_is_not_sent_in_plain_text_without_a_warning(self):
        """聞いたときは NTLM、送るときには Basic しか受け付けない。間に入った偽物が、読める形で送らせようとしている。"""
        proxy = self.proxy(login="ntlm", user="taro", password="pw", windows_user=False)
        self.use(proxy)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.plain), ("proxy_login", False))
        proxy_login.remember(PROXY, Login("taro", "pw"), True)
        proxy.logins = ("basic",)
        proxy.requests.clear()
        # 2 回目は、断り書きを見てやめた人の、次の確認。はじめに入れてもらったものを、勝手に送らない。
        for _check in range(2):
            problem = self.problem()
            self.assertEqual((problem.kind, problem.plain), ("proxy_login", True))
            self.assertEqual(self.logins(proxy), [])
        # 断ってから、もう一度入れてもらったものは、送ってよい。
        proxy_login.remember(PROXY, Login("taro", "pw"), True)
        self.assertEqual(self.fetch(), MANIFEST)


class BlockedTest(NetworkTestCase):
    """会社の決まりや機器に止められたとき。回り道はしない。"""

    def test_a_proxy_cannot_send_the_app_somewhere_else(self):
        """プロキシの返事は暗号化されていないので、途中の誰でも書ける。WinHTTP も止めるが、それだけには頼らない。"""
        self.use(self.proxy())
        self.patch(winhttp.Request, "answered_by_proxy", lambda _self: True)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.status), ("proxy_refused", 302))
        self.assertEqual(len(self.github.requests), 1)

    def test_a_refusal_is_shown_with_the_words_of_the_company(self):
        proxy, other = self.proxy(), self.proxy()
        self.use(proxy)
        self.use_as_well(other)
        for status in (403, 451, 411):
            with self.subTest(status=status):
                proxy.on_connect(GITHUB, answer=block_page(status), times=1)
                problem = self.problem()
                self.assertEqual((problem.kind, problem.status), ("proxy_refused", status))
                self.assertEqual((problem.host, problem.proxy), (GITHUB, PROXY))
                self.assertIn("会社の規則で禁止されています", problem.detail)
        self.assertEqual(other.requests, [])

    def test_the_proxy_for_this_app_alone_has_the_last_word(self):
        """担当者がこのアプリのために決めたものが断ったなら、ブラウザーの道で回り込まない。"""
        proxy, other = self.proxy(), self.proxy()
        proxy.on_connect(answer=block_page(403))
        self.use(other)
        one = self.client(proxy=proxy.address)
        self.assertEqual(self.problem(lambda: one.fetch(LATEST, 1000)).kind, "proxy_refused")
        self.assertEqual(other.requests, [])

    def test_a_proxy_that_cannot_reach_the_internet_is_a_passing_problem(self):
        """「配布元が応答できない」ではない。GitHub が直るのを待っても、直らない。"""
        proxy = self.proxy()
        self.use(proxy)
        for status, kind in ((502, "proxy_error"), (503, "proxy_error"), (504, "proxy_error"), (511, "interrupted")):
            with self.subTest(status=status):
                proxy.on_connect(GITHUB, answer=block_page(status), times=1)
                problem = self.problem()
                self.assertEqual((problem.kind, problem.status, problem.proxy), (kind, status, PROXY))

    def test_a_page_instead_of_the_file_is_never_taken_for_the_file(self):
        """「安全のため止めました」のページを、200 で返すものが、いちばん多い。"""
        proxy = self.proxy()
        self.use(proxy)
        loud = Answer(200, {"Content-Type": "TEXT/HTML"}, b"<P>STOP</P>")
        # タグが 1 つも無い、ことわりの文だけのもの。
        bare = Answer(200, {"Content-Type": "TEXT/HTML"}, b"Access denied")
        for page in (block_page(200), block_page(403), html_page(200, "ログインしてください"), loud, bare):
            with self.subTest(page=page):
                proxy.on_download(STORAGE, answer=page, times=1)
                problem = self.problem()
                self.assertEqual(problem.kind, "blocked_page")
                self.assertIn(STORAGE, problem.host)

    def test_being_sent_to_a_login_page_is_a_blocked_page(self):
        """喫茶店や会社の来客用の Wi-Fi。暗号化されていないページへ飛ばされても、ついて行かない。"""
        self.use(self.proxy())
        moved = Answer(302, {"Location": "http://login.example/hello"})
        self.github.answer(GITHUB, "/sukun-inu/RakuPrints/releases/latest/download/update.json", moved)
        problem = self.problem()
        self.assertEqual(problem.kind, "blocked_page")
        self.assertIn("login.example", problem.detail)

    def test_a_server_without_a_name_is_not_visited(self):
        """番地で書かれた相手を、Windows は「社内」とみなして、求められるとログオン情報を渡してしまう。"""
        proxy = self.proxy()
        self.use(proxy)
        # 会社の決まりで、置き場がはじめから番地で書いてあるとき。
        self.assertEqual(self.problem(lambda: self.fetch("https://10.0.0.5/update.json")).kind, "blocked_page")
        self.assertEqual(proxy.requests, [])
        for place in ("10.0.0.5", "[::1]", "0x7f.1", "0x7f000001", "10.0.0.0x5", "localhost", "127.0.0.1."):
            with self.subTest(place=place):
                self.github.answer(GITHUB, "/away", Answer(302, {"Location": f"https://{place}/update.json"}, b""))
                proxy.requests.clear()
                self.assertEqual(self.problem(lambda: self.fetch("https://github.com/away")).kind, "blocked_page")
                self.assertLessEqual({one.host for one in self.seen(proxy)}, {GITHUB})

    def test_going_round_in_circles_ends(self):
        self.use(self.proxy())
        self.github.answer(GITHUB, "/a", Answer(302, {"Location": "/a"}))
        self.assertEqual(self.problem(lambda: self.fetch("https://github.com/a")).kind, "unexpected")
        self.assertLessEqual(len(self.github.requests), 10)

    def test_a_missing_file_is_told_from_a_blocked_one(self):
        self.use(self.proxy())
        problem = self.problem(lambda: self.fetch("https://github.com/nothing"))
        self.assertEqual((problem.kind, problem.status), ("not_found", 404))

    def test_a_server_in_trouble_is_a_passing_problem(self):
        self.use(self.proxy())
        for status in (429, 500, 503):
            with self.subTest(status=status):
                self.github.answer(GITHUB, "/busy", Answer(status, {"Content-Type": "text/plain"}, b"later"))
                problem = self.problem(lambda: self.fetch("https://github.com/busy"))
                self.assertEqual((problem.kind, problem.status), ("server", status))

    def test_an_endless_answer_is_cut_off(self):
        self.use(self.proxy())
        for limit in (10, len(MANIFEST) - 1):
            with self.subTest(limit=limit):
                self.assertEqual(self.problem(lambda: self.client().fetch(LATEST, limit)).kind, "unexpected")
        self.assertEqual(self.client().fetch(LATEST, len(MANIFEST)), MANIFEST)

    def test_a_connection_that_breaks_while_reading_is_called_that(self):
        """「途中の機器が返事をしない」と言うと、担当者が、見当違いのところを調べる。"""
        self.use(self.proxy())

        def broken(_request, _seconds):
            raise WinHttpError("the request", winhttp.ERROR_WINHTTP_CONNECTION_ERROR)

        self.patch(winhttp.Request, "read", broken)
        problem = self.problem()
        self.assertEqual(problem.kind, "interrupted")
        self.assertIn("the request failed with 12030", problem.detail)

    def test_an_endless_page_is_not_read_to_the_end(self):
        """説明に要るのは、はじめの文だけ。残りを待って、画面を止めない。"""
        proxy = self.proxy()
        self.use(proxy)
        page = Answer(403, {"Content-Type": "text/html"}, b"<p>stop</p>".ljust(200_000))
        for seconds, drip in ((20.0, (100_000, FOREVER)), (1.0, (100, 0.1))):
            with self.subTest(drip=drip):
                self.patch(client, "PAGE_SECONDS", seconds)
                proxy.on_download(STORAGE, answer=page, drip=drip, times=1)
                started = time.monotonic()
                problem = self.problem()
                self.assertLess(time.monotonic() - started, 10)
                self.assertEqual(problem.kind, "blocked_page")
                self.assertTrue(problem.detail.endswith("HTTP 403 stop"), problem.detail)

    def test_a_page_that_breaks_off_is_still_a_refusal(self):
        """断りのページを送りかけて切る機器がある。「通信が切れました」では、断られたことが伝わらない。"""
        pieces = [b"<p>stop</p>"]

        def read(_seconds):
            if pieces:
                return pieces.pop()
            raise WinHttpError("the request", winhttp.ERROR_WINHTTP_CONNECTION_ERROR)

        self.assertEqual(Client()._page(unittest.mock.Mock(status=403, read=read)), "HTTP 403 stop")

    def test_a_page_that_does_not_say_what_it_is_is_recognised_too(self):
        """「偽物かもしれません」や「通信が切れました」では、会社に止められたことが分からず、探すところを間違える。"""
        proxy = self.proxy()
        self.use(proxy)
        for headers in ({}, {"Content-Type": "application/xhtml+xml"}):
            for action in (self.fetch, self.download):
                with self.subTest(headers=headers, action=action.__name__):
                    proxy.on_download(STORAGE, answer=Answer(200, headers, block_page().body), times=1)
                    problem = self.problem(action)
                    self.assertEqual(problem.kind, "blocked_page")
                    self.assertIn("会社の規則で禁止されています", problem.detail)

    def test_a_page_that_arrives_in_pieces_is_recognised_too(self):
        """はじめに届くのが、改行だけのことがある。そこで見分けるのをやめると、「偽物かもしれません」になる。"""
        proxy = self.proxy()
        self.use(proxy)
        page = Answer(200, {}, b"\r\n" * 20 + block_page().body)
        proxy.on_download(STORAGE, answer=page, drip=(40, 0.3))
        problem = self.problem()
        self.assertEqual(problem.kind, "blocked_page")
        self.assertIn("会社の規則で禁止されています", problem.detail)


class CertificateTest(NetworkTestCase):
    """通信を検査するプロキシと、なりすまし。証明書が確かめられなければ、必ず止まる。"""

    def test_each_bad_certificate_has_its_own_explanation(self):
        proxy = self.proxy()
        self.use(proxy)
        # 別の名前の証明書を見せるのは、行き先をすり替えて、お知らせのページへつなぐ機器。
        for certificate, kind in (("expired", "clock"), ("wrong_host", "blocked_page")):
            with self.subTest(certificate=certificate):
                proxy.on_connect(GITHUB, certificate=certificate, times=1)
                problem = self.problem()
                self.assertEqual((problem.kind, problem.host, problem.proxy), (kind, GITHUB, PROXY))
                self.assertTrue(problem.issuer)
        self.assertEqual(self.github.requests, [])

    def test_a_company_certificate_that_is_not_installed_is_refused(self):
        """社内のパソコンには会社の証明書が入っている。入っていなければ、覗かれているのと見分けが付かない。"""
        self.patch(winhttp, "Request", TrustingRequest.__base__)
        self.use(self.proxy())
        problem = self.problem()
        self.assertEqual(problem.kind, "certificate")
        self.assertIn("INVALID_CA", problem.detail)
        # 誰の証明書かが分かれば、担当者は、どの機器のことか分かる。
        self.assertRegex(problem.detail, f'certificate of ".+" issued by "{problem.issuer}"')
        self.assertTrue(problem.issuer.startswith("RakuPrint throw-away test CA"), problem.issuer)
        self.assertEqual(self.github.requests, [])

    def test_there_is_no_way_around(self):
        """別の道なら通る、としても、行かない（途中で覗いている相手に、道を選ばせない）。"""
        proxy, other = self.proxy(), self.proxy()
        self.use(proxy)
        self.use_as_well(other)
        for certificate in ("wrong_host", "expired"):
            with self.subTest(certificate=certificate):
                proxy.on_connect(GITHUB, certificate=certificate, times=1)
                self.problem()
        self.assertEqual(other.requests, [])

    def test_a_download_from_a_stranger_does_not_even_start(self):
        proxy = self.proxy()
        self.use(proxy)
        for certificate, kind in (("wrong_host", "blocked_page"), ("expired", "clock")):
            with self.subTest(certificate=certificate):
                proxy.requests.clear()
                proxy.on_connect(STORAGE, certificate=certificate, times=1)
                self.assertEqual(self.problem(self.download).kind, kind)
                self.assertEqual([one.host for one in self.seen(proxy)].count(STORAGE), 1)
        self.assertNotIn(STORAGE, {one.host for one in self.github.requests})

    def test_a_device_that_would_like_to_see_our_certificate_too_lets_us_through(self):
        """「そちらの証明書も、あれば見せて」と言う機器。ブラウザーは「無い」と答えて、そのまま通っている。"""
        for version in (ssl.TLSVersion.TLSv1_2, ssl.TLSVersion.TLSv1_3):
            with self.subTest(version=version.name):
                curious = self.github.ca._issue(GITHUB, "valid")
                curious.verify_mode = ssl.CERT_OPTIONAL
                curious.load_verify_locations(self.github.ca.certificate)
                curious.maximum_version = version
                with mock.patch.dict(self.github.ca._contexts, {(GITHUB, "valid"): curious}):
                    self.use(self.proxy())
                    self.assertEqual(self.fetch(), MANIFEST)


class OtherWaysTest(NetworkTestCase):
    """つながらない道を、次の道で補う。"""

    def test_a_dead_proxy_in_the_environment_does_not_stop_the_update(self):
        """前の職場や、古い道具の設定が、環境変数に残っている。"""
        self.use(self.proxy())
        for dead in (closed_port(), "proxy.invalid:8080"):
            with self.subTest(dead=dead):
                self.patch(Client, "_last_good", None)
                self.environment(dead)
                self.assertEqual(self.fetch(), MANIFEST)

    def test_an_old_proxy_in_the_environment_that_still_answers_does_not_stop_the_update(self):
        """ブラウザーは環境変数を見ないので、そちらはつながっていて、誰も気付かない。"""
        self.use(self.proxy())
        login = {"answer": html_page(407, "?", {"Proxy-Authenticate": 'Basic realm="old"'})}
        for how in ({"answer": block_page(403)}, {"answer": block_page(502)}, login, {"certificate": "expired"}):
            with self.subTest(how=how):
                self.patch(Client, "_last_good", None)
                old = self.proxy()
                old.on_connect(**how)
                self.environment(old)
                self.assertEqual(self.fetch(), MANIFEST)
                self.assertTrue(old.requests)

    def test_the_answer_of_the_proxy_in_the_environment_is_told_when_nothing_else_works(self):
        """そのプロキシのパスワードを入れてもらえば、通れるかもしれない。"""
        self.environment(self.proxy(login="basic", user="taro", password="pw"))
        problem = self.problem()
        self.assertEqual((problem.kind, problem.proxy, problem.plain), ("proxy_login", PROXY, True))
        self.assertIn("windows: github.com", problem.detail)

    def test_a_proxy_that_never_answers_is_left_behind(self):
        self.patch(client, "REACH_SECONDS", 1.5)
        self.patch(client, "ANSWER_SECONDS", 30.0)
        self.use(self.proxy(deaf=True))
        # つながりはする。VPN につなぎ忘れたのではない。
        started = time.monotonic()
        self.assertEqual(self.problem().kind, "timeout")
        # 返事を待つ長さ（ウイルスを調べるプロキシのための、長いほう）までは、待たない。
        self.assertLess(time.monotonic() - started, 15)
        self.use_as_well(self.proxy())
        self.assertEqual(self.fetch(), MANIFEST)

    def test_the_same_proxy_is_not_waited_for_twice(self):
        """Windows の設定・その予備・パソコン全体の設定に、同じプロキシが書いてある会社は多い。"""
        self.patch(client, "REACH_SECONDS", 1.5)
        proxy = self.proxy()
        proxy.on_connect(hold=FOREVER)
        self.use(proxy)
        self.patch(winhttp, "machine_proxy_settings", lambda: NO_SETTINGS._replace(proxy=proxy.address))
        self.assertEqual(self.problem().kind, "timeout")
        self.assertEqual(len(proxy.requests), 1)

    def test_where_there_is_no_proxy_the_update_comes_directly(self):
        """家と、小さな会社。前の会社のプロキシが設定に残っていても、直接つながるなら、届く。"""
        self.use(DEAD)
        self.patch(LocalSession, "direct", self.proxy().address)
        self.assertEqual(self.fetch(), MANIFEST)

    def test_whatever_windows_could_not_find_the_next_way_is_tried(self):
        """プロキシの名前や、自動構成スクリプトを、Windows が見つけられなかったとき。

        この PC の設定を変えないと起こせないので、WinHTTP の番号だけをまねる。
        """
        self.use_as_well(self.proxy())
        failures: list[int] = []

        class Failing(TrustingRequest):
            def send(self, *seconds):
                if failures:
                    raise WinHttpError("the request", failures.pop())
                return super().send(*seconds)

        self.patch(winhttp, "Request", Failing)
        for what, code in (
            ("the name of the proxy", 12007),
            ("a script with a mistake in it", 12166),
            ("the server of the script", 12167),
            ("a script of an unknown kind", 12176),
            ("a script that stops halfway", 12177),
            ("the Windows service for proxies", 12178),
            ("a proxy by itself (WPAD)", 12180),
        ):
            with self.subTest(what):
                self.patch(Client, "_last_good", None)
                failures.append(code)
                self.assertEqual(self.fetch(), MANIFEST)
                self.assertEqual(failures, [])

    def test_without_any_proxy_it_is_the_internet_that_is_missing(self):
        """LAN が抜けている。「プロキシにつながりません」では、探すところを間違える。"""
        self.patch(LocalSession, "windows", None)
        self.patch(LocalSession, "direct", None)
        # 番地で書いた相手には行かないことになっている。外へ出さずに試すため、ここでだけ外す。
        self.patch(client, "is_address", lambda _host: False)
        problem = self.problem(lambda: self.fetch("https://0.0.0.0:1/update.json"))
        self.assertEqual((problem.kind, problem.proxy, problem.host), ("offline", "", "0.0.0.0"))
        self.assertEqual(problem.detail, "windows: 0.0.0.0 -> the request failed with 12029 (direct)")

    def test_the_record_tells_every_way_that_was_tried(self):
        """担当者は、この記録だけを見て、どこを直せばよいかを決める。"""

        def unreadable():
            raise WinHttpError("WinHttpGetDefaultProxyConfiguration", 5)

        self.environment(DEAD)
        self.patch(winhttp, "machine_proxy_settings", unreadable)
        self.patch(LocalSession, "direct", self.proxy().address)
        one = self.client()
        self.assertEqual(one.fetch(LATEST, 1000), MANIFEST)
        self.assertEqual(
            one.journal[:4],
            [
                "environment: github.com -> the request failed with 12029 (via 0.0.0.0)",
                "windows: github.com -> the request failed with 12029 (via 0.0.0.0)",
                "computer: WinHttpGetDefaultProxyConfiguration failed with 5",
                "direct: github.com -> HTTP 302 (via 127.0.0.1)",
            ],
        )

    def nothing_works(self, *contacted: str) -> list[str]:
        """どの道も、つながらないことにする。WinHTTP が知らせてきた行き先は `contacted`。返すのは、送った回数の記録。"""
        sent = []

        class Failing(TrustingRequest):
            def send(self, *_seconds):
                sent.append("sent")
                self.contacted = list(contacted)
                raise WinHttpError("the request", winhttp.ERROR_WINHTTP_CANNOT_CONNECT)

        self.patch(winhttp, "Request", Failing)
        return sent

    def test_a_proxy_that_is_written_down_is_what_gets_explained(self):
        """WinHTTP が、どこへつなぎに行ったかを知らせてこないことがある。「LAN の線」を調べさせてしまわないように。"""
        self.nothing_works()
        settings = NO_SETTINGS._replace(proxy=DEAD)
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.proxy), ("proxy_unreachable", "0.0.0.0"))
        self.patch(winhttp, "user_proxy_settings", lambda: NO_SETTINGS)
        self.assertEqual(self.problem().kind, "offline")
        self.environment(DEAD)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.proxy), ("proxy_unreachable", "0.0.0.0"))

    def test_nobody_is_waited_for_twice(self):
        """つながらない相手を、1 つにつき 45 秒待つ。同じものが 2 か所に書いてあるのは、ふつうのこと。"""
        sent = self.nothing_works()
        settings = NO_SETTINGS._replace(proxy=DEAD)
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.environment(DEAD)
        self.assertNotIn("settings: ", self.problem().detail)
        self.assertEqual(len(sent), 3)
        # Windows に任せた道が、もう直接つなぎに行っていたとき。
        self.patch(winhttp, "user_proxy_settings", lambda: NO_SETTINGS)
        del os.environ["HTTPS_PROXY"]
        sent = self.nothing_works(GITHUB)
        self.assertEqual(self.problem().kind, "offline")
        self.assertEqual(len(sent), 1)

    def test_another_proxy_on_the_same_machine_is_tried(self):
        """1 台の機械の別々のポートで、古いものと新しいものが動いていることがある。"""
        old = self.proxy()
        old.on_connect(drop=True)
        self.environment(old)
        settings = NO_SETTINGS._replace(proxy=self.proxy().address)
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.assertEqual(self.fetch(), MANIFEST)

    def test_a_connection_cut_during_the_encryption_moves_on(self):
        """行き先の名前を見て、黙って切る機器がある。"""
        moved = Answer(302, {"Location": "https://login.example/"})
        ways = [{"drop": True}, {"drop": True, "reset": True}, *({"cut_tls": how} for how in CUT_TLS)]
        ways += [{"answer": moved}, {"answer": html_page(200, "ログインしてください")}]
        for how in ways:
            with self.subTest(how=how):
                self.patch(Client, "_last_good", None)
                self.patch(winhttp, "machine_proxy_settings", lambda: NO_SETTINGS)
                proxy = self.proxy()
                proxy.on_connect(GITHUB, **how)
                self.use(proxy)
                # インターネットが切れているのでも、プロキシにつながらないのでも、会社の証明書が無いのでもない。
                self.assertEqual(self.problem().kind, "interrupted")
                self.use_as_well(self.proxy())
                self.assertEqual(self.fetch(), MANIFEST)

    def test_strange_values_in_the_environment_are_ignored(self):
        self.use(self.proxy())
        for value in ("proxy.example:abc", "socks5://127.0.0.1:1", "http://", "::::"):
            with self.subTest(value=value):
                self.patch(Client, "_last_good", None)
                os.environ["HTTPS_PROXY"] = value
                self.assertEqual(self.fetch(), MANIFEST)

    def test_the_exceptions_in_the_environment_are_respected(self):
        proxy = self.proxy()
        self.environment(proxy)
        os.environ["NO_PROXY"] = "github.com,.githubusercontent.com"
        self.use(self.proxy())
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual(proxy.requests, [])

    def test_when_nothing_works_the_proxy_is_what_gets_explained(self):
        """「つながりません」だけでは、VPN につなぎ忘れたのか、LAN が抜けているのか、分からない。"""
        self.environment(DEAD)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.proxy), ("proxy_unreachable", "0.0.0.0"))
        # direct も、この模型では、つながらないプロキシへ行く。
        ways = [
            f"{way}: github.com -> the request failed with 12029 (via 0.0.0.0)"
            for way in ("environment", "windows", "direct")
        ]
        self.assertEqual(problem.detail.splitlines(), ways)

    def test_a_dead_proxy_is_named_even_when_windows_went_on_without_it(self):
        """「プロキシがだめなら直接」という設定。「つながりません」だけでは、VPN のつなぎ忘れだと気付けない。

        直接つなぐところは、外へ出てしまうので、WinHTTP の知らせだけをまねる。
        """
        self.nothing_works("proxy.example", GITHUB)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.proxy), ("proxy_unreachable", "proxy.example"))

    def test_the_settings_are_read_when_the_windows_service_is_off(self):
        """プロキシを探す Windows のサービスが止めてあると、設定があっても使わずに終わる。"""
        proxy = self.proxy()
        # 1 つ目が壊れたときのための予備も、書いてある。
        settings = ProxySettings(False, "", f"https={DEAD};https={proxy.address}", "<local>;*.kaisha.example")
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertTrue(proxy.requests)
        # プロキシを通さないと決めてある相手は、ここでも通さない。
        for route in Client()._routes_of("settings", LATEST):
            self.assertEqual(route.bypass, settings.bypass)

    def test_the_setting_of_the_whole_computer_is_the_last_resort(self):
        proxy = self.proxy()
        self.use_as_well(proxy)

        def broken():
            raise WinHttpError("WinHttpGetIEProxyConfigForCurrentUser", 2)

        self.patch(winhttp, "user_proxy_settings", broken)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertTrue(proxy.requests)

    def test_an_old_proxy_in_the_environment_may_also_block_inside_the_encryption(self):
        """中身を見るプロキシは、いったんつないでおいてから、断りのページを返すか、お知らせのページへ飛ばす。"""
        self.use(self.proxy())
        moved = Answer(302, {"Location": "http://block.example/"})
        for page in (block_page(200), block_page(403), block_page(502), moved):
            with self.subTest(status=page.status):
                self.patch(Client, "_last_good", None)
                old = self.proxy()
                old.on_download(answer=page)
                self.environment(old)
                self.assertEqual(self.fetch(), MANIFEST)
                self.assertTrue(old.requests)

    def test_a_proxy_that_falls_silent_after_the_login_is_left_behind_too(self):
        """名前とパスワードは受け取ったのに、つないでくれない。頼みごとは、まだどこにも届いていない。"""
        self.patch(client, "REACH_SECONDS", 1.5)
        silent = self.proxy(login="basic", user="taro", password="pw")
        silent.on_connect(hold=FOREVER)
        self.use(silent)
        self.use_as_well(self.proxy())
        proxy_login.remember(PROXY, Login("taro", "pw"), False)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual([one.login for one in silent.requests], ["", "Basic"])

    def test_a_proxy_that_falls_silent_after_a_second_login_is_left_behind_too(self):
        """Negotiate を断られて、NTLM で入り直したあとも同じ。前の返事（407）が来ていても、「届いた」のではない。"""
        self.patch(client, "REACH_SECONDS", 1.5)
        self.patch(proxy_login, "in_a_domain", lambda: True)
        silent = self.proxy(login=("negotiate", "ntlm"), broken=["negotiate"])
        silent.on_connect(hold=FOREVER)
        self.use(silent)
        self.use_as_well(self.proxy())
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual(silent.requests[-1].login, "NTLM")

    def test_a_setting_that_windows_cannot_read_does_not_stop_the_update(self):
        """プロキシの欄の書き間違い（最後の / など）。無いものとして、次の道へ進む。"""
        self.use_as_well(self.proxy())
        for setting in ("proxy.example:8080/", "proxy.example:abc", "[::1"):
            with self.subTest(setting=setting):
                self.patch(Client, "_last_good", None)
                settings = NO_SETTINGS._replace(proxy=setting)
                self.patch(winhttp, "user_proxy_settings", lambda: settings)
                self.assertEqual(self.fetch(), MANIFEST)

    def test_a_proxy_that_is_set_here_is_recognised_however_it_is_written(self):
        """見比べられないと、会社のプロキシを「いまつながっているネットワークが言ってきたもの」と言って、怖がらせる。"""
        for address in ("[::]:2", "[0:0:0:0:0:0:0:0]:2", "http://0.0.0.0:2"):
            with self.subTest(address=address):
                self.use(address)
                self.assertTrue(Client._is_set_here(client.WINDOWS_ROUTE, self.problem().proxy))

    def test_being_sent_to_a_strange_place_is_explained(self):
        """例外のまま出ていくと、担当者のための記録（--check-update の結果）が残らない。"""
        self.use(self.proxy())
        hosts = (":", "x:99999", "x:abc", "[::1", "a b", "a..b", "%zz", "x" * 300, "127.0.0.1%2e")
        long = "x" * 3000
        for place in [*(f"https://{host}/" for host in hosts), f"https://x.example/{long}", f"http://{long}/"]:
            with self.subTest(place=place[:20]):
                self.github.answer(GITHUB, "/away", Answer(302, {"Location": place}))
                detail = self.problem(lambda: self.fetch("https://github.com/away")).detail
                self.assertTrue(0 < len(detail) < 2000, detail)

    def test_a_way_that_worked_at_home_does_not_block_the_update_at_work(self):
        """アプリを開いたまま、家と会社を行き来するパソコン。会社では、直接の通信は、断りのページで止められる。"""
        self.use(DEAD)
        directly = self.proxy()
        self.patch(LocalSession, "direct", directly.address)
        self.assertEqual(self.fetch(), MANIFEST)
        directly.on_download(answer=block_page(403))
        self.use(self.proxy())
        self.assertEqual(self.problem().kind, "blocked_page")
        # 「もう一度」で、会社のプロキシを通る。アプリを閉じるまで、直接のほうだけを試し続けない。
        self.assertEqual(self.fetch(), MANIFEST)


class ScriptTest(NetworkTestCase):
    """自動構成スクリプト（PAC）で決めてある会社。"""

    def serve(self, script: str) -> str:
        class Handler(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                self.send_response(200)
                self.send_header("Content-Type", "application/x-ns-proxy-autoconfig")
                self.end_headers()
                self.wfile.write(script.encode())

            def log_message(self, *_arguments):
                pass

        server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        thread = threading.Thread(target=server.serve_forever)
        thread.start()
        self.addCleanup(thread.join)
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        return f"http://127.0.0.1:{server.server_port}/proxy.pac"

    def use_script(self, script: str) -> None:
        settings = ProxySettings(False, self.serve(script), "", "")
        self.patch(winhttp, "user_proxy_settings", lambda: settings)

    def use_two(self, one: CompanyProxy, two: CompanyProxy) -> None:
        """GitHub へは `one` を、ファイルの置き場へは `two` を通る。名前は同じで、番号（ポート）だけが違う。"""
        self.use_script(
            "function FindProxyForURL(url, host) {"
            f' if (dnsDomainIs(host, ".githubusercontent.com")) return "PROXY {two.address}";'
            f' return "PROXY {one.address}"; }}'
        )

    def test_the_script_chooses_the_proxy_for_each_host(self):
        one, two = self.proxy(), self.proxy()
        self.use_two(one, two)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertEqual({seen.host for seen in self.seen(one)}, {GITHUB})
        self.assertEqual({seen.host for seen in self.seen(two)}, {STORAGE})

    def test_two_proxies_of_one_name_are_content_with_one_password(self):
        """それぞれが、違う名乗りで聞いてくる。

        1 台目に通ったばかりのものを使わないと、正しいのに「正しくありません」と、いつまでも聞き直す。
        """
        for login in ("basic", "digest"):
            with self.subTest(login=login):
                how = {"login": login, "user": "taro", "password": "pw"}
                self.use_two(self.proxy(**how, realm="node 1"), self.proxy(**how, realm="node 2"))
                proxy_login.remember(PROXY, Login("taro", "pw"), False)
                self.assertEqual(self.fetch(), MANIFEST)

    def test_what_one_proxy_got_encrypted_is_not_sent_in_plain_text_to_the_next(self):
        """2 台目が「暗号化しないで送って」と言ってきたら、断ってから聞く。"""
        one = self.proxy(login="ntlm", user="taro", password="pw", windows_user=False)
        two = self.proxy(login="basic", user="taro", password="pw")
        self.use_two(one, two)
        proxy_login.remember(PROXY, Login("taro", "pw"), False)
        problem = self.problem()
        self.assertEqual((problem.kind, problem.plain), ("proxy_login", True))
        self.assertEqual([seen.login for seen in self.seen(two)], [""])

    def test_a_dead_proxy_in_the_script_falls_to_the_next_one(self):
        proxy = self.proxy()
        self.use_script(
            f'function FindProxyForURL(url, host) {{ return "PROXY {DEAD}; PROXY {proxy.address}; DIRECT"; }}'
        )
        self.assertEqual(self.fetch(), MANIFEST)
        # 2 回目も（最後にうまくいった道から始めるとき）。
        self.assertEqual(self.fetch(), MANIFEST)

    def test_a_broken_script_is_written_down_and_does_not_stop_the_rest(self):
        self.use_script("function FindProxyForURL(url, host) { return nonsense(; }")
        self.use_as_well(self.proxy())
        one = self.client()
        self.assertEqual(one.fetch(LATEST, 1000), MANIFEST)
        self.assertTrue(any(line.startswith("settings: ") for line in one.journal), one.journal)

    def test_the_exceptions_written_by_hand_do_not_count_for_the_script(self):
        """スクリプトが「プロキシへ」と言ったら、行く。Windows も、スクリプトがあるときは、手で書いたほうを見ない。"""
        settings = ProxySettings(False, "http://kaisha.example/proxy.pac", "old.example:1", "github.com")
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.patch(winhttp, "proxy_from_script", lambda *_arguments: "proxy.example:8080")
        [route] = self.client()._routes_of("settings", LATEST)
        self.assertEqual((route.proxy, route.bypass), ("proxy.example:8080", None))

    def test_the_proxy_beside_a_broken_script_is_used(self):
        """両方を設定してある会社。手で書いたほうは、スクリプトの置き場が止まったときの予備。"""
        proxy = self.proxy()
        settings = ProxySettings(False, self.serve("nonsense("), proxy.address, "")
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.assertEqual(self.fetch(), MANIFEST)
        self.assertTrue(proxy.requests)

    def test_a_login_in_the_address_of_the_script_is_not_written_down(self):
        """「詳細」は、そのまま会社の担当者や開発元に送られる。"""

        def broken(*_arguments):
            raise WinHttpError("WinHttpGetProxyForUrl", winhttp.ERROR_WINHTTP_UNABLE_TO_DOWNLOAD_SCRIPT)

        settings = ProxySettings(False, "http://taro:himitsu@kaisha.example/proxy.pac", "", "")
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.patch(winhttp, "proxy_from_script", broken)
        detail = self.problem().detail
        self.assertIn("http://kaisha.example/proxy.pac", detail)
        self.assertNotIn("himitsu", detail)


class BigFileTest(NetworkTestCase):
    """数十 MB のインストーラーは、細い回線と、中身を調べるプロキシを通ってくる。"""

    def setUp(self):
        super().setUp()
        # 効かないときに、テストまで 10 分待たないように。
        self.patch(client, "ANSWER_SECONDS", 8.0)
        self.patch(client, "FIRST_BYTE_SECONDS", 8.0)
        self.inspector = self.proxy()
        self.use(self.inspector)
        self.place = self.files[SETUP]

    def ranges(self) -> list[str | None]:
        return [one.headers["Range"] for one in self.github.requests if one.host == STORAGE]

    def test_a_cut_connection_continues_where_it_stopped(self):
        self.inspector.on_download(self.place, cut_after=300_000, times=2)
        content, progress = self.download()
        self.assertEqual(content, INSTALLER)
        self.assertEqual(progress, sorted(progress))
        self.assertEqual(self.ranges(), [None, "bytes=300000-", "bytes=600000-"])

    def test_a_proxy_that_only_knows_whole_files_starts_over(self):
        """続きを頼んでも、はじめから送ってくるものがある。つなぎ合わせると、壊れたファイルになる。"""
        self.inspector.on_download(self.place, cut_after=300_000, times=1)
        self.inspector.on_download(self.place, ignore_range=True)
        content, _progress = self.download()
        self.assertEqual(content, INSTALLER)

    def test_a_part_that_starts_somewhere_else_is_not_glued_on(self):
        """「続き」だと言いながら、違うところを送ってくるものがある。長さが合うと、つないでも、大きさでは気付けない。"""
        size, got = len(INSTALLER), 1000
        for length in (size, size - got):
            with self.subTest(length=length):
                headers = {"Content-Type": "application/octet-stream", "Content-Range": f"bytes 0-{length - 1}/{size}"}
                self.inspector.on_download(self.place, cut_after=got, times=1)
                wrong_part = Answer(206, headers, INSTALLER[:length])
                self.inspector.on_download(self.place, resuming=True, answer=wrong_part, times=1)
                self.assertEqual(self.download()[0], INSTALLER)

    def test_a_line_that_keeps_breaking_still_gets_there(self):
        self.inspector.on_download(self.place, cut_after=100_000)
        content, _progress = self.download()
        self.assertEqual(content, INSTALLER)
        self.assertGreater(len(self.ranges()), client.MAX_FRUITLESS_ATTEMPTS * 2)

    def test_failures_in_between_do_not_add_up(self):
        """混んでいる時間帯。少しずつでも進んでいるなら、あきらめない。"""
        for _step in range(client.MAX_FRUITLESS_ATTEMPTS + 1):
            self.inspector.on_download(self.place, cut_after=100_000, times=1)
            self.inspector.on_download(self.place, drop=True, times=1)
        self.assertEqual(self.download()[0], INSTALLER)

    def test_getting_nowhere_ends_after_a_few_tries(self):
        self.inspector.on_download(self.place, drop=True)
        problem = self.problem(self.download)
        self.assertEqual(problem.kind, "interrupted")
        self.assertEqual(len(self.ranges()), client.MAX_FRUITLESS_ATTEMPTS)
        # 切れただけなのに証明書のことが書いてあると、担当者が、証明書を調べはじめる。
        self.assertNotIn("certificate", problem.detail)

    def test_the_pauses_between_two_tries_grow(self):
        """混んでいるプロキシに、間を空けずに頼み続けると、会社じゅうの通信が遅くなる。"""
        pauses: list[float] = []
        self.patch(Client, "_pause", lambda _self, seconds: pauses.append(seconds))
        self.inspector.on_download(self.place, drop=True)
        self.problem(self.download)
        self.assertGreaterEqual(pauses[0], 1)
        self.assertEqual(pauses, sorted(set(pauses)))
        self.assertLessEqual(pauses[-1], 60)

    def test_a_line_that_gives_only_a_little_each_time_is_not_followed_forever(self):
        """少しずつは進むので、「進まない」には数えない。それでも、いつかは、だめだと伝える。"""
        self.inspector.on_download(self.place, cut_after=1000)
        self.assertEqual(self.problem(self.download).kind, "interrupted")
        self.assertLessEqual(len(self.ranges()), 100)

    def test_a_virus_check_may_be_silent_for_a_while(self):
        """全部を受け取って調べ終わるまで、最初の 1 バイトも来ない。届いてはいるので、「つながらない」ではない。"""
        self.patch(client, "ANSWER_SECONDS", 0.2)
        self.patch(client, "REACH_SECONDS", 1.5)
        self.inspector.on_download(self.place, hold=2.5)
        content, _progress = self.download()
        self.assertEqual(content, INSTALLER)
        self.assertEqual(len(self.ranges()), 1)

    def test_a_virus_check_that_lets_a_little_through_is_not_silent(self):
        """調べているあいだ、待ちくたびれないようにと、少しずつ渡してくるプロキシがある。

        黙り込んだと思って切ると、プロキシは、はじめから調べ直す。何度やっても同じところで切るので、いつまでも届かない。
        """
        self.patch(client, "SILENCE_SECONDS", 2.0)
        self.patch(client, "MAX_FRUITLESS_ATTEMPTS", 1)
        content = INSTALLER[:30_000]
        file = Answer(200, {"Content-Type": "application/octet-stream"}, content)
        self.inspector.on_download(self.place, answer=file, drip=(2_000, 0.2))
        self.assertEqual(self.download(len(content))[0], content)

    def test_a_proxy_that_took_the_question_and_never_answers_is_asked_twice(self):
        """1 回待つのが 10 分なので、道の数だけ、やり直しの数だけ待つと、1 時間を超える。"""
        self.patch(client, "FIRST_BYTE_SECONDS", 1.5)
        self.patch(client, "MAX_FRUITLESS_SECONDS", 2.0)
        other = self.proxy()
        self.use_as_well(other)
        self.inspector.on_download(self.place, hold=FOREVER)
        self.assertEqual(self.problem(self.download).kind, "timeout")
        self.assertEqual((self.ranges(), other.requests), ([None, None], []))

    def test_silence_in_the_middle_is_not_waited_for_forever(self):
        self.patch(client, "FIRST_BYTE_SECONDS", 30.0)
        self.patch(client, "SILENCE_SECONDS", 1.5)
        self.inspector.on_download(self.place, drip=(100_000, FOREVER), times=1)
        started = time.monotonic()
        content, _progress = self.download()
        self.assertEqual(content, INSTALLER)
        # 始まるまでは長く待つ（ウイルス検査）。始まったあとの沈黙は、切れている。
        self.assertLess(time.monotonic() - started, 15)

    def test_a_small_file_that_stops_in_the_middle_is_a_passing_problem(self):
        """あとでもう一度やれば届く。「壊れている」「開発者に連絡を」ではない。"""
        self.patch(client, "SILENCE_SECONDS", 1.5)
        for how, kind in (
            ({"drip": (5, FOREVER)}, "timeout"),
            ({"drip": (1, 0.2)}, "timeout"),
            ({"cut_after": 5, "reset": True}, "interrupted"),
        ):
            with self.subTest(how=how):
                self.inspector.on_download(self.files["update.json"], **how, times=1)
                self.assertEqual(self.problem().kind, kind)

    def test_other_ways_of_sending_are_understood(self):
        for how in ({"chunked": True}, {"drip": (50_000, 0.001)}):
            with self.subTest(how=how):
                self.inspector.on_download(self.place, **how, times=1)
                self.assertEqual(self.download()[0], INSTALLER)

    def test_too_much_is_refused(self):
        """お知らせにあった大きさより、1 バイトでも多ければ、別のもの。書きもしない（ディスクを埋めさせない）。"""
        for size in (len(INSTALLER) - 1, 10):
            with self.subTest(size=size):
                file = io.BytesIO()
                one = self.client()
                problem = self.problem(lambda: one.download(SETUP_URL, file, size, lambda _done: None))
                self.assertEqual(problem.kind, "damaged")
                self.assertLessEqual(len(file.getvalue()), size)
        # 落とし直しても同じなので、くり返さない。
        self.assertEqual(self.ranges(), [None, None])

    def test_a_login_that_is_asked_for_in_the_middle_is_told_at_once(self):
        """落としているあいだに、会社のパスワードが変わった。はじめからやり直しても、通れない。"""
        self.inspector.on_download(self.place, cut_after=300_000, times=1)

        def change_the_password(_done: int) -> None:
            self.inspector.logins, self.inspector.account = ("basic",), ("taro", NEW)

        one = self.client()
        file = io.BytesIO()
        problem = self.problem(lambda: one.download(SETUP_URL, file, len(INSTALLER), change_the_password))
        self.assertEqual(problem.kind, "proxy_login")
        self.assertEqual([one.status for one in self.inspector.requests].count(407), 1)

    def test_a_refusal_in_the_middle_is_not_repeated(self):
        """「exe は通しません」を、何度も聞きに行かない。"""
        self.inspector.on_download(self.place, cut_after=1000, times=1)
        self.inspector.on_download(self.place, answer=block_page(403))
        self.assertEqual(self.problem(self.download).kind, "blocked_page")
        self.assertEqual(self.ranges(), [None, "bytes=1000-", None])

    def test_a_proxy_that_refuses_only_the_rest_of_a_file_gives_the_whole(self):
        """続きだけを見ても、ウイルスを調べられないので、断る機器がある。"""
        self.inspector.on_download(self.place, resuming=True, answer=block_page(403))
        self.inspector.on_download(self.place, cut_after=1000, times=1)
        content, _progress = self.download()
        self.assertEqual(content, INSTALLER)
        self.assertEqual(self.ranges(), [None, "bytes=1000-", None])

    def test_the_host_that_was_cut_is_the_one_that_is_named(self):
        """インストーラーは、github.com ではないところから来る。違う名前だと、担当者が、通っているほうを調べる。"""
        self.inspector.on_download(self.place, cut_after=1000)
        problem = self.problem(self.download)
        self.assertEqual((problem.kind, problem.host), ("interrupted", STORAGE))
        self.assertIn(f"{STORAGE}: stopped after ", problem.detail)

        def broken(_request, _seconds):
            raise WinHttpError("the request", winhttp.ERROR_WINHTTP_CONNECTION_ERROR)

        with mock.patch.object(winhttp.Request, "read", broken):
            problem = self.problem()
        self.assertEqual((problem.kind, problem.host), ("interrupted", STORAGE))
        # 同じことを 2 度書かない。
        self.assertEqual(problem.detail.count("the request failed with 12030"), 1)

    def test_a_file_that_was_copied_only_halfway_is_not_called_a_blocked_one(self):
        """会社の置き場へのコピーが、途中で終わっている。「.exe を許可して」と言うと、担当者は、違うところを探す。"""
        self.github.publish("0.4.0", {SETUP: INSTALLER[:300_000]})
        self.assertEqual(self.problem(self.download).kind, "damaged")
        self.assertIn("bytes=300000-", self.ranges())

    def test_a_limit_of_the_size_is_not_tried_fifty_times(self):
        """いつも同じところで切られ、続きも頼めないとき。50 回も落とすと、会社の回線を 1 GB 以上使う。"""
        self.inspector.on_download(self.place, cut_after=300_000, ignore_range=True)
        self.assertEqual(self.problem(self.download).kind, "interrupted")
        self.assertEqual(len(self.ranges()), 1 + client.MAX_FRUITLESS_ATTEMPTS)

    def test_a_device_that_cuts_the_file_and_refuses_the_rest_is_not_tried_fifty_times(self):
        """はじめから落とし直すたびに、同じところまでは来る。それを「進んだ」と数えると、終わらない。"""
        self.inspector.on_download(self.place, resuming=True, answer=block_page(403))
        self.inspector.on_download(self.place, cut_after=300_000)
        self.problem(self.download)
        self.assertEqual(len(self.ranges()), 1 + client.MAX_FRUITLESS_ATTEMPTS)

    def test_a_small_file_that_was_cut_is_not_taken_for_a_whole_one(self):
        """「署名が合いません。偽物かもしれません」と驚かせない。通信が切れただけなので、もう一度やれば届く。"""
        for bytes_before_the_cut in (5, 0):
            with self.subTest(bytes_before_the_cut=bytes_before_the_cut):
                self.inspector.on_download(self.files["update.json"], cut_after=bytes_before_the_cut, times=1)
                self.assertEqual(self.problem().kind, "interrupted")


class StoppingTest(NetworkTestCase):
    def stop_while(self, action, waits=lambda: True) -> float:
        """`action` が待つところ（`waits`）まで来たら「中止」を押し、抜けるまでの秒数を返す。"""
        pressed: list[float] = []
        ended = threading.Event()

        def press() -> None:
            # 決めた秒数で押すと、忙しいパソコンでは、まだそこまで行っていない。
            while not waits() and not ended.wait(0.01):
                pass
            ended.wait(0.3)
            pressed.append(time.monotonic())

        presser = threading.Thread(target=press)
        presser.start()
        self.addCleanup(presser.join)
        self.addCleanup(ended.set)
        with self.assertRaises(Cancelled):
            action(lambda: bool(pressed))
        return time.monotonic() - pressed[0]

    def test_cancel_works_wherever_it_waits(self):
        # 効かないときに、テストまで 10 分待たないように。効いていても、忙しいパソコンでは、抜けるまで 2 秒を超える。
        for name in ("REACH_SECONDS", "FIRST_BYTE_SECONDS", "SILENCE_SECONDS"):
            self.patch(client, name, 20.0)
        # 1 つ目の種類で断られると、2 つ目の種類で試し直す。
        self.patch(proxy_login, "in_a_domain", lambda: True)
        twice = {"login": ("negotiate", "ntlm"), "broken": ["negotiate"]}
        place = self.files[SETUP]
        for label, login, rule in (
            ("connecting", {}, lambda proxy: proxy.on_connect(GITHUB, hold=FOREVER)),
            ("logging in", {"login": "ntlm"}, lambda proxy: proxy.on_connect(GITHUB, hold=FOREVER)),
            ("logging in again", twice, lambda proxy: proxy.on_connect(GITHUB, hold=FOREVER)),
            ("waiting for the first byte", {}, lambda proxy: proxy.on_download(place, hold=FOREVER)),
            ("in the middle", {}, lambda proxy: proxy.on_download(place, drip=(1000, FOREVER))),
            ("reading a refusal", {}, lambda proxy: proxy.on_download(answer=block_page(403), drip=(9, FOREVER))),
        ):
            with self.subTest(label):
                self.patch(Client, "_last_good", None)
                proxy = self.proxy(**login)
                self.use(proxy)
                rule(proxy)

                def action(cancelled):
                    self.client(cancelled).download(SETUP_URL, io.BytesIO(), len(INSTALLER), lambda _done: None)

                self.assertLess(self.stop_while(action, lambda proxy=proxy: not proxy.unmet()), 8.0)

    def test_a_stopped_client_asks_nobody(self):
        proxy = self.proxy()
        self.use(proxy)
        with self.assertRaises(Cancelled):
            self.client(lambda: True).fetch(LATEST, 1000)
        self.assertEqual(self.github.requests, [])

    def test_the_connections_are_closed_at_the_end(self):
        """何日も開いたままのアプリで、確かめるたびに、会社のプロキシにつなぎっぱなしの線を増やさない。"""
        self.use(self.proxy())
        real, opened = winhttp._open, []
        self.patch(winhttp, "_open", lambda *arguments: opened.append(arguments) or real(*arguments))
        with Client() as one:
            one.fetch(LATEST, 1000)
            sessions = list(one._sessions.values())
            self.assertTrue(sessions)
            # 転送をたどるあいだも、1 本の道を使い続ける。
            self.assertEqual(len(opened), len(sessions))
        self.assertEqual([session.handle for session in sessions], [None] * len(sessions))

    def test_waiting_for_the_script_of_the_company_can_be_stopped(self):
        """VPN につなぐ前。スクリプトの置いてあるサーバーは、断りもせずに、黙っている。"""
        server = self.enterContext(PacServer(pac_script("DIRECT"), deaf=True))
        settings = ProxySettings(False, server.url, "", "")
        self.patch(winhttp, "user_proxy_settings", lambda: settings)
        self.assertLess(self.stop_while(lambda cancelled: self.client(cancelled).fetch(LATEST, 1000)), 8.0)


class PauseTest(unittest.TestCase):
    def test_waiting_between_two_tries_can_be_stopped(self):
        started = time.monotonic()
        with self.assertRaises(Cancelled):
            Client(lambda: time.monotonic() > started + 0.2)._pause(6)
        self.assertLess(time.monotonic() - started, 5)

    def test_a_pause_ends_by_itself(self):
        """終わらないと、一度切れただけで、更新がそこで止まったままになる。"""
        started, asked = time.monotonic(), []
        Client(lambda: asked.append(1) or time.monotonic() > started + 5)._pause(0.1)
        self.assertGreaterEqual(time.monotonic() - started, 0.1)
        # 休まずに回って、CPU を使い切っていないこと。
        self.assertLess(len(asked), 20)


class KindTest(unittest.TestCase):
    def test_what_cannot_be_simulated_is_explained_too(self):
        """会社の証明書の話か、原因の分からない失敗か。取り違えると、担当者が、見当違いのところを調べる。"""
        for what, code, kind in (
            ("the certificate of a proxy that speaks https", 12188, "certificate"),
            ("the certificate of the server", 12175, "certificate"),
            ("something inside of WinHTTP", 12004, "unexpected"),
        ):
            with self.subTest(what):
                self.assertEqual(client._kind_of(WinHttpError("the request", code), True, "proxy.example"), kind)


class SettingTextTest(unittest.TestCase):
    def test_what_windows_keeps_is_understood(self):
        for text, expected in {
            "": [],
            "proxy.example:8080": ["proxy.example:8080"],
            "http=a:1;https=b:2;ftp=c:3;socks=d:4": ["b:2"],
            "http=a:1": [],
            "a:1;b:2": ["a:1", "b:2"],
            "https=http://b:2; ": ["http://b:2"],
        }.items():
            with self.subTest(text=text):
                self.assertEqual(client.https_proxies(text), expected)


class PageTextTest(unittest.TestCase):
    def test_the_words_of_a_page_are_found(self):
        page = "<html><style>p {}</style><script>x()</script><p>この サイトは\n禁止</p></html>"
        for encoding in ("utf-8", "cp932"):
            with self.subTest(encoding=encoding):
                self.assertEqual(page_text(page.encode(encoding)), "この サイトは 禁止")
        self.assertEqual(page_text(b""), "")
        self.assertEqual(len(page_text(b"word " * 1000)), 300)
        # 閉じるほうが多い、壊れたページ。
        self.assertEqual(page_text(b"</script></style>hello"), "hello")

    def test_a_long_page_that_was_cut_inside_a_letter_can_still_be_read(self):
        """ページは途中までしか読まない。最後の 1 文字が欠けただけで、担当者の書いた文が、全部、化けないように。"""
        page = "<p>会社の規則で禁止されています</p>".encode() + "あ".encode() * 100
        for missing in range(3):
            with self.subTest(missing=missing):
                self.assertTrue(page_text(page[: len(page) - missing]).startswith("会社の規則で禁止されています"))

    def test_a_page_with_an_endless_number_is_still_read(self):
        """そこで例外になると、断られたことが伝わらない。環境変数のプロキシのページなら、ほかの道も試さずに終わる。"""
        for page in (b"<p>stop</p>&#" + b"1" * 5000, b"<p>stop</p><a href='&#" + b"1" * 5000 + b"'>"):
            with self.subTest(page=page[:30]):
                self.assertEqual(page_text(page), "stop")


class EnvironmentRouteTest(ClientTestCase):
    def test_what_people_write_is_understood(self):
        named = winhttp.WINHTTP_ACCESS_TYPE_NAMED_PROXY
        for text, expected in {
            "http://proxy.example:8080": Route("environment", named, "proxy.example:8080"),
            "proxy.example:8080": Route("environment", named, "proxy.example:8080"),
            "http://proxy.example/": Route("environment", named, "proxy.example:80"),
            "https://proxy.example:8443": Route("environment", named, "proxy.example:8443"),
            "http://[fd00::1]:3128": Route("environment", named, "[fd00::1]:3128"),
            "http://taro@proxy.example:1": Route("environment", named, "proxy.example:1", None, Login("taro", "")),
            # 会社のアカウントの \ は、URL の中では %5C と書く。
            "http://KAISHA%5Ctaro:p%40ss@proxy.example:1": Route(
                "environment", named, "proxy.example:1", None, Login("KAISHA\\taro", "p@ss")
            ),
            # SOCKS のプロキシに HTTP で話しかけても、黙っているだけで、時間を無駄にする。
            "socks5://proxy.example:1080": None,
        }.items():
            with self.subTest(text=text), unittest.mock.patch.dict("os.environ", {"HTTPS_PROXY": text}):
                self.assertEqual(client.environment_route(LATEST), expected)

    def test_the_variable_for_everything_counts_and_the_one_for_http_does_not(self):
        os.environ["HTTP_PROXY"] = "http-only.example:1"
        self.assertIsNone(client.environment_route(LATEST))
        os.environ["ALL_PROXY"] = "everything.example:2"
        self.assertEqual(client.environment_route(LATEST).proxy, "everything.example:2")
        os.environ["HTTPS_PROXY"] = "https.example:3"
        self.assertEqual(client.environment_route(LATEST).proxy, "https.example:3")


if __name__ == "__main__":
    unittest.main()
