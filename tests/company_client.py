"""app/net/client.py を、会社のネットワークの模型（tests/company_network.py）につなぐための土台。

本物の WinHTTP を使う。偽物にするのは、次の 3 つだけ:

- Windows のプロキシの設定（このパソコンのものは使わない）。何も決めなければ「直接」も含めてどこにもつながらない。
  「Windows に任せる」道では、本物と同じく、どのプロキシへ行くかを client.py は知らない（LocalSession）
- 会社の証明書。模型の認証局は Windows に入れないので、「知らない認証局」だけを見逃す。名前と期限は本物が確かめる
- 資格情報マネージャー（このパソコンに保存してあるものを、読みも書きもしない）
"""

from __future__ import annotations

import os
import socket
import unittest
from typing import NamedTuple
from unittest import mock

import pywintypes

from app.net import proxy_login, winhttp
from app.net.client import Client
from app.net.winhttp import ProxySettings, WinHttpError
from tests.company_network import CompanyProxy, FakeGitHub

NO_SETTINGS = ProxySettings(False, "", "", "")
# つなごうとすると、その場で失敗するプロキシ（閉じているポートだと、Windows は 2 秒ねばる）。
DEAD = "0.0.0.0:2"
# 何も決めていない道の行き先。DEAD と別の番号なのは、同じ相手は 2 度試さないから。
NOWHERE = "0.0.0.0:1"


class TrustingRequest(winhttp.Request):
    """会社の証明書が入っている、社内のパソコンの代わり。"""

    def __init__(self, *arguments) -> None:
        super().__init__(*arguments)
        # WINHTTP_OPTION_SECURITY_FLAGS に SECURITY_FLAG_IGNORE_UNKNOWN_CA。
        winhttp._set_number(self._handle, 31, 0x100)


class LocalSession(winhttp.Session):
    """外へ出ない道。「Windows に任せる」と「直接」の行き先を、ここで決める。None なら、プロキシを通らない。"""

    windows: str | None = NOWHERE
    direct: str | None = NOWHERE

    def __init__(self, agent: str, access_type: int, proxy: str | None = None, bypass: str | None = None) -> None:
        if access_type != winhttp.WINHTTP_ACCESS_TYPE_NAMED_PROXY:
            by_windows = access_type == winhttp.WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY
            proxy = self.windows if by_windows else self.direct
            named, nothing = winhttp.WINHTTP_ACCESS_TYPE_NAMED_PROXY, winhttp.WINHTTP_ACCESS_TYPE_NO_PROXY
            access_type = named if proxy else nothing
        super().__init__(agent, access_type, proxy, bypass)


class FakeVault:
    """資格情報マネージャーの代わり。"""

    def __init__(self) -> None:
        self.saved: dict[str, dict] = {}

    def CredRead(self, target, _type):
        if target not in self.saved:
            raise pywintypes.error(1168, "CredRead", "Element not found.")
        return self.saved[target]

    def CredWrite(self, credential, _flags):
        self.saved[credential["TargetName"]] = {
            **credential,
            "CredentialBlob": credential["CredentialBlob"].encode("utf-16-le"),
        }

    def CredDelete(self, target, _type, _flags):
        if self.saved.pop(target, None) is None:
            raise pywintypes.error(1168, "CredDelete", "Element not found.")


def closed_port() -> str:
    """誰も待っていない番地。"""
    with socket.create_server(("127.0.0.1", 0)) as server:
        return f"127.0.0.1:{server.getsockname()[1]}"


def address_of(proxy: CompanyProxy | str) -> str:
    return proxy if isinstance(proxy, str) else proxy.address


class Seen(NamedTuple):
    """プロキシに届いた CONNECT を、比べやすい形にしたもの。"""

    host: str
    login: str
    status: int


class ClientTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self.addCleanup(self.assert_nothing_is_left, set(winhttp._alive))
        self.patch(winhttp, "Session", LocalSession)
        self.patch(LocalSession, "windows", NOWHERE)
        self.patch(LocalSession, "direct", NOWHERE)
        self.patch(winhttp, "user_proxy_settings", lambda: NO_SETTINGS)
        self.patch(winhttp, "machine_proxy_settings", lambda: NO_SETTINGS)
        self.patch(winhttp, "Request", TrustingRequest)
        self.vault = FakeVault()
        for name in ("CredRead", "CredWrite", "CredDelete"):
            self.patch(proxy_login.win32cred, name, getattr(self.vault, name))
        self.forget_logins()
        self.patch(proxy_login, "_refused", set())
        self.patch(proxy_login, "in_a_domain", lambda: False)
        self.patch(Client, "_last_good", None)
        self.patch(Client, "_proxies", {})
        self.patch(Client, "_strangers", set())
        self.patch(Client, "_warned", {})
        clean = {name: "" for name in os.environ if name.lower().endswith("_proxy")}
        patcher = mock.patch.dict(os.environ, clean)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.github = self.enterContext(FakeGitHub())

    def assert_nothing_is_left(self, before: set[int]) -> None:
        """失敗したときも、打ち切り忘れが無いこと。

        WinHTTP がまだ手を離していないものが残ると、アプリが終わるところで、プロセスごと落ちることがある。
        """
        self.assertEqual(set(winhttp._alive) - before, set())

    def patch(self, target, name: str, value):
        patcher = mock.patch.object(target, name, value)
        patcher.start()
        self.addCleanup(patcher.stop)
        return value

    def pretend_older_windows(self) -> None:
        """「ログオン情報はプロキシにだけ」という決め方（PROXY_ONLY）を知らない、少し前の Windows 10 のつもりにする。"""
        real = winhttp._set_number

        def set_number(handle, option, value):
            if (option, value) == (77, 3):
                raise WinHttpError("WinHttpSetOption", 87)
            real(handle, option, value)

        self.patch(winhttp, "_set_number", set_number)

    def forget_logins(self) -> None:
        """アプリを閉じて、開き直す（資格情報マネージャーに保存したものは残る）。"""
        self.patch(proxy_login, "_typed", {})
        self.patch(proxy_login, "_accepted", {})

    def proxy(self, **how) -> CompanyProxy:
        proxy = self.enterContext(CompanyProxy(self.github, **how))
        self.addCleanup(lambda: self.assertEqual(proxy.unmet(), []))
        return proxy

    def use(self, proxy: CompanyProxy | str, announced: bool = False) -> None:
        """Windows が、このプロキシを使うことにする。設定してあるか、ネットワークが言ってきたか（`announced`）。"""
        address = address_of(proxy)
        self.patch(LocalSession, "windows", address)
        settings = NO_SETTINGS._replace(auto_detect=True, proxy="" if announced else address)
        self.patch(winhttp, "user_proxy_settings", lambda: settings)

    def use_as_well(self, proxy: CompanyProxy | str) -> None:
        """パソコン全体の設定（`netsh winhttp set proxy`）。Windows の設定のものがだめなときに、次に試す。"""
        # 同じ名前のプロキシは 2 度試さないので、別の名前で呼ぶ。
        address = address_of(proxy).replace("127.0.0.1", "localhost")
        self.patch(winhttp, "machine_proxy_settings", lambda: NO_SETTINGS._replace(proxy=address))

    def environment(self, proxy: CompanyProxy | str, login: str = "") -> None:
        """環境変数にも、このプロキシが書いてあることにする。Windows の設定より先に試す。"""
        os.environ["HTTPS_PROXY"] = f"http://{login}{'@' if login else ''}{address_of(proxy)}"

    def client(self, cancelled=lambda: False, proxy: str = "") -> Client:
        return self.enterContext(Client(cancelled, proxy))

    @staticmethod
    def seen(proxy: CompanyProxy) -> list[Seen]:
        return [Seen(one.line.split()[1].partition(":")[0], one.login, one.status) for one in proxy.requests]
