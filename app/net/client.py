"""更新のための通信（読み取りだけ）。会社のネットワークの中からでも届くように、道を順に試す。

WinHTTP の呼び方は winhttp.py にある。ここでは、次のことを決める。

- **道の順番。** 会社がこのアプリのために決めたプロキシ → 環境変数のプロキシ → Windows の設定（手動・自動構成
  スクリプト・自動検出）→ パソコン全体の設定 → 直接。次の道へ進むのは、つながらなかったときだけ。プロキシに断られた
  ときは進まない（通さないのは会社の決まりなので、回り道をしない）。環境変数のプロキシだけは、断られても進む。もう
  使っていないものが残っていることがあり、ブラウザーは見ないので、誰も気付かない。
- **プロキシの認証。** 相手がプロキシのときだけ、求められてから、`_keys` の順に試す。サーバーには、求められても何も
  渡さない。
- **失敗の言い換え。** WinHTTP の番号のままにせず、必ず UpdateProblem（app/update_problem.py）にする。
"""

from __future__ import annotations

import codecs
import ipaddress
import queue
import re
import threading
import time
from html.parser import HTMLParser
from typing import BinaryIO, Callable, Iterator, NamedTuple
from urllib import request as urllib_request
from urllib.parse import unquote, urljoin, urlsplit

from app.net import proxy_login, winhttp
from app.net.proxy_login import Login
from app.net.winhttp import Cancelled, ProxySettings, WinHttpError
from app.update_problem import PASSING, UpdateProblem
from app.version import __version__

__all__ = ["Cancelled", "Client"]

AGENT = f"RakuPrint/{__version__}"

# 相手に届くまで（プロキシ探し・接続・暗号化の準備の合計）に、1 本の道で待つ長さ。
REACH_SECONDS = 45.0
# 小さなファイルの返事を待つ長さ。
ANSWER_SECONDS = 60.0
# 大きなファイルの返事が始まるまで待つ長さ。ウイルスを調べるプロキシは、全部を受け取って調べ終わるまで、黙っている。
FIRST_BYTE_SECONDS = 600.0
# 受け取っている途中で、何も届かないまま待つ長さ。
SILENCE_SECONDS = 120.0
# 断られたときのページ（説明に使うだけ）を受け取る長さ。全部で。
PAGE_SECONDS = 5.0
MAX_REDIRECTS = 5
# 少しも進まないまま、続けてやり直す回数と、やり直しを始めてよい長さ。全部を調べてから渡すプロキシが黙り込んだとき、
# 10 分待つのを 2 回までにする（1 回目のあいだに調べ終わっていれば、2 回目はすぐに届く）。
MAX_FRUITLESS_ATTEMPTS = 5
MAX_FRUITLESS_SECONDS = 900.0
# 進んでいても、これ以上はやり直さない。
MAX_ATTEMPTS = 50

# 「つながらなかった」とみなして、次の道へ進む失敗。
_UNREACHABLE = {
    winhttp.ERROR_WINHTTP_TIMEOUT,
    winhttp.ERROR_WINHTTP_NAME_NOT_RESOLVED,
    winhttp.ERROR_WINHTTP_CANNOT_CONNECT,
    winhttp.ERROR_WINHTTP_CONNECTION_ERROR,
    winhttp.ERROR_WINHTTP_INVALID_SERVER_RESPONSE,
    winhttp.ERROR_WINHTTP_BAD_AUTO_PROXY_SCRIPT,
    winhttp.ERROR_WINHTTP_UNABLE_TO_DOWNLOAD_SCRIPT,
    winhttp.ERROR_WINHTTP_UNHANDLED_SCRIPT_TYPE,
    winhttp.ERROR_WINHTTP_SCRIPT_EXECUTION_ERROR,
    winhttp.ERROR_WINHTTP_AUTO_PROXY_SERVICE_ERROR,
    winhttp.ERROR_WINHTTP_AUTODETECTION_FAILED,
}
# 証明書のどこが悪かったか（winhttp.CERTIFICATE_PROBLEMS）。
_WRONG_NAME = 0x10
_WRONG_DATE = 0x20
# 証明書を見る前に、暗号化の準備を断られた。行き先の名前を見て止める機器が、こうすることがある。
_NO_CERTIFICATE = 0x80000000

# 使える認証の種類を、安全な順に（Edge と同じ順）。Basic だけは、パスワードを暗号化しないで送る。
_SCHEMES = {
    winhttp.WINHTTP_AUTH_SCHEME_NEGOTIATE: "Negotiate",
    winhttp.WINHTTP_AUTH_SCHEME_NTLM: "NTLM",
    winhttp.WINHTTP_AUTH_SCHEME_DIGEST: "Digest",
    winhttp.WINHTTP_AUTH_SCHEME_BASIC: "Basic",
}
_WINDOWS_SCHEMES = (winhttp.WINHTTP_AUTH_SCHEME_NEGOTIATE, winhttp.WINHTTP_AUTH_SCHEME_NTLM)


class Route(NamedTuple):
    """外へ出る 1 本の道。"""

    name: str
    access_type: int
    proxy: str | None = None
    bypass: str | None = None
    login: Login | None = None


WINDOWS_ROUTE = Route("windows", winhttp.WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY)
DIRECT_ROUTE = Route("direct", winhttp.WINHTTP_ACCESS_TYPE_NO_PROXY)
# 道の名前を、試す順に。
_WAYS = ("policy", "environment", "windows", "settings", "computer", "direct")


def environment_route(url: str) -> Route | None:
    """環境変数（HTTPS_PROXY・NO_PROXY）で決めてあるプロキシ。無ければ None。"""
    proxies = urllib_request.getproxies_environment()
    if urllib_request.proxy_bypass_environment(urlsplit(url).netloc, proxies):
        return None
    return named_route("environment", proxies.get("https") or proxies.get("all") or "")


def named_route(name: str, value: str) -> Route | None:
    """`proxy.example:8080` や `http://taro:password@proxy.example:8080` で決めてあるプロキシ。読めなければ None。"""
    try:
        parts = urlsplit(value if "://" in value else f"http://{value}")
        port = parts.port or 80
    except ValueError:
        # 書き間違い（ポートが数字でないなど）。無いものとして、次の道へ進む。
        return None
    if parts.scheme not in ("http", "https") or not parts.hostname:
        return None
    host = f"[{parts.hostname}]" if ":" in parts.hostname else parts.hostname
    login = Login(unquote(parts.username), unquote(parts.password or "")) if parts.username else None
    return Route(name, winhttp.WINHTTP_ACCESS_TYPE_NAMED_PROXY, f"{host}:{port}", None, login)


def https_proxies(setting: str) -> list[str]:
    """Windows の設定（`proxy:8080`・`http=a:1;https=b:2`・`a:1;b:2`）のうち、https に使うもの。試す順。"""
    entries = (entry.rpartition("=") for entry in re.split(r"[;\s]+", setting))
    return [address for scheme, _, address in entries if address and scheme in ("", "https")]


def _name(address: str) -> str:
    """`proxy.example:8080` の、名前のところ。読めない書き方（`[::1` など）なら空。"""
    try:
        name = urlsplit(address if "://" in address else f"//{address}").hostname or ""
        # IPv6 の番地は、いくつもの書き方ができる。WinHTTP が知らせてくる形（いちばん短いもの）に揃える。
        return str(ipaddress.ip_address(name)) if ":" in name else name
    except ValueError:
        return ""


def is_address(host: str) -> bool:
    """名前ではなく、番地（IP アドレス）で書いてあるか。このパソコン自身（localhost）も同じに扱う。"""
    last = host.rstrip(".").rpartition(".")[2]
    return ":" in host or last.isdigit() or last.startswith("0x") or last == "localhost"


def _was_refused_without_a_certificate(error: WinHttpError) -> bool:
    return error.certificate == _NO_CERTIFICATE


def _kind_of(error: WinHttpError, connected: bool, proxy: str) -> str:
    """つなぐところでの失敗を、UpdateProblem の種類に言い換える。"""
    timed_out = error.code == winhttp.ERROR_WINHTTP_TIMEOUT
    if error.code not in _UNREACHABLE and not _was_refused_without_a_certificate(error):
        if error.certificate & _WRONG_NAME:
            # 別の名前の証明書を見せてきた。会社の機器が、行き先をすり替えて、お知らせのページへつないでいる。
            return "blocked_page"
        if error.certificate & _WRONG_DATE:
            return "clock"
        insecure = error.code in (winhttp.ERROR_WINHTTP_SECURE_FAILURE, winhttp.ERROR_WINHTTP_SECURE_FAILURE_PROXY)
        return "certificate" if insecure else "unexpected"
    if connected:
        return "timeout" if timed_out else "interrupted"
    return "proxy_unreachable" if proxy else "offline"


def _way(proxy: str) -> str:
    return f"via {proxy}" if proxy else "direct"


def _offered(answer: winhttp.Request) -> dict[int, str]:
    """プロキシが受け付ける認証の種類を、安全な順に。値は聞き方（種類と、プロキシの名乗り）。"""
    # 長すぎるものは、読む前に切る。下の正規表現は、長さの 2 乗の時間がかかり、そのあいだ、アプリ全体が固まる。
    asked = ", ".join(answer.headers("Proxy-Authenticate"))[:4096]
    schemes = answer.login_schemes()
    offered = {}
    for scheme, name in _SCHEMES.items():
        if schemes & scheme:
            found = re.search(rf'\b{name} (?:[^"]|"[^"]*")*?realm="([^"]*)"', asked, re.IGNORECASE)
            # 名乗りは、説明の画面と、保存するときの見出しにも出る。
            offered[scheme] = f"{name} {found[1][:100]}" if found and scheme not in _WINDOWS_SCHEMES else name
    return offered


def _scheme_for(proxy: str, offered: dict[int, str], login: Login | None) -> int:
    """入力してもらったものを送る種類。ふつうは、いちばん安全なもの。

    断られたのと同じものを、もう一度入れてきたなら、打ち間違いではない。次に安全な種類で試す。
    """
    for scheme, asked in offered.items():
        if not login or not proxy_login.was_refused(proxy, asked, login):
            return scheme
    return next(iter(offered))


class _PageText(HTMLParser):
    """プロキシの「お知らせ」のページから、読める文だけを取り出す。"""

    def __init__(self) -> None:
        super().__init__()
        self.words: list[str] = []
        self._hidden = 0

    def handle_starttag(self, tag: str, attrs: object) -> None:
        self._hidden += tag in ("script", "style")

    def handle_endtag(self, tag: str) -> None:
        self._hidden -= tag in ("script", "style") and self._hidden > 0

    def handle_data(self, data: str) -> None:
        if not self._hidden:
            self.words.extend(data.split())


def page_text(page: bytes, limit: int = 300) -> str:
    """HTML を、短い 1 行の文にする。文字コードは、いまの標準（UTF-8）→ 古い日本語のページ（Shift_JIS）の順に試す。"""
    try:
        # 長いページは途中までしか読まないので、最後の 1 文字は、欠けていることがある。
        text = codecs.getincrementaldecoder("utf-8")().decode(page)
    except UnicodeDecodeError:
        text = page.decode("cp932", "replace")
    parser = _PageText()
    try:
        parser.feed(text)
    except ValueError:
        # 桁の多すぎる文字番号（&#111…）を、Python は数に直さない。そこまでに読めた文を使う。
        pass
    return " ".join(parser.words)[:limit]


class Client:
    """with で使う。`cancelled` が True を返したら、どこで待っていても、すぐに Cancelled で抜ける。

    `proxy` は、会社がこのアプリのために決めたプロキシ（app/updates.py の Policy）。
    """

    # 最後にうまくいった道の名前。会社の中では毎回同じなので、2 回目からは、だめな道を待たずに済む。
    _last_good: str | None = None
    # 道と行き先 → 通ったプロキシ（直接なら空）。前の接続を使い回すと、WinHTTP はもう知らせてこない。
    # 使い回しは、Client を作り直しても続くので、ここも分けない。
    _proxies: dict[tuple[Route, str], str] = {}
    # ドメインに入っていないこのパソコンの、Windows のログオン情報を断ったプロキシ。会社のアカウントと同じ名前だと、
    # 断られるたびに、会社の側で「間違えた回数」が増える。アプリを開き直すまで、もう送らない。
    _strangers: set[str] = set()
    # プロキシ → 最後にパスワードを聞いたとき、「暗号化しないで送ります」と断ったか。
    _warned: dict[str, bool] = {}

    def __init__(self, cancelled: Callable[[], bool] = lambda: False, proxy: str = "") -> None:
        self._cancelled = cancelled
        self._policy = named_route("policy", proxy)
        self._sessions: dict[Route, winhttp.Session] = {}
        # プロキシの名前 → Windows のログオン情報で通れた種類（だめなら 0）。別のサーバーへ移るたびに試し直さない。
        self._windows_schemes: dict[str, int] = {}
        # プロキシの名前と認証の種類 → 通れたもの。1 つの名前の裏に何台もあると、行き先ごとに別の 1 台が、違う名乗りで
        # 聞いてくる。種類も見るのは、暗号化して送ったものを、黙って Basic でも送ってしまわないように。
        self._logins: dict[tuple[str, int], Login] = {}
        # いまの返事が通ってきたプロキシ（直接なら空）。
        self._proxy = ""
        # いま話している相手。転送された先で切れたのを、はじめの相手（github.com）のせいにしないように。
        self._host = ""
        # したことの記録（技術的な詳細として見せる）。
        self.journal: list[str] = []
        if proxy and not self._policy:
            # 黙って無いものにすると、配った担当者が、書き間違いに気付けない（パスワードが入るので、中身は書かない）。
            self.journal.append("policy: the address of the proxy cannot be read")

    def __enter__(self) -> Client:
        return self

    def __exit__(self, *_error: object) -> None:
        self.close()

    def close(self) -> None:
        sessions, self._sessions = self._sessions, {}
        for session in sessions.values():
            session.close()

    # ---- 使う側の入口 ----

    def fetch(self, url: str, limit: int) -> bytes:
        """小さなファイルを、まるごと受け取る。`limit` バイトを超えたら、目当てのものではないとみなす。"""
        with self._get(url, {"Cache-Control": "no-cache"}, ANSWER_SECONDS) as answer:
            data = bytearray()
            deadline = time.monotonic() + SILENCE_SECONDS
            for chunk in self._body(answer, url):
                data += chunk
                if len(data) > limit:
                    raise self._problem("unexpected", f"more than {limit} bytes", url)
                if time.monotonic() > deadline:
                    # 小さなファイルなのに、少しずつ送り続けて、終わらない。
                    raise self._problem("timeout", f"only {len(data)} bytes so far", url)
            size = answer.header("Content-Length")
            if size.isdecimal() and len(data) < int(size):
                # 途中で切られても、WinHTTP は「終わり」としか言わない。黙って渡すと、署名の合わない「偽物」に見える。
                raise self._problem("interrupted", f"stopped after {len(data)} of {size} bytes", url)
            return bytes(data)

    def download(self, url: str, file: BinaryIO, size: int, progress: Callable[[int], None]) -> None:
        """大きなファイルを、ちょうど `size` バイト受け取って `file` に書く。途切れたら、続きから受け取り直す。"""
        # いま持っている分・いちばん先まで進んだところ・続けて進まなかった回数。
        done = farthest = fruitless = 0
        moved = time.monotonic()
        for _attempt in range(MAX_ATTEMPTS):
            start = done
            try:
                for chunk in self._chunks(url, start):
                    if chunk is None:
                        # プロキシが「続きから」を知らず、はじめから送ってきた。
                        done = self._throw_away(file)
                        continue
                    done += len(chunk)
                    if done > size:
                        raise self._problem("damaged", f"more than {size} bytes", url)
                    file.write(chunk)
                    progress(done)
                if done == size:
                    return
                problem = self._problem("interrupted", f"stopped after {done} of {size} bytes", url)
            except UpdateProblem as error:
                if error.kind not in PASSING:
                    if not start or error.kind == "proxy_login":
                        raise
                    # 「続きから」という頼み方だけを断る機器がある。はじめから頼めば、通るかもしれない。
                    done = self._throw_away(file)
                problem = error
            if done > farthest:
                # はじめから送り直されただけのものは、進んだうちに数えない（同じところで切れるのを、くり返す）。
                farthest, fruitless, moved = done, 0, time.monotonic()
            else:
                fruitless += 1
            if fruitless >= MAX_FRUITLESS_ATTEMPTS or time.monotonic() - moved > MAX_FRUITLESS_SECONDS:
                raise problem
            self._pause(min(2.0**fruitless, 15.0))
        raise problem

    @staticmethod
    def _throw_away(file: BinaryIO) -> int:
        """途中まで受け取ったものを捨てる。返すのは、そのあとに持っている分（0）。"""
        file.seek(0)
        file.truncate()
        return 0

    # ---- 1 回の受け取り ----

    def _chunks(self, url: str, start: int) -> Iterator[bytes | None]:
        """`start` バイト目からの中身。はじめから送り直されたときは、最初に None を返す。"""
        headers = {"Range": f"bytes={start}-"} if start else {}
        with self._get(url, headers, FIRST_BYTE_SECONDS) as answer:
            if start and not re.match(rf"bytes {start}-", answer.header("Content-Range")):
                yield None
            yield from self._body(answer, url)

    def _body(self, answer: winhttp.Request, url: str) -> Iterator[bytes]:
        """中身を、届いた順に。"""
        first = answer.status == 200
        while chunk := self._read(answer, url):
            start = chunk.lstrip(b"\xef\xbb\xbf \t\r\n")
            if first and start.startswith(b"<"):
                # HTML だと言わずに、断りのページを返す機器がある。ここで頼むもの（JSON と exe）は、< では始まらない。
                raise self._problem("blocked_page", self._page(answer, chunk), url, answer.status)
            # 改行だけが、先に届くことがある。
            first = first and not start
            yield chunk

    def _read(self, answer: winhttp.Request, url: str) -> bytes:
        try:
            return answer.read(SILENCE_SECONDS)
        except WinHttpError as error:
            kind = "timeout" if error.code == winhttp.ERROR_WINHTTP_TIMEOUT else "interrupted"
            raise self._problem(kind, str(error), url) from error

    def _get(self, url: str, headers: dict[str, str], answer_seconds: float) -> winhttp.Request:
        """転送をたどって、本物の中身が始まるところまで進む。"""
        try:
            return self._follow(url, headers, answer_seconds)
        except UpdateProblem:
            # 前にうまくいった道が、いまいる場所では止められている（家で直接つながったあと、会社へ戻った、など）のかも
            # しれない。次は、順番どおりに試す。
            Client._last_good = None
            raise

    def _follow(self, url: str, headers: dict[str, str], answer_seconds: float) -> winhttp.Request:
        for _hop in range(MAX_REDIRECTS + 1):
            self._host = _name(url)
            if is_address(_name(url)):
                # WinHTTP は、番地で書かれた相手を「社内」とみなし、求められるとログオン情報を渡してしまう（実測）。
                raise self._problem("blocked_page", "an address without a name", url)
            answer = self._reach(url, headers, answer_seconds)
            try:
                target = self._check(answer, url)
                if not target:
                    return answer
                url = target
                answer.close()
            except BaseException:
                answer.close()
                raise
        raise self._problem("unexpected", "too many redirects", url)

    def _check(self, answer: winhttp.Request, url: str) -> str:
        """目当ての中身なら空を、転送なら、その先の URL を返す。どちらでもなければ、理由を付けて止める。"""
        status, html = answer.status, answer.header("Content-Type").lower().startswith("text/html")
        by_proxy = answer.answered_by_proxy()
        if status in (301, 302, 303, 307, 308) and not by_proxy:
            try:
                target = urljoin(url, answer.header("Location"))
                place = urlsplit(target)
                usable = place.scheme == "https" and place.hostname and place.port != 0
            except (ValueError, WinHttpError) as error:
                # 数字でないポート・閉じていない [ ]・長すぎる URL。
                raise self._problem("blocked_page", f"redirected to nowhere: {error}"[:200], url) from error
            if not usable:
                # 会社の「お知らせ」のページへ飛ばされたとき、たいていここへ来る。
                raise self._problem("blocked_page", f"redirected to {place.netloc[:200]}", url)
            return target
        if status == 511:
            # 「先に、このネットワークにログインして」。
            raise self._problem("interrupted", self._page(answer), url, status)
        if status == 429 or status >= 500:
            # プロキシの 502・503・504 は「先につながらない」で、「通さない」ではない。
            raise self._problem("proxy_error" if by_proxy else "server", self._page(answer), url, status)
        if by_proxy:
            raise self._problem("proxy_refused", self._page(answer), url, status)
        if status in (200, 206) and not html:
            return ""
        if status == 416:
            # 「続き」が、もう無い。置いてあるファイルが、はじめから短い（コピーが途中で終わっている、など）。
            raise self._problem("damaged", "HTTP 416", url, status)
        if status == 404:
            raise self._problem("not_found", "HTTP 404", url, status)
        raise self._problem("blocked_page", self._page(answer), url, status)

    def _page(self, answer: winhttp.Request, start: bytes = b"") -> str:
        """断られたときに返ってきたページの文。読めなくても、理由の説明は続ける。`start` は、もう受け取ったところ。"""
        page = bytearray(start)
        deadline = time.monotonic() + PAGE_SECONDS
        try:
            while len(page) < 64 * 1024 and (chunk := answer.read(deadline - time.monotonic())):
                page += chunk
        except WinHttpError:
            pass
        return f"HTTP {answer.status} {page_text(bytes(page))}".strip()

    # ---- 道を選ぶ ----

    def _routes(self, url: str) -> Iterator[Route]:
        """試す順の道。後ろのものは、前がだめだったときにだけ調べる。"""
        for name in ([Client._last_good] if Client._last_good else []) + list(_WAYS):
            yield from self._routes_of(name, url)

    def _routes_of(self, name: str, url: str) -> list[Route]:
        if name == WINDOWS_ROUTE.name:
            return [WINDOWS_ROUTE]
        if name == DIRECT_ROUTE.name:
            return [DIRECT_ROUTE]
        if name in ("policy", "environment"):
            route = self._policy if name == "policy" else environment_route(url)
            return [route] if route else []
        # 自動設定を扱う Windows のサービスが止めてあると、WINDOWS_ROUTE は、設定があっても使わずに終わる。その予備。
        try:
            settings = self._settings(url) if name == "settings" else winhttp.machine_proxy_settings()
        except WinHttpError as error:
            self.journal.append(f"{name}: {error}")
            return []
        return [
            Route(name, winhttp.WINHTTP_ACCESS_TYPE_NAMED_PROXY, proxy, settings.bypass or None)
            for proxy in https_proxies(settings.proxy)
        ]

    def _settings(self, url: str) -> ProxySettings:
        """Windows の「プロキシ」の設定。自動構成スクリプトがあれば、動かして、その答えに置き換える。"""
        settings = winhttp.user_proxy_settings()
        if settings.pac_url:
            try:
                return settings._replace(proxy=self._proxy_from_script(settings.pac_url, url), bypass="")
            except WinHttpError as error:
                # 番地に、ユーザー名とパスワードが書いてあることがある。記録は、そのまま人に渡される。
                place = re.sub(r"//[^/]*@", "//", settings.pac_url)
                self.journal.append(f"settings: {place[:200]}: {error}")
        return settings

    def _proxy_from_script(self, pac_url: str, url: str) -> str:
        """スクリプトの答え。

        この頼み方は、途中で打ち切れない（スクリプトの置き場が黙っていると、30 秒かかる）。別のスレッドで待たせて、
        「中止」のときは置いていく。道（Session）も、そのスレッドだけのものにする。
        """
        answers: queue.SimpleQueue[str | WinHttpError] = queue.SimpleQueue()

        def ask() -> None:
            try:
                with winhttp.Session(AGENT, DIRECT_ROUTE.access_type) as session:
                    answers.put(winhttp.proxy_from_script(session, pac_url, url))
            except WinHttpError as error:
                answers.put(error)

        threading.Thread(target=ask, daemon=True).start()
        while True:
            self.stop_if_cancelled()
            try:
                answer = answers.get(timeout=0.1)
            except queue.Empty:
                continue
            if isinstance(answer, WinHttpError):
                raise answer
            return answer

    def _session(self, route: Route) -> winhttp.Session:
        if route not in self._sessions:
            self._sessions[route] = winhttp.Session(AGENT, route.access_type, route.proxy, route.bypass)
        return self._sessions[route]

    def _reach(self, url: str, headers: dict[str, str], answer_seconds: float) -> winhttp.Request:
        """つながる道が見つかるまで順に試し、返事の先頭まで受け取った Request を返す。"""
        host = _name(url)
        # もう試した相手。同じ相手を、もう一度待たない。
        tried: set[str] = set()
        problems: list[UpdateProblem] = []
        # 環境変数のプロキシに断られたとき。ほかの道が全部だめだったときにだけ、これを伝える。
        refusals: list[UpdateProblem] = []
        # WinHTTP が読めないもの。設定の書き間違い（`proxy.example:8080/` など）か、おかしな転送先。
        unreadable: list[UpdateProblem] = []
        for route in self._routes(url):
            target = route.proxy or (host if route == DIRECT_ROUTE else route.name)
            if target in tried or _name(target) in tried:
                continue
            tried.add(target)
            try:
                answer = winhttp.Request(self._session(route), url, headers, self._cancelled)
            except (ValueError, WinHttpError) as error:
                self.journal.append(f"{route.name}: {host} -> {error}")
                unreadable.append(UpdateProblem("unexpected", "", host=host))
                continue
            try:
                answer.send(REACH_SECONDS, answer_seconds)
                if answer.asks_for_login():
                    answer = self._log_in(answer, route, url, headers, answer_seconds)
                self._proxy = self._proxy_of(route, answer, host)
                self.journal.append(f"{route.name}: {host} -> HTTP {answer.status} ({_way(self._proxy)})")
                if route.name == "environment":
                    # 中身を見るプロキシは、いったんつないでおいてから、断りのページを返してくる。
                    self._check(answer, url)
            except UpdateProblem as problem:
                answer.close()
                if route.name != "environment":
                    raise
                refusals.append(problem)
                continue
            except WinHttpError as error:
                answer.close()
                if route == WINDOWS_ROUTE:
                    # Windows に任せた道では、どこへ行ったかが、あとから、名前だけ分かる。
                    tried.update(answer.contacted)
                # 「プロキシがだめなら直接」という設定では、両方に触れる。説明に役立つのは、プロキシのほう。
                touched = [name for name in answer.contacted if name != host]
                proxy = touched[0] if touched else self._proxy_of(route, answer, host)
                self.journal.append(f"{route.name}: {host} -> {error} ({_way(proxy)})")
                kind = _kind_of(error, answer.connected, proxy)
                problem = UpdateProblem(kind, "\n".join(self.journal), host=host, proxy=proxy, issuer=error.issuer)
                if route.name == "environment":
                    problems.append(problem)
                    continue
                # answer に聞かない。_log_in が作り直したあとの失敗だと、前の（407 をもらった）ほうを見ることになる。
                if error.sent and error.code == winhttp.ERROR_WINHTTP_TIMEOUT:
                    # 頼みごとは届いている。別の道で頼み直して、また同じだけ待つことはしない。
                    raise problem from error
                if error.code not in _UNREACHABLE and not _was_refused_without_a_certificate(error):
                    raise problem from error
                problems.append(problem)
                continue
            except BaseException:
                answer.close()
                raise
            Client._last_good = route.name
            return answer
        # どの道もだめだった。返事をくれたもの、プロキシに触れたものの順に、役に立つ説明になる。
        worst = [*refusals, *(problem for problem in problems if problem.proxy), *problems, *unreadable][0]
        worst.detail = "\n".join(self.journal)
        raise worst

    # ---- プロキシの認証 ----

    def _log_in(
        self, answer: winhttp.Request, route: Route, url: str, headers: dict[str, str], answer_seconds: float
    ) -> winhttp.Request:
        """プロキシの 407 に答え、通してもらった Request を返す。通らなければ proxy_login で止める。"""
        host = _name(url)
        proxy = self._proxy = self._proxy_of(route, answer, host)
        offered = _offered(answer)
        if not offered:
            # こちらの知らないやり方。入力してもらっても、通れない。
            raise self._problem("proxy_refused", self._page(answer), url, answer.status)
        self.journal.append(f"{route.name}: {host} -> HTTP 407 ({_way(proxy)}; {', '.join(offered.values())})")
        refused = None
        first = True
        for scheme, login in self._keys(route, proxy, offered):
            try:
                if not first:
                    # 種類を変えるには、Request から作り直すしかない（winhttp.Request.use_login）。
                    answer.close()
                    answer = winhttp.Request(self._session(route), url, headers, self._cancelled)
                    answer.send(REACH_SECONDS, answer_seconds)
                    if not answer.asks_for_login():
                        return answer
                first = False
                if self._passes(answer, scheme, login, answer_seconds):
                    if login:
                        proxy_login.accept(proxy, offered[scheme], login)
                        self._logins[proxy, scheme] = login
                    else:
                        self._windows_schemes[proxy] = scheme
                    return answer
            except BaseException:
                answer.close()
                raise
            if login:
                proxy_login.refuse(proxy, offered[scheme], login)
                refused = login
            who = "the user name and password" if login else "the Windows login"
            self.journal.append(f"{route.name}: {proxy} refused {who} ({_SCHEMES[scheme]})")
        answer.close()
        plain = Client._warned[proxy] = _scheme_for(proxy, offered, refused) == winhttp.WINHTTP_AUTH_SCHEME_BASIC
        raise UpdateProblem(
            "proxy_login",
            "\n".join(self.journal),
            host=host,
            proxy=proxy,
            status=407,
            plain=plain,
            announced=not self._is_set_here(route, proxy),
        )

    def _keys(self, route: Route, proxy: str, offered: dict[int, str]) -> Iterator[tuple[int, Login | None]]:
        """このプロキシに試すもの（認証の種類と、ユーザー名・パスワード。None は Windows のログオン情報）を、順に。

        1 つのパスワードは、1 つの種類でだけ送る。間違ったものを何度も送ると、会社のアカウントがロックされる。
        """
        if login := proxy_login.typed(proxy):
            scheme = _scheme_for(proxy, offered, login)
            if scheme == winhttp.WINHTTP_AUTH_SCHEME_BASIC and not Client._warned.get(proxy, True):
                # 聞いたときは、暗号化して送る種類があった。黙って Basic に落とさず、断ってから、もう一度聞く。
                proxy_login.forget(proxy)
                return
            yield scheme, login
            return
        passed_before = False
        for scheme, asked in offered.items():
            if login := proxy_login.find(proxy, asked) or self._logins.get((proxy, scheme)):
                passed_before = True
                yield scheme, login
                break
        if route.login:
            # この環境変数を読むほかの道具（curl・git など）は、Basic で送る。それに合わせる。
            basic = winhttp.WINHTTP_AUTH_SCHEME_BASIC
            scheme = basic if basic in offered else next(iter(offered))
            if not proxy_login.was_refused(proxy, offered[scheme], route.login):
                yield scheme, route.login
        in_a_domain = proxy_login.in_a_domain()
        if passed_before or proxy in Client._strangers or not (in_a_domain or self._is_set_here(route, proxy)):
            # - 入力してもらったもので通れていたプロキシは、Windows のログオン情報では通れない
            # - 出先のネットワークが勝手に言ってきたプロキシには、渡さない（弱いパスワードなら、割り出されてしまう）
            return
        schemes = [scheme for scheme in _WINDOWS_SCHEMES if scheme in offered]
        if not schemes:
            # 試していないものを、下で「断られた」と覚えない。同じ名前の、別のポートのプロキシなら通れることがある。
            return
        if not in_a_domain:
            # Negotiate と NTLM は、どちらも同じ名前とパスワードを送る。2 つ目は、間違えた回数を増やすだけ。
            schemes = schemes[:1]
        for scheme in schemes:
            if self._windows_schemes.get(proxy, scheme) == scheme:
                yield scheme, None
        self._windows_schemes[proxy] = 0
        if not in_a_domain:
            Client._strangers.add(proxy)

    def _passes(self, answer: winhttp.Request, scheme: int, login: Login | None, answer_seconds: float) -> bool:
        try:
            if login:
                answer.use_login(scheme, login.user, login.password)
            else:
                answer.use_windows_login(scheme)
        except WinHttpError as error:
            # その種類では送れない文字が入っている。
            self.journal.append(str(error))
            return False
        answer.send(REACH_SECONDS, answer_seconds)
        return not answer.asks_for_login()

    @staticmethod
    def _is_set_here(route: Route, proxy: str) -> bool:
        """プロキシが、このパソコンに設定してあるものか。違えば、いまつながっているネットワークが言ってきたもの。"""
        if route.name != WINDOWS_ROUTE.name:
            return True
        try:
            settings = winhttp.user_proxy_settings()
        except WinHttpError:
            # 読めないなら、設定してあるとは言えない。
            return False
        return bool(settings.pac_url) or proxy in map(_name, https_proxies(settings.proxy))

    # ---- 失敗の言い換え ----

    def _proxy_of(self, route: Route, answer: winhttp.Request, host: str) -> str:
        """通ったプロキシの名前。直接なら空。予備のプロキシがあるときは、最後につなぎに行ったものが、返事をしたもの。"""
        if answer.contacted:
            last = answer.contacted[-1]
            Client._proxies[route, host] = "" if last == host else last
        return Client._proxies.get((route, host), _name(route.proxy or ""))

    def _problem(self, kind: str, what: str, url: str, status: int = 0) -> UpdateProblem:
        host = self._host or _name(url)
        self.journal.append(f"{host}: {what}")
        return UpdateProblem(kind, "\n".join(self.journal), host=host, proxy=self._proxy, status=status)

    def stop_if_cancelled(self) -> None:
        if self._cancelled():
            raise Cancelled()

    def _pause(self, seconds: float) -> None:
        deadline = time.monotonic() + seconds
        while time.monotonic() < deadline:
            self.stop_if_cancelled()
            time.sleep(0.05)
