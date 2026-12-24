"""会社のネットワークの模型: 通信の中身を見るプロキシと、その先の偽の GitHub。

ログインを求める・会社の証明書で包み直す・ウイルス検査で黙り込む・断りのページを返す、といったプロキシのふるまいは、
本物の会社へ行かないと起きない。それを 127.0.0.1 の中だけで起こす。

    with FakeGitHub() as github, CompanyProxy(github, login="ntlm") as proxy:
        files = github.publish("0.4.0", {"update.json": b"...", "RakuPrint_Setup_0.4.0.exe": b"..."})
        proxy.on_connect("github.com", answer=block_page(502), times=1)
        proxy.on_download(files["RakuPrint_Setup_0.4.0.exe"], cut_after=1000, times=1)
        ...  # proxy.address をプロキシにして https://github.com/... を取りに行く
        github.requests  # GitHub に届いたもの
        proxy.requests  # プロキシに届いたもの（CONNECT と、そのときの認証）

守っていること:

- 外へは何も出ない。どの名前への CONNECT も、名前を引かずに、この偽の GitHub へつなぐ
- Windows の設定と証明書ストアには触らない。CI が自分の runner に入れるための証明書は `company_ca().certificate`
- ポートは空いているものを使い、抜けるときに全部閉じる。続けて何度使っても、並べて動かしても、ぶつからない
- 待たせるところは、秒数のほかに合図（threading.Event）でも書ける。テストの結果を、PC の速さに頼らせないため
- 記録に、パスワードとトークンは残さない（残すのは、認証の種類とユーザー名だけ）
"""

from __future__ import annotations

import atexit
import base64
import contextlib
import ctypes
import functools
import hashlib
import hmac
import ipaddress
import math
import os
import re
import secrets
import shutil
import socket
import ssl
import struct
import subprocess
import tempfile
import threading
import uuid
from dataclasses import dataclass, field, replace
from datetime import datetime, timedelta, timezone
from http.client import HTTPMessage, parse_headers, responses
from pathlib import Path
from typing import Any, Callable, Iterator, Mapping, Sequence
from urllib.parse import quote, urlsplit
from urllib.request import parse_http_list, parse_keqv_list

import pywintypes
import sspi
import sspicon

REPOSITORY = "sukun-inu/RakuPrints"
GITHUB = "github.com"
STORAGE = "release-assets.githubusercontent.com"
LOCAL_NAMES = ("localhost", "127.0.0.1")

# on_connect の certificate に渡せるもの。
CERTIFICATES = ("valid", "expired", "wrong_host", "unknown_authority")
# CompanyProxy の login に渡せるもの。
LOGINS = {"basic": "Basic", "digest": "Digest", "ntlm": "NTLM", "negotiate": "Negotiate"}
REALM = "Kaisha Proxy"
# on_connect の cut_tls に渡せるもの: 静かに切る・RST で切る・TLS の「お断り」を送ってから切る。
CUT_TLS = ("close", "reset", "alert")
# CompanyProxy の after_407 に渡せるもの: つないだまま・切ると言ってから切る・何も言わずに切る。
AFTER_407 = ("keep", "close", "close_silently")
# hold に渡すと、いつまでも返事をしない。
FOREVER = math.inf

Wait = float | threading.Event


# ---- 証明書 ----------------------------------------------------------------------------------------------------------

# 置き場所の名前に何が入っていても困らないように、openssl はこのフォルダーの中で動かし、ファイルは名前だけで指す。
_OPENSSL_SETTINGS = """\
[req]
distinguished_name = name
x509_extensions = authority
prompt = no
encrypt_key = no
default_md = sha256
[name]
CN = {name}
[authority]
basicConstraints = critical, CA:TRUE
keyUsage = critical, keyCertSign, cRLSign
subjectKeyIdentifier = hash
[ca]
default_ca = issue
[issue]
database = index.txt
new_certs_dir = .
certificate = ca.crt
private_key = ca.key
default_md = sha256
policy = anything
rand_serial = yes
unique_subject = no
[anything]
commonName = supplied
"""
_SERVER_EXTENSIONS = """\
basicConstraints = critical, CA:FALSE
keyUsage = critical, digitalSignature
extendedKeyUsage = serverAuth
authorityKeyIdentifier = keyid
subjectAltName = {names}
"""
_NEW_KEY = ("-newkey", "ec", "-pkeyopt", "ec_paramgen_curve:prime256v1")


def find_openssl() -> str:
    """openssl の場所。PATH に無くても、Git for Windows に入っている。"""
    git = Path(os.environ.get("ProgramFiles", "C:/Program Files")) / "Git"
    places = [git / folder / "openssl.exe" for folder in ("usr/bin", "mingw64/bin", "ucrt64/bin")]
    found = shutil.which("openssl") or next((str(place) for place in places if place.is_file()), None)
    if found is None:
        raise FileNotFoundError(f"openssl is neither on PATH nor in {git} (install Git for Windows)")
    return found


class CertificateAuthority:
    """使い捨ての認証局（会社のプロキシが、通信を包み直すのに使うもの）。鍵は `folder` の中だけに置く。"""

    def __init__(self, folder: Path, name: str) -> None:
        self.certificate = folder / "ca.crt"
        self._folder = folder
        self._openssl = find_openssl()
        self._lock = threading.RLock()
        self._contexts: dict[tuple[str, str], ssl.SSLContext] = {}
        self._stranger: CertificateAuthority | None = None
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "openssl.cnf").write_text(_OPENSSL_SETTINGS.format(name=name), encoding="ascii")
        (folder / "index.txt").touch()
        self._run("req", "-x509", *_NEW_KEY, "-keyout", "ca.key", "-out", "ca.crt", "-days", "30")
        self._run("req", "-new", *_NEW_KEY, "-keyout", "server.key", "-out", "server.csr", "-subj", "/CN=test server")

    def server_context(self, host: str, kind: str = "valid") -> ssl.SSLContext:
        """`host` のサーバーになるための設定。`kind` は CERTIFICATES のどれか。一度作ったものは使い回す。"""
        if kind not in CERTIFICATES:
            raise ValueError(f"unknown kind of certificate: {kind!r}")
        with self._lock:
            if (host, kind) not in self._contexts:
                try:
                    self._contexts[host, kind] = self._issue(host, kind)
                except OSError as error:
                    # OSError のままだと、接続を受け持つスレッドが「相手が切った」とみなして、黙って捨てる。
                    raise RuntimeError(f"could not make a certificate for {host}") from error
            return self._contexts[host, kind]

    def _issue(self, host: str, kind: str) -> ssl.SSLContext:
        if kind == "unknown_authority":
            # この認証局の証明書は、誰にも渡さない。CI が会社の証明書を runner に入れても、これは信頼されない。
            self._stranger = self._stranger or CertificateAuthority(self._folder / "stranger", "Unknown test authority")
            return self._stranger.server_context(host)
        names = LOCAL_NAMES if host in LOCAL_NAMES else (host,)
        if kind == "wrong_host":
            names = ("another-host.example",)
        # 期限切れのものも、始まりは終わりより前にする（始まりを今にすると、本物には無い形の証明書になる）。
        now = datetime.now(timezone.utc)
        start, end = now - timedelta(days=60), now + timedelta(days=-1 if kind == "expired" else 30)
        stem = f"server{len(self._contexts)}"
        extensions = _SERVER_EXTENSIONS.format(names=", ".join(map(_alternative_name, names)))
        (self._folder / f"{stem}.ext").write_text(extensions, encoding="ascii")
        dates = ("-startdate", f"{start:%Y%m%d%H%M%SZ}", "-enddate", f"{end:%Y%m%d%H%M%SZ}")
        self._run(
            "ca", "-batch", "-notext", *dates, "-extfile", f"{stem}.ext", "-in", "server.csr", "-out", f"{stem}.crt"
        )
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        context.load_cert_chain(self._folder / f"{stem}.crt", self._folder / "server.key")
        return context

    def _run(self, command: str, *arguments: str) -> None:
        done = subprocess.run(
            [self._openssl, command, "-config", "openssl.cnf", *arguments],
            cwd=self._folder,
            stdin=subprocess.DEVNULL,
            capture_output=True,
            creationflags=subprocess.CREATE_NO_WINDOW,
        )
        if done.returncode:
            raise RuntimeError(f"openssl {command} failed: {done.stderr.decode(errors='replace')}")


def _alternative_name(host: str) -> str:
    try:
        return f"IP:{ipaddress.ip_address(host)}"
    except ValueError:
        return f"DNS:{host}"


@functools.cache
def company_ca() -> CertificateAuthority:
    """会社の認証局。作るのに 0.3 秒ほどかかるので、プロセスで 1 つを使い回し、終わるときにフォルダーごと消す。"""
    folder = Path(tempfile.mkdtemp(prefix="rakuprint_test_ca_"))
    atexit.register(shutil.rmtree, folder, ignore_errors=True)
    return CertificateAuthority(folder, f"RakuPrint throw-away test CA {secrets.token_hex(4)}")


# ---- HTTP の要求と返事 ----------------------------------------------------------------------------------------------


@dataclass(frozen=True)
class Answer:
    """HTTP の返事。Content-Length は自動で付く。同じ名前のヘッダーを 2 つ付けるときは、値をリストにする。"""

    status: int = 200
    headers: Mapping[str, str | Sequence[str]] = field(default_factory=dict)
    body: bytes = b""


NOT_FOUND = Answer(404, {"Content-Type": "text/plain; charset=utf-8"}, b"Not Found")


def html_page(status: int, text: str, headers: Mapping[str, str | Sequence[str]] | None = None) -> Answer:
    page = f"<!DOCTYPE html>\n<html><head><title>{status}</title></head><body><h1>{text}</h1></body></html>\n"
    return Answer(status, {"Content-Type": "text/html; charset=utf-8", **(headers or {})}, page.encode())


def block_page(status: int = 200) -> Answer:
    """会社のフィルターが、ファイルの代わりに返す断りのページ。ステータスが 200 のものも、よくある。"""
    return html_page(status, "このサイトへの接続は、会社の規則で禁止されています")


@dataclass(frozen=True)
class SeenRequest:
    """サーバーに届いた要求。`headers` は名前の大文字と小文字を区別しない（`headers["Range"]`。無ければ None）。"""

    scheme: str
    host: str
    path: str  # ? から後ろも入る
    headers: HTTPMessage = field(repr=False)

    @property
    def url(self) -> str:
        return f"{self.scheme}://{self.host}{self.path}"


@dataclass(frozen=True)
class ProxyRequest:
    """プロキシに届いた要求と、それへの返事。"""

    line: str  # "CONNECT github.com:443 HTTP/1.1"
    login: str  # 付いてきた認証の種類（"NTLM" など）。無ければ ""
    user: str  # 分かったときだけ
    status: int  # プロキシ自身の返事（通したなら 200）。0 なら、返事をしていない
    connection: int  # 何本目の接続か。NTLM は、同じ接続の中で終わらせないといけない


@dataclass(frozen=True)
class _Head:
    """要求の、本文より前の部分。"""

    method: str
    target: str
    version: str
    headers: HTTPMessage

    @property
    def line(self) -> str:
        return f"{self.method} {self.target} {self.version}"

    @property
    def keeps_connection(self) -> bool:
        return self.version == "HTTP/1.1" and self.headers.get("Connection", "").lower() != "close"

    def credentials(self) -> tuple[str, str]:
        """Proxy-Authorization の、認証の種類（小文字）とトークン。"""
        scheme, _, token = self.headers.get("Proxy-Authorization", "").partition(" ")
        return scheme.lower(), token.strip()


def _without_secrets(headers: HTTPMessage) -> HTTPMessage:
    """記録に残す写し。認証のヘッダーは種類だけにして、Cookie は中身を残さない。"""
    copy = HTTPMessage()
    for name, value in headers.items():
        if name.lower() in ("authorization", "proxy-authorization"):
            value = f"{value.partition(' ')[0]} (removed)"
        copy[name] = "(removed)" if name.lower() == "cookie" else value
    return copy


def _first_lines(answer: Answer, *more: str) -> bytes:
    """返事の、本文より前の部分。"""
    lines = [f"HTTP/1.1 {answer.status} {responses.get(answer.status, 'Unknown')}"]
    for name, value in answer.headers.items():
        lines += [f"{name}: {one}" for one in ([value] if isinstance(value, str) else value)]
    return "\r\n".join([*lines, *more, "", ""]).encode("latin-1")


def _with_length(answer: Answer) -> bytes:
    """返事の全体。"""
    return _first_lines(answer, f"Content-Length: {len(answer.body)}") + answer.body


def _requested_part(answer: Answer, headers: HTTPMessage) -> Answer:
    """Range の付いた要求に、GitHub のファイル置き場（Azure）と同じように答える。"""
    wanted = re.fullmatch(r"bytes=(\d*)-(\d*)", headers.get("Range", "").strip())
    if answer.status != 200 or answer.headers.get("Accept-Ranges") != "bytes" or not wanted or not any(wanted.groups()):
        return answer
    if headers.get("If-Range") not in (None, answer.headers.get("ETag")):
        # 前に受け取った分とは、もう別のファイル。つなぎ合わせられないよう、最初から全部を返す。
        return answer
    size, (first, last) = len(answer.body), wanted.groups()
    start = int(first) if first else max(size - int(last), 0)
    end = min(int(last), size - 1) if first and last else size - 1
    if start > end:
        return replace(answer, status=416, headers={**answer.headers, "Content-Range": f"bytes */{size}"}, body=b"")
    headers_of_part = {**answer.headers, "Content-Range": f"bytes {start}-{end}/{size}"}
    return replace(answer, status=206, headers=headers_of_part, body=answer.body[start : end + 1])


# ---- 待ち受け --------------------------------------------------------------------------------------------------------


class _Finished(Exception):
    """この接続には、もう用が無い（模型のほうから切る）。"""


class _Connection:
    """受けた接続 1 本。CONNECT に応じたあとは、同じ接続の上で TLS が始まる。"""

    def __init__(self, sock: socket.socket, number: int) -> None:
        self.number = number
        self._sock = sock
        # 先読みをしない。CONNECT のすぐ後ろに続く TLS の始まりまで読んでしまうと、TLS に渡せない。
        self._reader = sock.makefile("rb", buffering=0)
        self._closed = False

    def send_at_once(self) -> None:
        """見出しと本文を分けて送るので、これが無いと、相手の受け取りの知らせを待って止まることがある。"""
        self._sock.setsockopt(socket.IPPROTO_TCP, socket.TCP_NODELAY, 1)

    def start_tls(self, context: ssl.SSLContext) -> None:
        self._reader.close()
        self._sock = context.wrap_socket(self._sock, server_side=True, do_handshake_on_connect=False)
        if self._closed:
            # 包み直しているあいだに模型が止められた。close() が閉じたのは、包む前の抜け殻のほう。
            raise _Finished()
        self._sock.do_handshake()
        self._reader = self._sock.makefile("rb")

    def read_head(self) -> _Head | None:
        """次の要求。相手が切ったら None。"""
        line = self._reader.readline(65537).decode("latin-1").strip()
        if not line:
            return None
        parts = line.split(" ")
        if len(parts) != 3:
            raise ValueError(f"this is not an HTTP request: {line[:60]!r}")
        return _Head(*parts, parse_headers(self._reader))

    def read_some(self) -> bytes:
        """届いた分だけ。"""
        return self._sock.recv(65536)

    def send(self, data: bytes | memoryview) -> None:
        self._sock.sendall(data)

    def hang_up(self, reset: bool = False) -> None:
        """こちらから切る。TLS の「終わり」は送らない（本物の、途中で切れた通信と同じ）。

        `reset` でなければ、ここまでに送った分は相手に必ず届く。すぐに閉じると、まだ読まれていない分まで捨てられることが
        あるので、もう送らないことだけを伝えて、相手が切るのを待つ。
        """
        if reset:
            self._sock.setsockopt(socket.SOL_SOCKET, socket.SO_LINGER, struct.pack("HH", 1, 0))
            socket.close(self._sock.detach())
        else:
            socket.socket.shutdown(self._sock, socket.SHUT_WR)
            while socket.socket.recv(self._sock, 65536):
                pass
        raise _Finished()

    def close(self) -> None:
        """すぐに閉じる。別のスレッドから呼んでもよく、読み書きで止まっているスレッドは、これで起きる。

        self._sock.close() では足りない（self._reader があるうちは、本当には閉じない）。先に self._reader を閉じるのも
        だめで、それを読んでいる途中のスレッドを待って、こちらまで止まる。
        """
        self._closed = True
        with contextlib.suppress(OSError):
            socket.socket.shutdown(self._sock, socket.SHUT_RDWR)
        handle = self._sock.detach()
        if handle != -1:
            socket.close(handle)


class _Server:
    """127.0.0.1 の空いているポートで待ち、接続 1 本ごとにスレッドを 1 本使う。with で使う。

    `deaf`: 接続だけは受けて、何も読まず、何も答えない。
    """

    def __init__(self, *, deaf: bool = False) -> None:
        self.port = 0
        self._deaf = deaf
        self._stopping = threading.Event()
        self._lock = threading.Lock()
        self._connections: list[_Connection] = []
        self._threads: list[threading.Thread] = []
        self._surprises: list[Exception] = []

    @property
    def address(self) -> str:
        return f"127.0.0.1:{self.port}"

    def __enter__(self):
        self._listener = socket.create_server(("127.0.0.1", 0))
        self.port = self._listener.getsockname()[1]
        self._run_in_thread(self._accept)
        return self

    def __exit__(self, _type: type | None, error: BaseException | None, _traceback: object) -> None:
        with self._lock:
            self._stopping.set()
        self._listener.close()
        for connection in self._connections:
            connection.close()
        for thread in self._threads:
            thread.join(timeout=10)
        # 黙って捨てると、模型の誤りが「アプリの誤り」に見える。テストがもう落ちているなら、その説明に書き足す。
        if any(thread.is_alive() for thread in self._threads):
            self._surprises.append(RuntimeError("a thread of the simulated network did not stop"))
        for surprise in self._surprises:
            if error is None:
                raise surprise
            error.add_note(f"in the simulated network: {surprise!r}")

    def _run_in_thread(self, work: Callable, *arguments: object) -> None:
        thread = threading.Thread(target=work, args=arguments, name=type(self).__name__, daemon=True)
        self._threads.append(thread)
        thread.start()

    def _accept(self) -> None:
        while not self._stopping.is_set():
            try:
                sock, _address = self._listener.accept()
            except OSError:
                # 模型が止まるか、受ける前に相手が切ったか。あとのほうなら、次の接続を待つ。
                continue
            with self._lock:
                if self._stopping.is_set():
                    sock.close()
                    return
                connection = _Connection(sock, len(self._connections) + 1)
                self._connections.append(connection)
                self._run_in_thread(self._handle, connection)

    def _handle(self, connection: _Connection) -> None:
        try:
            connection.send_at_once()
            if self._deaf:
                self._hold(FOREVER)
            self._serve(connection)
        except (_Finished, OSError):
            # 相手が切った（証明書を断った、取り消した、など）か、こちらから切った。
            pass
        except Exception as error:
            self._surprises.append(error)
        finally:
            connection.close()

    def _serve(self, connection: _Connection) -> None:
        raise NotImplementedError

    def _hold(self, wait: Wait) -> None:
        """秒数がたつか、合図が来るまで待つ。模型が止まるときは、待つのをやめて接続を捨てる。"""
        if isinstance(wait, threading.Event):
            while not wait.wait(0.02) and not self._stopping.is_set():
                pass
        elif wait:
            self._stopping.wait(None if wait == FOREVER else wait)
        if self._stopping.is_set():
            raise _Finished()


# ---- 偽の GitHub -----------------------------------------------------------------------------------------------------


class FakeGitHub(_Server):
    """https の返事を（名前, パス）ごとに決めておくサーバー。

    CompanyProxy の先にいて、どの名前の代わりもする。プロキシを通らない通信を試すときは、`https://{github.address}/`
    へ直接つなげる（そのときの名前は "127.0.0.1" か "localhost"）。
    """

    def __init__(self, *, deaf: bool = False) -> None:
        super().__init__(deaf=deaf)
        self.ca = company_ca()
        self.requests: list[SeenRequest] = []
        self._answers: dict[tuple[str, str], Answer] = {}
        self._latest = ""

    def answer(self, host: str, path: str, answer: Answer) -> None:
        """この URL への返事を決める。`path` に ? から後ろも書くと、それも一致したときだけの返事になる。"""
        self._answers[host, path] = answer

    def publish(self, version: str, files: Mapping[str, bytes], *, latest: bool = True) -> dict[str, str]:
        """リリースを公開する。本物と同じく、releases/ の URL から転送されて、署名の付いた長い URL に着く。

        返すのは、ファイルの名前 → 転送の先にある本当の置き場所。`CompanyProxy.on_download` にそのまま渡せる。
        """
        if latest:
            self._latest = version
        places = {}
        for name, body in files.items():
            place = f"/github-production-release-asset/1150800837/{uuid.uuid4()}"
            signed = f"{place}?{_signature(name)}"
            moved = {"Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-cache"}
            self.answer(
                GITHUB,
                f"/{REPOSITORY}/releases/download/v{version}/{name}",
                Answer(302, {**moved, "Location": f"https://{STORAGE}{signed}"}),
            )
            self.answer(STORAGE, signed, _stored_file(name, body))
            # 署名を書き換えたり落としたりすると、本物も断る。
            self.answer(STORAGE, place, Answer(403, {"Content-Type": "application/xml"}, b"<Error>signature</Error>"))
            places[name] = STORAGE + place
        return places

    def look_up(self, scheme: str, host: str, head: _Head) -> Answer:
        """要求を記録して、返事を決める（Range は、まだ見ない）。"""
        if head.method != "GET":
            raise ValueError(f"only GET is understood here: {head.line}")
        path = head.target
        self.requests.append(SeenRequest(scheme, host, path, _without_secrets(head.headers)))
        latest = f"/{REPOSITORY}/releases/latest/download/"
        if host == GITHUB and self._latest and path.startswith(latest) and (host, path) not in self._answers:
            # その名前のファイルが無くても、まず最新の版の URL へ送る（404 は、その先で返る）。
            tagged = f"https://{GITHUB}/{REPOSITORY}/releases/download/v{self._latest}/{path.removeprefix(latest)}"
            return Answer(302, {"Content-Type": "text/html; charset=utf-8", "Location": tagged})
        without_query = self._answers.get((host, path.partition("?")[0]), NOT_FOUND)
        return self._answers.get((host, path), without_query)

    def _serve(self, connection: _Connection) -> None:
        connection.start_tls(self.ca.server_context(LOCAL_NAMES[0]))
        while (head := connection.read_head()) is not None:
            host = urlsplit(f"//{head.headers['Host']}").hostname or ""
            connection.send(_with_length(_requested_part(self.look_up("https", host, head), head.headers)))
            if not head.keeps_connection:
                return


def _signature(name: str) -> str:
    """本物の URL と同じ形の、? から後ろ。+ と %2B と %20 が混ざる（途中で書き直すと、署名が合わなくなる）。"""
    shown = f"attachment; filename={name}"
    fields = {
        "sp": "r",
        "sv": "2018-11-09",
        "sr": "b",
        "spr": "https",
        "se": quote("2030-01-01T00:00:00Z", safe=""),
        "rscd": quote(shown, safe=" ").replace(" ", "+"),
        "rsct": quote("application/octet-stream", safe=""),
        "sig": quote(base64.b64encode(b"\xfb\xef\xff" + secrets.token_bytes(29)).decode(), safe=""),
        "jwt": f"{secrets.token_urlsafe(200)}.{secrets.token_urlsafe(32)}",
        "response-content-disposition": quote(shown, safe=""),
        "response-content-type": quote("application/octet-stream", safe=""),
    }
    return "&".join(f"{key}={value}" for key, value in fields.items())


def _stored_file(name: str, body: bytes) -> Answer:
    headers = {
        "Content-Type": "application/octet-stream",
        "Content-Disposition": f"attachment; filename={name}",
        "ETag": f'"0x8{hashlib.sha256(body).hexdigest()[:14].upper()}"',
        "Last-Modified": "Thu, 23 Jul 2026 09:48:00 GMT",
        "Accept-Ranges": "bytes",
    }
    return Answer(200, headers, body)


# ---- 会社のプロキシ --------------------------------------------------------------------------------------------------


@dataclass(kw_only=True)
class _Rule:
    """会社の都合 1 つ。`left` は、あと何回効くか。`met` は、一度でも効いたか。"""

    host: str
    left: float
    met: bool = False
    answer: Answer | None = None
    hold: Wait = 0
    drop: bool = False
    reset: bool = False


@dataclass(kw_only=True)
class _ConnectRule(_Rule):
    certificate: str = "valid"
    cut_tls: str = ""


@dataclass(kw_only=True)
class _DownloadRule(_Rule):
    path: str = "/"
    resuming: bool = False
    tamper: bool = False
    drip: tuple[int, Wait] = (65536, 0)
    cut_after: int | None = None
    ignore_range: bool = False
    length_off_by: int = 0
    chunked: bool = False


class CompanyProxy(_Server):
    """TLS を会社の証明書で包み直して、中身を見るプロキシ。何も決めなければ、GitHub の返事をそのまま渡す。

    `login`: 受け付ける認証（"basic"・"digest"・"ntlm"・"negotiate"）。複数なら、その順に並べて見せる。
    `user`・`password`: basic と digest で通す人。
    `realm`: basic と digest で聞くときの名乗り。
    `windows_user`: ntlm と negotiate で、いま Windows にログオンしている人を通す（本物の NTLM）。False なら、その人は
    断って、`user` だけを通す（会社のドメインに入っていない PC から見た、会社のプロキシ）。
    `broken`: `login` のうち、見せるだけで、いつも断るもの（Kerberos の用意が無いのに Negotiate を見せる、など）。
    `after_407`: ログインの前の要求に 407 を返したあと、接続をどうするか（AFTER_407 のどれか）。
    `deaf`: 接続だけは受けて、何も読まず、何も答えない。
    """

    def __init__(
        self,
        github: FakeGitHub,
        *,
        login: str | Sequence[str] = (),
        user: str = "",
        password: str = "",
        realm: str = REALM,
        windows_user: bool = True,
        broken: Sequence[str] = (),
        after_407: str = "keep",
        deaf: bool = False,
    ) -> None:
        super().__init__(deaf=deaf)
        self.requests: list[ProxyRequest] = []
        self.logins = (login,) if isinstance(login, str) else tuple(login)
        self.account = (user, password)
        self.realm = realm
        self.windows_user = windows_user
        self.broken = tuple(broken)
        self.nonces: set[str] = set()
        if not set(self.logins) <= set(LOGINS) or after_407 not in AFTER_407:
            raise ValueError(f"unknown login or after_407: {login!r}, {after_407!r}")
        if not set(self.broken) <= set(self.logins):
            raise ValueError(f"broken must be a part of login: {broken!r}")
        if not user and (not windows_user or {"basic", "digest"} & set(self.logins)):
            raise ValueError("this login needs a user and a password")
        self._github = github
        self._after_407 = after_407
        self._connect_rules: list[_ConnectRule] = []
        self._download_rules: list[_DownloadRule] = []

    def on_connect(self, host: str = "*", *, times: float = FOREVER, **what) -> None:
        """`host` への CONNECT で起きること（"*" はどこでも）。`times` 回だけ効く。

        `answer=Answer`: つながずに、この返事をする（`block_page(403)` など）。
        `hold=秒数か合図`: 応じる前に待つ。FOREVER なら、いつまでも答えない。
        `drop=True`: 何も答えずに切る。`reset=True` も付けると、RST で切る。
        `certificate=種類`: 包み直すのに使う証明書（CERTIFICATES のどれか）。
        `cut_tls=切り方`: 応じておいて、暗号化の準備で行き先の名前が見えたところで切る（CUT_TLS のどれか）。
        """
        rule = _ConnectRule(host=host, left=times, **what)
        if rule.certificate not in CERTIFICATES or rule.cut_tls not in ("", *CUT_TLS):
            raise ValueError(f"unknown certificate or cut_tls: {rule.certificate!r}, {rule.cut_tls!r}")
        self._connect_rules.append(rule)

    def on_download(self, where: str = "*", *, times: float = FOREVER, **what) -> None:
        """`where`（"名前" か "名前/パスの始まり"。"*" は全部）から来る返事に起きること。`times` 回だけ効く。

        合うものが複数あれば、先に書いたものから使い、使い切ったら次のものになる。1 回に効くのは 1 つなので、重ねたい
        ことは 1 度に書く（`cut_after=1000, ignore_range=True`）。`answer`・`hold`・`drop` のほかは、本文のある返事に
        だけ効く（転送の返事は素通りさせ、回数にも数えない）。

        `answer=Answer`: 代わりに、この返事をする（`block_page()` など）。
        `hold=秒数か合図`: 返事の最初の 1 バイトまで黙る（ウイルス検査）。FOREVER なら、いつまでも。
        `drop=True`: 何も答えずに切る。
        `cut_after=バイト数`: 本文をそこまで渡して切る。本文がそれより短ければ、切らない。
        `reset=True`: 切るときに RST を送る。相手がまだ読んでいない分は、消えることがある。
        `tamper=True`: 本文を、同じ大きさの別物にすり替える。
        `drip=(バイト数, 秒数か合図)`: 少しずつ、間を空けて渡す。FOREVER なら、最初の 1 切れのあと、黙り込む。
        `resuming=True`: ほかに書いたことが、続きだけを頼まれたときにだけ効く。
        `ignore_range=True`: 続きだけを頼まれても、最初から全部を返す。
        `length_off_by=バイト数`: Content-Length を、本当の長さからこれだけずらす。渡し終えたら切る。
        `chunked=True`: Content-Length を消して、chunked で渡す。
        """
        host, _, path = where.partition("/")
        self._download_rules.append(_DownloadRule(host=host, path=f"/{path}", left=times, **what))

    def unmet(self) -> list[str]:
        """決めておいたのに、一度も起きなかったこと。残っているなら、そのテストは、言っているほどには確かめていない。"""
        return [str(rule) for rule in (*self._connect_rules, *self._download_rules) if not rule.met]

    def _serve(self, connection: _Connection) -> None:
        login = _Login(self)
        while (head := connection.read_head()) is not None:
            if head.target.startswith("/"):
                # プロキシへの頼み方ではない。開いたポートを、この PC のほかのプログラムが覗きに来ることがある（実際に
                # あった）。アプリがしたことに数えると、関係のないテストが、たまに落ちる。
                return
            offers = login.check(head)
            if offers:
                self._record(connection, head, login, 407)
                first = not head.credentials()[0]
                closing = {"Connection": "close"} if first and self._after_407 == "close" else {}
                page = html_page(407, "プロキシのログインが必要です", {"Proxy-Authenticate": offers, **closing})
                connection.send(_with_length(page))
                if first and self._after_407 != "keep":
                    connection.hang_up()
            elif head.method == "CONNECT":
                self._connect(connection, head, login)
            else:
                self._record(connection, head, login, 200)
                url = urlsplit(head.target)
                path = url.path + (f"?{url.query}" if url.query else "")
                self._forward(connection, url.scheme, url.hostname or "", replace(head, target=path))

    def _record(self, connection: _Connection, head: _Head, login: _Login, status: int) -> None:
        name = LOGINS.get(head.credentials()[0], "")
        self.requests.append(ProxyRequest(head.line, name, login.user, status, connection.number))

    def _connect(self, connection: _Connection, head: _Head, login: _Login) -> None:
        host = head.target.rpartition(":")[0]
        rule = _use_up(self._lock, self._connect_rules, lambda rule: rule.host in ("*", host))
        rule = rule or _ConnectRule(host=host, left=1)
        silent = rule.drop or rule.hold == FOREVER
        self._record(connection, head, login, 0 if silent else rule.answer.status if rule.answer else 200)
        self._hold(rule.hold)
        if rule.drop:
            connection.hang_up(rule.reset)
        if rule.answer is not None:
            connection.send(_with_length(rule.answer))
            return
        context = self._github.ca.server_context(host, rule.certificate)
        connection.send(b"HTTP/1.1 200 Connection established\r\n\r\n")
        if rule.cut_tls:
            connection.read_some()
            if rule.cut_tls == "alert":
                # 「その名前は知らない」（unrecognized_name）。
                connection.send(bytes([21, 3, 3, 0, 2, 2, 112]))
            connection.hang_up(rule.cut_tls == "reset")
        connection.start_tls(context)
        while (inner := connection.read_head()) is not None:
            self._forward(connection, "https", host, inner)
        raise _Finished()

    def _forward(self, connection: _Connection, scheme: str, host: str, head: _Head) -> None:
        """GitHub の返事を、会社の都合で変えて渡す。"""
        answer = self._github.look_up(scheme, host, head)

        def fits(rule: _DownloadRule) -> bool:
            here = rule.host in ("*", host) and head.target.startswith(rule.path)
            here = here and (not rule.resuming or "Range" in head.headers)
            return here and bool(answer.body or rule.answer or rule.hold or rule.drop)

        rule = _use_up(self._lock, self._download_rules, fits) or _DownloadRule(host=host, left=1)
        self._hold(rule.hold)
        if rule.drop:
            connection.hang_up(rule.reset)
        answer = rule.answer or (answer if rule.ignore_range else _requested_part(answer, head.headers))
        body = memoryview(answer.body.translate(_OTHER_BYTES) if rule.tamper else answer.body)
        length = "Transfer-Encoding: chunked" if rule.chunked else f"Content-Length: {len(body) + rule.length_off_by}"
        connection.send(_first_lines(answer, length))
        cut = rule.cut_after is not None and rule.cut_after < len(body)
        body = body[: rule.cut_after] if cut else body
        size, pause = rule.drip
        for start in range(0, len(body), size):
            piece = body[start : start + size]
            connection.send(b"%x\r\n%b\r\n" % (len(piece), piece) if rule.chunked else piece)
            self._hold(pause)
        if cut or rule.length_off_by:
            connection.hang_up(rule.reset)
        if rule.chunked:
            connection.send(b"0\r\n\r\n")
        if not head.keeps_connection:
            raise _Finished()


# 同じ大きさの別物を作るための、1 バイトずつの置き換え表。
_OTHER_BYTES = bytes(value ^ 0xFF for value in range(256))


def _use_up(lock: threading.Lock, rules: list, fits: Callable) -> Any:
    """いま効くものを 1 つ選んで、残りの回数を減らす。無ければ None。"""
    with lock:
        rule = next((rule for rule in rules if rule.left > 0 and fits(rule)), None)
        if rule is not None:
            rule.left -= 1
            rule.met = True
        return rule


# ---- プロキシのログイン ----------------------------------------------------------------------------------------------


class _Refused(Exception):
    """この人は通せない。"""


class _WindowsUser:
    """いま Windows にログオンしている人だけを通す、NTLM・Negotiate のサーバー側。確かめるのは Windows 自身。"""

    def __init__(self, package: str) -> None:
        self.user = ""  # 通したら、その人の名前が入る
        self._server = sspi.ServerAuth(package)

    def step(self, token: bytes) -> bytes:
        """相手から来たものを受け取り、次に渡すものを返す。"""
        try:
            _status, answer = self._server.authorize(token)
        except pywintypes.error as error:
            raise _Refused() from error
        if self._server.authenticated:
            self.user = self._server.ctxt.QueryContextAttributes(sspicon.SECPKG_ATTR_NAMES)
        return answer[0].Buffer


class _OneAccount:
    """決めた 1 人だけを通す、NTLM のサーバー側（MS-NLMP の NTLMv2 の計算を、自分でする）。

    Windows が確かめられるのは、この PC にあるアカウントだけ。「ログオンしている人では断られて、会社のユーザー名と
    パスワードを入れてもらう」場面は、これが無いと作れない。
    """

    def __init__(self, user: str, password: str) -> None:
        self.user = ""
        self._account = (user, password)
        self._nonce = b""

    def step(self, token: bytes) -> bytes:
        if not token.startswith(b"NTLMSSP\0"):
            raise ValueError("only plain NTLM messages are understood here")
        kind, flags = struct.unpack_from("<8xII", token)
        if kind == 1:
            return self._challenge(flags)
        if not self._nonce:
            raise _Refused()  # 別の接続で始めたやり取りの続き

        def part(at: int) -> bytes:
            size, _room, start = struct.unpack_from("<HHI", token, at)
            return token[start : start + size]

        response, domain, user = part(20), part(28).decode("utf-16-le"), part(36).decode("utf-16-le")
        expected_user, password = self._account
        key = hmac.digest(_md4(password.encode("utf-16-le")), (user.upper() + domain).encode("utf-16-le"), "md5")
        proof = hmac.digest(key, self._nonce + response[16:], "md5")
        names = (user.lower(), f"{domain}\\{user}".lower())
        if not hmac.compare_digest(proof, response[:16]) or expected_user.lower() not in names:
            raise _Refused()
        self.user = user
        return b""

    def _challenge(self, offered: int) -> bytes:
        """2 通目（こちらの名前と、毎回変わる数）。相手が出してきた約束ごとのうち、NTLMv2 で使うものだけを受ける。"""
        self._nonce = secrets.token_bytes(8)
        name = "KAISHA".encode("utf-16-le")
        about = b"".join(struct.pack("<HH", kind, len(name)) + name for kind in (2, 1)) + bytes(4)
        flags = offered & 0xE2088205 | 0x00810000
        places = (len(name), len(name), 56, flags, self._nonce, len(about), len(about), 56 + len(name), b"\x0a")
        return struct.pack("<8sIHHII8s8xHHI8s", b"NTLMSSP\0", 2, *places) + name + about


def _md4(data: bytes) -> bytes:
    """NTLM のパスワードの鍵に要る。いまの OpenSSL では hashlib から使えないので、Windows に計算させる。"""
    digest = ctypes.create_string_buffer(16)
    algorithm = ctypes.c_void_p(0x11)  # bcrypt.h の BCRYPT_MD4_ALG_HANDLE
    status = ctypes.windll.bcrypt.BCryptHash(algorithm, None, 0, data, len(data), digest, len(digest))
    if status:
        raise OSError(f"BCryptHash failed: {status & 0xFFFFFFFF:#x}")
    return digest.raw


class _Login:
    """1 本の接続の上でのログイン。NTLM と Negotiate は、要求ではなく接続を通すので、接続ごとに覚えておく。"""

    def __init__(self, proxy: CompanyProxy) -> None:
        self.user = ""
        self._proxy = proxy
        self._passed = False
        self._handshake: _WindowsUser | _OneAccount | None = None

    def check(self, head: _Head) -> list[str]:
        """通してよければ空。だめなら、Proxy-Authenticate に並べるもの。"""
        scheme, token = head.credentials()
        if not self._proxy.logins or (self._passed and not scheme):
            return []
        self.user = ""
        self._passed = False
        with contextlib.suppress(_Refused):
            if scheme in self._proxy.logins and scheme not in self._proxy.broken:
                if scheme in ("ntlm", "negotiate"):
                    return self._windows(scheme, token)
                self._basic(token) if scheme == "basic" else self._digest(head, token)
                return []
        return [self._offer(name) for name in self._proxy.logins]

    def _offer(self, scheme: str) -> str:
        if scheme == "basic":
            return f'Basic realm="{self._proxy.realm}"'
        if scheme == "digest":
            nonce = secrets.token_hex(16)
            self._proxy.nonces.add(nonce)
            return f'Digest realm="{self._proxy.realm}", nonce="{nonce}", qop="auth", algorithm=MD5'
        return LOGINS[scheme]

    def _basic(self, token: str) -> None:
        sent = base64.b64decode(token)
        try:
            text = sent.decode("utf-8")
        except UnicodeDecodeError:
            text = sent.decode("mbcs", "replace")  # WinHTTP は、その PC の文字コードで送ってくる
        self.user, _, password = text.partition(":")
        if (self.user, password) != self._proxy.account:
            raise _Refused()

    def _digest(self, head: _Head, token: str) -> None:
        """パスワードそのものは送られてこない。同じ計算（RFC 7616）をして、答えを比べる。"""
        sent = parse_keqv_list(parse_http_list(token))
        self.user = sent["username"]
        user, password = self._proxy.account

        def md5(*parts: str) -> str:
            return hashlib.md5(":".join(parts).encode()).hexdigest()

        secret, request = md5(user, self._proxy.realm, password), md5(head.method, sent["uri"])
        expected = md5(secret, sent["nonce"], sent["nc"], sent["cnonce"], sent["qop"], request)
        if sent["response"] != expected or sent["uri"] != head.target or sent["nonce"] not in self._proxy.nonces:
            raise _Refused()

    def _windows(self, scheme: str, token: str) -> list[str]:
        """やり取りを 1 歩進める。まだ続きがあれば、相手に渡すものを返す。"""
        if self._handshake is None:
            by_windows = self._proxy.windows_user
            self._handshake = _WindowsUser(LOGINS[scheme]) if by_windows else _OneAccount(*self._proxy.account)
        handshake = self._handshake
        try:
            answer = handshake.step(base64.b64decode(token))
        except _Refused:
            self._handshake = None  # 次は、最初からやり直させる
            raise
        if not handshake.user:
            return [f"{LOGINS[scheme]} {base64.b64encode(answer).decode()}"]
        self._handshake = None
        self._passed = True
        self.user = handshake.user
        return []


# ---- プロキシの自動設定 ----------------------------------------------------------------------------------------------


def pac_script(route: str) -> str:
    """どの URL にも同じ道を答えるスクリプト。`route` は "PROXY 127.0.0.1:8080; DIRECT" のような並び。"""
    return f'function FindProxyForURL(url, host) {{ return "{route}"; }}\n'


class PacServer(_Server):
    """自動構成スクリプト（PAC）を配る Web サーバー。`script` は、途中で差し替えてよい。"""

    def __init__(self, script: str, *, deaf: bool = False) -> None:
        super().__init__(deaf=deaf)
        self.script = script
        self.requests: list[SeenRequest] = []
        # Windows は、同じ URL のスクリプトをしばらく覚えている。ポートがたまたま同じでも、前のものを使わせない。
        self._path = f"/{uuid.uuid4().hex}/proxy.pac"

    @property
    def url(self) -> str:
        return f"http://{self.address}{self._path}"

    def _serve(self, connection: _Connection) -> None:
        while (head := connection.read_head()) is not None:
            self.requests.append(SeenRequest("http", self.address, head.target, _without_secrets(head.headers)))
            script = Answer(200, {"Content-Type": "application/x-ns-proxy-autoconfig"}, self.script.encode())
            connection.send(_with_length(script if head.target == self._path else NOT_FOUND))
            if not head.keeps_connection:
                return


@contextlib.contextmanager
def dead_address() -> Iterator[str]:
    """だれも聞いていないアドレス（電源の入っていないプロキシ）。使っているあいだ、ほかに取られないよう押さえておく。"""
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        yield f"127.0.0.1:{sock.getsockname()[1]}"
