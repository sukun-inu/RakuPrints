"""更新を探し、本物だと確かめて、手元に置くまで（画面なし）。

画面（知らせ・進み具合・確認）は controller/update_manager.py。会社のネットワークの点検（`RakuPrint.exe
--check-update`、app/update_check.py）は、画面なしで、ここと同じ道を通る。

**確かめる順番。** 更新の情報（update.json）の署名 → 前に見たものより古くないこと → インストーラーの大きさと
SHA-256 が、署名された情報のとおりであること。どれか 1 つでも違えば、そこで止める。「それでも続けますか」とは聞かない。
聞かれても判断できる人はいないし、止まるはずのないところで止まったのなら、入れてはいけない。
"""

from __future__ import annotations

import contextlib
import errno
import os
import re
import shutil
import time
import uuid
import winreg
from pathlib import Path
from typing import BinaryIO, Callable, Iterator, NamedTuple, Protocol
from urllib.parse import urlsplit

from app.net.client import Client, is_address
from app.update_assets import (
    MANIFEST_LIMIT,
    MANIFEST_NAME,
    ManifestProblem,
    Update,
    is_newer,
    read_manifest,
    sha256_file,
)
from app.update_keys import PUBLIC_KEYS
from app.update_problem import UpdateProblem
from app.update_signature import SignatureProblem, open_sealed
from app.version import __version__

REPOSITORY = "https://github.com/sukun-inu/RakuPrints"
# 利用者がブラウザーで開くページ。
DOWNLOAD_PAGE = f"{REPOSITORY}/releases/latest"
# 会社が決めておくところ（HKEY_LOCAL_MACHINE の中）。書き方は docs/COMPANY.ja.md。
POLICY_KEY = r"Software\Policies\RakuPrint"
# インストーラーを置いたあとに、これだけは空いていること（Windows も、ほかのアプリも、空きが無いと動かなくなる）。
SPARE_BYTES = 200 * 1024 * 1024
# ウイルス対策のソフトが、届いたばかりの exe を調べ終わるまで待つ長さ。
SCAN_SECONDS = 10.0
# 「ディスクがいっぱい」（ERROR_HANDLE_DISK_FULL・ERROR_DISK_FULL・ERROR_DISK_QUOTA_EXCEEDED）。
_DISK_FULL = (39, 112, 1295)

Progress = Callable[[int], None]


def release_page(version: str) -> str:
    """その版のページ（利用者がブラウザーで開く）。"""
    return f"{REPOSITORY}/releases/tag/v{version}"


class Policy(NamedTuple):
    """会社が、パソコンごとに決めておけること。"""

    # 更新の置き場。空なら GitHub。
    source: str = ""
    # False なら、確かめも、知らせもしない（会社が自分で配る）。
    check: bool = True
    # このアプリだけが使うプロキシ。
    proxy: str = ""


def policy() -> Policy:
    """見るのは、このパソコンの管理者だけが書ける場所。

    利用者の権限で動く悪いプログラムに、置き場を変えさせない（変えられても偽物は入らないが、更新を止めることはできて
    しまう）。
    """
    values = {}
    access = winreg.KEY_READ | winreg.KEY_WOW64_64KEY
    with (
        contextlib.suppress(OSError),
        winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, POLICY_KEY, access=access) as key,
    ):
        for name in ("UpdateSource", "UpdateCheck", "Proxy"):
            with contextlib.suppress(OSError):
                # 数で書いても、文字で書いてもよい。
                values[name] = str(winreg.QueryValueEx(key, name)[0]).strip()
    # 番地に書いた名前とパスワード（https://taro:password@server）は、使われない。人に渡す記録にも出さない。
    source = re.sub(r"(?i)^(https?://)[^/]*@", r"\1", values.get("UpdateSource", ""))
    return Policy(source, values.get("UpdateCheck") != "0", values.get("Proxy", ""))


class Source(Protocol):
    """更新の置き場。どこに置いてあっても、中身は署名で確かめるので、置き場そのものは信用しない。"""

    # 置き場の番地（担当者に見せる記録に書く）。
    place: str
    # 会社の担当者が、中身を入れ替えているところか。
    kept_by_company: bool

    def manifest(self, client: Client) -> bytes: ...

    def installer(self, client: Client, update: Update, file: BinaryIO, progress: Progress) -> None: ...


class GitHubSource:
    """いつもの置き場。API（api.github.com）は使わない。

    API には、1 つのグローバル IP アドレスにつき 1 時間 60 回までという決まりがある。会社では、全員が同じアドレスから
    出ていくので、ほかの人の分で使い切られていることがある。
    """

    place = REPOSITORY
    kept_by_company = False

    def manifest(self, client: Client) -> bytes:
        return client.fetch(f"{REPOSITORY}/releases/latest/download/{MANIFEST_NAME}", MANIFEST_LIMIT)

    def installer(self, client: Client, update: Update, file: BinaryIO, progress: Progress) -> None:
        # 番地は、署名された版から自分で組み立てる。番地を教わって、そこから落とすことはしない。
        url = f"{REPOSITORY}/releases/download/v{update.version}/{update.installer}"
        client.download(url, file, update.size, progress)


class WebSource:
    """社内のウェブサーバー。1 つの場所に、update.json とインストーラーが並べて置いてある。"""

    kept_by_company = True

    def __init__(self, address: str) -> None:
        self.place = address.rstrip("/")

    def manifest(self, client: Client) -> bytes:
        return client.fetch(f"{self.place}/{MANIFEST_NAME}", MANIFEST_LIMIT)

    def installer(self, client: Client, update: Update, file: BinaryIO, progress: Progress) -> None:
        client.download(f"{self.place}/{update.installer}", file, update.size, progress)


class FolderSource:
    """社内の共有フォルダー。中身の並びは WebSource と同じ。"""

    kept_by_company = True

    def __init__(self, folder: str) -> None:
        self.place = folder

    def manifest(self, client: Client) -> bytes:
        with self._reading(), self._open(MANIFEST_NAME) as file:
            return file.read(MANIFEST_LIMIT + 1)

    def installer(self, client: Client, update: Update, file: BinaryIO, progress: Progress) -> None:
        done = 0
        with self._reading():
            source = self._open(update.installer)
        with source:
            while True:
                client.stop_if_cancelled()
                # 書くほうの失敗（ディスクがいっぱい）と取り違えないよう、読むところだけを包む。
                with self._reading():
                    chunk = source.read(256 * 1024)
                if not chunk:
                    return
                done += len(chunk)
                if done > update.size:
                    # 終わりの無いファイルで、ディスクをいっぱいにさせない。
                    what = f"{update.installer}: more than {update.size} bytes"
                    raise UpdateProblem("damaged", what, host=self.place)
                file.write(chunk)
                progress(done)

    def _open(self, name: str) -> BinaryIO:
        return (Path(self.place) / name).open("rb")

    @contextlib.contextmanager
    def _reading(self) -> Iterator[None]:
        try:
            yield
        except OSError as error:
            raise UpdateProblem("source", str(error), host=self.place) from error


def _names_a_server(address: str) -> bool:
    """https の番地に、つなげるサーバーの名前があるか。IP アドレスのサーバーには、app/net/client.py がつながない。"""
    try:
        parts = urlsplit(address)
        return parts.port != 0 and bool(re.fullmatch(r"[\w.-]+", parts.hostname)) and not is_address(parts.hostname)
    except (TypeError, ValueError):
        return False


def source_at(place: str) -> Source:
    if place.lower().startswith("https://") and _names_a_server(place):
        return WebSource(place)
    if re.match(r"\\\\[^\\]|[A-Za-z]:\\", place):
        return FolderSource(place)
    # 書き間違いを「社内のネットワークにつながっていない」と取り違えさせない。
    forms = r"https://server/folder (a name, not an IP address), \\server\folder or D:\folder"
    what = f"UpdateSource is {place!r}, but it has to be like {forms}"
    raise UpdateProblem("source", what, host=place)


def current_source() -> Source:
    """会社が置き場を決めていれば、そこ。決めていなければ GitHub。"""
    place = policy().source
    return source_at(place) if place else GitHubSource()


def published_update(source: Source, client: Client, seen: str = __version__) -> Update:
    """置き場にある、いちばん新しい版（いまの版と同じこともある）。本物だと確かめてから返す。

    `seen` は、このパソコンがこれまでに見た、いちばん新しい版。それより古い情報は、本物の署名が付いていても使わず、
    「確かめられなかった」に数える。「新しい版は無い」と読むと、古い情報を返し続けるところ（中身を入れ替えていない社内の
    置き場や、通信を書き換える相手）の前で、直した穴が開いたままの版を、安心して使い続けることになる。
    """
    try:
        update = read_manifest(open_sealed(source.manifest(client), PUBLIC_KEYS))
    except SignatureProblem as error:
        raise UpdateProblem(
            "untrusted", "\n".join([*client.journal, f"{MANIFEST_NAME}: {error}"]), host=source.place
        ) from error
    except ManifestProblem as error:
        raise UpdateProblem(
            "unexpected", "\n".join([*client.journal, f"{MANIFEST_NAME}: {error}"]), host=source.place
        ) from error
    if is_newer(seen, update.version):
        what = f"{MANIFEST_NAME}: {update.version} ({update.published_at}), but {seen} was already seen"
        raise UpdateProblem("outdated", "\n".join([*client.journal, what]), host=source.place)
    return update


def download(update: Update, source: Source, client: Client, folder: Path, progress: Progress) -> Path:
    """インストーラーを `folder` に置いて、その場所を返す。署名された情報と 1 バイトでも違えば、置かない。"""
    target = folder / update.version / update.installer
    with contextlib.suppress(OSError):
        if sha256_file(target) == update.sha256:
            # 前に落として、入れなかったもの。
            progress(update.size)
            return target
    clear(folder)
    # アプリを 2 つ開いていると、同時に落とすことがある。相手の途中のファイルには、書かない。
    part = target.with_name(f"{target.name}.{uuid.uuid4().hex[:8]}.part")
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        free = shutil.disk_usage(target.parent).free
        if free < update.size + SPARE_BYTES:
            raise UpdateProblem("disk", f"{free} bytes free, {update.size + SPARE_BYTES} needed")
        for _attempt in range(2):
            with part.open("wb") as file:
                source.installer(client, update, file, progress)
            if _put_in_place(part, target, update, client):
                return target
            # 途中のプロキシが、壊れた控えを返すことがある。はじめから 1 回だけ、やり直す。
            client.journal.append(f"{update.installer}: the content does not match the signed information")
    except OSError as error:
        # いっぱいのディスクに、使えない途中のものを残さない。
        with contextlib.suppress(OSError):
            part.unlink()
        full = error.errno == errno.ENOSPC or error.winerror in _DISK_FULL
        # いっぱいでもないのに書けない・消えた・開けないのは、このパソコンの中の何かが止めている。
        raise UpdateProblem("disk" if full else "blocked_here", str(error)) from error
    clear(folder)
    raise UpdateProblem("damaged", "\n".join(client.journal), host=source.place)


def _put_in_place(part: Path, target: Path, update: Update, client: Client) -> bool:
    """中身を確かめて、使う名前にする。署名された情報と違えば、何もしないで False。"""
    deadline = time.monotonic() + SCAN_SECONDS
    while True:
        try:
            if part.stat().st_size != update.size or sha256_file(part) != update.sha256:
                return False
            os.replace(part, target)
            return True
        except PermissionError:
            # 届いたばかりの exe は、ウイルス対策のソフトが調べ終わるまで、開けないことがある。
            if time.monotonic() > deadline:
                raise
        client.stop_if_cancelled()
        time.sleep(0.1)


def clear(folder: Path) -> None:
    """落としたものを片づける。使用中で消せないものは、次の機会に消す。"""
    shutil.rmtree(folder, ignore_errors=True)
