"""配布物（GitHub Release に置くもの）の名前と、更新の情報（update.json）の中身の約束。

アプリの更新（app/updates.py）が「何を読んで、どう確かめるか」と、リリースを作る側（tools/release.py・
.github/workflows/release.yml）が「何を置くか」が、同じこの約束を使う。別々に書くと、片方だけ変わったときに、配った先の
更新が黙って止まる。

更新の情報は、署名を確かめてから（app/update_signature.py）ここで読む。

標準ライブラリだけで動くこと（リリースの workflow が、PySide6 の無い runner で読み込む）。
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
from pathlib import Path
from typing import NamedTuple

MANIFEST_NAME = "update.json"
# これより大きな更新の情報は、読まずに捨てる（リリースノートを入れても、ふつうは数十 KB）。
MANIFEST_LIMIT = 1024 * 1024
_SCHEMA = 1
_PRODUCT = "RakuPrint"
# re.ASCII と同じ意味になるよう、数字は [0-9] と書く（\d は「٣」のような、ほかの文字の数字も通す）。
_VERSION = re.compile(r"[0-9]{1,5}\.[0-9]{1,5}\.[0-9]{1,5}")
_SHA256 = re.compile(r"[0-9a-f]{64}")
_LARGEST_INSTALLER = 2 * 1024**3


class ManifestProblem(Exception):
    """更新の情報の中身が、約束と違う。"""


class Update(NamedTuple):
    """配布されている版。"""

    version: str
    published_at: str
    notes: str
    size: int
    sha256: str

    @property
    def installer(self) -> str:
        return installer_name(self.version)


def installer_name(version: str) -> str:
    """その版のインストーラーのファイル名（installer.iss の OutputBaseFilename と同じ）。"""
    return f"RakuPrint_Setup_{version}.exe"


def parse_version(text: str) -> tuple[int, ...]:
    """`v0.3.4` のような版を、比べられる数の組にする。"""
    parts = re.findall(r"\d+", text)
    if not parts:
        return (0,)
    return tuple(int(p) for p in parts)


def is_newer(version: str, current: str) -> bool:
    return parse_version(version) > parse_version(current)


def write_manifest(update: Update, commit: str) -> bytes:
    """更新の情報を作る（リリースを作る側）。"""
    content = {
        "schema": _SCHEMA,
        "product": _PRODUCT,
        "version": update.version,
        "published_at": update.published_at,
        "commit": commit,
        "notes": update.notes,
        "installer": {"name": update.installer, "size": update.size, "sha256": update.sha256},
    }
    return json.dumps(content, ensure_ascii=False, indent=1).encode("utf-8")


def read_manifest(payload: bytes) -> Update:
    """署名を確かめたあとの更新の情報を読む。約束と 1 つでも違えば ManifestProblem。"""
    try:
        content = json.loads(payload)
        installer = content["installer"]
        update = Update(
            version=content["version"],
            published_at=content["published_at"],
            notes=content["notes"],
            size=installer["size"],
            sha256=installer["sha256"],
        )
        if (content["schema"], content["product"]) != (_SCHEMA, _PRODUCT):
            raise ManifestProblem(f"made for something else ({content['product']!r}, schema {content['schema']!r})")
        if not all(isinstance(text, str) for text in (update.version, update.published_at, update.notes)):
            raise ManifestProblem("a text is not a text")
        if dt.datetime.fromisoformat(update.published_at).tzinfo is None:
            raise ManifestProblem(f"strange time {update.published_at!r}")
        if not _VERSION.fullmatch(update.version):
            raise ManifestProblem(f"strange version {update.version!r}")
        if installer["name"] != update.installer:
            raise ManifestProblem(f"strange installer name {installer['name']!r}")
        if type(update.size) is not int or not 0 < update.size <= _LARGEST_INSTALLER:
            raise ManifestProblem(f"strange size {update.size!r}")
        if not isinstance(update.sha256, str) or not _SHA256.fullmatch(update.sha256):
            raise ManifestProblem("strange checksum")
    except (ValueError, KeyError, TypeError, RecursionError) as error:
        raise ManifestProblem(f"cannot be read ({type(error).__name__}: {error})") from error
    return update


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest().lower()
