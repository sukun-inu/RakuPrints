"""配っているアプリに入っている部品と、そのライセンス（licenses/parts.toml）。

アプリは全体で AGPL-3.0 なので、入っているものの著作権・ライセンス・ソースの場所を、使う人が見られるようにしておく。
［ライセンス］の画面（app/ui/licenses_dialog.py）のほか、部品の一覧（tools/release.py）と、ビルドの確かめ
（tools/licenses.py）も、ここから読む。公開するジョブでも動くように、標準ライブラリだけで書く。
"""

from __future__ import annotations

import importlib
import re
import sys
import tomllib
from dataclasses import dataclass
from pathlib import Path

# 固めた exe でも、RakuPrint.spec が同じ並びで入れる。
FOLDER = Path(__file__).resolve().parents[1] / "licenses"
PYTHON_TEXT = "Python/LICENSE.txt"


@dataclass(frozen=True)
class Part:
    """部品 1 つ。それぞれの意味は、表（licenses/parts.toml）のはじめに書いてある。"""

    name: str
    license: str
    copyright: str
    texts: list[str]
    files: list[str]
    version_from: str = ""
    source: str = ""
    project: str = ""
    purl: str = ""

    def version(self) -> str:
        """いま動いている部品に聞いた版。聞く先の無い部品は空。"""
        if not self.version_from:
            return ""
        module, _, name = self.version_from.partition(":")
        found = getattr(importlib.import_module(module), name)
        # OpenSSL は「OpenSSL 3.5.9 29 Sep 2026」と答える。
        return re.search(r"\d+(\.\d+)+", found() if callable(found) else found)[0]

    def link(self, version: str) -> str:
        """`version` のソースの置き場。そこまでの決まりの無い部品は、もとの場所。どちらも無ければ空。"""
        return (self.source or self.project).format(version=version, minor=version.rpartition(".")[0])


def load() -> list[Part]:
    """部品の全部。はじめの 1 つが、アプリそのもの。"""
    table = tomllib.loads((FOLDER / "parts.toml").read_text(encoding="utf-8"))
    return [Part(**entry) for entry in table["part"]]


def read_text(name: str) -> str:
    """ライセンスの文。"""
    path = FOLDER / name
    if name == PYTHON_TEXT and not path.exists():
        # ソースから動かしているとき。配るアプリには、ビルドが入れる（RakuPrint.spec）。
        path = Path(sys.base_prefix, "LICENSE.txt")
    return path.read_text(encoding="utf-8")
