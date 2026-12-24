"""もう配ったアプリ（v0.3.3 まで）が、リリースをどう読むか。

配ったものは直せない。古いアプリが「見つけて、落として、確かめて、入れる」まで進める形で置かないと、新しい版は、古い版の
人に届かない。だから、リリースを作る側（tools/release.py）が、毎回ここで、古いアプリと同じ読み方で確かめる。

新しいアプリの読み方は app/update_assets.py にある（こちらに合わせる必要はない）。
"""

from __future__ import annotations

from typing import Iterable


def pick_installer(assets: Iterable[dict]) -> str:
    """リリースに付いたファイルから選ぶインストーラーの名前。無ければ空。"""
    names = [str(item.get("name") or "") for item in assets]
    programs = [name for name in names if name.lower().endswith(".exe")]
    return next((name for name in programs if "setup" in name.lower()), programs[0] if programs else "")


def pick_checksums(assets: Iterable[dict]) -> str:
    """リリースに付いたファイルから選ぶチェックサムの一覧の名前。無ければ空。

    名前に SHA256 を含む **最初の** ものを取る。だから、一覧のほかに SHA256 を名前に含むものを置いてはいけない。
    """
    names = [str(item.get("name") or "") for item in assets]
    return next((name for name in names if "SHA256" in name.upper() or name.upper() == "CHECKSUMS.TXT"), "")


def accepts(checksums: bytes, file_name: str, sha256: str) -> bool:
    """v0.3.1〜v0.3.3 が、チェックサムの一覧と比べて、そのインストーラーを受け入れるか。

    先頭に BOM があると、BOM をハッシュの一部として読み、正しいものを「改ざんの疑い」で止める（v0.3.2 のリリースで
    起きた。PowerShell の `Out-File -Encoding utf8` が付けていた）。
    """
    for line in checksums.decode("utf-8").splitlines():
        parts = line.strip().split()
        if len(parts) >= 2 and parts[1].lower().lstrip("*") == file_name.lower():
            return parts[0].lower() == sha256
    return False
