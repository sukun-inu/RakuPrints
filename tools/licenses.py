"""配るアプリの中身が、部品の表（licenses/parts.toml）のとおりかを確かめる。

    python -m tools.licenses check dist/RakuPrint   # 表に無いファイルが混ざっていないか（scripts/build.ps1）
    python -m tools.licenses sources                # 部品のソースが、表に書いた場所にあるか（build.yml）

PyInstaller は、部品の新しい版が連れてきたものも、黙って入れる。GPL でしか使えない Qt の部品や、文を付けて渡す決まりの
ものが混ざっても、アプリはふつうに動くので、見ていないと誰も気づかない。
"""

import argparse
import http.client
import re
import sys
import urllib.error
import urllib.request
from fnmatch import fnmatchcase
from pathlib import Path

from app.licenses import Part, load

# その場所には、もう無い。ほかの理由（込んでいる・つながらない）は、待てば直ることがある。
GONE = ("HTTP 404", "HTTP 410")


def shipped(folder: Path) -> list[str]:
    """作ったアプリのファイル。版ごとのフォルダー（app-0.4.1）の名前は外しておく。"""
    names = [path.relative_to(folder).as_posix() for path in folder.rglob("*") if path.is_file()]
    return sorted(re.sub(r"^app-[\d.]+/", "", name) for name in names)


def owner(file: str, parts: list[Part]) -> str:
    """`file` の入っている部品の名前。どれでもなければ空。"""
    name, _, kind = file.partition("/")[0].partition(".")
    if name in sys.stdlib_module_names and kind in ("", "pyc", "pyd"):
        return "Python"
    return next((part.name for part in parts if any(fnmatchcase(file, pattern) for pattern in part.files)), "")


def problems(files: list[str], parts: list[Part]) -> list[str]:
    owners = {file: owner(file, parts) for file in files}
    strangers = [file for file, name in owners.items() if not name]
    absent = [part.name for part in parts if part.name not in owners.values()]
    return [
        *(
            f"{file} is in the app but not in licenses/parts.toml: whose is it, and may we give it out?"
            for file in strangers
        ),
        *(f"{name} is in licenses/parts.toml, but none of its files is in the app" for name in absent),
    ]


def trouble(url: str) -> str:
    """`url` のものを落とせるか（落とさずに聞く）。落とせるなら空、だめなら理由。"""
    request = urllib.request.Request(url, method="HEAD", headers={"User-Agent": "link-check"})
    try:
        with urllib.request.urlopen(request, timeout=30):
            return ""
    except urllib.error.HTTPError as error:
        return f"HTTP {error.code}"
    except (OSError, http.client.HTTPException) as error:
        return str(error) or type(error).__name__


def command_check(folder: Path) -> int:
    files, parts = shipped(folder), load()
    found = problems(files, parts)
    for problem in found:
        print(f"::error::{problem}")
    print(f"{len(files)} files, {len(parts)} parts, {len(found)} problems")
    return 1 if found else 0


def command_sources() -> int:
    """よその場所が込んでいるだけのときは、止めない（急いで直しを出したい日に、出せなくなる）。"""
    gone = 0
    for part in load():
        if part.source:
            url = part.link(part.version())
            reason = trouble(url)
            level = "::error::" if reason in GONE else "::warning::" if reason else ""
            print(f"{level}{url}: {reason or 'ok'}")
            gone += reason in GONE
    return 1 if gone else 0


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Compare the app that is given out with licenses/parts.toml.")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("check").add_argument("folder", type=Path)
    commands.add_parser("sources")
    args = parser.parse_args(argv)
    return command_check(args.folder) if args.command == "check" else command_sources()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
