"""依存のロック（ハッシュつき）を作り直す。

    python tools/lock.py              # 直接の依存（requirements.txt）を直したあと
    python tools/lock.py --upgrade    # 間接の依存も、入る中でいちばん新しい版に上げる

requirements.txt（手で直す・Dependabot が直す）から requirements.lock を作る。ロックには間接の依存まで全部の版と
sha256 が入り、CI とリリースのビルドは `pip install --require-hashes -r requirements.lock` でこれだけを入れる。
「コードを 1 行も触っていないのに、ビルドした日によって中身の違うインストーラーができる」のを防ぐため。

--upgrade を付けなければ、もうロックにある版とハッシュはそのまま残る（uv が前の出力を読む）。だから CI の Format が
毎回作り直しても、直接の依存を変えていなければ差分は出ない。

アプリのロックは Windows のものとして解決する（--python-platform windows）。こうすると、どこで作っても同じ中身になり、
CI の Linux の runner でも、pywin32 のような Windows だけの依存まで脆弱性を調べられる（tools/audit.py）。
"""

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PYTHON_VERSION = (ROOT / ".python-version").read_text(encoding="utf-8").strip()

# (元のファイル, ロック, 解決のしかた)
LOCKS = [
    ("requirements.txt", "requirements.lock", ["--python-platform", "windows"]),
    # 道具は、CI の Linux と手元の Windows の両方で入れる。
    ("tools/requirements.txt", "tools/requirements.lock", ["--universal"]),
]


def uv_command() -> list[str]:
    """uv の呼び方。いまの Python に入っていればそれを、無ければ PATH にあるものを使う。"""
    if subprocess.run([sys.executable, "-m", "uv", "--version"], capture_output=True).returncode == 0:
        return [sys.executable, "-m", "uv"]
    found = shutil.which("uv")
    if found:
        return [found]
    raise SystemExit("uv is not installed (pip install -r tools/requirements.txt)")


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Regenerate the hash-locked requirements.")
    parser.add_argument(
        "--upgrade", action="store_true", help="also move transitive dependencies to their newest versions"
    )
    args = parser.parse_args(argv)
    uv = uv_command()
    for source, lock, how in LOCKS:
        command = [*uv, "pip", "compile", source, "--quiet", "--output-file", lock, "--generate-hashes"]
        command += ["--python-version", PYTHON_VERSION, *how, "--custom-compile-command", "python tools/lock.py"]
        if args.upgrade:
            command.append("--upgrade")
        subprocess.run(command, cwd=ROOT, check=True)
        # uv は Windows では CRLF で書くことがある。どこで作っても同じバイトにする。
        path = ROOT / lock
        path.write_bytes(path.read_bytes().replace(b"\r\n", b"\n"))
        print(f"{lock}: written from {source}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
