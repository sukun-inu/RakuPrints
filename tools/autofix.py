"""整形とロックの直しを、CI がブランチに積む（.github/workflows/format.yml）。

    python -m tools.autofix keep <code か lock> <置き場>    # いまの差分をファイルに取っておく。差分があれば 1 で終わる
    python -m tools.autofix push <置き場>                   # 確かめてから、commit して push する

**積む側は、差分を信じない。** 差分を作るのは、外から取ってきた部品（black と uv）で、積むジョブは、リポジトリに
書き込める。部品が乗っ取られたとき、「整形しただけ」に見える commit に、好きなコードを混ぜられないように、積む前に
確かめる:

- `code`  もうある .py だけ。整形の前と後で、プログラムとして同じ
- `lock`  ロックだけ。どの行も「名前==版」と sha256 と注釈（別の置き場から取ってこさせる行は、通さない）

それぞれの差分が、本当にそのジョブの作ったものかは、ジョブの出力の SHA-256 と比べる。成果物は、同じ run のほかのジョブ
からも差し替えられるが、ジョブの出力は、そのジョブにしか書けない。
"""

import argparse
import ast
import hashlib
import json
import os
import re
import subprocess
import sys
from pathlib import Path

from tools.lock import LOCKS, ROOT

LOCK_FILES = {lock for _source, lock, _how in LOCKS}
_CONDITION = r"[a-z_]+ [!<>=]+ '[\w.]+'"
LOCK_LINE = re.compile(
    r"(?: *#.*"
    rf"|[a-z0-9][a-z0-9._-]*==[0-9][0-9a-z.+!]*(?: ; {_CONDITION}(?: (?:and|or) {_CONDITION})*)? \\"
    r"|    --hash=sha256:[0-9a-f]{64}(?: \\)?"
    r")?"
)
SUBJECT = "ci(autofix): 整形とロックを CI が作り直したものに揃える"


def git(*args: str) -> bytes:
    return subprocess.run(["git", *args], cwd=ROOT, check=True, stdout=subprocess.PIPE).stdout


def patch_name(kind: str) -> str:
    return f"{kind}.patch"


# --- 差分を作る側 -----------------------------------------------------------------------------------------------------


def keep(kind: str, folder: Path, env: dict[str, str]) -> int:
    """いまの差分を取っておく。新しくできたファイルも入れる（あれば、積む側が断って、人に見てもらう）。"""
    git("add", "--all")
    print(git("diff", "--cached", "--stat", "HEAD").decode())
    patch = git("diff", "--cached", "--binary", "HEAD")
    if not patch:
        print("up to date")
        return 0
    folder.mkdir(parents=True, exist_ok=True)
    (folder / patch_name(kind)).write_bytes(patch)
    with open(env["GITHUB_OUTPUT"], "a", encoding="utf-8") as f:
        f.write(f"patch={hashlib.sha256(patch).hexdigest()}\n")
    print(f"::error::The files listed above are out of date. The fix is in the artifact 'fix-{kind}'.")
    return 1


# --- 積む側 -----------------------------------------------------------------------------------------------------------


def meaning(source: bytes) -> str:
    """プログラムとしての中身（構文木）。整形で変わらないはずのもの。

    docstring の字下げと行末の空白だけは、black が直すので、そろえてから比べる。
    """
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)):
            first = node.body[0] if node.body else None
            if isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant):
                first.value.value = [line.strip() for line in str(first.value.value).strip().splitlines()]
    return ast.dump(tree)


def refusal(kind: str, path: str, old: bytes, new: bytes) -> str:
    """`path` の変わり方が、`kind` の直しとしておかしければ、その理由。"""
    if kind == "code":
        if not path.endswith(".py"):
            return "not a Python file"
        return "" if meaning(old) == meaning(new) else "this is more than formatting"
    if path not in LOCK_FILES:
        return "not a lock file"
    strange = [line for line in new.decode("utf-8").splitlines() if not LOCK_LINE.fullmatch(line)]
    return f"unexpected line: {strange[0]}" if strange else ""


def apply(kind: str, patch: Path, digest: str) -> list[str]:
    """当てて（git の index まで）、確かめる。だめな理由があれば、全部返す。"""
    if hashlib.sha256(patch.read_bytes()).hexdigest() != digest:
        return [f"{patch.name} is not the file that the job '{kind}' made"]
    before = git("write-tree").decode().strip()
    if subprocess.run(["git", "apply", "--index", str(patch)], cwd=ROOT).returncode != 0:
        # プルリクエストの検査は、main と混ぜたもので回る。main が同じところを変えていると、ブランチには当たらない。
        return [f"{patch.name} does not fit this branch; merge main into it first"]
    after = git("write-tree").decode().strip()
    fields = git("diff-tree", "-r", "-z", "--no-renames", before, after).decode("utf-8").split("\0")
    problems = []
    for change, path in zip(fields[0::2], fields[1::2]):
        old_mode, new_mode, old, new, status = change.removeprefix(":").split(" ")
        if status != "M" or not old_mode == new_mode == "100644":
            why = f"only changes inside existing files can be pushed ({status}, {new_mode})"
        else:
            why = refusal(kind, path, git("cat-file", "blob", old), git("cat-file", "blob", new))
        if why:
            problems.append(f"{path}: {why}")
    return problems


def push(folder: Path, env: dict[str, str]) -> int:
    branch, tested, run_id = env["BRANCH"], env["TESTED"], env["GITHUB_RUN_ID"]
    if branch == "main":
        # main をリリースブランチに入れるプルリクエストでは、出し元が main になる（github.ref は main にならない）。
        print("::error::Format finds changes on main. Fix them in a pull request.")
        return 1
    if git("rev-parse", "HEAD").decode().strip() != tested:
        print(f"The branch has moved on (this run tested {tested}). Leaving it to the newer run.")
        return 0
    # 直しを積んだ直後なのにまた差分が出るなら、道具が、回すたびに違う結果を出している。積み続けると止まらない。
    if git("log", "-1", "--format=%s").decode("utf-8").strip() == SUBJECT:
        print("::error::The previous commit is already an autofix, but Format still finds changes. Fix it by hand.")
        return 1
    made = {kind: job["outputs"].get("patch", "") for kind, job in json.loads(env["FIXES"]).items()}
    problems = []
    for kind, digest in made.items():
        if digest:
            problems += apply(kind, folder / patch_name(kind), digest)
    if problems:
        print("\n".join(f"::error::{problem}" for problem in problems))
        return 1
    print(git("diff", "--cached", "--stat").decode())
    bot = ["-c", "user.name=github-actions[bot]"]
    bot += ["-c", "user.email=41898282+github-actions[bot]@users.noreply.github.com"]
    text = f"CI（run {run_id}）の Format が作った差分を積んだもの。"
    if branch.startswith("dependabot/"):
        # この印が無いと、Dependabot は、人が commit を積んだと見て、main とぶつかっても作り直さなくなる。
        text += "\n\n[dependabot skip]"
    git(*bot, "commit", "-q", "-m", SUBJECT, "-m", text)
    subprocess.run(["gh", "auth", "setup-git"], check=True)
    if subprocess.run(["git", "push", "origin", f"HEAD:refs/heads/{branch}"], cwd=ROOT).returncode != 0:
        # release/** では、プルリクエストと push の 2 つの run が、同じ直しを積もうとする。先を越されただけなら終わる。
        git("fetch", "-q", "origin", f"refs/heads/{branch}")
        moved_on = git("rev-parse", "FETCH_HEAD").decode().strip() != tested
        print("Another run has already updated the branch." if moved_on else "::error::The push was refused.")
        return 0 if moved_on else 1
    # workflow のトークンでの push では、検査は始まらないか、人が押すのを待つ。手で回す口から回し直す。回し直した run の
    # 合否は、Merge gate が commit の印として付ける（ci.yml）。
    subprocess.run(["gh", "workflow", "run", "ci.yml", "--ref", branch], check=True)
    return 0


def main(argv: list[str], env: dict[str, str]) -> int:
    parser = argparse.ArgumentParser(description="Push the formatting and lock files that CI made again.")
    commands = parser.add_subparsers(dest="command", required=True)
    keeping = commands.add_parser("keep")
    keeping.add_argument("kind", choices=["code", "lock"])
    keeping.add_argument("folder", type=Path)
    commands.add_parser("push").add_argument("folder", type=Path)
    args = parser.parse_args(argv)
    if args.command == "keep":
        return keep(args.kind, args.folder, env)
    return push(args.folder, env)


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:], dict(os.environ)))
