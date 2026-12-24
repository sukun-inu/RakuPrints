"""変異テスト: コードを 1 か所ずつわざと壊して、テストが落ちることを確かめる。

    python -m tools.mutate.run                              # 全部の一覧
    python -m tools.mutate.run rules_engine printer_utils   # 選んだ一覧だけ
    python -m tools.mutate.run --shard 0/6                  # 6 つに割ったうちの 1 つ目（CI が runner を並べる）

**なぜ要るか。** 実行率（カバレッジ）はテストの質を保証しない。全部呼んで何も確かめなければ、99% でも出る。書いた
テストが本当に何かを守っているかは、守っているはずのものを壊してみるのがいちばん確か。

一覧は tools/mutate/lists/<名前>.py に書く:

    TESTS = ["tests.test_rules_engine"]     # 壊したときに回すテスト（関係のあるものだけ）
    MUTS = [
        ("拡張子の大文字小文字を区別してしまう", "app/controller/rules_engine.py", ".suffix.lower()", ".suffix"),
    ]

パスはリポジトリの直下から。置き換える前の文は、そのファイルにちょうど 1 か所だけあること。

変異は、リポジトリを一時フォルダーへ写したものに当てる（手元の作業ツリーは書き換えない。途中で止めても、壊した
コードが残らない）。一覧ごとに、最初に「何も変えないもの」を回す。これが通らないと、ほかの結果は全部「落ちた」に
見えて何も確かめていないことになるので、その一覧はそこで止める（そのときだけ、テストの出力を出す）。

1 つでも捕まらなかった変異（SURVIVED）があれば、終了コード 1 で終わる。ログに出す文は英語にしてある（日本語は、
Windows の端末で `gh run view` すると文字化けする）。変異の名前は、一覧に書いた日本語のまま出す。
"""

import argparse
import importlib
import os
import pkgutil
import queue
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
TIMEOUT_SECONDS = 180
# 結果の言葉。KILLED で始まるものだけが「テストが捕まえた」。
SURVIVED = "SURVIVED"
KILLED = "killed"
BASELINE = "(何も変えない。通るはず)"
SKIPPED_FOLDERS = {".git", ".venv", ".claude", "build", "dist", "installer_output", "__pycache__", "logging"}


@dataclass(frozen=True)
class Mutant:
    list_name: str
    tests: tuple[str, ...]
    label: str
    path: str = ""
    before: str = ""
    after: str = ""


def list_names() -> list[str]:
    from tools.mutate import lists

    return sorted(info.name for info in pkgutil.iter_modules(lists.__path__))


def load(name: str) -> list[Mutant]:
    module = importlib.import_module(f"tools.mutate.lists.{name}")
    return [Mutant(name, tuple(module.TESTS), *mut) for mut in module.MUTS]


def parse_shard(text: str) -> tuple[int, int]:
    """`i/n`（n 個に割ったうちの i 番目。i は 0 から）を読む。"""
    index, _, count = text.partition("/")
    if not index.isdigit() or not count.isdigit() or not int(index) < int(count):
        raise SystemExit(f"--shard must be i/n with 0 <= i < n (got {text!r})")
    return int(index), int(count)


def select(mutants: list[Mutant], shard: tuple[int, int]) -> list[Mutant]:
    index, count = shard
    return [mutant for position, mutant in enumerate(mutants) if position % count == index]


def apply(mutant: Mutant, tree: Path) -> str:
    """変異を木に当てる。当てられなければ理由を返す。"""
    target = tree / mutant.path
    text = target.read_bytes().decode("utf-8").replace("\r\n", "\n")
    count = text.count(mutant.before)
    if count != 1:
        return f"NOT APPLIED (the text to replace must appear exactly once; found {count})"
    if mutant.before == mutant.after:
        return "NOT APPLIED (the mutant changes nothing)"
    target.write_bytes(text.replace(mutant.before, mutant.after).encode("utf-8"))
    return ""


def run_tests(tests: tuple[str, ...], tree: Path) -> tuple[bool, str]:
    # .pyc を書かせない。同じ長さの変異を同じ秒のうちに当てると、古い .pyc がそのまま使われて「捕まらない」に見える。
    env = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONUTF8": "1", "QT_QPA_PLATFORM": "offscreen"}
    command = [sys.executable, "-m", "unittest", "-f", *tests]
    # 出力はパイプではなくファイルに。テストが残した子プロセスがパイプを握っていると、時間切れでも戻ってこない。
    with tempfile.TemporaryFile() as output:
        try:
            done = subprocess.run(
                command, cwd=tree, env=env, stdout=output, stderr=subprocess.STDOUT, timeout=TIMEOUT_SECONDS
            )
        except subprocess.TimeoutExpired:
            return False, "timeout"
        output.seek(0)
        return done.returncode == 0, output.read().decode("utf-8", "replace")


def run_one(mutant: Mutant, tree: Path) -> str:
    """1 つの変異を当ててテストを回し、結果の言葉を返す（木は元に戻す）。"""
    target = tree / mutant.path
    original = target.read_bytes()
    try:
        problem = apply(mutant, tree)
        if problem:
            return problem
        passed, output = run_tests(mutant.tests, tree)
        if passed:
            return SURVIVED
        return f"{KILLED} (timeout)" if output == "timeout" else KILLED
    finally:
        target.write_bytes(original)


def summary(rows: list[tuple[Mutant, str]]) -> None:
    """結果の表を CI の Summary に書く（CI の外なら何もしない）。"""
    out = os.environ.get("GITHUB_STEP_SUMMARY")
    if not out:
        return
    with open(out, "a", encoding="utf-8") as f:
        f.write("| list | mutant | result |\n|---|---|---|\n")
        for mutant, result in rows:
            f.write(f"| {mutant.list_name} | {mutant.label} | {result} |\n")


def run_all(mutants: list[Mutant], jobs: int) -> list[tuple[Mutant, str]]:
    """作業用の木を jobs 個作り、並べて回す。返す順は渡した順。"""
    with tempfile.TemporaryDirectory(prefix="rakuprint_mutate_", ignore_cleanup_errors=True) as folder:
        trees: queue.Queue[Path] = queue.Queue()
        for number in range(jobs):
            tree = Path(folder) / str(number)
            shutil.copytree(ROOT, tree, ignore=lambda _folder, names: SKIPPED_FOLDERS.intersection(names))
            trees.put(tree)

        def with_tree(work):
            tree = trees.get()
            try:
                return work(tree)
            finally:
                trees.put(tree)

        with ThreadPoolExecutor(jobs) as pool:
            suites = {mutant.list_name: mutant.tests for mutant in mutants}
            baselines = dict(
                zip(suites, pool.map(lambda tests: with_tree(lambda tree: run_tests(tests, tree)), suites.values()))
            )
            rows: list[tuple[Mutant, str]] = []
            for name, (passed, output) in baselines.items():
                rows.append((Mutant(name, suites[name], BASELINE), "baseline passed" if passed else "baseline FAILED"))
                if not passed:
                    print(f"--- {name}: the tests fail without any mutation\n{output}", flush=True)
            runnable = [mutant for mutant in mutants if baselines[mutant.list_name][0]]
            results = pool.map(lambda mutant: with_tree(lambda tree: run_one(mutant, tree)), runnable)
            for mutant, result in zip(runnable, results):
                print(f"{result}: [{mutant.list_name}] {mutant.label}", flush=True)
                rows.append((mutant, result))
    return rows


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Apply each mutant and check that the tests fail.")
    parser.add_argument("lists", nargs="*", help="names under tools/mutate/lists/ (default: all)")
    parser.add_argument("--shard", default="0/1", help="i/n: run the i-th of n slices (default 0/1)")
    parser.add_argument("--jobs", type=int, default=min(4, os.cpu_count() or 1), help="how many to run side by side")
    args = parser.parse_args(argv)
    sys.stdout.reconfigure(encoding="utf-8")
    mutants = [mutant for name in (args.lists or list_names()) for mutant in load(name)]
    selected = select(mutants, parse_shard(args.shard))
    if not selected:
        print("no mutants to run")
        return 2
    rows = run_all(selected, max(1, args.jobs))
    summary(rows)
    bad = [(mutant, result) for mutant, result in rows if not result.startswith((KILLED, "baseline passed"))]
    print(f"shard {args.shard}: {len(selected)} mutants, {len(bad)} problems")
    for mutant, result in bad:
        print(f"  {result}: [{mutant.list_name}] {mutant.label} ({mutant.path})")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
