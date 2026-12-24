"""変異テスト（tools/mutate/run.py）と、その一覧（tools/mutate/lists/）。"""

import ast
import contextlib
import io
import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest import mock

from tools.mutate import run as mutate
from tools.mutate.lists import tool_mutate
from tools.mutate.run import Mutant

ROOT = Path(__file__).resolve().parents[1]


class MutationToolTest(unittest.TestCase):
    """変異テストの道具が壊れて全部「捕まえた」と言うと、テストの質を誰も見ていないことになる。"""

    def setUp(self):
        self.tree = Path(self.enterContext(tempfile.TemporaryDirectory()))
        (self.tree / "m.py").write_bytes(b"x = 1\r\ny = 1\r\n")

    def run_one(self, before: str, after: str, result=(False, "")) -> str:
        with mock.patch.object(mutate, "run_tests", return_value=result):
            return mutate.run_one(Mutant("l", ("t",), "x", "m.py", before, after), self.tree)

    def test_the_verdict_follows_the_tests_and_the_file_is_restored(self):
        self.assertEqual(self.run_one("x = 1", "x = 2"), "killed")
        self.assertEqual(self.run_one("x = 1", "x = 2", (True, "")), "SURVIVED")
        self.assertEqual(self.run_one("x = 1", "x = 2", (False, "timeout")), "killed (timeout)")
        self.assertEqual((self.tree / "m.py").read_bytes(), b"x = 1\r\ny = 1\r\n")

    def test_a_mutant_that_cannot_be_applied_is_not_counted_as_caught(self):
        for before, after in (("z = 1", "z = 2"), ("= 1", "= 2"), ("x = 1", "x = 1")):
            with self.subTest(before=before):
                self.assertTrue(self.run_one(before, after).startswith("NOT APPLIED"))

    def test_a_multi_line_mutant_matches_whatever_the_line_ends_are(self):
        self.assertEqual(self.run_one("x = 1\ny = 1\n", "y = 1\n"), "killed")

    def test_the_tests_see_the_mutated_file(self):
        seen = []
        read = lambda tests, tree: seen.append((tree / "m.py").read_bytes()) or (False, "")  # noqa: E731
        with mock.patch.object(mutate, "run_tests", read):
            mutate.run_one(Mutant("l", ("t",), "x", "m.py", "x = 1", "x = 2"), self.tree)
        self.assertEqual(seen, [b"x = 2\ny = 1\n"])

    def test_a_list_is_read_as_it_is_written(self):
        self.assertIn("tool_mutate", mutate.list_names())
        mutants = mutate.load("tool_mutate")
        self.assertEqual([(item.label, item.path, item.before, item.after) for item in mutants], tool_mutate.MUTS)
        self.assertEqual({(item.list_name, item.tests) for item in mutants}, {("tool_mutate", (*tool_mutate.TESTS,))})

    def test_the_shards_cover_every_mutant_exactly_once(self):
        mutants = [Mutant("l", (), str(number)) for number in range(11)]
        parts = [mutate.select(mutants, mutate.parse_shard(f"{index}/4")) for index in range(4)]
        self.assertEqual(sorted(int(item.label) for part in parts for item in part), list(range(11)))
        for bad in ("4/4", "x/4", "1", "-1/2"):
            with self.subTest(bad=bad), self.assertRaises(SystemExit):
                mutate.parse_shard(bad)

    def main(self, *results: str) -> int:
        rows = [(Mutant("l", (), "m", "m.py"), result) for result in results]
        with (
            mock.patch.object(mutate, "load", return_value=[Mutant("l", (), "m")]),
            mock.patch.object(mutate, "run_all", return_value=rows),
            mock.patch.object(mutate, "summary"),
            contextlib.redirect_stdout(io.TextIOWrapper(io.BytesIO(), encoding="utf-8")),
        ):
            return mutate.main(["l"])

    def test_only_caught_mutants_give_exit_code_zero(self):
        self.assertEqual(self.main("baseline passed", "killed", "killed (timeout)"), 0)
        for bad in ("SURVIVED", "NOT APPLIED (x)", "baseline FAILED"):
            with self.subTest(bad=bad):
                self.assertEqual(self.main("baseline passed", bad, "killed"), 1)


# 変異テストに掛ける、小さなリポジトリ。
SMALL = {
    "m.py": "x = 1\r\ny = 1\r\n",
    # 出す字は、日本語の Windows の文字コードにも、英語のものにも無い。
    "check.py": """
import os, unittest
import m

class Check(unittest.TestCase):
    def test_x(self):
        print("한국어")
        self.assertEqual((m.x, os.environ["QT_QPA_PLATFORM"]), (1, "offscreen"))
""",
    "broken.py": "import unittest\n\nclass Check(unittest.TestCase):\n    def test_x(self):\n        self.fail('왜')\n",
    # 止めるところが壊れていても、いつまでも残らないように、いつかは終わる。
    "endless.py": "import time\n\ntime.sleep(15)\n",
}
# 写すと何分も止まり、ディスクがいっぱいになるもの（.venv だけで 1 GB。.claude には、ほかの作業ツリーが丸ごとある）。
HEAVY = [".git", ".venv", ".claude", "build", "dist", "installer_output", "app/__pycache__", "app/logging"]


class SmallRepositoryTest(unittest.TestCase):
    """本当にテストを動かす。"""

    def setUp(self):
        # 時間切れで止めたテストが、フォルダーを一瞬つかんでいることがある（venv の python は、もう 1 段はさんで動く）。
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory(ignore_cleanup_errors=True)))
        for name, text in {**SMALL, **{f"{folder}/x": "x" for folder in HEAVY}}.items():
            (self.root / name).parent.mkdir(parents=True, exist_ok=True)
            (self.root / name).write_bytes(text.encode("utf-8"))
        self.summary = self.root / "summary.md"
        self.enterContext(mock.patch.object(mutate, "ROOT", self.root))
        self.enterContext(mock.patch.dict(os.environ, {"GITHUB_STEP_SUMMARY": str(self.summary)}))
        # 道具が自分で決めるはずのもの。変異テストの中で動いているときは、外側の道具の分が見えている。
        for name in ("PYTHONDONTWRITEBYTECODE", "PYTHONUTF8", "QT_QPA_PLATFORM"):
            os.environ.pop(name, None)

    def main(self, lists: dict[str, list[Mutant]], *argv: str) -> int:
        shown = io.TextIOWrapper(io.BytesIO(), encoding="ascii")
        with (
            mock.patch.object(mutate, "load", lists.get),
            mock.patch.object(mutate, "list_names", lambda: list(lists)),
            contextlib.redirect_stdout(shown),
        ):
            code = mutate.main(["--jobs", "2", *argv])
        shown.flush()
        self.shown = shown.buffer.getvalue().decode("utf-8").replace("\r\n", "\n")
        return code

    def test_every_mutant_is_judged_by_its_own_tests(self):
        """手元の作業ツリーは、途中で止めても壊れたまま残らないように、写したもののほうだけを壊す。"""
        mutants = [Mutant("a", ("check",), f"x を {n}", "m.py", "x = 1", f"x = {n}") for n in (2, 3)]
        mutants.insert(1, Mutant("a", ("check",), "y を 2", "m.py", "y = 1", "y = 2"))
        self.assertEqual(self.main({"a": mutants}), 1)
        self.assertIn("killed: [a] x を 2\nSURVIVED: [a] y を 2\nkilled: [a] x を 3\n", self.shown)
        self.assertIn("3 mutants, 1 problems\n  SURVIVED: [a] y を 2 (m.py)\n", self.shown)
        self.assertEqual((self.root / "m.py").read_bytes(), SMALL["m.py"].encode())
        table = self.summary.read_text(encoding="utf-8").splitlines()
        self.assertEqual(table[:2], ["| list | mutant | result |", "|---|---|---|"])
        self.assertEqual(table[3:], ["| a | x を 2 | killed |", "| a | y を 2 | SURVIVED |", "| a | x を 3 | killed |"])

    def test_a_list_whose_tests_fail_without_any_mutation_proves_nothing(self):
        """はじめから落ちるテストは、どの変異も「捕まえた」と言う。"""
        lists = {
            "bad": [Mutant("bad", ("broken",), "何でも", "m.py", "x = 1", "x = 2")],
            "good": [Mutant("good", ("check",), "x を 2", "m.py", "x = 1", "x = 2")],
        }
        self.assertEqual(self.main(lists), 1)
        self.assertIn("bad: the tests fail without any mutation\n", self.shown)
        self.assertIn("AssertionError: 왜", self.shown)
        self.assertNotIn("[bad] 何でも", self.shown)
        self.assertIn("killed: [good] x を 2", self.shown)
        self.assertIn("baseline FAILED: [bad]", self.shown)
        # 手元で、選んだ一覧だけを回す（CI の Summary は無い）。
        del os.environ["GITHUB_STEP_SUMMARY"]
        self.assertEqual(self.main(lists, "good"), 0)
        self.assertNotIn("the tests fail without any mutation", self.shown)

    def test_an_empty_shard_is_not_a_success(self):
        """割る数を間違えた CI が、1 つも確かめずに緑になる。"""
        mutant = Mutant("a", ("check",), "x を 2", "m.py", "x = 1", "x = 2")
        self.assertEqual(self.main({"a": [mutant]}, "--shard", "1/2"), 2)

    def test_tests_that_never_end_are_stopped(self):
        """終わらなくなる変異が 1 つあるだけで、CI が 45 分の時間切れまで何も言わなくなる。"""
        with mock.patch.object(mutate, "TIMEOUT_SECONDS", 0.5):
            self.assertEqual(mutate.run_tests(("endless",), self.root), (False, "timeout"))

    def test_nothing_is_left_that_could_hide_the_next_mutant(self):
        """同じ長さの変異を同じ秒のうちに当てると、残った .pyc のほうが動いて「捕まらない」に見える。"""
        self.assertTrue(mutate.run_tests(("check",), self.root)[0])
        self.assertEqual(list(self.root.rglob("*.pyc")), [])

    def test_folders_that_no_test_needs_are_not_copied(self):
        seen = set()

        def look(_tests, tree):
            seen.update(path.relative_to(tree).as_posix() for path in tree.rglob("*") if path.is_file())
            return True, ""

        with mock.patch.object(mutate, "run_tests", look), contextlib.redirect_stdout(io.StringIO()):
            mutate.run_all([Mutant("a", ("check",), "x", "m.py", "x = 1", "x = 2")], 1)
        self.assertEqual(seen, set(SMALL))

    def test_tests_that_leave_a_program_behind_are_stopped_in_time_too(self):
        """PDF の印刷のように、別のプロセスを動かすテスト。それが残ると、時間切れになっても戻らず、いつまでも待つ。"""
        leave = "import os, subprocess, sys, time\n\ncommand = [sys.executable, '-c', 'import time; time.sleep(15)']\n"
        leave += "subprocess.Popen(command, cwd=os.path.dirname(os.getcwd()))\ntime.sleep(15)\n"
        (self.root / "leaves.py").write_text(leave, encoding="utf-8")
        started = time.monotonic()
        with mock.patch.object(mutate, "TIMEOUT_SECONDS", 3):
            self.assertEqual(mutate.run_tests(("leaves",), self.root), (False, "timeout"))
        self.assertLess(time.monotonic() - started, 10)


class ListsTest(unittest.TestCase):
    def test_every_list_can_be_applied_to_the_current_code(self):
        """コードを直したのに一覧が古いままだと、CI の変異テストで初めて分かる。ここなら数秒で分かる。"""
        names = mutate.list_names()
        self.assertTrue(names)
        for name in names:
            mutants = mutate.load(name)
            self.assertTrue(mutants, name)
            for test in mutants[0].tests:
                # `tests.モジュール` だけでなく `tests.モジュール.クラス` とも書ける。
                loader = unittest.TestLoader()
                self.assertGreater(loader.loadTestsFromName(test).countTestCases(), 0, test)
                self.assertEqual(loader.errors, [], test)
            for mutant in mutants:
                with self.subTest(list=name, mutant=mutant.label):
                    text = (ROOT / mutant.path).read_bytes().decode("utf-8").replace("\r\n", "\n")
                    self.assertEqual(text.count(mutant.before), 1)
                    self.assertNotEqual(mutant.before, mutant.after)
                    if mutant.path.endswith(".py"):
                        # 読み込めなくなるだけの変異は、何も確かめていないのに「捕まえた」に見える。
                        ast.parse(text.replace(mutant.before, mutant.after))


if __name__ == "__main__":
    unittest.main()
