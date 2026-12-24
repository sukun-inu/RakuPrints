"""依存のロック（requirements.lock・tools/requirements.lock）と、それを作る道具（tools/lock.py）。"""

import contextlib
import functools
import io
import re
import runpy
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from tools import lock

ROOT = Path(__file__).resolve().parents[1]

# uv の代わり。受け取る指定は本物（0.14）と同じ。前のロックを読み、解決した先の OS と Python を、版の代わりに書く。
FAKE_UV = '''
import argparse, os, sys
from pathlib import Path

if not os.path.samefile(os.getcwd(), os.path.dirname(__file__)):
    sys.exit("the files are named relative to the repository")
parser = argparse.ArgumentParser(allow_abbrev=False)
for word in ("pip", "compile"):
    parser.add_argument(word, choices=[word])
parser.add_argument("source", type=Path)
parser.add_argument("--output-file", type=Path)
for name in ("--python-version", "--python-platform", "--custom-compile-command"):
    parser.add_argument(name)
for name in ("--quiet", "--generate-hashes", "--universal", "--upgrade"):
    parser.add_argument(name, action="store_true")
options = parser.parse_args()
if "unknown" in options.source.read_text(encoding="utf-8"):
    sys.exit("No solution found when resolving dependencies")
where = "universal" if options.universal else options.python_platform or sys.platform
old = options.output_file.read_text(encoding="utf-8") if options.output_file.exists() else ""
kept = "kept" if "==" in old and not options.upgrade else "newest"
digest = " --hash=sha256:00" if options.generate_hashes else ""
text = f"""#    {options.custom_compile_command or " ".join(sys.argv)}
a=={where}.{options.python_version}.{kept}{digest}
"""
options.output_file.write_bytes(text.replace("\\n", "\\r\\n").encode("utf-8"))
if not options.quiet:
    print(text)
'''


def pins(text: str) -> dict[str, str]:
    found = re.findall(r"^([A-Za-z0-9._-]+)==([^\s\\;]+)", text, re.MULTILINE)
    return {name.lower().replace("_", "-"): version for name, version in found}


class LockFilesTest(unittest.TestCase):
    def test_every_direct_dependency_is_pinned_and_locked_at_the_same_version(self):
        """requirements.txt だけ直してロックを作り直し忘れると、上げたつもりの古い版で作ったものを配る。"""
        for source, locked, _ in lock.LOCKS:
            text = (ROOT / source).read_text(encoding="utf-8")
            direct = pins(text)
            lines = [line for line in text.splitlines() if line.strip() and not line.lstrip().startswith("#")]
            self.assertEqual(len(direct), len(lines), f"{source}: every line must be name==version")
            inside = pins((ROOT / locked).read_text(encoding="utf-8"))
            for name, version in direct.items():
                self.assertEqual(inside.get(name), version, f"{name} in {locked}")

    def test_every_locked_package_has_a_hash(self):
        for _, locked, _ in lock.LOCKS:
            blocks = re.split(r"(?m)^(?=[A-Za-z0-9])", (ROOT / locked).read_text(encoding="utf-8"))
            packages = [block for block in blocks if "==" in block.splitlines()[0]]
            self.assertGreater(len(packages), 10)
            for block in packages:
                self.assertIn("--hash=sha256:", block, block.splitlines()[0])

    def test_the_python_version_is_the_same_everywhere(self):
        version = (ROOT / ".python-version").read_text(encoding="utf-8").strip()
        self.assertEqual(lock.PYTHON_VERSION, version)
        compact = "py" + version.replace(".", "")
        config = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
        self.assertIn(f'target-version = ["{compact}"]', config)
        self.assertIn(f'target-version = "{compact}"', config)


class RegenerateTest(unittest.TestCase):
    """作り直し。CI の Format が毎回これを回すので、同じ入力から違うものができると、直しを積み続けて終わらない。"""

    APP = "a==windows.3.13.{} --hash=sha256:00\n"
    TOOLS = "a==universal.3.13.{} --hash=sha256:00\n"

    def setUp(self):
        self.root = Path(self.enterContext(tempfile.TemporaryDirectory()))
        fake = self.root / "uv.py"
        fake.write_text(FAKE_UV, encoding="utf-8")
        (self.root / "tools").mkdir()
        for name in ("requirements.txt", "tools/requirements.txt"):
            (self.root / name).write_text("a==1\n", encoding="utf-8")
        self.enterContext(mock.patch.object(lock, "ROOT", self.root))
        self.enterContext(mock.patch.object(lock, "uv_command", lambda: [sys.executable, "-I", str(fake)]))

    def locks(self) -> list[str]:
        return [(self.root / name).read_bytes().decode() for name in ("requirements.lock", "tools/requirements.lock")]

    def make(self, *argv: str) -> list[str]:
        with contextlib.redirect_stdout(io.StringIO()):
            self.assertEqual(lock.main(list(argv)), 0)
        return self.locks()

    def test_the_locks_are_the_same_wherever_they_are_made(self):
        """作った場所の OS・Python・フォルダーの名前が混ざると、手元で作ったロックが、CI でいつも「古い」になる。"""
        header = "#    python tools/lock.py\n"
        self.assertEqual(self.make(), [header + self.APP.format("newest"), header + self.TOOLS.format("newest")])

    def test_locked_versions_move_only_when_asked(self):
        """頼んでいない日に間接の依存が上がると、触っていないものが変わったインストーラーを配る。"""
        self.make()
        self.assertEqual([text.count(".kept ") for text in self.make()], [1, 1])
        self.assertEqual([text.count(".newest ") for text in self.make("--upgrade")], [1, 1])

    def test_a_lock_that_cannot_be_made_stops_with_the_old_one_untouched(self):
        """解けない組み合わせを黙って飛ばすと、直接の依存を上げたつもりで、古いロックのまま配る。"""
        before = self.make()
        (self.root / "requirements.txt").write_text("unknown==1\n", encoding="utf-8")
        quietly = functools.partial(subprocess.run, stderr=subprocess.DEVNULL)
        with mock.patch("subprocess.run", quietly), self.assertRaises(subprocess.CalledProcessError):
            self.make()
        self.assertEqual(self.locks(), before)


class UvCommandTest(unittest.TestCase):
    """どの uv を使うか。"""

    def command(self, in_python: bool, on_path: str | None) -> list[str]:
        asked = [sys.executable, "-m", "uv", "--version"]

        def run(command, **_options):
            self.assertEqual(command, asked)
            return subprocess.CompletedProcess(command, 0 if in_python else 1)

        with mock.patch("subprocess.run", run), mock.patch("shutil.which", {"uv": on_path}.get):
            return lock.uv_command()

    def test_the_pinned_uv_is_preferred_to_the_one_on_the_path(self):
        """版の違う uv は、書き方も違うことがある。CI と同じ版（tools/requirements.txt）があれば、必ずそれ。"""
        self.assertEqual(self.command(True, "C:/x/uv.exe"), [sys.executable, "-m", "uv"])
        self.assertEqual(self.command(False, "C:/x/uv.exe"), ["C:/x/uv.exe"])

    def test_a_missing_uv_is_explained(self):
        with self.assertRaisesRegex(SystemExit, "uv is not installed"):
            self.command(False, None)


class CommandTest(unittest.TestCase):
    def test_it_runs_as_a_plain_script(self):
        """説明にも、Autofix の文にも `python tools/lock.py` と書いてある（`-m` ではない）。"""
        script = str(ROOT / "tools" / "lock.py")
        with (
            mock.patch.object(sys, "argv", [script, "--help"]),
            contextlib.redirect_stdout(io.StringIO()) as shown,
            self.assertRaises(SystemExit) as stopped,
        ):
            runpy.run_path(script, run_name="__main__")
        self.assertEqual(stopped.exception.code, 0)
        self.assertIn("--upgrade", shown.getvalue())


if __name__ == "__main__":
    unittest.main()
