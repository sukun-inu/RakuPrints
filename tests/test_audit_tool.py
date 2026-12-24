"""依存の脆弱性の検査（tools/audit.py）。"""

import contextlib
import datetime as dt
import io
import json
import os
import re
import runpy
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from tools import audit
from tools.audit import Finding, Ignore, judge, parse_report, read_ignores

TODAY = dt.date(2026, 12, 24)
FINDING = Finding("wheel", "1.0", "PYSEC-2026-1", ("CVE-2026-1", "GHSA-aaaa"), ("1.1",))
OTHER = Finding("pillow", "2.0", "PYSEC-2026-2", ("CVE-2026-2",))

# pip-audit の代わりに `python -m pip_audit` で動く。受け取る指定と答えの形は、本物（2.10）と同じ。通信はせず、部品を
# 入れてしまう呼び方と、OSV を調べない呼び方は断る。
FAKE_PIP_AUDIT = """
import argparse, json, re, sys
from pathlib import Path

parser = argparse.ArgumentParser(allow_abbrev=False)
parser.add_argument("--requirement", type=Path, required=True)
parser.add_argument("--vulnerability-service", choices=["osv", "pypi"], default="pypi")
parser.add_argument("--format", choices=["columns", "json"], default="columns")
parser.add_argument("--progress-spinner", choices=["on", "off"], default="on")
for name in ("--disable-pip", "--require-hashes", "--no-deps"):
    parser.add_argument(name, action="store_true")
options = parser.parse_args()
text = options.requirement.read_text(encoding="utf-8")
if not options.disable_pip:
    sys.exit("this would install the packages")
if not (options.require_hashes or options.no_deps):
    sys.exit("the --disable-pip flag can only be used with a hashed requirements file or --no-deps")
if options.require_hashes and not all("--hash" in item for item in re.split("(?m)^(?=[a-z])", text)[1:]):
    sys.exit("a requirement does not contain a hash")
if options.vulnerability_service != "osv" or options.format != "json":
    sys.exit("Found 1 known vulnerability in 1 package")
vuln = {"id": "PYSEC-1", "fix_versions": [], "aliases": [], "description": "説明"}
packages = [{"name": n, "version": v, "vulns": [vuln]} for n, v in re.findall(r"(?m)^([a-z-]+)==([0-9.]+)", text)]
if options.progress_spinner == "on":
    print("Collecting inputs")
sys.stdout.buffer.write(json.dumps({"dependencies": packages, "fixes": []}, ensure_ascii=False).encode("utf-8"))
print("Found 1 known vulnerability in 1 package", file=sys.stderr)
sys.exit(1)
"""


def report(*packages: dict) -> dict:
    return {"dependencies": list(packages), "fixes": []}


class JudgeTest(unittest.TestCase):
    def test_a_finding_without_a_decision_is_reported(self):
        self.assertEqual(judge([FINDING], [], TODAY).findings, [FINDING])

    def test_a_decision_matches_by_any_of_the_numbers_until_its_last_day(self):
        """同じ脆弱性に CVE・GHSA・PYSEC の番号があり、どれで書かれるかは決まっていない。"""
        for number in ("PYSEC-2026-1", "CVE-2026-1", "GHSA-aaaa"):
            with self.subTest(number=number):
                verdict = judge([FINDING], [Ignore(number, "x", TODAY)], TODAY)
                self.assertEqual((verdict.findings, verdict.ignored, verdict.problems), ([], [FINDING], []))

    def test_a_decision_hides_only_its_own_vulnerability(self):
        """1 つを通すと決めただけで、ほかの脆弱性まで消えると、危ない部品の入った版を、知らないまま配る。"""
        verdict = judge([OTHER, FINDING], [Ignore("CVE-2026-1", "x", TODAY)], TODAY)
        self.assertEqual((verdict.findings, verdict.ignored, verdict.problems), ([OTHER], [FINDING], []))

    def test_an_expired_decision_no_longer_hides_anything(self):
        """「あとで直す」と書いたまま忘れられるのを防ぐ。"""
        verdict = judge([FINDING], [Ignore("CVE-2026-1", "x", TODAY - dt.timedelta(days=1))], TODAY)
        self.assertEqual((verdict.findings, verdict.ignored), ([FINDING], []))
        self.assertIn("expired", verdict.problems[0])

    def test_a_renewed_decision_does_not_cover_for_the_one_that_expired(self):
        """延ばしたつもりで古いほうを残すと、どちらの理由がいまの判断か分からなくなる。"""
        old, new = Ignore("CVE-2026-1", "x", TODAY - dt.timedelta(days=1)), Ignore("GHSA-aaaa", "y", TODAY)
        verdict = judge([FINDING], [old, new], TODAY)
        self.assertEqual((verdict.findings, verdict.ignored), ([], [FINDING]))
        self.assertEqual(len(verdict.problems), 1)
        self.assertIn("CVE-2026-1 expired on 2026-12-23", verdict.problems[0])

    def test_a_decision_that_matches_nothing_must_be_removed(self):
        """直ったあとも残っていると、次に同じ部品の別の版を入れたときに黙って通す。"""
        for findings in ([], [OTHER]):
            verdict = judge(findings, [Ignore("CVE-2026-1", "x", TODAY)], TODAY)
            self.assertIn("CVE-2026-1 no longer matches", verdict.problems[0])


class IgnoreFileTest(unittest.TestCase):
    GOOD = '[[ignore]]\nid = "CVE-1"\nreason = "待ち"\nexpires = 2027-01-01\n'

    def test_reason_and_expiry_are_mandatory(self):
        self.assertEqual(read_ignores(self.GOOD), [Ignore("CVE-1", "待ち", dt.date(2027, 1, 1))])
        self.assertEqual(read_ignores(""), [])
        for bad in (
            self.GOOD.replace('reason = "待ち"\n', ""),
            self.GOOD.replace("待ち", " "),
            self.GOOD.replace("expires = 2027-01-01\n", ""),
            self.GOOD + 'note = "x"\n',
        ):
            with self.subTest(bad=bad), self.assertRaisesRegex(SystemExit, "every entry needs id, reason and expires"):
                read_ignores(bad)

    def test_the_expiry_must_be_a_plain_day(self):
        """文字や時刻で書かれた期限は、比べるところで落ちて、何を直せばよいか分からない。"""
        for value in ('"2027-01-01"', "2027-01-01T00:00:00", "20270101"):
            with self.subTest(value=value), self.assertRaisesRegex(SystemExit, "expires must be a date like"):
                read_ignores(self.GOOD.replace("2027-01-01", value))

    def test_the_file_in_the_repository_can_be_read(self):
        read_ignores(audit.IGNORE_FILE.read_text(encoding="utf-8"))


class ReportTest(unittest.TestCase):
    VULN = {"id": "PYSEC-2026-1", "aliases": ["CVE-2026-1", "GHSA-aaaa"], "fix_versions": ["1.1"], "description": ""}

    def test_findings_are_read_once_even_when_a_package_is_listed_per_platform(self):
        package = {"name": "wheel", "version": "1.0", "vulns": [self.VULN]}
        clean = {"name": "pip", "version": "2", "vulns": []}
        self.assertEqual(parse_report(report(package, clean, package)), [FINDING])

    def test_a_package_that_could_not_be_checked_is_not_taken_as_safe(self):
        with self.assertRaisesRegex(SystemExit, "could not check x: not on PyPI"):
            parse_report(report({"name": "x", "skip_reason": "not on PyPI"}))

    def test_the_text_names_the_package_the_cve_and_the_fix(self):
        self.assertEqual(FINDING.text(), "wheel 1.0: PYSEC-2026-1, CVE-2026-1 (fixed in 1.1)")
        self.assertIn("no fixed version yet", Finding("a", "1", "GHSA-b").text())


class ScanTest(unittest.TestCase):
    """pip-audit の呼び方。間違えると、何も調べないまま「見つからなかった」になる。"""

    def setUp(self):
        folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        (folder / "pip_audit.py").write_text(FAKE_PIP_AUDIT, encoding="utf-8")
        self.enterContext(mock.patch.dict(os.environ, {"PYTHONPATH": str(folder)}))
        self.lock = folder / "x.lock"

    def test_what_pip_audit_finds_is_returned(self):
        """見つかったときの pip-audit は 1 で終わる。それを「失敗」と読むと、見つかった日にだけ、中身が分からない。"""
        self.lock.write_text("wheel==1.0 --hash=sha256:aa\npip==2.0 --hash=sha256:bb\n", encoding="utf-8")
        self.assertEqual(audit.scan(self.lock), [Finding("wheel", "1.0", "PYSEC-1"), Finding("pip", "2.0", "PYSEC-1")])

    def test_a_list_without_hashes_is_read_only_when_told_so(self):
        """v0.3.3 までの一覧にはハッシュが無い。いまのロックで無くなっていたら、それは異常。"""
        self.lock.write_text("wheel==1.0\n", encoding="utf-8")
        self.assertEqual(audit.scan(self.lock, hashed=False), [Finding("wheel", "1.0", "PYSEC-1")])
        with self.assertRaisesRegex(SystemExit, "(?s)pip-audit failed on .*does not contain a hash"):
            audit.scan(self.lock)

    def test_a_line_for_another_system_is_checked_too(self):
        """本物の pip-audit（2.10）は、いまの OS に当てはまらない行を、何も言わずに落とす。"""
        fake = FAKE_PIP_AUDIT.replace(", text)]", ', re.sub("(?m)^.*;.*$", "", text))]')
        self.assertNotEqual(fake, FAKE_PIP_AUDIT)
        (self.lock.parent / "pip_audit.py").write_text(fake, encoding="utf-8")
        line = "pip==2.0 ; sys_platform == 'plan9' and python_version >= '3.13' \\\n    --hash=sha256:bb\n"
        self.lock.write_text("wheel==1.0 \\\n    --hash=sha256:aa\n" + line, encoding="utf-8")
        self.assertEqual(audit.scan(self.lock), [Finding("wheel", "1.0", "PYSEC-1"), Finding("pip", "2.0", "PYSEC-1")])

    def test_a_renamed_package_is_looked_up_under_its_original_name_too(self):
        """PyMuPDF の脆弱性は、pymupdf の名前で登録される。pymupdf-lite しか調べないと、いつまでも「見つからない」。"""
        lite = "pymupdf-lite==2.2 \\\n    --hash=sha256:aa \\\n    --hash=sha256:bb\n    # via -r requirements.txt\n"
        self.lock.write_text(lite + "wheel==1.0 --hash=sha256:cc\n", encoding="utf-8")
        found = [(item.package, item.version) for item in audit.scan(self.lock)]
        self.assertEqual(found, [("pymupdf-lite", "2.2"), ("pymupdf", "2.2"), ("wheel", "1.0")])


class ScanLocksTest(unittest.TestCase):
    def scan_locks(self, scan) -> list[Finding]:
        with mock.patch.object(audit, "scan", scan):
            return audit.scan_locks()

    def test_the_findings_of_both_locks_are_put_together(self):
        found = {"requirements.lock": [FINDING], "tools/requirements.lock": [OTHER]}
        self.assertEqual(
            self.scan_locks(lambda path: found.pop(path.relative_to(audit.ROOT).as_posix())), [FINDING, OTHER]
        )
        self.assertEqual(found, {})

    def test_one_lock_that_could_not_be_checked_stops_everything(self):
        """一覧を取ってこられなかった日を「見つからなかった」と数えると、見張りが壊れても気づけない。"""

        def scan(path: Path) -> list[Finding]:
            if path.parent.name == "tools":
                raise SystemExit("network down")
            return []

        with self.assertRaisesRegex(SystemExit, "network down"):
            self.scan_locks(scan)


class CheckTest(unittest.TestCase):
    def check(self, findings: list[Finding], ignores: str = "") -> tuple[int, str]:
        with (
            mock.patch.object(audit, "scan_locks", lambda: findings),
            mock.patch.object(audit, "IGNORE_FILE", mock.Mock(read_text=lambda encoding: ignores)),
            contextlib.redirect_stdout(io.StringIO()) as out,
        ):
            return audit.check(), out.getvalue()

    def test_the_exit_code_follows_the_findings(self):
        self.assertEqual(self.check([])[0], 0)
        code, out = self.check([FINDING])
        self.assertEqual(code, 1)
        self.assertIn("::error::wheel 1.0", out)
        self.assertIn("1 known vulnerabilities, 0 ignored", out)

    def test_an_ignored_finding_stays_visible(self):
        code, out = self.check([FINDING], '[[ignore]]\nid = "CVE-2026-1"\nreason = "x"\nexpires = 2999-01-01\n')
        self.assertEqual(code, 0)
        self.assertIn("::warning::ignored until it expires: wheel 1.0", out)
        self.assertIn("1 known vulnerabilities, 1 ignored", out)

    def test_a_stale_decision_fails_the_check_and_says_which(self):
        code, out = self.check([], '[[ignore]]\nid = "CVE-1"\nreason = "x"\nexpires = 2999-01-01\n')
        self.assertEqual(code, 1)
        self.assertIn("::error::audit_ignore.toml: CVE-1 no longer matches anything; remove it", out)
        # 期限は、動かした日と比べる。
        code, out = self.check([FINDING], '[[ignore]]\nid = "CVE-2026-1"\nreason = "x"\nexpires = 2020-01-01\n')
        self.assertEqual(code, 1)
        self.assertIn("::error::wheel 1.0", out)
        self.assertIn("::error::audit_ignore.toml: CVE-2026-1 expired on 2020-01-01", out)

    def test_the_command_itself_fails_when_something_is_found(self):
        """終わりの値が 0 のままだと、CI は緑で、脆弱性のある版がそのまま公開される。"""
        asked = []

        def run(command, **_options):
            lock = Path(command[command.index("--requirement") + 1])
            pins = re.findall(r"^([\w.-]+)==([^\s;]+)", lock.read_text(encoding="utf-8"), re.MULTILINE)
            packages = [{"name": name, "version": version, "vulns": []} for name, version in pins]
            packages[-1]["vulns"].append({"id": "PYSEC-TEST", "aliases": [], "fix_versions": []})
            asked.append(f"::error::{' '.join(pins[-1])}: PYSEC-TEST (no fixed version yet)\n")
            return subprocess.CompletedProcess(command, 1, json.dumps(report(*packages)), "")

        with (
            mock.patch("subprocess.run", run),
            contextlib.redirect_stdout(io.StringIO()) as out,
            self.assertRaises(SystemExit) as stopped,
        ):
            runpy.run_path(str(audit.ROOT / "tools" / "audit.py"), run_name="__main__")
        self.assertEqual((stopped.exception.code, len(asked)), (1, 2))
        for line in asked:
            self.assertIn(line, out.getvalue())


if __name__ == "__main__":
    unittest.main()
