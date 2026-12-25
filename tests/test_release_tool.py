"""リリースの道具（tools/release.py）。"""

import contextlib
import hashlib
import http.client
import io
import json
import os
import platform
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
import unittest
import urllib.error
from pathlib import Path
from unittest import mock

from app import licenses
from app.update_assets import read_manifest
from app.update_signature import is_signed_by, open_sealed, seal, signed_bytes
from tests.update_samples import make_key, make_manifest, make_update
from tools import old_apps, release
from tools.release import Situation, decide, policy_problems

NOTES = "# らーく印刷 v0.4.0 リリースノート\n\n`RakuPrint_Setup_0.4.0.exe` を実行してください。\n"


def pull_request(**changes) -> Situation:
    """正しいリリースのプルリクエスト（0.3.3 の main へ、release/v0.4.0 から）。"""
    fields = {"head": "release/v0.4.0", "base": "main", "version_before": "0.3.3", "version_at_base": "0.3.3"}
    return Situation(**{"version": "0.4.0", "notes": NOTES, **fields, **changes})


class PolicyTest(unittest.TestCase):
    def assert_problem(self, now: Situation, words: str):
        problems = policy_problems(now)
        self.assertTrue(any(words in problem for problem in problems), f"no {words!r} in {problems}")

    def test_a_proper_release_pull_request_passes(self):
        self.assertEqual(policy_problems(pull_request()), [])

    def test_a_change_that_does_not_touch_the_version_passes_from_any_branch(self):
        """文書や依存の更新は、版を変えずに main に入れてよい（公開はされない）。その版を公開したあとでも。"""
        same = {"version_before": "0.4.0", "version_at_base": "0.4.0"}
        for now in (
            pull_request(head="docs/readme", **same),
            pull_request(head="docs/readme", released=True, **same),
            # main に入れたあと、公開を承認する前に見つかった直し。
            pull_request(**same),
        ):
            self.assertEqual(policy_problems(now), [])

    def test_a_version_that_could_never_update_itself_is_refused(self):
        """公開鍵の無い版を配ると、入れた人は、二度とアプリの中から更新できない。"""
        words = "app/update_keys.py has no public key"
        self.assert_problem(pull_request(can_verify_updates=False), words)
        self.assert_problem(Situation("0.4.0", tag="v0.4.0", notes=NOTES, can_verify_updates=False), words)
        # 何も配らないものは、止めない。止めると、鍵を用意する日まで、何も直せない。
        for now in (
            pull_request(head="docs/x", version_before="0.4.0", can_verify_updates=False),
            pull_request(head="feature", base="release/v0.4.0", can_verify_updates=False),
            Situation("0.4.0", branch="release/v0.4.0", notes=NOTES, can_verify_updates=False),
        ):
            self.assertEqual(policy_problems(now), [])

    def test_only_the_release_branch_of_that_version_may_change_the_version(self):
        """main で版が変わると、そのまま公開される。思いがけない公開は、使う人全員への更新の知らせになる。"""
        self.assert_problem(pull_request(head="feature/x"), "only release/v0.4.0 may do that")

    def test_the_branch_name_and_the_version_must_agree(self):
        """v0.3.3 が release/v0.3.2 から出て、どのブランチがどの版か分からなくなったことがある。"""
        self.assert_problem(pull_request(head="release/v0.3.4"), "must hold version 0.3.4")
        self.assert_problem(Situation("0.3.3", branch="release/v0.3.4", notes=NOTES), "must hold version 0.3.4")
        self.assert_problem(pull_request(head="fix/y", base="release/v0.5.0"), "must hold version 0.5.0")

    def test_the_version_must_go_up(self):
        """下がった版を出すと、配ったアプリは「新しくない」と判断して、誰にも届かない。"""
        now = pull_request(version_before="0.3.3", version_at_base="0.4.1")
        self.assert_problem(now, "not newer than main (0.4.1)")

    def test_a_number_can_be_used_again_until_it_is_published(self):
        """承認の前に間違いに気づいたら、同じブランチで直して、もう一度入れる。squash で入れたあとは、こう見える。"""
        again = {"version_before": "0.3.3", "version_at_base": "0.4.0"}
        self.assertEqual(policy_problems(pull_request(**again)), [])
        self.assert_problem(pull_request(**again, released=True), "not newer than main (0.4.0)")

    def test_a_released_version_cannot_be_changed_afterwards(self):
        """公開した版のブランチに直しを足しても、同じ番号のインストーラーはもう差し替えられない。"""
        self.assert_problem(pull_request(version_before="0.4.0", released=True), "already released")

    def test_versions_other_than_three_plain_numbers_are_refused(self):
        """配ったアプリは 0.4.0-rc1 を (0,4,0,1) と読むので、あとの 0.4.0 の知らせが出なくなる。"""
        for version in ("0.4", "0.4.0-rc1", "v0.4.0", "0.4.0.1", "0.04.0", ""):
            with self.subTest(version=version):
                self.assert_problem(Situation(version, branch="x"), "must be X.Y.Z")

    def test_a_tag_must_match_the_version_and_sit_on_a_known_branch(self):
        """違う commit にタグを打つと、別の中身のインストーラーがその番号で配られる。"""
        self.assertEqual(policy_problems(Situation("0.4.0", tag="v0.4.0", notes=NOTES)), [])
        self.assert_problem(Situation("0.4.0", tag="v0.4.1", notes=NOTES), "does not match")
        lost = Situation("0.4.0", tag="v0.4.0", notes=NOTES, tag_is_on_a_known_branch=False)
        self.assert_problem(lost, "on neither main nor release/v0.4.0")

    def test_release_notes_are_required_and_name_the_right_version(self):
        """リリースノートは、更新の知らせの窓にそのまま出る。前の版の写し間違いは、使う人の目に触れる。"""
        self.assert_problem(pull_request(notes=None), "RELEASE_NOTES/v0.4.0.md is missing")
        self.assert_problem(pull_request(notes=""), "the first line of RELEASE_NOTES/v0.4.0.md must be a heading")
        self.assert_problem(pull_request(notes=NOTES.replace("# らーく印刷 v0.4.0", "# らーく印刷 v0.3.3")), "heading")
        self.assert_problem(pull_request(notes=NOTES.replace(" v0.4.0 ", " v0.4.01 ")), "heading")
        self.assert_problem(pull_request(notes=NOTES.replace("Setup_0.4.0", "Setup_0.3.3")), "another version (0.3.3)")

    def test_notes_are_looked_at_wherever_a_release_is_prepared(self):
        """出す日になって、初めて足りないと分かるのでは遅い。ほかの作業のブランチでは、求めない。"""
        for now in (
            Situation("0.4.0", branch="release/v0.4.0"),
            pull_request(base="develop", notes=None),
            pull_request(head="feature", base="release/v0.4.0", notes=None),
        ):
            with self.subTest(now=now):
                self.assert_problem(now, "is missing")
        self.assertEqual(policy_problems(Situation("0.4.0", branch="feature")), [])

    def test_the_invisible_mark_that_windows_editors_write_is_no_reason_to_refuse(self):
        self.assertEqual(policy_problems(pull_request(notes=f"\ufeff{NOTES}")), [])

    def test_notes_with_pictures_are_refused(self):
        """アプリの中では絵が出ない（app/ui/notes_view.py）。書いた人は、GitHub の上で見えるので気づかない。"""
        for picture in ("![画面](https://example.com/a.png)", '<IMG src="a.png">'):
            self.assert_problem(pull_request(notes=f"{NOTES}\n{picture}\n"), "has a picture")
        self.assertEqual(policy_problems(pull_request(notes=f"{NOTES}\n[画面](https://example.com/a.png)\n")), [])

    def test_an_unfinished_template_may_stay_on_the_release_branch_but_not_go_out(self):
        draft = NOTES + "TODO: 書く\n"
        self.assertEqual(policy_problems(Situation("0.4.0", branch="release/v0.4.0", notes=draft)), [])
        self.assert_problem(pull_request(notes=draft), "still contains TODO")
        self.assert_problem(Situation("0.4.0", tag="v0.4.0", notes=draft), "still contains TODO")
        self.assert_problem(Situation("0.4.0", branch="main", notes=draft), "still contains TODO")

    def test_the_repository_itself_follows_the_policy(self):
        """いまの版のリリースノートが、いまの決まりを通ること。"""
        version = release.current_version()
        notes = release.notes_path(version).read_text(encoding="utf-8")
        self.assertEqual(policy_problems(Situation(version, branch=f"release/v{version}", notes=notes)), [])


class SituationTest(unittest.TestCase):
    """GitHub Actions の環境変数の読み方。間違えると、決まりの確かめが黙って素通りする。"""

    def situation(self, env: dict, pull: dict | None = None, ancestors: tuple[str, ...] = ()) -> Situation:
        def fake_git(*args):
            if args == ("branch", "--show-current"):
                return "here\n"
            if args[0] == "ls-remote":
                return "abc\trefs/tags/v0\n" if env.get("released") else ""
            if args[0] == "merge-base":
                return "START\n"
            return '__version__ = "0.1.0"\n' if args[1].startswith("START:") else '__version__ = "0.2.0"\n'

        with (
            mock.patch.object(release, "git", fake_git),
            mock.patch.object(release, "git_ok", lambda *args: args[-1] in ancestors),
            mock.patch.object(release, "open_pull_request", lambda branch: pull),
        ):
            return release.situation(env)

    def test_pull_request(self):
        env = {"GITHUB_EVENT_NAME": "pull_request", "GITHUB_REF": "refs/pull/1/merge"}
        now = self.situation({**env, "GITHUB_HEAD_REF": "a", "GITHUB_BASE_REF": "main"})
        self.assertEqual((now.head, now.base, now.branch, now.tag), ("a", "main", "", ""))
        self.assertEqual((now.version_before, now.version_at_base), ("0.1.0", "0.2.0"))

    def test_push_to_a_branch(self):
        now = self.situation({"GITHUB_EVENT_NAME": "push", "GITHUB_REF": "refs/heads/release/v1.0.0"})
        self.assertEqual((now.branch, now.head, now.base, now.tag), ("release/v1.0.0", "", "", ""))
        self.assertFalse(now.released)
        self.assertTrue(self.situation({"GITHUB_REF": "refs/heads/main", "released": "1"}).released)

    def test_tag(self):
        env = {"GITHUB_EVENT_NAME": "push", "GITHUB_REF": "refs/tags/v1.0.0"}
        self.assertEqual(self.situation(env).tag, "v1.0.0")
        self.assertFalse(self.situation(env).tag_is_on_a_known_branch)
        self.assertTrue(self.situation(env, ancestors=("origin/main",)).tag_is_on_a_known_branch)
        branch = f"origin/release/v{release.current_version()}"
        self.assertTrue(self.situation(env, ancestors=(branch,)).tag_is_on_a_known_branch)

    def test_a_run_started_by_hand_is_judged_like_its_pull_request(self):
        """手で回した run の合否は、プルリクエストの Merge gate に数えられる。ゆるく見ると、抜け道になる。"""
        env = {"GITHUB_EVENT_NAME": "workflow_dispatch", "GITHUB_REF": "refs/heads/feature"}
        now = self.situation(env, pull={"number": 1})
        self.assertEqual((now.head, now.base, now.branch), ("feature", "main", ""))
        self.assertEqual((now.version_before, now.version_at_base), ("0.1.0", "0.2.0"))
        self.assertEqual(self.situation(env).branch, "feature")
        # push の run と main は、プルリクエストとして見ない（main の版は、もう main にある版より新しくない）。
        for other in ({"GITHUB_EVENT_NAME": "push"}, {"GITHUB_REF": "refs/heads/main"}):
            now = self.situation({**env, **other}, pull={"number": 1})
            self.assertEqual((now.head, now.base, bool(now.branch)), ("", "", True))

    def test_on_a_developers_pc_the_current_branch_is_checked(self):
        self.assertEqual(self.situation({}).branch, "here")

    def test_the_notes_and_the_keys_of_this_very_version_are_looked_at(self):
        version = release.current_version()
        self.assertEqual(self.situation({}).notes, release.notes_path(version).read_text(encoding="utf-8"))
        with mock.patch.object(release, "current_version", lambda: "99.0.0"):
            self.assertIsNone(self.situation({}).notes)
        for keys, expected in (((), False), ((3,), True)):
            with mock.patch.object(release, "PUBLIC_KEYS", keys):
                self.assertIs(self.situation({}).can_verify_updates, expected)

    def test_open_pull_request_asks_only_for_open_ones_into_main(self):
        with mock.patch.object(release, "gh", return_value='[{"number": 5}]') as gh:
            self.assertEqual(release.open_pull_request("feature"), {"number": 5})
        self.assertEqual(gh.call_args.args[:2], ("pr", "list"))
        for pair in (("--head", "feature"), ("--base", "main"), ("--state", "open")):
            self.assertIn(pair, list(zip(gh.call_args.args, gh.call_args.args[1:])))
        with mock.patch.object(release, "gh", return_value="[]"):
            self.assertIsNone(release.open_pull_request("feature"))


class PrepareTest(unittest.TestCase):
    def setUp(self):
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.root = Path(holder.name)
        (self.root / "app").mkdir()
        (self.root / "RELEASE_NOTES").mkdir()
        (self.root / "app/version.py").write_bytes(b'__version__ = "0.3.3"\r\n')

    def test_the_version_and_a_notes_template_are_written(self):
        changed = release.prepare("0.3.4", self.root)
        self.assertEqual(changed, ["app/version.py", "RELEASE_NOTES/v0.3.4.md"])
        self.assertEqual((self.root / "app/version.py").read_bytes(), b'__version__ = "0.3.4"\r\n')
        notes = (self.root / "RELEASE_NOTES/v0.3.4.md").read_text(encoding="utf-8")
        self.assertEqual(release.notes_problems("0.3.4", notes, final=False), [])
        self.assertTrue(release.notes_problems("0.3.4", notes, final=True))

    def test_notes_that_are_already_written_are_kept(self):
        path = self.root / "RELEASE_NOTES/v0.3.4.md"
        path.write_text("書いた", encoding="utf-8")
        self.assertEqual(release.prepare("0.3.4", self.root), ["app/version.py"])
        self.assertEqual(path.read_text(encoding="utf-8"), "書いた")

    def test_going_back_or_an_odd_version_is_refused_without_writing(self):
        old, odd = "is not newer than the current version 0.3.3", "must be X.Y.Z with plain numbers"
        for version, words in (("0.3.3", old), ("0.3.2", old), ("0.4", odd), ("0.4.0-beta", odd)):
            with self.subTest(version=version), self.assertRaisesRegex(SystemExit, words):
                release.prepare(version, self.root)
        self.assertEqual((self.root / "app/version.py").read_bytes(), b'__version__ = "0.3.3"\r\n')
        self.assertEqual(list((self.root / "RELEASE_NOTES").iterdir()), [])

    def git(self, *args: str) -> str:
        who = ("-c", "user.name=x", "-c", "user.email=x@example.com", "-c", "core.autocrlf=false")
        done = subprocess.run(["git", *who, *args], cwd=self.root, check=True, capture_output=True, encoding="utf-8")
        return done.stdout

    def test_the_printed_steps_commit_everything_that_was_written(self):
        """入れ忘れると、CI の Version が「無い」と言って止まる。取り替えた公開鍵なら、古い鍵のまま公開される。"""
        keys = self.root / "app/update_keys.py"
        keys.write_text("PUBLIC_KEYS = ()", encoding="utf-8")
        self.git("init", "-q", "--template=")
        self.git("add", "--all")
        self.git("commit", "-q", "-m", "x")
        keys.write_text("PUBLIC_KEYS = (1, 2)", encoding="utf-8")
        prepare = release.prepare
        with (
            mock.patch.object(release, "prepare", lambda version: prepare(version, self.root)),
            contextlib.redirect_stdout(io.StringIO()) as output,
        ):
            self.assertEqual(release.main(["prepare", "0.3.4"]), 0)
        self.assertIn("written: app/version.py\nwritten: RELEASE_NOTES/v0.3.4.md\n", output.getvalue())
        self.assertIn("(write RELEASE_NOTES/v0.3.4.md)", output.getvalue())
        for step in re.findall(r"^  git (.*)", output.getvalue(), re.MULTILINE):
            self.git(*shlex.split(step))
        self.assertEqual(self.git("status", "--short"), "")
        self.assertEqual(self.git("branch", "--show-current"), "release/v0.3.4\n")

    def test_the_advice_for_missing_notes_can_be_followed(self):
        """言われたとおりに打つと、「その版は、いまの版より新しくない」と断られ、どうすればよいか分からなくなる。"""
        (problem,) = release.notes_problems("0.3.3", None, final=False)
        for version in re.findall(r"tools\.release prepare ([\d.]+)", problem):
            release.prepare(version, self.root)


LOCK = """certifi==2026.1.1 \\
    --hash=sha256:aa \\
    --hash=sha256:bb
    # via x
pyinstaller==6.1
pymupdf-lite==2.2.9
pyside6==6.1.2
pywin32==312 ; sys_platform == 'win32'
"""


class AssetsTest(unittest.TestCase):
    def setUp(self):
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.folder = Path(holder.name)
        self.installer = self.folder / "RakuPrint_Setup_0.4.0.exe"
        self.installer.write_bytes(b"installer")
        # 手元では、前の版のものが同じ場所に残っている。
        (self.folder / "RakuPrint_Setup_0.3.3.exe").write_bytes(b"old")

    def test_the_written_files_are_what_the_shipped_app_can_read(self):
        """v0.3.2 は、チェックサムに BOM が付いて、配ったアプリが更新を拒んだ。"""
        release.write_assets(self.folder, "0.4.0", LOCK)
        self.assertEqual(release.asset_problems(self.folder, "0.4.0"), [])
        raw = (self.folder / "SHA256SUMS.txt").read_bytes()
        digest = hashlib.sha256(b"installer").hexdigest()
        self.assertTrue(old_apps.accepts(raw, "RakuPrint_Setup_0.4.0.exe", digest))
        self.assertEqual(raw.splitlines(keepends=True)[0], f"{digest}  RakuPrint_Setup_0.4.0.exe\n".encode())
        self.assertNotIn(b"0.3.3", raw)

    def test_the_part_list_says_what_is_inside_and_on_what_terms(self):
        """あとで脆弱性が見つかったときに、その版に入っていたかを調べる。作るときにだけ使うもの（certifi）は載せない。"""
        release.write_assets(self.folder, "0.4.0", LOCK)
        listing = json.loads((self.folder / "RakuPrint_0.4.0.sbom.cdx.json").read_text(encoding="utf-8"))
        self.assertEqual((listing["bomFormat"], listing["specVersion"], listing["version"]), ("CycloneDX", "1.6", 1))
        self.assertRegex(listing["serialNumber"], r"^urn:uuid:[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$")
        app, *parts = licenses.load()
        product = {"type": "application", "name": "RakuPrint", "version": "0.4.0"}
        product |= {"licenses": [{"expression": "AGPL-3.0-only"}], "copyright": app.copyright}
        self.assertEqual(listing["metadata"]["component"], product)
        listed = {item["name"]: item for item in listing["components"]}
        self.assertEqual(
            {name: (item["type"], item["licenses"], item["copyright"]) for name, item in listed.items()},
            {part.name: ("library", [{"expression": part.license}], part.copyright) for part in parts},
        )
        # 版は、ロックにあるものはロックのもの。ほかは、いま入っているもの。
        python = platform.python_version()
        for name, version, purl in (
            ("PyMuPDF", "2.2.9", "pkg:pypi/pymupdf-lite@2.2.9"),
            ("pywin32", "312", "pkg:pypi/pywin32@312"),
            ("PyInstaller", "6.1", "pkg:pypi/pyinstaller@6.1"),
            ("Python", python, f"pkg:generic/python@{python}"),
        ):
            self.assertEqual((listed[name]["version"], listed[name]["purl"]), (version, purl))
        self.assertEqual(
            listed["PyMuPDF"]["externalReferences"],
            [
                {
                    "type": "source-distribution",
                    "url": "https://files.pythonhosted.org/packages/source/p/pymupdf-lite/pymupdf_lite-2.2.9.tar.gz",
                }
            ],
        )
        # 空の版や、空の番地を載せると、一覧として読めなくなる。
        self.assertEqual(listed["Microsoft Visual C++ Runtime"].keys(), {"type", "name", "licenses", "copyright"})

    def test_the_release_says_where_the_source_is(self):
        """AGPL と LGPL の部品は、落とすところのすぐ隣に、その版のソースの場所を書いて配る決まり。"""
        release.write_assets(self.folder, "0.4.0", LOCK)
        text = release.release_text(self.folder, "0.4.0", "o/r")
        notes, _, after = text.partition("\n\n## ライセンスとソース\n\n")
        self.assertEqual(notes, release.notes_path("0.4.0").read_text(encoding="utf-8").rstrip())
        self.assertIn("全体で [GNU AGPL 3.0](https://github.com/o/r/blob/v0.4.0/licenses/AGPL-3.0.txt) です", after)
        self.assertIn("保証はありません", after)
        links = dict(re.findall(r"^- \[(.+)\]\((https://\S+)\)$", after, re.MULTILINE))
        self.assertEqual(links.pop("らーく印刷 0.4.0"), "https://github.com/o/r/tree/v0.4.0")
        given = {part.name: part for part in licenses.load() if part.source}
        versions = {name: part.version() for name, part in given.items()}
        versions |= {"PyMuPDF": "2.2.9", "Qt for Python (PySide6, Shiboken6)": "6.1.2"}
        self.assertEqual(links, {f"{name} {versions[name]}": part.link(versions[name]) for name, part in given.items()})

    def test_the_real_lock_file_is_read_completely(self):
        """一覧から漏れた部品は、あとで脆弱性が見つかっても「入っていない」と答えることになる。"""
        lock = (release.ROOT / "requirements.lock").read_text(encoding="utf-8")
        found = [f"{name}=={version}" for name, version in release.locked_packages(lock).items()]
        self.assertEqual(found, [line.split()[0] for line in lock.splitlines() if re.match(r"[^\s#].*==", line)])
        names = {pin.partition("==")[0] for pin in found}
        self.assertLessEqual({"pyside6", "pymupdf-lite", "pywin32", "pyinstaller", "altgraph"}, names)

    def test_a_missing_installer_stops_the_build(self):
        self.installer.unlink()
        with self.assertRaisesRegex(SystemExit, "RakuPrint_Setup_0.4.0.exe was not built"):
            release.write_assets(self.folder, "0.4.0", LOCK)

    def test_every_defect_of_the_files_is_reported(self):
        release.write_assets(self.folder, "0.4.0", LOCK)
        sums = self.folder / "SHA256SUMS.txt"
        good = sums.read_bytes()
        parts = self.folder / "RakuPrint_0.4.0.sbom.cdx.json"
        cases = {
            "BOM": (sums, b"\xef\xbb\xbf" + good),
            "CRLF": (sums, good.replace(b"\n", b"\r\n")),
            "installer changed": (self.installer, b"tampered"),
            "part list changed": (parts, b"{}"),
        }
        for label, (path, data) in cases.items():
            with self.subTest(label):
                before = path.read_bytes()
                path.write_bytes(data)
                (problem,) = release.asset_problems(self.folder, "0.4.0")
                self.assertIn("SHA256SUMS.txt is not the plain list of these files", problem)
                path.write_bytes(before)
        sums.unlink()
        self.assertEqual(release.asset_problems(self.folder, "0.4.0"), ["missing: SHA256SUMS.txt"])

    def test_the_build_command_writes_all_files_of_this_version(self):
        with (
            mock.patch.object(release, "current_version", lambda: "0.4.0"),
            contextlib.redirect_stdout(io.StringIO()) as output,
        ):
            self.assertEqual(release.main(["assets", str(self.folder)]), 0)
        self.assertEqual(release.asset_problems(self.folder, "0.4.0"), [])
        listing = json.loads((self.folder / "RakuPrint_0.4.0.sbom.cdx.json").read_text(encoding="utf-8"))
        self.assertGreater(len(listing["components"]), 5)
        self.assertEqual(output.getvalue().split()[2::3], release.built_names("0.4.0"))

    def verify(self, fingerprint: str) -> tuple[int, str]:
        with (
            mock.patch.object(release, "current_version", lambda: "0.4.0"),
            contextlib.redirect_stdout(io.StringIO()) as output,
        ):
            code = release.main(["verify", str(self.folder), "--fingerprint", fingerprint])
        return code, output.getvalue()

    def test_files_replaced_between_two_jobs_are_noticed(self):
        """成果物は、同じ run のほかのジョブからも差し替えられる。中身とチェックサムを、そろえて替えられたとき。"""
        release.write_assets(self.folder, "0.4.0", LOCK)
        made = hashlib.sha256((self.folder / "SHA256SUMS.txt").read_bytes()).hexdigest()
        self.assertEqual(self.verify(made)[0], 0)
        # 渡し忘れ（空）を、「比べるものが無いから通す」にしない。
        self.assertEqual(self.verify("")[0], 1)
        self.installer.write_bytes(b"evil")
        release.write_assets(self.folder, "0.4.0", LOCK)
        code, output = self.verify(made)
        self.assertEqual((release.asset_problems(self.folder, "0.4.0"), code), ([], 1))
        self.assertIn("is not the one that Build made in this run", output)

    def test_the_shipped_app_picks_the_right_files_in_any_order(self):
        """名前の付け方を変えると、配ったアプリが部品の一覧をチェックサムと取り違えたりする。"""
        names = release.asset_names("0.4.0")
        self.assertIn("update.json", names)
        for listed in (names, names[::-1], names[1:] + names[:1]):
            self.assertEqual(release.old_app_problems([{"name": name} for name in listed], "0.4.0"), [])
        for extra, lost in (("Another_Setup.exe", "installer"), ("sha256.txt", "checksum list")):
            with self.subTest(extra=extra):
                (problem,) = release.old_app_problems([{"name": name} for name in [extra, *names]], "0.4.0")
                self.assertEqual(problem, f"the apps already in use would not pick the {lost}")


class SignTest(unittest.TestCase):
    """release.yml の sign の「更新の情報に署名する」段。"""

    def setUp(self):
        holder = tempfile.TemporaryDirectory()
        self.addCleanup(holder.cleanup)
        self.folder = Path(holder.name)
        (self.folder / "RakuPrint_Setup_0.4.0.exe").write_bytes(b"installer")
        release.write_assets(self.folder, "0.4.0", LOCK)
        notes = self.folder / "notes.md"
        notes.write_bytes("\ufeff# らーく印刷 v0.4.0\n".encode())
        self.key = make_key("usual")
        self.signed: list[tuple[bytes, str]] = []
        # もう配った版と、その版が信じている鍵。
        self.published: dict[str, list[str] | None] = {"v0.3.3": None}
        for name, value in {
            "current_version": lambda: "0.4.0",
            "notes_path": lambda version: notes,
            "PUBLIC_KEYS": (self.key.public, make_key("spare").public),
            "sign": self.sign,
            "git": self.git,
            "git_ok": lambda *args: self.published[args[-1].split(":")[0]] is not None,
        }.items():
            patcher = mock.patch.object(release, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def sign(self, message: bytes, private_key: str) -> bytes:
        self.signed.append((message, private_key))
        return self.key.sign(message)

    def git(self, *args: str) -> str:
        if args[0] == "tag":
            return "\n".join(self.published)
        tag, _, path = args[-1].partition(":")
        self.assertEqual(path, "app/update_keys.py")
        return "".join(f"    0x{make_key(name).public:X},\n" for name in self.published[tag])

    def run_sign(self, **env) -> int:
        given = {"UPDATE_SIGNING_KEY": "PEM", "GITHUB_SHA": "abc", **env}
        with contextlib.redirect_stdout(io.StringIO()) as self.output, mock.patch.dict(os.environ, given):
            return release.main(["sign", str(self.folder)])

    def test_the_app_can_read_what_is_written(self):
        self.assertEqual(self.run_sign(), 0)
        payload = open_sealed((self.folder / "update.json").read_bytes(), [self.key.public])
        update = read_manifest(payload)
        self.assertEqual((update.version, update.notes), ("0.4.0", "# らーく印刷 v0.4.0\n"))
        self.assertEqual(json.loads(payload)["commit"], "abc")
        self.assertEqual((update.size, update.sha256), (9, hashlib.sha256(b"installer").hexdigest()))
        self.assertRegex(update.published_at, r"^20\d\d-\d\d-\d\dT[\d:]{8}\+00:00$")
        self.assertEqual([private_key for _message, private_key in self.signed], ["PEM"])
        self.assertNotIn("PEM", self.output.getvalue())

    def refused(self, words: str, **env):
        with self.assertRaises(SystemExit) as stopped:
            self.run_sign(**env)
        self.assertIn(words, str(stopped.exception))
        self.assertFalse((self.folder / "update.json").exists())

    def test_an_empty_key_is_explained(self):
        """workflow の渡し忘れでは、エラーにならずに、空の値が来る。"""
        self.refused("UPDATE_SIGNING_KEY is empty", UPDATE_SIGNING_KEY="")
        self.assertEqual(self.signed, [])

    def test_a_key_the_app_does_not_know_is_refused(self):
        """取り替えた公開鍵を commit し忘れたまま出すと、配った先の全員が「本物だと確かめられない」で止まる。"""
        self.key = make_key("stranger")
        self.refused("the app would refuse update.json")

    def test_a_replaced_key_has_to_be_in_the_version_too(self):
        """漏れた鍵を予備と取り替えても、公開鍵を commit し忘れると、新しい版まで、漏れた鍵を信じたままになる。"""
        self.key = make_key("spare")
        self.refused("commit the file that scripts/setup-signing.ps1 wrote")

    def test_a_changed_installer_is_not_signed(self):
        (self.folder / "RakuPrint_Setup_0.4.0.exe").write_bytes(b"other")
        self.refused("SHA256SUMS.txt is not the plain list of these files")
        self.assertEqual(self.signed, [])

    def test_the_version_in_use_must_know_the_key(self):
        """鍵の取り替え方を間違えると、使っている全員が更新できなくなり、出してからでは直せない。"""
        self.published |= {"v0.3.10": ["old", "old spare"], "v0.3.9": ["usual"]}
        self.refused("v0.3.10 would refuse this update")
        # タグから出すときは、いま作っている版のタグも、もうある。それと比べて「大丈夫」と言わない。
        self.published["v0.4.0"] = ["usual"]
        self.refused("v0.3.10 would refuse this update")
        # 漏れた鍵の代わりに、前の版がもう信じている予備を使うのが、正しい取り替え方。
        self.published["v0.3.10"] = ["old", "usual"]
        self.assertEqual(self.run_sign(), 0)
        self.assertNotIn("::warning::", self.output.getvalue())

    def test_versions_left_behind_by_two_changes_are_named(self):
        self.published |= {"v0.3.9": ["older", "old"], "v0.3.10": ["old", "usual"], "v0.5.0": ["newer"]}
        self.assertEqual(self.run_sign(), 0)
        self.assertEqual(self.output.getvalue().count("::warning::"), 1)
        self.assertIn("::warning::v0.3.9 cannot verify this update", self.output.getvalue())

    def test_a_description_of_another_installer_is_noticed(self):
        sealed = make_manifest(make_update(b"installer", "0.4.0"), self.key)
        digest = hashlib.sha256(b"installer").hexdigest()
        self.assertEqual(release.manifest_problems(sealed, "0.4.0", 9, digest), [])
        for case in (("0.4.1", 9, digest), ("0.4.0", 8, digest), ("0.4.0", 9, "0" * 64)):
            with self.subTest(case=case):
                self.assertEqual(release.manifest_problems(sealed, *case), ["update.json describes another installer"])
        # 署名は合っていても、アプリが読めない形なら、公開する前に止める。
        nonsense = seal(b"{}", self.key.sign(signed_bytes(b"{}")))
        (problem,) = release.manifest_problems(nonsense, "0.4.0", 9, digest)
        self.assertIn("the app would refuse update.json", problem)

    def test_a_checkout_without_tags_is_not_taken_as_nobody_is_locked_out(self):
        """release.yml から fetch-depth: 0 が消えると、配った版の鍵を 1 つも見ないまま、署名が通る。"""
        self.published.clear()
        self.refused("no version tags")


class KeyFileTest(unittest.TestCase):
    """秘密の鍵を、openssl に渡すところ。"""

    def sign(self, exit_code: int = 0) -> bytes:
        def run(command, input, **_options):
            self.command, self.message = " ".join(command), input
            self.key_file = Path(command[command.index("-sign") + 1])
            self.written = self.key_file.read_text(encoding="ascii")
            return subprocess.CompletedProcess(command, exit_code, b"signature", b"unable to load SECRET")

        with mock.patch("subprocess.run", run):
            return release.sign(b"message", "SECRET")

    def test_the_key_is_seen_by_openssl_only_and_is_gone_afterwards(self):
        """引数は、同じ機械のほかのプログラムからも見える。残ったファイルは、あとの step が持ち出せる。"""
        self.assertEqual((self.sign(), self.message, self.written), (b"signature", b"message", "SECRET"))
        self.assertNotIn("SECRET", self.command)
        self.assertFalse(self.key_file.parent.exists())
        with self.assertRaisesRegex(SystemExit, "UPDATE_SIGNING_KEY must be a PEM private key") as stopped:
            self.sign(exit_code=1)
        self.assertNotIn("SECRET", str(stopped.exception))
        self.assertFalse(self.key_file.parent.exists())


class OpensslTest(unittest.TestCase):
    """本物の openssl で作った署名を、アプリの確かめ方が通すこと（この 2 つだけが、リリースとアプリの接点）。"""

    def setUp(self):
        if not shutil.which("openssl"):
            # CI では必ず動かす。手元に無い人のテストまでは止めない。
            self.assertNotIn("CI", os.environ, "openssl is missing on the runner")
            self.skipTest("openssl is not installed")

        make = ["openssl", "genpkey", "-quiet", "-algorithm", "RSA", "-pkeyopt", "rsa_keygen_bits:3072"]
        self.pem = subprocess.run(make, capture_output=True, text=True, check=True).stdout
        show = ["openssl", "rsa", "-noout", "-modulus"]
        modulus = subprocess.run(show, input=self.pem, capture_output=True, text=True, check=True).stdout
        self.public = int(modulus.strip().removeprefix("Modulus="), 16)

    def test_a_signature_made_by_openssl_is_accepted(self):
        message = "署名の対象".encode()
        signature = release.sign(message, self.pem)
        self.assertTrue(is_signed_by(self.public, message, signature))
        self.assertFalse(is_signed_by(self.public, message + b"x", signature))
        with self.assertRaises(SystemExit) as stopped:
            release.sign(message, "not a key")
        self.assertNotIn("not a key", str(stopped.exception))

    def test_the_steps_as_the_workflows_run_them(self):
        """小さなリポジトリで、決まりの確かめから、鍵を渡して署名し、アプリが通すところまで。次の版の準備も。

        英語や日本語の Windows の Python は、何も言わないと、ファイルを UTF-8 で読まない。言い忘れは、警告で止まる。
        """
        repo = Path(self.enterContext(tempfile.TemporaryDirectory(ignore_cleanup_errors=True)))
        for folder in ("app", "tools", "RELEASE_NOTES", "out"):
            (repo / folder).mkdir()
        for name in ("app/__init__.py", "app/update_assets.py", "app/update_signature.py", "tools/__init__.py"):
            shutil.copyfile(release.ROOT / name, repo / name)
        for name in ("app/licenses.py", "tools/old_apps.py", "tools/release.py", "requirements.lock"):
            shutil.copyfile(release.ROOT / name, repo / name)
        shutil.copytree(release.ROOT / "licenses", repo / "licenses")
        (repo / "app/version.py").write_text('__version__ = "0.4.0"\n', encoding="utf-8")
        (repo / "app/update_keys.py").write_text(f"PUBLIC_KEYS = (0x{self.public:X},)\n", encoding="utf-8")
        (repo / "RELEASE_NOTES/v0.4.0.md").write_text(NOTES, encoding="utf-8")
        (repo / "out/RakuPrint_Setup_0.4.0.exe").write_bytes(b"installer")
        who = ("-c", "user.name=x", "-c", "user.email=x@example.com")
        for command in ("init -q --template=", "remote add origin .", "add app", "commit -q -m x", "tag v0.3.9"):
            subprocess.run(["git", *who, *command.split()], cwd=repo, check=True, capture_output=True)
        env = {"GITHUB_EVENT_NAME": "push", "GITHUB_REF": "refs/heads/main", "GITHUB_SHA": "abc"}
        env |= {"UPDATE_SIGNING_KEY": self.pem}
        strict = ("-S", "-X", "utf8=0", "-X", "warn_default_encoding", "-W", "error::EncodingWarning")
        output = ""
        for command in ("check", "assets out", "sign out", "prepare 0.4.1"):
            # 部品の一覧だけは、部品を入れてあるところ（build.yml）で作る。ほかは、標準ライブラリだけで動くこと（-S）。
            flags = strict[1:] if command == "assets out" else strict
            done = subprocess.run(
                [sys.executable, *flags, "-m", "tools.release", *command.split()],
                cwd=repo,
                env={**os.environ, **env},
                capture_output=True,
                encoding="utf-8",
            )
            output += done.stdout + done.stderr
            self.assertEqual(done.returncode, 0, output)
        update = read_manifest(open_sealed((repo / "out/update.json").read_bytes(), [self.public]))
        self.assertEqual((update.version, update.notes, update.size), ("0.4.0", NOTES, len(b"installer")))
        self.assertIn("signed update.json for RakuPrint_Setup_0.4.0.exe", output)
        self.assertIn("リリースノート", (repo / "RELEASE_NOTES/v0.4.1.md").read_text(encoding="utf-8"))
        for line in self.pem.splitlines():
            self.assertNotIn(line, output)


def entry(tag: str, draft: bool = False, prerelease: bool = False) -> dict:
    return {"tag_name": tag, "draft": draft, "prerelease": prerelease}


class DecideTest(unittest.TestCase):
    MAIN = "refs/heads/main"

    def test_a_new_version_on_main_is_published_as_the_latest(self):
        plan = decide(self.MAIN, "0.4.0", False, [entry("v0.3.3"), entry("v0.3.2")])
        self.assertEqual((plan.publish, plan.latest), (True, True))

    def test_nothing_happens_when_the_version_is_already_out(self):
        self.assertFalse(decide(self.MAIN, "0.3.3", True, [entry("v0.3.3")]).publish)
        self.assertFalse(decide("refs/tags/v0.3.3", "0.3.3", True, [entry("v0.3.3")]).publish)

    def test_main_leaves_a_tag_that_was_pushed_by_hand_to_its_own_run(self):
        plan = decide(self.MAIN, "0.4.0", True, [])
        self.assertEqual((plan.publish, plan.latest), (False, False))
        self.assertIn("tag v0.4.0 already exists (its own run publishes it)", plan.reason)
        self.assertTrue(decide("refs/tags/v0.4.0", "0.4.0", True, []).publish)

    def test_a_fix_for_an_old_line_does_not_become_the_latest(self):
        """0.4.0 を使っている人への知らせが止まり、入れ直した人が 0.3.5 に戻ってしまう。"""
        plan = decide("refs/tags/v0.3.5", "0.3.5", True, [entry("v0.4.0"), entry("v0.3.4")])
        self.assertEqual((plan.publish, plan.latest), (True, False))

    def test_versions_are_compared_as_numbers(self):
        self.assertTrue(decide(self.MAIN, "0.3.10", False, [entry("v0.3.9")]).latest)

    def test_a_draft_left_by_a_failed_run_does_not_count_as_published(self):
        plan = decide(self.MAIN, "0.4.0", False, [entry("v0.4.0", draft=True), entry("v9.0.0", draft=True)])
        self.assertEqual((plan.publish, plan.latest), (True, True))

    def test_an_upgrade_is_tried_from_the_newest_version_that_is_not_newer(self):
        """0.4.0 を出したあとに 0.3.10 を作るときは、0.3.9 から。同じ版の作り直しは、その版から。"""
        published = [entry(tag) for tag in ("v0.4.0", "v0.3.9", "v0.3.2", "v0.1.0")]
        unfinished = [entry("v0.3.10", draft=True), entry("v0.3.10", prerelease=True)]
        for version, expected in (("0.3.10", "v0.3.9"), ("0.3.9", "v0.3.9"), ("0.5.0", "v0.4.0")):
            with self.subTest(version=version):
                self.assertEqual(release.previous(version, [*unfinished, *published]), expected)
        # 字の順で選ぶと、v0.3.9 のほうが v0.3.10 より新しく見える。
        self.assertEqual(release.previous("0.3.11", [entry("v0.3.9"), entry("v0.3.10"), entry("v0.3.8")]), "v0.3.10")

    def test_a_trial_version_does_not_take_the_latest_mark_away(self):
        """「プレリリース」は、アプリが見る「最新」には入らない。その番号に遠慮すると、誰にも知らせが出ない。"""
        self.assertTrue(decide(self.MAIN, "0.4.0", False, [entry("v0.5.0", prerelease=True)]).latest)

    def test_other_refs_never_publish(self):
        for ref in ("refs/heads/release/v0.4.0", "refs/tags/v0.4.1", "refs/pull/1/merge", ""):
            with self.subTest(ref=ref):
                plan = decide(ref, "0.4.0", True, [])
                self.assertEqual((plan.publish, plan.reason), (False, f"{ref} is neither main nor tag v0.4.0"))

    def test_a_release_that_is_no_version_does_not_take_the_latest_mark_away(self):
        """資料などを置いたリリースのタグの数字と比べると、そのあとのどの版にも「最新」が付かず、誰にも知らせが出ない。"""
        self.assertTrue(decide(self.MAIN, "0.4.0", False, [entry("v0.3.3"), entry("samples-2026")]).latest)


class FakeGitHub:
    """GitHub の代わり。`gh`・`git ls-remote`・使う人の道（fetch）に、渡された指定のとおりに答える。"""

    WITH_VALUE = {"--repo", "--title", "--notes", "--target"}

    def __init__(self):
        self.releases = [{**entry("v0.3.3"), "assets": [], "latest": True}]
        self.tags = {"v0.3.3": "old commit"}
        self.calls: list[tuple] = []
        self.contents: dict[tuple[str, str], bytes] = {}
        # 置く途中と、公開したあとで、ファイルに起きること。None を返すと、届かない。
        self.receive = self.serve = lambda _name, data: data
        # ハッシュ（digest）を計算し終わるまでに、一覧を何回見られるか。
        self.hashing = 0

    def find(self, tag: str) -> dict:
        return next(item for item in self.releases if item["tag_name"] == tag)

    def git(self, *args: str) -> str:
        assert args[:3] == ("ls-remote", "--tags", "origin"), args
        refs = {f"refs/tags/{tag}": commit for tag, commit in self.tags.items()}
        return "".join(f"{commit}\t{ref}\n" for ref, commit in refs.items() if ref in args[3:] or not args[3:])

    def fetch(self, url: str, **_options) -> bytes:
        """使う人に見えるもの。下書きは見えない。"""
        place, name = url.removeprefix("https://github.com/o/r/releases/").rsplit("/", 1)
        for item in self.releases:
            here = "latest/download" if item.get("latest") else None, f"download/{item['tag_name']}"
            if place in here and not item["draft"] and (item["tag_name"], name) in self.contents:
                return self.serve(name, self.contents[item["tag_name"], name])
        raise urllib.error.HTTPError(url, 404, "Not Found", None, None)

    def __call__(self, *args: str) -> str:
        self.calls.append(args)
        if args[0] == "api":
            return self.api(args)
        action, tag = args[1:3]
        options, files, rest = {}, [], list(args[3:])
        while rest:
            name, _, value = rest.pop(0).partition("=")
            if not name.startswith("--"):
                files.append(Path(name))
            else:
                options[name] = rest.pop(0) if name in self.WITH_VALUE else value or "true"
        assert (args[0], options["--repo"]) == ("release", "o/r"), args
        if "--verify-tag" in options and tag not in self.tags:
            raise SystemExit("gh release failed: tag doesn't exist in the repo")
        if action == "create":
            self.releases.append({**entry(tag), "assets": []})
        getattr(self, action)(self.find(tag), options, files)
        return ""

    def api(self, args: tuple[str, ...]) -> str:
        if args[-1] == "repos/o/r/releases/latest":
            return json.dumps(next(item for item in self.releases if item.get("latest")))
        size = int(args[-1].removeprefix("repos/o/r/releases?per_page="))
        pages = [self.releases[start : start + size] for start in range(0, len(self.releases), size)]
        text = [json.dumps(page) for page in (pages if "--paginate" in args else pages[:1])]
        for asset in (asset for item in self.releases for asset in item["assets"]):
            if asset.get("wait"):
                asset["wait"] -= 1
                asset["digest"] = None if asset["wait"] else asset["hash"]
        return f"[{','.join(text)}]" if "--slurp" in args else "".join(text)

    def create(self, item: dict, options: dict[str, str], files: list[Path]) -> None:
        self.upload(item, options, files)
        self.edit(item, {"--draft": "false", **options}, [])

    def upload(self, item: dict, options: dict[str, str], files: list[Path]) -> None:
        for path in files:
            old = [asset for asset in item["assets"] if asset["name"] == path.name]
            if old and "--clobber" not in options:
                raise SystemExit(f"gh release upload failed: asset under the same name already exists: {path.name}")
            data = self.receive(path.name, path.read_bytes())
            if data is None:
                continue
            asset = {"name": path.name, "hash": f"sha256:{hashlib.sha256(data).hexdigest()}", "wait": self.hashing}
            asset["digest"] = None if self.hashing else asset["hash"]
            item["assets"] = [asset for asset in item["assets"] if asset not in old] + [asset]
            self.contents[item["tag_name"], path.name] = data

    def edit(self, item: dict, options: dict[str, str], _files: list[Path]) -> None:
        item |= {name: value for name, value in options.items() if name in self.WITH_VALUE}
        item["draft"] = options.get("--draft", str(item["draft"]).lower()) == "true"
        if not item["draft"]:
            # タグが無ければ、公開した瞬間に GitHub が打つ。場所を渡していなければ、そのときの main の先頭に。
            self.tags.setdefault(item["tag_name"], item.get("--target", "tip of main"))
            if options.get("--latest", "true") == "true":
                for other in self.releases:
                    other["latest"] = other is item


class PublishTest(unittest.TestCase):
    ENV = {"GITHUB_REPOSITORY": "o/r", "GITHUB_REF": "refs/heads/main", "GITHUB_SHA": "abc123"}

    def setUp(self):
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory()))
        (self.folder / "RakuPrint_Setup_0.4.0.exe").write_bytes(b"installer")
        release.write_assets(self.folder, "0.4.0", LOCK)
        (self.folder / "update.json").write_bytes(make_manifest(make_update(b"installer", "0.4.0")))
        self.github = FakeGitHub()
        for name, value in {
            "PUBLIC_KEYS": (make_key().public,),
            "fetch": self.github.fetch,
            "gh": self.github,
            "git": self.github.git,
            "current_version": lambda: "0.4.0",
        }.items():
            self.enterContext(mock.patch.object(release, name, value))
        self.sleep = self.enterContext(mock.patch("time.sleep"))

    def publish(self, **env) -> int:
        with (
            contextlib.redirect_stdout(io.StringIO()) as self.output,
            mock.patch.dict(os.environ, {**self.ENV, **env}),
        ):
            return release.main(["publish", str(self.folder)])

    def writes(self) -> list[tuple]:
        return [call for call in self.github.calls if call[0] == "release"]

    def assert_published(self, commit: str) -> dict:
        item = self.github.find("v0.4.0")
        self.assertEqual((item["draft"], item["--title"], self.github.tags["v0.4.0"]), (False, "v0.4.0", commit))
        self.assertEqual(item["--notes"], release.release_text(self.folder, "0.4.0", "o/r"))
        for name in release.asset_names("0.4.0"):
            self.assertEqual(self.github.contents["v0.4.0", name], (self.folder / name).read_bytes(), name)
        self.assertEqual(len(item["assets"]), 4)
        return item

    def assert_not_published(self, words: str) -> None:
        with self.assertRaises(SystemExit) as stopped:
            self.publish()
        self.assertIn(words, str(stopped.exception))
        self.assertNotIn("v0.4.0", self.github.tags)
        self.assertTrue(self.github.find("v0.3.3")["latest"])

    def test_the_files_are_uploaded_to_a_draft_and_published_in_one_last_step(self):
        """公開してからファイルを足すと、その間に更新を確かめた人が「インストーラーが無い」と言われる。"""
        self.assertEqual(self.publish(), 0)
        create, publish = self.writes()
        self.assertEqual((create[1], "--draft" in create, publish[1]), ("create", True, "edit"))
        self.assertTrue(self.assert_published("abc123")["latest"])
        self.assertIn("published v0.4.0 (latest: True)", self.output.getvalue())

    def test_a_tag_pushed_by_hand_is_used_as_it_is(self):
        self.github.releases.append({**entry("v0.5.0"), "assets": []})
        self.github.tags["v0.4.0"] = "def456"
        self.assertEqual(self.publish(GITHUB_REF="refs/tags/v0.4.0", GITHUB_SHA="def456"), 0)
        self.assertFalse(self.assert_published("def456").get("latest", False))
        self.assertTrue(all("--target" not in call for call in self.writes()))

    def test_a_tag_that_was_taken_back_is_not_made_again(self):
        """承認を待つあいだに、やめるつもりで消したタグ。打ち直すと、やめたはずの版が公開される。"""
        tags = self.github.tags

        def gone_after_the_last_look(*args: str) -> str:
            seen = self.github.git(*args)
            if "refs/tags/v0.4.0^{}" in args:
                del tags["v0.4.0"]
            return seen

        for before, git in (({}, self.github.git), ({"v0.4.0": "abc123"}, gone_after_the_last_look)):
            with self.subTest(before), mock.patch.object(release, "git", git), self.assertRaises(SystemExit):
                tags.update(before)
                self.publish(GITHUB_REF="refs/tags/v0.4.0")
            self.assertNotIn("v0.4.0", tags)
            self.assertTrue(self.github.find("v0.3.3")["latest"])

    def test_a_draft_left_by_a_failed_run_is_continued(self):
        """前の回の途中の下書きには、別の commit と、別の中身のファイルが付いている。"""
        old = {"name": "RakuPrint_Setup_0.4.0.exe", "digest": "sha256:00"}
        self.github.releases.append({**entry("v0.4.0", draft=True), "--target": "older commit", "assets": [old]})
        self.assertEqual(self.publish(), 0)
        self.assert_published("abc123")
        self.assertEqual(len(self.github.releases), 2)

    def test_a_damaged_upload_is_never_published(self):
        self.github.receive = lambda _name, data: data + b"x"
        self.assert_not_published("the draft was not published:\nRakuPrint_0.4.0.sbom.cdx.json on GitHub differs from")
        self.assertTrue(self.github.find("v0.4.0")["draft"])

    def test_an_upload_that_got_lost_is_never_published(self):
        """インストーラーの無い版が「最新」になると、使う人の全員が、更新に失敗する。"""
        self.github.receive = lambda name, data: None if name == "update.json" else data
        self.assert_not_published("not uploaded: update.json")

    def test_the_hashes_are_waited_for(self):
        """GitHub は、置いてから少しあとにハッシュを出す。待たないと、正しく置けたのに公開が止まる。"""
        self.github.hashing = 4
        self.assertEqual(self.publish(), 0)
        self.assert_published("abc123")
        self.assertEqual([call.args for call in self.sleep.call_args_list], [(5,)] * 4)

    def test_files_that_nobody_could_check_are_not_published(self):
        self.github.hashing = 99
        self.assert_not_published("differs from the file that was tested")
        self.assertLess(self.sleep.call_count, 10)

    def test_a_draft_that_disappears_is_explained(self):
        """人が、画面から下書きを消したとき。"""
        with mock.patch.object(self.github, "create", lambda *_args: self.github.releases.pop()):
            with self.assertRaisesRegex(SystemExit, "the draft for v0.4.0 disappeared"):
                self.publish()

    def test_an_extra_file_on_the_draft_stops_the_release(self):
        """余計な .exe や、SHA256 を名前に含むものがあると、配ったアプリが取り違える。"""
        extra = {"name": "SHA256SUMS.txt.asc", "digest": "sha256:00"}
        self.github.releases.append({**entry("v0.4.0", draft=True), "assets": [extra]})
        self.assert_not_published("unexpected file on the release: SHA256SUMS.txt.asc")
        self.assertTrue(self.github.find("v0.4.0")["draft"])

    def test_bad_local_files_stop_before_anything_is_written(self):
        (self.folder / "RakuPrint_Setup_0.4.0.exe").write_bytes(b"other")
        self.assert_not_published("SHA256SUMS.txt is not the plain list of these files")
        self.assertEqual(self.writes(), [])

    def test_an_update_information_the_app_would_refuse_is_never_published(self):
        """署名の無い（合わない）まま公開すると、新しいアプリの人には、更新が「本物でない」としか見えない。"""
        for label, data in {
            "another key": make_manifest(make_update(b"installer", "0.4.0"), make_key("stranger")),
            "another file": make_manifest(make_update(b"other", "0.4.0")),
            "nonsense": b"{}",
        }.items():
            with self.subTest(label):
                (self.folder / "update.json").write_bytes(data)
                self.assert_not_published("update.json")
        self.assertEqual(self.writes(), [])

    def test_a_version_published_meanwhile_is_left_alone(self):
        """plan のジョブのあとに、ほかの run が公開した。リリースが 100 を超えても、気づくこと。"""
        self.assertEqual(self.publish(), 0)
        self.github.releases[:0] = [{**entry(f"v0.2.{number}"), "assets": []} for number in range(100)]
        self.github.calls.clear()
        self.assertEqual(self.publish(), 0)
        self.assertIn("nothing to do: v0.4.0 is already published", self.output.getvalue())
        self.assertEqual(self.writes(), [])

    def test_a_tag_pushed_meanwhile_is_left_to_its_own_run(self):
        """別の commit を指しているかもしれない。そのまま公開すると、タグのソースと、配ったものの中身が食い違う。"""
        self.github.tags["v0.4.0"] = "another commit"
        self.assertEqual(self.publish(), 0)
        self.assertEqual(self.writes(), [])

    def test_problems_seen_after_publishing_turn_the_run_red(self):
        self.github.serve = lambda name, data: data + b"x" if name.endswith(".exe") else data
        self.assertEqual(self.publish(), 1)
        self.assertIn("::error::update.json describes another installer", self.output.getvalue())

    def test_a_release_that_does_not_become_the_latest_turns_the_run_red(self):
        with mock.patch.object(release, "becomes_latest", return_value=False):
            self.assertEqual(self.publish(), 1)
        self.assertIn("will not offer this update", self.output.getvalue())

    def plan(self, **env) -> str:
        out = self.folder / "output"
        out.write_text("before=1\n", encoding="utf-8")
        given = {**self.ENV, "GITHUB_OUTPUT": str(out), **env}
        with contextlib.redirect_stdout(io.StringIO()) as self.output, mock.patch.dict(os.environ, given):
            self.assertEqual(release.main(["plan"]), 0)
        return out.read_text(encoding="utf-8").removeprefix("before=1\n")

    def test_the_plan_is_written_for_the_next_job(self):
        self.assertEqual(self.plan(), "publish=true\nversion=0.4.0\n")
        self.assertEqual(self.output.getvalue(), "publish: True (v0.4.0 is not published yet); latest: True\n")
        # ここが true のままだと、文書を直すたびに、公開の承認を求められる。
        self.github.releases.append({**entry("v0.4.0"), "assets": []})
        self.assertEqual(self.plan(), "publish=false\nversion=0.4.0\n")
        # 手元で見るだけのとき。
        self.assertEqual(self.plan(GITHUB_OUTPUT=""), "")
        self.assertIn("publish: False (v0.4.0 is already published)", self.output.getvalue())

    def test_the_starting_point_of_the_upgrade_test_is_printed_alone(self):
        """build.yml は、出た文字をそのまま、落とす版のタグとして使う。"""
        with contextlib.redirect_stdout(io.StringIO()) as output, mock.patch.dict(os.environ, self.ENV):
            self.assertEqual(release.main(["previous"]), 0)
        self.assertEqual(output.getvalue(), "v0.3.3\n")

    def test_a_rerun_after_a_bad_download_stays_red_until_the_download_is_good(self):
        """公開したあとの確かめで落ちた run を回し直すと、「やることは無い」で緑になり、届かないままでも気づけない。"""
        self.github.serve = lambda name, data: data + b"x" if name.endswith(".exe") else data
        self.assertEqual(self.publish(), 1)
        self.assertEqual(self.publish(), 1)
        self.github.serve = lambda _name, data: data
        self.assertEqual(self.publish(), 0)

    def test_a_tag_that_was_moved_after_the_build_is_not_published(self):
        """承認を待つあいだに直して打ち直すと、直す前のインストーラーが、直したあとのタグの名前で公開される。"""
        self.github.tags["v0.4.0"] = "the fixed commit"
        with self.assertRaisesRegex(SystemExit, "no longer points to"):
            self.publish(GITHUB_REF="refs/tags/v0.4.0", GITHUB_SHA="the commit that was built")
        self.assertEqual(self.writes(), [])


class DownloadedReleaseTest(unittest.TestCase):
    """公開したあと、使う人と同じ道で落として確かめる段。"""

    def setUp(self):
        self.place = "https://github.com/o/r/releases/download/v0.4.0"
        digest = hashlib.sha256(b"installer").hexdigest()
        self.served = {
            f"{self.place}/RakuPrint_Setup_0.4.0.exe": b"installer",
            f"{self.place}/SHA256SUMS.txt": f"{digest}  RakuPrint_Setup_0.4.0.exe\n".encode(),
            f"{self.place}/update.json": make_manifest(make_update(b"installer", "0.4.0")),
        }
        for target, name, value in (
            (release, "PUBLIC_KEYS", (make_key().public,)),
            (release.urllib.request, "urlopen", self.urlopen),
        ):
            patcher = mock.patch.object(target, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    def urlopen(self, request, timeout: float):
        self.assertGreater(timeout, 0)
        # 認証を付けると、使う人には見えないもの（下書きなど）まで受け取れて、「届く」と言ってしまう。
        self.assertNotIn("Authorization", request.headers)
        return io.BytesIO(self.served[request.full_url])

    def test_new_and_old_apps_accept_the_downloaded_files(self):
        self.assertEqual(release.download_problems("o/r", "0.4.0"), [])

    def test_a_line_that_breaks_once_does_not_turn_a_good_release_red(self):
        """もう公開したあとなので、赤くなると、持ち主は、出たのか出ていないのか分からない。"""
        installer = f"{self.place}/RakuPrint_Setup_0.4.0.exe"
        breaks = [
            urllib.error.HTTPError(installer, 404, "Not Found", None, None),
            http.client.RemoteDisconnected("closed"),
            http.client.IncompleteRead(b"inst"),
        ]

        def urlopen(request, timeout: float):
            if breaks and request.full_url == installer:
                raise breaks.pop()
            return self.urlopen(request, timeout)

        with mock.patch.object(release.urllib.request, "urlopen", urlopen), mock.patch("time.sleep") as sleep:
            self.assertEqual(release.download_problems("o/r", "0.4.0"), [])
            self.assertEqual([call.args for call in sleep.call_args_list], [(5,)] * 3)
            # いつまでも切れるなら、黙って終わらない。
            breaks += [ConnectionResetError()] * 9
            with self.assertRaises(ConnectionResetError):
                release.download_problems("o/r", "0.4.0")

    def test_a_damaged_installer_is_noticed_by_both(self):
        self.served[f"{self.place}/RakuPrint_Setup_0.4.0.exe"] = b"something else"
        self.assertEqual(len(release.download_problems("o/r", "0.4.0")), 2)

    def test_a_checksum_list_the_old_apps_cannot_read_is_noticed(self):
        """v0.3.2 は、一覧の先頭の BOM 1 つで、配った先の全員の更新が止まった。"""
        self.served[f"{self.place}/SHA256SUMS.txt"] = b"\xef\xbb\xbf" + self.served[f"{self.place}/SHA256SUMS.txt"]
        (problem,) = release.download_problems("o/r", "0.4.0")
        self.assertIn("the apps already in use would refuse", problem)

    def test_waiting_for_the_latest_mark_gives_up_after_a_while(self):
        """2 つの口（API と update.json）の片方だけが新しい間は、まだ全員には届かない。"""
        latest = "https://github.com/o/r/releases/latest/download/update.json"
        self.served[latest] = self.served[f"{self.place}/update.json"]
        with (
            mock.patch.object(release, "gh", return_value='{"tag_name": "v0.4.0"}') as gh,
            mock.patch("time.sleep") as sleep,
        ):
            self.assertTrue(release.becomes_latest("o/r", "0.4.0"))
            self.assertEqual((gh.call_count, sleep.call_count), (1, 0))
            self.served[latest] = make_manifest(make_update(b"installer", "0.3.9"))
            self.assertFalse(release.becomes_latest("o/r", "0.4.0", attempts=3))
            self.assertEqual(gh.call_count, 4)
            # GitHub が切り替えるまで、あいだを置く。続けて尋ねるだけだと、うまくいった公開が、赤くなる。
            self.assertEqual([call.args[0] for call in sleep.call_args_list if call.args[0]], [5, 5])
            self.served[latest] = self.served[f"{self.place}/update.json"]
            gh.return_value = '{"tag_name": "v0.3.9"}'
            self.assertFalse(release.becomes_latest("o/r", "0.4.0", attempts=2))

    def test_the_release_before_may_have_no_update_information_or_another_key(self):
        """「最新」は少し遅れて切り替わる。v0.3.3 までには update.json が無く、待つあいだは 404 が返る。"""
        latest = "https://github.com/o/r/releases/latest/download/update.json"
        missing = urllib.error.HTTPError(latest, 404, "Not Found", None, None)
        old = io.BytesIO(make_manifest(make_update(b"old", "0.3.9"), make_key("stranger")))
        new = io.BytesIO(self.served[f"{self.place}/update.json"])
        answers = [missing, http.client.IncompleteRead(b""), old, new]
        with (
            mock.patch.object(release.urllib.request, "urlopen", side_effect=answers),
            mock.patch.object(release, "gh", return_value='{"tag_name": "v0.4.0"}'),
            mock.patch("time.sleep") as sleep,
        ):
            self.assertTrue(release.becomes_latest("o/r", "0.4.0"))
        self.assertEqual(sleep.call_count, 3)


class RealGitTest(unittest.TestCase):
    """本物の git に尋ねるところ。尋ね方を間違えると、答えはいつも「無い」になり、決まりが黙って素通りする。

    main:           v0.3.3（鍵なし） → v0.4.0（usual と spare） → 0.4.1
    release/v0.5.0:                       └→ 0.5.0（いまここ）
    """

    @classmethod
    def setUpClass(cls):
        folder = Path(cls.enterClassContext(tempfile.TemporaryDirectory(ignore_cleanup_errors=True)))
        cls.repo = folder / "repo"
        cls.git(folder, "init", "-q", "--bare", "--template=", "origin.git")
        cls.git(folder, "init", "-q", "--template=", "-b", "main", "repo")
        with open(cls.repo / ".git" / "config", "a", encoding="utf-8") as config:
            config.write("[user]\n\tname = 人\n\temail = a@example.com\n[core]\n\tautocrlf = false\n")
            config.write('[remote "origin"]\n\turl = ../origin.git\n\tfetch = +refs/heads/*:refs/remotes/origin/*\n')
        (cls.repo / "app").mkdir()
        cls.commit("0.3.3")
        cls.git(cls.repo, "tag", "v0.3.3")
        keys = "".join(f"    0x{make_key(name).public:X},\n" for name in ("usual", "spare"))
        (cls.repo / "app/update_keys.py").write_text(f"PUBLIC_KEYS = (\n{keys})\n", encoding="utf-8")
        cls.commit("0.4.0")
        cls.git(cls.repo, "tag", "v0.4.0")
        cls.commit("0.4.1")
        cls.git(cls.repo, "switch", "-q", "-c", "release/v0.5.0", "v0.4.0")
        cls.commit("0.5.0")
        cls.git(cls.repo, "push", "-q", "origin", "main", "release/v0.5.0", "v0.3.3", "v0.4.0")

    @staticmethod
    def git(folder: Path, *args: str) -> None:
        subprocess.run(["git", *args], cwd=folder, check=True, capture_output=True)

    @classmethod
    def commit(cls, version: str) -> None:
        (cls.repo / "app/version.py").write_text(f'__version__ = "{version}"\n', encoding="utf-8")
        cls.git(cls.repo, "add", "--all")
        cls.git(cls.repo, "commit", "-q", "-m", f"版 {version}")

    def setUp(self):
        self.enterContext(mock.patch.object(release, "ROOT", self.repo))

    def situation(self, version: str, **env) -> Situation:
        with mock.patch.object(release, "current_version", lambda: version):
            return release.situation(env)

    def test_a_pull_request_is_compared_with_where_it_started_and_with_main_today(self):
        env = {"GITHUB_EVENT_NAME": "pull_request", "GITHUB_HEAD_REF": "release/v0.5.0", "GITHUB_BASE_REF": "main"}
        now = self.situation("0.5.0", **env)
        self.assertEqual((now.version_before, now.version_at_base, now.released), ("0.4.0", "0.4.1", False))

    def test_a_tag_must_be_on_main_or_on_the_branch_of_its_version(self):
        for version, known in (("0.5.0", True), ("0.4.0", False)):
            with self.subTest(version=version):
                now = self.situation(version, GITHUB_REF=f"refs/tags/v{version}")
                self.assertEqual((now.tag, now.tag_is_on_a_known_branch), (f"v{version}", known))

    def test_a_tag_on_github_is_seen_even_before_there_is_a_release(self):
        self.assertTrue(self.situation("0.4.0", GITHUB_REF="refs/heads/main").released)
        with mock.patch.object(release, "fetch_releases", lambda repo: []):
            for version, publish in (("0.4.0", False), ("0.5.0", True)):
                with mock.patch.object(release, "current_version", lambda version=version: version):
                    self.assertIs(release.make_plan("o/r", "refs/heads/main").publish, publish)

    def test_the_keys_of_every_published_version_are_found(self):
        payload = b"{}"
        for name, refused in (("usual", []), ("spare", []), ("stranger", ["v0.4.0"])):
            with self.subTest(key=name):
                sealed = seal(payload, make_key(name).sign(signed_bytes(payload)))
                self.assertEqual(release.locked_out(sealed, "0.5.0"), (refused, "v0.4.0"))

    def test_a_question_that_failed_is_not_the_answer_no(self):
        """GitHub が答えない日に「そのタグは無い」と読むと、もうある版を、別の中身で公開し直す。"""
        with self.assertRaises(subprocess.CalledProcessError):
            release.git("ls-remote", "--tags", "nowhere", "refs/tags/v0.4.0")


class CommandLineTest(unittest.TestCase):
    def test_every_command_reaches_its_function(self):
        for name, *rest in (
            ("check",),
            ("plan",),
            ("prepare", "9.9.9"),
            ("assets", "x"),
            ("sign", "x"),
            ("publish", "x"),
        ):
            with self.subTest(name), mock.patch.object(release, f"command_{name}", return_value=7) as called:
                self.assertEqual(release.main([name, *rest]), 7)
                self.assertEqual([str(item) for item in called.call_args.args if not isinstance(item, dict)], rest)

    def run_tool(self, *args: str) -> subprocess.CompletedProcess:
        # -S は、pip で入れた部品を見えなくする。公開するジョブには、1 つも入っていない。
        command = [sys.executable, "-S", "-m", "tools.release", *args]
        return subprocess.run(command, cwd=release.ROOT, capture_output=True, text=True)

    def test_the_publishing_jobs_need_nothing_from_outside(self):
        """外の部品を読み込む 1 行が混ざっても、手元と CI では動き、公開する日に初めて落ちる。"""
        done = self.run_tool("version")
        self.assertEqual((done.returncode, done.stdout.strip()), (0, release.current_version()), done.stderr)

    def test_a_refusal_stops_the_workflow(self):
        """終わりの値が 0 だと、次の step が、差し替えられたファイルに署名する。"""
        with tempfile.TemporaryDirectory() as folder:
            done = self.run_tool("verify", folder, "--fingerprint", "0" * 64)
        self.assertEqual((done.returncode, done.stderr), (1, ""))
        self.assertIn("::error::missing: RakuPrint_Setup_", done.stdout)

    def check(self, now: Situation) -> tuple[int, str]:
        with (
            mock.patch.object(release, "situation", lambda env: now),
            contextlib.redirect_stdout(io.StringIO()) as output,
        ):
            return release.main(["check"]), output.getvalue()

    def test_the_policy_check_names_every_problem(self):
        self.assertEqual(self.check(pull_request()), (0, "version 0.4.0 on release/v0.4.0 -> main\n"))
        code, output = self.check(pull_request(head="feature", notes=None))
        self.assertEqual((code, output.count("::error::")), (1, 2))

    def gh(self, code: str) -> str:
        """`gh` の代わりに Python を動かす。"""
        real = subprocess.run

        def run(command, **options):
            self.assertEqual(command[0], "gh")
            # 何も言わなければ、英語の Windows（build.yml の runner）の文字コードで読まれる。
            return real([sys.executable, "-c", code, *command[1:]], **{"encoding": "cp1252", **options})

        with mock.patch("subprocess.run", run):
            return release.gh("api", "repos/o/r/releases")

    def test_the_answer_of_github_is_read_as_it_is(self):
        code = "import sys; sys.stdout.buffer.write(f'{sys.argv[1:]} 版'.encode())"
        self.assertEqual(self.gh(code), "['api', 'repos/o/r/releases'] 版")

    def test_no_answer_from_github_stops_with_its_reason(self):
        """空の答えを「リリースは 1 つも無い」と読むと、もうある版を公開し直し、古い版に「最新」の印を付ける。"""
        with self.assertRaisesRegex(SystemExit, "gh api repos/o/r/releases failed: HTTP 502"):
            self.gh("import sys; print('[]'); sys.exit('HTTP 502')")


class VersionFileTest(unittest.TestCase):
    def test_a_file_without_a_version_stops(self):
        self.assertEqual(release.version_in('"""x"""\n__version__ = "1.2.3"\n'), "1.2.3")
        with self.assertRaisesRegex(SystemExit, "app/version.py has no __version__"):
            release.version_in("version = 1")


if __name__ == "__main__":
    unittest.main()
