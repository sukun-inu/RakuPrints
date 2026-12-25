"""毎日の見張り（tools/watch.py）。見張り自身が黙って壊れると、誰も気づかない。"""

import contextlib
import fnmatch
import io
import json
import os
import re
import runpy
import subprocess
import sys
import unittest
from pathlib import Path
from unittest import mock

from tools import audit, watch
from tools.audit import Finding
from tools.release import SOURCES_HEADING

FINDING = Finding("wheel", "1.0", "PYSEC-2026-1", ("CVE-2026-1", "GHSA-aaaa"), ("1.1",))
RUN = {"GITHUB_SERVER_URL": "https://github.com", "GITHUB_REPOSITORY": "o/r", "GITHUB_RUN_ID": "7"}
RUN_URL = "https://github.com/o/r/actions/runs/7"


def options(args: tuple[str, ...]) -> dict[str, str]:
    """`--名前 値` の並びを読む。値の無いもの（--force など）は空。"""
    following = [*args[1:], "--"]
    return {
        name: "" if value.startswith("--") else value for name, value in zip(args, following) if name.startswith("--")
    }


class FakeGitHub:
    """`gh` と `git show` の代わり。渡された指定のとおりに絞り、書き換える。余計な問い合わせは断る。"""

    def __init__(self):
        self.latest = "v0.4.0"
        self.tags = ["v0.4.0", "v0.3.10"]
        self.inno_setup = "is-7_0_0"
        self.files = {"v0.4.0:requirements.lock": "wheel==1.0 --hash=sha256:00\n"}
        self.assets = ["RakuPrint_Setup_0.4.0.exe", "SHA256SUMS.txt", "update.json"]
        self.runs: list[dict] = []
        self.texts: dict[str, str | None] = {}
        self.labels: set[str] = set()
        self.issues: list[dict] = []
        self.down = False

    def add_issue(self, title: str, labels: tuple[str, ...] = ("watch",), state: str = "open") -> dict:
        issue = {"number": len(self.issues) + 1, "title": title, "labels": set(labels), "state": state}
        self.issues.append({**issue, "body": "はじめの本文", "comments": []})
        return self.issues[-1]

    def __call__(self, *args: str, check: bool = True) -> str | None:
        if self.down:
            raise SystemExit("gh failed: HTTP 502")
        given = options(args)
        match args[:3]:
            case ("git", "show", place):
                if place not in self.files and check:
                    raise SystemExit(f"git show {place} failed")
                return self.files.get(place)
            case ("gh", "release", "view"):
                return json.dumps({"tagName": self.latest}) if given == {"--json": "tagName"} else self.latest
            case ("gh", "release", "download"):
                assert args[3] == self.latest, args
                for name in fnmatch.filter(self.assets, given.get("--pattern", "*")):
                    (Path(given["--dir"]) / name).touch()
                return ""
            case ("gh", "api", "repos/{owner}/{repo}/git/matching-refs/tags/v"):
                # 1 ページに 30 個まで。いちばん新しいものが、はじめのページにあるとは限らない。
                shown = self.tags if "--paginate" in given else self.tags[:30]
                refs = [{"ref": f"refs/tags/{tag}"} for tag in shown]
                return "".join(f"{ref['ref']}\n" for ref in refs) if given["--jq"] == ".[].ref" else json.dumps(refs)
            case ("gh", "api", "repos/jrsoftware/issrc/releases/latest"):
                return f"{self.inno_setup}\n" if given == {"--jq": ".tag_name"} else "{}"
            case ("gh", "api", "repos/{owner}/{repo}/releases?per_page=100"):
                # どの版も、別のページにあることにする。
                pages = [json.dumps([{"tag_name": tag, "body": text}]) for tag, text in self.texts.items()]
                shown = pages if "--paginate" in given else pages[:1]
                return f"[{','.join(shown)}]" if "--slurp" in given else "".join(shown)
            case ("gh", "run", "list"):
                asked = {name: given.get(f"--{name}") for name in ("workflow", "branch", "event", "status")}
                found = [
                    item for item in self.runs if all(value in (None, item[name]) for name, value in asked.items())
                ]
                shown = found[: int(given.get("--limit", 20))]
                return json.dumps([{name: item[name] for name in given["--json"].split(",")} for item in shown])
            case ("gh", "label", "create"):
                assert args[3] not in self.labels or "--force" in given, "the label exists already"
                self.labels.add(args[3])
                return ""
            case ("gh", "issue", action):
                return getattr(self, action)(args, given)
        raise AssertionError(f"unexpected command: {args}")

    def list(self, _args: tuple, given: dict[str, str]) -> str:
        found = [
            issue
            for issue in self.issues
            if given.get("--state", "open") in ("all", issue["state"])
            and ("--label" not in given or given["--label"] in issue["labels"])
        ]
        return json.dumps([{name: issue[name] for name in given["--json"].split(",")} for issue in found])

    def create(self, _args: tuple, given: dict[str, str]) -> str:
        assert given["--title"] and given["--body"], "gh would ask for them"
        assert given["--label"] in self.labels, "gh does not make a label by itself"
        self.add_issue(given["--title"], (given["--label"],))["body"] = given["--body"]
        return ""

    def edit(self, args: tuple, given: dict[str, str]) -> str:
        self.issues[int(args[3]) - 1]["body"] = given["--body"]
        return ""

    def close(self, args: tuple, given: dict[str, str]) -> str:
        issue = self.issues[int(args[3]) - 1]
        issue["state"] = "closed"
        issue["comments"].append(given["--comment"])
        return ""


class WatchTestCase(unittest.TestCase):
    def setUp(self):
        self.github = FakeGitHub()
        self.patch(watch, "run", self.run_command)

    def patch(self, target, name, value):
        patcher = mock.patch.object(target, name, value)
        patcher.start()
        self.addCleanup(patcher.stop)

    def run_command(self, *args: str, check: bool = True) -> str | None:
        return self.github(*args, check=check)

    def open_issues(self) -> list[int]:
        return [issue["number"] for issue in self.github.issues if issue["state"] == "open"]


class ReportTest(WatchTestCase):
    """見つけたことを Issue にするところ。"""

    def report(self, found: str) -> str:
        return watch.report("updates", found, RUN_URL)

    def test_something_new_opens_an_issue(self):
        self.assertEqual(self.report("届きません"), "opened")
        (issue,) = self.github.issues
        self.assertEqual((issue["title"], issue["labels"]), (watch.TITLES["updates"], {"watch"}))
        self.assertIn("届きません", issue["body"])
        self.assertIn(RUN_URL, issue["body"])

    def test_an_open_issue_is_updated_instead_of_opening_another_every_day(self):
        self.github.add_issue(watch.TITLES["vulnerabilities"])
        self.report("届きません")
        self.assertEqual(self.report("まだ届きません"), "updated")
        other, mine = self.github.issues
        self.assertIn("まだ届きません", mine["body"])
        self.assertEqual(other["body"], "はじめの本文")

    def test_only_its_own_issue_is_closed_when_all_is_well(self):
        self.github.add_issue(watch.TITLES["vulnerabilities"])
        for _twice in range(2):
            mine = self.github.add_issue(watch.TITLES["updates"])
        self.assertEqual(self.report(""), "closed")
        # 同じものが 2 つ開いていたら、両方。残ったほうは、直ったあとも「届きません」と言い続ける。
        self.assertEqual(self.open_issues(), [1])
        self.assertIn(RUN_URL, mine["comments"][0])

    def test_a_quiet_day_writes_nothing(self):
        self.github.add_issue(watch.TITLES["vulnerabilities"])
        before = json.dumps(self.github.issues, default=sorted)
        self.assertEqual(self.report(""), "nothing to report")
        self.assertEqual(json.dumps(self.github.issues, default=sorted), before)

    def test_an_issue_of_somebody_else_with_the_same_title_is_not_used(self):
        """公開のリポジトリなので、同じ題の Issue は誰でも立てられる。そこに書いた知らせは、立てた人が閉じて消せる。"""
        strange = self.github.add_issue(watch.TITLES["updates"], labels=())
        self.assertEqual(self.report("届きません"), "opened")
        self.assertEqual((strange["body"], len(self.github.issues)), ("はじめの本文", 2))
        self.assertEqual(self.report(""), "closed")
        self.assertEqual(self.open_issues(), [strange["number"]])

    def test_an_issue_that_was_closed_before_is_not_written_to(self):
        """閉じた Issue に書いても、誰の目にも入らない。"""
        self.github.add_issue(watch.TITLES["updates"], state="closed")
        self.github.labels.add("watch")
        self.assertEqual(self.report("届きません"), "opened")
        self.assertEqual(self.open_issues(), [2])


class VulnerabilitiesTest(WatchTestCase):
    def look(self, main=(), released=(), ignores: str = "") -> str:
        self.scanned: list[tuple[str, bool]] = []
        self.patch(audit, "scan_locks", lambda: list(main))
        self.patch(
            audit, "scan", lambda path, hashed: self.scanned.append((path.read_text("utf-8"), hashed)) or list(released)
        )
        self.patch(audit, "IGNORE_FILE", mock.Mock(read_text=lambda encoding: ignores))
        return watch.vulnerabilities()

    def test_a_finding_only_in_the_released_version_counts(self):
        """main では直っていても、使う人のところで動いているのは公開した版のほう。"""
        text = self.look(released=[FINDING])
        self.assertIn("v0.4.0", text)
        # 表の形が崩れると、Issue の上で 1 行の文字の固まりになる。
        self.assertIn(
            "| 部品 | 版 | 番号 | 直った版 |\n|---|---|---|---|\n"
            "| wheel | 1.0 | [PYSEC-2026-1](https://osv.dev/vulnerability/PYSEC-2026-1)、CVE-2026-1 | 1.1 |\n\n",
            text,
        )
        self.assertIn("### main\n\nありません。\n\n###", text)
        for advice in ("python tools/lock.py --upgrade", "main で直しただけでは使う人に届かない"):
            self.assertIn(advice, text)

    def test_a_finding_only_in_main_counts_too(self):
        text = self.look(main=[Finding("a", "1", "GHSA-b"), Finding("b", "1", "GHSA-c", (), ("2", "3"))])
        self.assertIn("| a | 1 | [GHSA-b](https://osv.dev/vulnerability/GHSA-b) | まだ無い |\n| b | 1 |", text)
        self.assertIn("| 2、3 |", text)

    def test_nothing_found_is_silent(self):
        self.assertEqual(self.look(), "")

    def test_what_was_decided_to_pass_is_silent_until_it_expires(self):
        decision = '[[ignore]]\nid = "CVE-2026-1"\nreason = "x"\nexpires = {}-01-01\n'
        self.assertEqual(self.look([FINDING], [FINDING], decision.format(2999)), "")
        text = self.look([FINDING, Finding("a", "1", "GHSA-b")], [], decision.format(2999))
        self.assertIn("GHSA-b", text)
        self.assertNotIn("PYSEC-2026-1", text)
        self.assertIn("PYSEC-2026-1", self.look([FINDING], [], decision.format(2020)))

    def test_the_lock_of_the_released_version_is_the_one_checked(self):
        self.look()
        self.assertEqual(self.scanned, [("wheel==1.0 --hash=sha256:00\n", True)])

    def test_old_releases_without_a_lock_are_read_from_their_requirements(self):
        """v0.3.3 までは requirements.lock が無い。"""
        self.github.files = {"v0.4.0:requirements.txt": "setuptools==83.0.0  # 日本語\n"}
        self.look()
        self.assertEqual(self.scanned, [("setuptools==83.0.0  # 日本語\n", False)])

    def test_a_released_version_that_cannot_be_read_stops_the_watch(self):
        """タグの無い checkout で動かしたとき。空の一覧を調べて「ありません」と言わない。"""
        self.github.files = {}
        with self.assertRaises(SystemExit):
            self.look()
        self.assertEqual(self.scanned, [])


class UpdatesTest(WatchTestCase):
    """いちばん新しい版が、使う人に届く形になっているか。"""

    GOOD = {"ok": True, "latest": "0.4.0"}

    def setUp(self):
        super().setUp()
        self.setups: list[tuple[str, ...]] = []
        self.slept: list[float] = []
        self.patch(watch.time, "sleep", self.slept.append)

    def run_command(self, *args: str, check: bool = True, env: dict[str, str] | None = None) -> str | None:
        if args[0] in ("gh", "git"):
            return super().run_command(*args, check=check)
        # 本物のインストーラーは動かさない。渡されたファイルが、落としたものであることだけ見る。
        assert Path(args[0]).is_file(), args
        assert env and "GH_TOKEN" not in env, "the installer could write to the repository"
        self.setups.append(args)
        return ""

    def look(self, *results: dict) -> str:
        left = list(results)
        self.asked: list[Path] = []
        self.patch(watch, "check_update", lambda exe, _output: self.asked.append(exe) or left.pop(0))
        with contextlib.redirect_stdout(io.StringIO()):
            return watch.updates()

    def test_the_installed_app_is_the_one_asked(self):
        # チェックサムや、展開版の exe を、インストーラーとして動かさない。
        self.github.assets = ["RakuPrint.exe", *self.github.assets]
        self.assertEqual(self.look(self.GOOD), "")
        (setup,) = self.setups
        self.assertEqual(Path(setup[0]).name, "RakuPrint_Setup_0.4.0.exe")
        folder = next(part for part in setup if part.startswith("/DIR=")).removeprefix("/DIR=")
        self.assertEqual(self.asked, [Path(folder) / "RakuPrint.exe"])
        # どれか 1 つでも欠けると、誰も押せない窓を出したまま、時間切れまで止まる。
        self.assertLessEqual({"/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/CURRENTUSER"}, set(setup))

    def test_the_first_version_with_the_check_is_watched(self):
        """この次に出す版。ここを飛ばすと、出したその日から見張れない。"""
        self.github.latest, self.github.tags = "v0.3.4", ["v0.3.4", "v0.3.3"]
        self.look({"ok": True, "latest": "0.3.4"})
        self.assertEqual(len(self.asked), 1)

    def test_a_passing_trouble_opens_no_issue(self):
        self.assertEqual(self.look({"ok": False}, {"ok": False}, self.GOOD), "")
        self.assertEqual(self.slept, [60, 60])

    def test_a_lasting_trouble_is_reported_with_the_details(self):
        text = self.look(*[{"ok": False, "problem": "certificate", "detail": "証明書"}] * 3)
        self.assertIn('```json\n{\n  "ok": false,\n  "problem": "certificate",\n  "detail": "証明書"\n}\n```', text)
        self.assertIn("v0.4.0", text)

    def test_an_answer_about_another_version_is_a_trouble(self):
        """配布元が、古い更新の情報を返し続けている。"""
        self.assertIn("0.3.9", self.look(*[{"ok": True, "latest": "0.3.9"}] * 3))

    def test_a_newer_version_that_nobody_gets_is_reported(self):
        """「最新」の印を古い版に付け替えるだけで、使う人の全員を、古い版のままにしておける。"""
        self.github.tags = ["v0.4.0", "v0.10.0", "v0.9.0"]
        text = self.look()
        self.assertIn("いちばん新しい版は v0.10.0", text)
        self.assertIn("v0.4.0 です", text)
        self.assertEqual(self.asked, [])

    def test_the_newest_version_is_found_behind_the_first_page(self):
        """GitHub は 1 回に 30 個しか返さない。版が増えたある日から、見張りが黙って甘くなる。"""
        self.github.tags = [f"v0.3.{number}" for number in range(40)] + ["v0.4.0", "v0.5.0"]
        self.assertIn("いちばん新しい版は v0.5.0", self.look())

    def test_going_back_to_a_version_without_the_check_is_reported_too(self):
        """点検の無い版に「最新」の印を付け替えられたとき。「まだ調べられない」と流すと、いちばん困る替え方を見逃す。"""
        self.github.latest = "v0.3.3"
        self.assertIn("「最新」（Latest）の印が付いたリリースは v0.3.3 です", self.look())

    def test_versions_without_the_check_are_left_alone(self):
        """v0.3.3 に --check-update を渡すと、ふつうに画面が開いて、いつまでも終わらない。"""
        self.github.latest, self.github.tags = "v0.3.3", ["v0.3.3"]
        self.assertEqual(self.look(), "")
        self.assertEqual((self.asked, self.setups), ([], []))


class CheckUpdateTest(unittest.TestCase):
    def setUp(self):
        self.output = mock.MagicMock()

    def check(self, exists: bool) -> dict:
        self.output.exists.return_value = exists
        self.output.read_text.side_effect = lambda encoding: '{"ok": true, "detail": "届いた"}'
        with (
            mock.patch.dict(os.environ, {"GH_TOKEN": "secret"}),
            mock.patch("subprocess.run", return_value=subprocess.CompletedProcess([], 3)) as run,
        ):
            result = watch.check_update(Path("RakuPrint.exe"), self.output)
        # 落としたアプリに、このリポジトリに書ける鍵を渡さない。ほかの環境変数（TEMP など）は要る。
        self.assertEqual(os.environ.keys() - run.call_args.kwargs["env"].keys() - {"GH_TOKEN"}, set())
        self.assertNotIn("GH_TOKEN", run.call_args.kwargs["env"])
        self.assertEqual(run.call_args.args[0], ["RakuPrint.exe", "--check-update", str(self.output), "--download"])
        # 終わらないアプリを待ち続けると、ジョブが時間切れになるまで、何も言えない。
        self.assertTrue(run.call_args.kwargs.get("timeout"))
        # 前の回の結果を、今回のものとして読まない。
        self.output.unlink.assert_called_once_with(missing_ok=True)
        return result

    def test_the_report_of_the_app_is_read(self):
        self.assertEqual(self.check(exists=True), {"ok": True, "detail": "届いた"})

    def test_an_app_that_dies_before_writing_is_a_trouble(self):
        result = self.check(exists=False)
        self.assertEqual((result["ok"], "exit code 3" in result["problem"]), (False, True))

    def test_an_app_that_never_ends_is_a_trouble_too(self):
        """点検が終わらない版こそ、使う人は更新できない。見張りごと落ちると、run が赤くなるだけで、Issue は立たない。"""
        with mock.patch("subprocess.run", side_effect=subprocess.TimeoutExpired("RakuPrint.exe", 1)) as run:
            result = watch.check_update(Path("RakuPrint.exe"), self.output)
        self.assertFalse(result["ok"])
        self.assertIn("did not finish", result["problem"])
        # 3 回と、あいだの 1 分ずつが、ジョブの 60 分に収まる。
        self.assertLess(3 * run.call_args.kwargs["timeout"] + 2 * 60, 55 * 60)


class InnoSetupTest(WatchTestCase):
    def look(self, tag: str) -> str:
        self.github.inno_setup = tag
        return watch.inno_setup()

    def test_a_newer_version_is_reported(self):
        used = re.search(r'\$Version = "([\d.]+)"', watch.INNO_SETUP_SCRIPT.read_text("utf-8-sig"))[1]
        self.assertEqual(self.look("is-" + used.replace(".", "_")), "")
        self.assertEqual(self.look("is-6_7_4"), "")
        text = self.look("is-99_1_0")
        self.assertIn(f"いま使っているのは {used}、新しい版は 99.1.0 です", text)
        self.assertIn("scripts/ci/install-inno-setup.ps1", text)


class SourcesTest(WatchTestCase):
    """配っている版の全部について、ソースが、書いた場所にまだあるか。"""

    OLD, NEW, QT = (f"https://example.com/{name}" for name in ("mupdf-1.27.tar.gz", "mupdf-1.28.tar.gz", "qt/6.12/"))

    def setUp(self):
        super().setUp()
        self.github.texts = {
            "v0.5.0": f"# ノート\n\n[よそ](https://example.com/notes)\n\n{SOURCES_HEADING}\n\n"
            f"- [MuPDF 1.28]({self.NEW})\n- [Qt 6.12]({self.QT})\n",
            "v0.4.0": f"# ノート\n\n{SOURCES_HEADING}\n\n- [MuPDF 1.27]({self.OLD})\n- [Qt 6.12]({self.QT})\n",
            "v0.3.3": "# 場所を書いていない版",
            "v0.3.2": None,
        }
        self.sleep = self.enterContext(mock.patch("time.sleep"))

    def look(self, **answers) -> str:
        """`answers` は、場所ごとの、返事の並び（空なら、ある）。"""
        self.asked = []
        replies = {getattr(self, name): list(given) for name, given in answers.items()}

        def trouble(url: str) -> str:
            self.asked.append(url)
            return replies[url].pop(0) if replies.get(url) else ""

        self.patch(watch, "trouble", trouble)
        return watch.sources()

    def test_the_sources_of_all_releases_are_asked_for(self):
        """「最新」でない版も、置いてあるかぎり、配っている。同じ場所には、1 度だけ聞く。"""
        self.assertEqual(self.look(), "")
        self.assertEqual(sorted(self.asked), sorted([self.OLD, self.NEW, self.QT]))
        self.sleep.assert_not_called()

    def test_a_source_that_is_gone_is_reported_with_the_versions_that_need_it(self):
        found = self.look(QT=["HTTP 404"] * 3, OLD=["HTTP 410"] * 3)
        self.assertIn(f"- {self.QT} … HTTP 404（v0.5.0、v0.4.0）\n", found)
        self.assertIn(f"- {self.OLD} … HTTP 410（v0.4.0）\n", found)
        self.assertNotIn(self.NEW, found)
        self.assertIn("**直し方**", found)

    def test_a_passing_trouble_opens_no_issue(self):
        self.assertEqual(self.look(NEW=["timed out", "HTTP 503"]), "")
        self.assertEqual([call.args for call in self.sleep.call_args_list], [(60,)] * 2)
        # もう答えたところには、聞き直さない。
        self.assertEqual((self.asked.count(self.NEW), len(self.asked)), (3, 5))


class WeeklyTest(WatchTestCase):
    """月曜の検査を始めるのは機械なので、落ちても、GitHub からは誰にもメールが来ない。"""

    def ran(self, conclusion: str, workflow: str = "ci.yml", **changes: str) -> None:
        """新しいものほど前に並ぶ。"""
        run = {"workflow": workflow, "branch": "main", "event": "workflow_dispatch", "status": "completed", **changes}
        self.github.runs.insert(0, {**run, "conclusion": conclusion, "url": f"https://run/{len(self.github.runs)}"})

    def test_a_failure_is_reported_until_the_check_passes_again(self):
        self.assertEqual(watch.weekly(), "")
        for workflow in ("ci.yml", "codeql.yml"):
            with self.subTest(workflow=workflow):
                self.ran("failure", workflow)
                self.assertIn(f"- [{workflow}](https://run/{len(self.github.runs) - 1})（failure）", watch.weekly())
                # 承認を待つあいだに替わった run は、直ったことにも、落ちたことにもならない。
                self.ran("cancelled", workflow)
                self.assertIn(workflow, watch.weekly())
                # 直しを main に入れたとき。次の月曜まで待たない。
                self.ran("success", workflow, event="push")
                self.assertEqual(watch.weekly(), "")

    def test_other_runs_say_nothing_about_main_on_a_quiet_day(self):
        """人が push して落ちたものは、その人にメールが行く（承認を断ったときも、落ちたことになる）。"""
        self.ran("success")
        self.ran("failure", event="push")
        self.ran("cancelled")
        self.ran("failure", branch="feature")
        self.ran("", status="in_progress")
        self.assertEqual(watch.weekly(), "")


class MainTest(WatchTestCase):
    def main(self, topic: str) -> str:
        with contextlib.redirect_stdout(io.StringIO()) as printed:
            self.assertEqual(watch.main([topic], RUN), 0)
        return printed.getvalue()

    def test_every_topic_reports_under_its_own_title(self):
        self.assertEqual(watch.WATCHES.keys(), watch.TITLES.keys())
        self.assertEqual(len(set(watch.TITLES.values())), len(watch.TITLES))
        for number, topic in enumerate(watch.WATCHES):
            with self.subTest(topic=topic), mock.patch.dict(watch.WATCHES, {topic: lambda: "困ったこと"}):
                printed = self.main(topic)
                self.assertIn("困ったこと\nissue: opened", printed)
                issue = self.github.issues[number]
                self.assertEqual(issue["title"], watch.TITLES[topic])
                self.assertIn(RUN_URL, issue["body"])

    def test_a_quiet_day_says_so_in_the_log(self):
        with mock.patch.dict(watch.WATCHES, {"updates": lambda: ""}):
            self.assertEqual(self.main("updates"), "nothing found\nissue: nothing to report\n")

    def test_a_check_that_could_not_be_made_changes_no_issue(self):
        """GitHub が答えない日に「直りました」と閉じると、まだ届いていない更新を、誰も見なくなる。"""
        for topic in watch.WATCHES:
            self.github.add_issue(watch.TITLES[topic])
        self.github.down = True
        self.patch(audit, "scan_locks", lambda: [])
        for topic in watch.WATCHES:
            with self.subTest(topic=topic), self.assertRaises(SystemExit):
                self.main(topic)
        self.assertEqual(self.open_issues(), [1, 2, 3, 4, 5])


class CommandTest(unittest.TestCase):
    """外の命令の呼び方（本当に動かす）と、workflow からの呼ばれ方。"""

    def test_a_check_that_could_not_be_made_turns_the_run_red(self):
        """見張りが何もしないまま緑で終わると、止まっていることに、誰も気づかない。"""
        with (
            mock.patch("subprocess.run", return_value=subprocess.CompletedProcess([], 1, "", "HTTP 502")),
            mock.patch.object(sys, "argv", ["watch.py", "inno-setup"]),
            self.assertRaisesRegex(SystemExit, "failed: HTTP 502"),
        ):
            runpy.run_path(str(watch.ROOT / "tools" / "watch.py"), run_name="__main__")

    def test_the_answer_is_read_as_it_is_written(self):
        code = "import os, sys; sys.stdout.buffer.write((os.getcwd() + '|版').encode()); print('x', file=sys.stderr)"
        folder, text = watch.run(sys.executable, "-c", code).split("|")
        self.assertEqual((Path(folder), text), (watch.ROOT, "版"))

    def test_a_failing_command_stops_the_watch(self):
        """「調べられなかった」を「見つからなかった」にしない。"""
        command = (sys.executable, "-c", "import sys; print('half'); sys.exit('no permission')")
        self.assertIsNone(watch.run(*command, check=False))
        with self.assertRaisesRegex(SystemExit, "failed: no permission"):
            watch.run(*command)


if __name__ == "__main__":
    unittest.main()
