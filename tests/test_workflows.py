"""workflow・ビルド・設定ファイルどうしの噛み合わせ。

どれも、ずれても手元では何も起きず、CI かリリースの本番で初めて壊れる（または、黙って何も確かめなくなる）もの。
"""

import json
import re
import unittest
from pathlib import Path

from app.update_assets import installer_name
from tools import release

ROOT = Path(__file__).resolve().parents[1]
WORKFLOWS = sorted((ROOT / ".github/workflows").glob("*.yml"))


def read(path: str | Path) -> str:
    return (ROOT / path).read_text(encoding="utf-8")


def code(path: str | Path) -> str:
    """コメントだけの行を除いた中身。"""
    return "\n".join(line for line in read(path).splitlines() if not line.lstrip().startswith("#"))


def jobs(path: str | Path) -> dict[str, str]:
    """workflow のジョブの名前（鍵）と、その中身。"""
    body = code(path).split("\njobs:\n", 1)[1]
    parts = re.split(r"(?m)^  ([a-z][a-z0-9-]*):\n", body)
    return dict(zip(parts[1::2], parts[2::2]))


class WorkflowTest(unittest.TestCase):
    def test_the_merge_gate_waits_for_every_check(self):
        """main に入れてよいかは Merge gate だけを見る。needs に書き忘れた検査は、落ちていても入ってしまう。"""
        ci = jobs(".github/workflows/ci.yml")
        needed = re.search(r"needs: \[(.*?)\]", ci["gate"]).group(1).split(", ")
        self.assertEqual(sorted(needed), sorted(ci.keys() - {"gate", "release"}))
        self.assertIn("if: always()", ci["gate"])
        self.assertIn('.result == "success"', ci["gate"])

    def test_nothing_is_released_without_the_merge_gate(self):
        job = jobs(".github/workflows/ci.yml")["release"]
        self.assertIn("needs: [gate, build]", job)
        condition = re.search(r"if: (.*)", job).group(1)
        self.assertNotIn("always()", condition)
        self.assertIn("github.ref == 'refs/heads/main'", condition)
        self.assertIn("startsWith(github.ref, 'refs/tags/v')", condition)
        self.assertNotIn("pull_request", condition)

    def test_the_ruleset_requires_the_gate_by_its_exact_name(self):
        """名前がずれると、来ない検査を待ち続けて、誰も main に入れられなくなる。"""
        name = re.search(r"name: (.*)", jobs(".github/workflows/ci.yml")["gate"]).group(1)
        rules = json.loads(read(".github/rulesets/main.json"))["rules"]
        checks = next(rule["parameters"] for rule in rules if rule["type"] == "required_status_checks")
        self.assertEqual([item["context"] for item in checks["required_status_checks"]], [name])
        self.assertIn(f'context="{name}"', read(".github/workflows/ci.yml"))

    def test_every_outside_action_is_pinned_to_a_commit(self):
        """タグは、あとから別の中身に付け替えられる。ここが破られると、配るインストーラーをすり替えられる。"""
        used: dict[str, set[str]] = {}
        for path in WORKFLOWS:
            for target in re.findall(r"(?m)^ +(?:- )?uses: (\S+.*)", code(path)):
                if target.startswith("./"):
                    self.assertTrue((ROOT / target).is_file(), target)
                    continue
                self.assertRegex(target, r"^[\w.-]+/[\w./-]+@[0-9a-f]{40} # v\d+\.\d+\.\d+$", path.name)
                name, _, commit = target.partition("@")
                used.setdefault("/".join(name.split("/")[:2]), set()).add(commit)
        self.assertGreater(len(used), 3)
        for name, commits in used.items():
            self.assertEqual(len(commits), 1, f"{name} is used in more than one version")

    def test_the_default_token_can_only_read(self):
        for path in WORKFLOWS:
            with self.subTest(path.name):
                self.assertIn("\npermissions:\n  contents: read\n", code(path))
                self.assertNotIn("pull_request_target", code(path))
                self.assertNotIn("write-all", code(path))
                self.assertEqual(code(path).count("actions/checkout@"), code(path).count("persist-credentials: false"))

    def test_only_few_jobs_can_write_and_they_install_nothing(self):
        """書き込めるジョブに外の部品を入れると、その部品が乗っ取られたとき、配るものやコードを書き換えられる。"""
        writers = {("format.yml", "autofix"), ("release.yml", "publish"), ("watch.yml", "weekly")}
        # 呼び出す側。呼ばれた先のジョブに渡してよい上限を決めるだけで、自分では何も動かさない。
        callers = {("ci.yml", "format"), ("ci.yml", "release")}
        for path in WORKFLOWS:
            for name, body in jobs(path).items():
                with self.subTest(f"{path.name}/{name}"):
                    writes = bool(re.search(r"(contents|id-token|packages|actions): write", body))
                    self.assertEqual(writes, (path.name, name) in writers | callers)
                    if (path.name, name) in {*writers, ("release.yml", "sign")}:
                        self.assertNotIn("pip install", body)

    def test_the_signing_key_reaches_the_one_step_that_signs(self):
        """渡し忘れると、GitHub はエラーを出さずに空の値を渡す。渡しすぎると、ほかの step からも盗める。"""
        release_job = jobs(".github/workflows/ci.yml")["release"]
        self.assertIn("UPDATE_SIGNING_KEY: ${{ secrets.UPDATE_SIGNING_KEY }}", release_job)
        self.assertRegex(
            code(".github/workflows/release.yml"),
            r"\n    secrets:\n      UPDATE_SIGNING_KEY:\n        required: true\n",
        )
        sign = jobs(".github/workflows/release.yml")["sign"]
        users = [step for step in sign.split("      - name: ") if "secrets.UPDATE_SIGNING_KEY" in step]
        self.assertEqual(len(users), 1)
        self.assertIn("run: python3 -m tools.release sign installer_output", users[0])
        for path in WORKFLOWS:
            self.assertNotIn("secrets: inherit", code(path))
            expected = {"ci.yml": 1, "release.yml": 1}.get(path.name, 0)
            self.assertEqual(code(path).count("secrets.UPDATE_SIGNING_KEY"), expected, path.name)

    def test_nothing_is_signed_without_the_approval_of_the_owner(self):
        """承認は environment の release に付いている。別の名前のジョブで署名すると、誰にも聞かずに公開される。"""
        jobs_of = jobs(".github/workflows/release.yml")
        self.assertRegex(jobs_of["sign"], r"environment:\n      name: release\n")
        self.assertIn("needs: [plan, sign]", jobs_of["publish"])
        # 持ち主の承認が要るかどうかを決める形は、1 か所にだけ書く。
        self.assertIn('"required_reviewers"', read("scripts/release-environment.ps1"))
        for script in ("scripts/setup-github.ps1", "scripts/setup-signing.ps1"):
            self.assertIn("Get-ReleaseEnvironmentProblem $repo", read(script))

    def test_only_the_watch_has_a_schedule(self):
        """GitHub は、60 日動きが無いと、schedule を持つ workflow を止める。

        CI に付けて巻き込まれると、しばらくぶりに push したとき、検査が始まらず、Merge gate を待ったまま
        main に入れられない。
        """
        self.assertEqual([path.name for path in WORKFLOWS if "\n  schedule:" in code(path)], ["watch.yml"])
        started = re.findall(r"gh workflow run (\S+)", jobs(".github/workflows/watch.yml")["weekly"])
        self.assertEqual(started, ["ci.yml", "codeql.yml"])
        for name in started:
            self.assertIn("\n  workflow_dispatch:", code(f".github/workflows/{name}"))

    def test_the_weekly_check_never_asks_to_publish(self):
        """身に覚えのない日に承認の依頼が来ると、「よく分からないが押す」くせがつく。"""
        self.assertIn(
            "gh workflow run ci.yml --ref main -f only_check=true", jobs(".github/workflows/watch.yml")["weekly"]
        )
        self.assertIn("\n      only_check:\n", code(".github/workflows/ci.yml"))
        self.assertIn("&& !inputs.only_check &&", jobs(".github/workflows/ci.yml")["release"])

    def test_the_installer_is_kept_while_the_owner_has_not_approved_yet(self):
        """承認した日に、確かめたインストーラーがもう消えていると、公開できない。"""
        upload = jobs(".github/workflows/build.yml")["installer"].split("- name: ")[-1]
        self.assertGreaterEqual(int(re.search(r"retention-days: (\d+)", upload).group(1)), 30)

    def test_a_run_waiting_for_approval_does_not_hold_up_the_next_one(self):
        """main の run を 1 つの組にまとめると、承認を待つあいだ、次の commit の検査が始まらない。"""
        group = re.search(r"(?s)concurrency:\n  group: >-\n(.*?)\n  cancel", code(".github/workflows/ci.yml")).group(1)
        self.assertIn(
            "(github.ref == 'refs/heads/main' || startsWith(github.ref, 'refs/tags/')) && github.run_id", group
        )

    def test_every_job_has_a_time_limit(self):
        """止まったままのジョブは 6 時間居座り、その間リリースも待たされる。"""
        for path in WORKFLOWS:
            for name, body in jobs(path).items():
                with self.subTest(f"{path.name}/{name}"):
                    self.assertTrue("timeout-minutes:" in body or "    uses: ./" in body)

    def test_packages_are_installed_only_from_the_locks(self):
        for path in WORKFLOWS:
            for line in re.findall(r".*pip install.*", code(path)):
                self.assertRegex(line, r"--require-hashes( -r (tools/)?requirements\.lock)+$", path.name)

    def test_the_shards_of_the_mutation_job_match_its_command(self):
        """割る数とずれると、回らない変異ができる。"""
        job = jobs(".github/workflows/tests.yml")["mutation"]
        shards = re.search(r"shard: \[(.*?)\]", job).group(1).split(", ")
        self.assertEqual(shards, [str(number) for number in range(len(shards))])
        self.assertIn(f'"$SHARD/{len(shards)}"', job)

    def test_the_release_uses_the_artifact_that_was_tested(self):
        """公開するときに作り直すと、確かめたものと違うものを配ることになる。"""
        build, publish = read(".github/workflows/build.yml"), jobs(".github/workflows/release.yml")["publish"]
        self.assertIn("name: installer\n          path: installer_output/*", build)
        self.assertNotIn("build.ps1", publish)
        self.assertIn(f"RakuPrint_${{{{ needs.plan.outputs.version }}}}{release.sbom_name('X').split('X')[1]}", publish)

    def test_every_job_that_receives_the_installer_checks_it_first(self):
        """成果物は、同じ run のほかのジョブからも差し替えられる。受け取ったら、使う前に Build の出力と比べる。"""
        receivers = []
        for path in WORKFLOWS:
            for name, body in jobs(path).items():
                steps = body.split("      - name: ")
                for step, following in zip(steps, steps[1:] + [""]):
                    if "actions/download-artifact@" in step and "name: installer\n" in step:
                        receivers.append(name)
                        self.assertRegex(following, r"tools\.release verify installer_output --fingerprint", name)
        self.assertEqual(sorted(receivers), ["publish", "sign", "smoke"])
        self.assertIn(
            "fingerprint: ${{ needs.build.outputs.fingerprint }}", jobs(".github/workflows/ci.yml")["release"]
        )

    def test_the_ci_guide_names_every_workflow_and_check(self):
        """落ちた検査の名前で説明を引けること。"""
        guide = read("docs/CI.ja.md")
        for path in WORKFLOWS:
            self.assertIn(path.name, guide)
        for name in re.findall(r"(?m)^    name: (.*)", code(".github/workflows/ci.yml")):
            self.assertIn(name.split(" (")[0], guide)

    def test_a_certificate_is_made_only_for_the_files_that_were_checked(self):
        """release verify が見るのは、いまの版の 3 つだけ。`*` で選ぶと、成果物に混ぜられた別の .exe にも証明が付く。"""
        publish = jobs(".github/workflows/release.yml")["publish"]
        names = re.findall(r"(?:subject|sbom)-(?:path|checksums): (.*)", publish)
        self.assertEqual(len(names), 3)
        self.assertEqual([name for name in names if "*" in name], [])


class BuildFilesTest(unittest.TestCase):
    def test_the_version_is_written_in_one_place_only(self):
        """exe が v0.3.1〜v0.3.3 のあいだ 0.3.0 と名乗っていたのは、同じ版を 3 か所に手で書いていたため。"""
        version = release.current_version()
        for path in ("installer.iss", "RakuPrint.spec", "scripts/build.ps1", "pyproject.toml"):
            self.assertNotRegex(code(path), rf"(?<![\d.]){re.escape(version)}(?![\d.])", path)
        self.assertIn('GetStringFileInfo("dist\\RakuPrint\\RakuPrint.exe", "ProductVersion")', read("installer.iss"))

    def test_the_spec_reads_the_same_version_as_the_release_tool(self):
        pattern = re.search(r"re\.search\(r'(.*?)', Path", read("RakuPrint.spec")).group(1)
        self.assertEqual(re.search(pattern, read("app/version.py")).group(1), release.current_version())

    def test_the_app_id_never_changes(self):
        """変えると、もう入っているアプリの上に更新できず、2 つ並んで入る。"""
        script = read("installer.iss")
        self.assertIn('#define MyAppId "{{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}"', script)
        self.assertIn("\nAppId={#MyAppId}\n", script.replace("\r\n", "\n"))
        self.assertIn('$AppId = "{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}"', read("scripts/smoke-test.ps1"))

    def test_the_installer_is_named_the_way_the_updater_expects(self):
        base = re.search(r"OutputBaseFilename=(.*)", read("installer.iss")).group(1).strip()
        self.assertEqual(base.replace("{#MyAppVersion}", "1.2.3") + ".exe", installer_name("1.2.3"))

    def test_the_installer_is_built_with_the_inno_setup_written_down(self):
        """runner に入っている版は、イメージの更新で黙って変わり、上書き更新の動きも変わる。"""
        script = read("scripts/ci/install-inno-setup.ps1")
        version = re.search(r'\$Version = "([\d.]+)"', script).group(1)
        self.assertRegex(script, r'\$Sha256 = "[0-9a-f]{64}"')
        self.assertIn(f"#if Ver < EncodeVer({version.replace('.', ', ')})", read("installer.iss"))
        major = version.split(".")[0]
        for path in ("scripts/build.ps1", "scripts/ci/install-inno-setup.ps1", "docs/DEVELOPMENT.ja.md", "AGENTS.md"):
            self.assertEqual(set(re.findall(r"Inno Setup (\d+)", read(path))), {major}, path)
        job = jobs(".github/workflows/build.yml")["installer"]
        self.assertLess(job.index("install-inno-setup.ps1"), job.index("build.ps1"))

    def test_updates_still_find_the_versions_already_installed(self):
        """64 ビットの入れ方に変えると、これまでの版を見失い、上書きの代わりに 2 つ目が入る。"""
        script = code("installer.iss")
        self.assertNotIn("ArchitecturesInstallIn64BitMode", re.sub(r"(?m)^;.*$", "", script))
        self.assertNotIn("SetupArchitecture", script)

    def test_powershell_scripts_can_be_read_by_windows_powershell(self):
        """BOM が無いと、Windows PowerShell 5.1 は日本語のコメントを Shift_JIS として読み、次の行まで壊す。"""
        scripts = sorted([*(ROOT / "scripts").rglob("*.ps1"), *(ROOT / "e2e").glob("*.ps1")])
        self.assertGreater(len(scripts), 4)
        for path in scripts:
            data = path.read_bytes()
            self.assertTrue(data.isascii() or data.startswith(b"\xef\xbb\xbf"), path.name)

    def test_the_rulesets_can_be_read(self):
        targets = {}
        for path in (ROOT / ".github/rulesets").glob("*.json"):
            ruleset = json.loads(path.read_text(encoding="utf-8"))
            self.assertEqual(ruleset["enforcement"], "active")
            targets[path.stem] = ruleset["conditions"]["ref_name"]["include"]
        self.assertEqual(targets["version-tags"], ["refs/tags/v*"])
        self.assertEqual(targets["release-branches"], ["refs/heads/release/v*"])


if __name__ == "__main__":
    unittest.main()
