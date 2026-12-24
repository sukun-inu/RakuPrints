"""GitHub の設定をそろえるスクリプトと、更新の署名の鍵を作るスクリプト（scripts/setup-*.ps1）。

どちらも、持ち主が 1 回だけ流す。間違っていても、その場では何も起きず、鍵を盗まれたときか、配った先の全員が更新できなく
なったときに初めて分かる。本物の PowerShell で流し、GitHub（gh）だけを偽物にする。
"""

import json
import os
import re
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

from app.update_signature import open_sealed, seal, signed_bytes
from tools import release

SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
PASSPHRASE = "correct horse battery"

# GitHub の代わり。受け取った命令を書き留め、gh と同じ形で答える。スクリプトと同じ PowerShell の中の関数にしてあるのは、
# gh を 1 回呼ぶたびにプロセスを起こすと、それだけで何十秒もかかるため。
FAKE_GH = r"""
$ErrorActionPreference = "Stop"
$global:State = Get-Content -Raw -LiteralPath $env:FAKE_GH_STATE | ConvertFrom-Json -AsHashtable
function global:gh {
    $given = @($input) -join "`n"
    $words = @($args | ForEach-Object { "$_" })
    $State.calls += $words -join " "
    $global:LASTEXITCODE = 0
    $changing = $words -contains "-X"
    $place = "$($words -match '^(repos|users)/' | Select-Object -First 1)" -replace "^repos/owner/repo", ""
    $name = "$($words -match '^name=')" -replace "^name=", ""
    if ($words[0] -eq "repo") { return "owner/repo" }
    if ($words[0] -eq "secret" -and $words[1] -eq "list") { return $State.secrets }
    if ($words[0] -eq "secret") {
        if ($State.refuse_secret) { $global:LASTEXITCODE = 1 }
        else { $State.stored = @{ args = @($words | Select-Object -Skip 2); value = $given } }
        return
    }
    switch ($place) {
        "users/owner" { return "42" }
        "/environments/release" {
            if ($changing) {
                $shape = $given | ConvertFrom-Json
                $names = @{ 42 = "owner" }
                $reviewers = @($shape.reviewers | ForEach-Object {
                    @{ type = $_.type; reviewer = @{ login = $names[[int]$_.id] } }
                })
                $approval = @{ type = "required_reviewers"; reviewers = $reviewers }
                $State.environment = @{
                    protection_rules = @($approval, @{ type = "branch_policy" })
                    can_admins_bypass = $shape.can_admins_bypass -or $State.ignore_bypass
                }
            }
            if (-not $State.environment) { $global:LASTEXITCODE = 1; return }
            return $State.environment | ConvertTo-Json -Depth 9
        }
        "/environments/release/deployment-branch-policies" {
            if ($changing) { $State.places += $name }
            return $State.places
        }
        { $_ -match "^/rulesets" } {
            if ($changing) {
                $file = $words[[array]::IndexOf($words, "--input") + 1]
                $given = Get-Content -Raw -LiteralPath $file | ConvertFrom-Json
                $id = [int]($place -replace "^/rulesets/?", "")
                if ($id) { $State.rulesets[$id - 1].enforcement = $given.enforcement }
                else {
                    $id = $State.rulesets.Count + 1
                    $State.rulesets += @{ id = $id; name = $given.name; enforcement = $given.enforcement }
                }
            }
            return ConvertTo-Json @($State.rulesets)
        }
        default {
            if ($changing) { $State.settings += $place }
            elseif ($State.settings -contains $place) { return "true" }
            else { $global:LASTEXITCODE = 1 }
        }
    }
}
try { & ([scriptblock]::Create($env:FAKE_GH_COMMAND)) }
finally { $State | ConvertTo-Json -Depth 9 | Set-Content -LiteralPath $env:FAKE_GH_STATE }
"""


class SetupTestCase(unittest.TestCase):
    def setUp(self):
        if not shutil.which("pwsh"):
            # CI では必ず動かす。手元に無い人のテストまでは止めない。
            self.assertNotIn("CI", os.environ, "PowerShell 7 is missing on the runner")
            self.skipTest("PowerShell 7 is not installed")
        self.folder = Path(self.enterContext(tempfile.TemporaryDirectory(ignore_cleanup_errors=True)))
        self.root, self.usb, self.state_file = self.folder / "repo", self.folder / "usb", self.folder / "state.json"
        shutil.copytree(SCRIPTS, self.root / "scripts")
        shutil.copytree(SCRIPTS.parent / ".github" / "rulesets", self.root / ".github" / "rulesets")
        self.usb.mkdir()
        self.state = {
            **{"calls": [], "secrets": [], "stored": None, "refuse_secret": False, "ignore_bypass": False},
            **{"environment": None, "places": [], "rulesets": [], "settings": []},
        }
        self.keys_file = self.root / "app" / "update_keys.py"
        self.keys_file.parent.mkdir()
        self.keys_file.write_text('"""公開鍵。"""\n\nPUBLIC_KEYS: tuple[int, ...] = ()\n', encoding="utf-8")

    def run_script(self, command: str) -> str:
        """`command` を流して、画面に出たもの（失敗したら、そのわけも）を返す。"""
        self.state_file.write_text(json.dumps(self.state), encoding="utf-8")
        environment = {**os.environ, "FAKE_GH_STATE": str(self.state_file), "FAKE_GH_COMMAND": command}
        shell = ["pwsh", "-NoProfile", "-NonInteractive", "-Command", FAKE_GH]
        done = subprocess.run(shell, cwd=self.root, env=environment, capture_output=True, timeout=120)
        self.state = json.loads(self.state_file.read_text(encoding="utf-8"))
        self.failed = done.returncode != 0
        # エラーの文は、画面の幅で折り返される。
        text = re.sub(r"\x1b\[[\d;]*m", "", (done.stdout + done.stderr).decode("utf-8", "replace"))
        return re.sub(r"\s*\r?\n\s*\|?\s*", " ", text)


class GitHubSettingsTest(SetupTestCase):
    def setup_github(self, *options: str) -> str:
        return self.run_script(f"./scripts/setup-github.ps1 {' '.join(options)}")

    def test_everything_is_set_once_and_the_second_run_changes_nothing(self):
        shown = self.setup_github()
        self.assertFalse(self.failed, shown)
        self.assertIn("there is no environment 'release'", shown)
        self.assertEqual([call for call in self.state["calls"] if " -X " in f" {call} "], [])

        shown = self.setup_github("-Apply")
        self.assertFalse(self.failed, shown)
        environment = self.state["environment"]
        self.assertIs(environment["can_admins_bypass"], False)
        [reviewer] = environment["protection_rules"][0]["reviewers"]
        self.assertEqual(reviewer, {"type": "User", "reviewer": {"login": "owner"}})
        self.assertEqual(self.state["places"], ["main", "v*"])
        self.assertEqual([one["enforcement"] for one in self.state["rulesets"]], ["active"] * 3)

        before = {name: value for name, value in self.state.items() if name != "calls"}
        self.state["calls"] = []
        shown = self.setup_github("-Apply")
        self.assertNotRegex(shown, "changed|not set")
        self.assertEqual({name: value for name, value in self.state.items() if name != "calls"}, before)
        self.assertEqual([call for call in self.state["calls"] if " -X " in f" {call} "], [])

    def test_a_rule_that_was_switched_off_is_switched_on_again(self):
        """間違えたタグを消すには、いったん止めるしかない。戻し忘れると、main も公開した版も守られていない。"""
        self.setup_github("-Apply")
        self.state["rulesets"][0]["enforcement"] = "disabled"
        name = self.state["rulesets"][0]["name"]
        self.assertIn(f"not set  ruleset '{name}'", self.setup_github())
        self.setup_github("-Apply")
        self.assertEqual([one["enforcement"] for one in self.state["rulesets"]], ["active"] * 3)

    def test_a_setting_that_did_not_take_effect_is_not_reported_as_done(self):
        """承認を飛ばせるままなのに「変えた」と出ると、守られていると思い込む。"""
        self.state["ignore_bypass"] = True
        shown = self.setup_github("-Apply")
        self.assertTrue(self.failed)
        self.assertIn("still not safe for the signing key: administrators can skip the approval", shown)


class SigningKeyTest(SetupTestCase):
    def setUp(self):
        super().setUp()
        rules = [{"type": "required_reviewers", "reviewers": [{"type": "User", "reviewer": {"login": "owner"}}]}]
        self.state["environment"] = {"protection_rules": rules, "can_admins_bypass": False}
        self.state["places"] = ["main", "v*"]

    def setup_signing(self, new: str, *options: str, passphrase: str = PASSPHRASE) -> str:
        secret = f"(ConvertTo-SecureString '{passphrase}' -AsPlainText -Force)"
        old = f"-OldPassphrase {secret}" if "-PromoteSpare" in options else ""
        command = f"./scripts/setup-signing.ps1 -NewSpare '{self.usb / new}' {' '.join(options)} {old}"
        return self.run_script(f"{command} -NewPassphrase {secret}")

    def public_keys(self) -> list[int]:
        names: dict = {}
        exec(self.keys_file.read_text(encoding="utf-8"), names)
        return list(names["PUBLIC_KEYS"])

    def assert_signs_for(self, key: int) -> None:
        """GitHub に入れた鍵で、リリースの道具が署名でき、`key` を信じるアプリが受け取る。"""
        self.assertEqual(
            self.state["stored"]["args"], ["UPDATE_SIGNING_KEY", "--repo", "owner/repo", "--env", "release"]
        )
        sealed = seal(b"{}", release.sign(signed_bytes(b"{}"), self.state["stored"]["value"]))
        self.assertEqual(open_sealed(sealed, [key]), b"{}")

    def test_from_the_first_keys_to_a_leaked_one(self):
        shown = self.setup_signing("spare.pem")
        self.assertFalse(self.failed, shown)
        usual, spare = self.public_keys()
        self.assert_signs_for(usual)
        self.assertNotIn("PRIVATE KEY", shown)
        # USB メモリーを失くしても、パスフレーズが無ければ使えない。
        self.assertIn("BEGIN ENCRYPTED PRIVATE KEY", (self.usb / "spare.pem").read_text(encoding="ascii"))

        # いつもの鍵が漏れた。配った先がもう信じている予備を、いつもの鍵にする。
        shown = self.setup_signing("spare-2.pem", "-PromoteSpare", f"'{self.usb / 'spare.pem'}'")
        self.assertFalse(self.failed, shown)
        promoted, new_spare = self.public_keys()
        self.assertEqual(promoted, spare)
        self.assertNotIn(new_spare, (usual, spare))
        self.assert_signs_for(spare)

        # 予備だけを失くした。いつもの鍵には触らない。
        self.state["stored"] = None
        shown = self.setup_signing("spare-3.pem", "-KeepUsual")
        self.assertFalse(self.failed, shown)
        kept, newest = self.public_keys()
        self.assertEqual((kept, self.state["stored"]), (promoted, None))
        self.assertNotIn(newest, (usual, spare, new_spare))

    def assert_refused(self, words: str, new: str = "spare.pem", *options: str, **more: str) -> None:
        before = self.keys_file.read_bytes()
        shown = self.setup_signing(new, *options, **more)
        self.assertTrue(self.failed)
        self.assertIn(words, shown)
        self.assertEqual((self.keys_file.read_bytes(), self.state["stored"]), (before, None))
        self.assertEqual(list(self.usb.iterdir()), [])

    def test_a_key_is_never_stored_where_it_could_be_taken(self):
        """承認なしで鍵が渡る形のままだと、push できる人が、workflow を書き換えて持ち出せる。"""
        safe = json.dumps(self.state)
        for words, change in {
            "does not wait for the approval of the owner": {"environment": {"can_admins_bypass": False}},
            "administrators can skip the approval": {
                "environment": {**self.state["environment"], "can_admins_bypass": True}
            },
            "it is not limited to main and the tags v*": {"places": ["main", "v*", "feature/*"]},
            "has a repository secret UPDATE_SIGNING_KEY": {"secrets": ["UPDATE_SIGNING_KEY"]},
        }.items():
            with self.subTest(words):
                self.state = {**json.loads(safe), **change}
                self.assert_refused(words)

    def test_mistakes_change_nothing(self):
        self.assert_refused("there are no keys yet", "spare.pem", "-KeepUsual")
        self.assert_refused("at least 12 characters", passphrase="short")
        self.state["refuse_secret"] = True
        self.assert_refused("could not be stored on GitHub")

    def test_the_spare_key_cannot_end_up_in_a_repository(self):
        """GitHub の runner では、一時フォルダーが短い名前（C:\\Users\\RUNNER~1\\…）で来る。それでも見分けること。"""
        (self.root / ".git").mkdir()
        for place in (self.root / "spare.pem", self.root / "scripts" / "spare.pem"):
            shown = self.run_script(f"./scripts/setup-signing.ps1 -NewSpare '{place}'")
            self.assertIn("must not be inside a git repository", shown)
            self.assertFalse(place.exists())


if __name__ == "__main__":
    unittest.main()
