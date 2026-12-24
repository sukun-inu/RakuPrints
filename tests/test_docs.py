"""文書の中の、指している先。ファイルや見出しの名前を変えると、文書のほうは黙って行き止まりになる。"""

import re
import unittest
from pathlib import Path

from app.update_problem import KINDS

ROOT = Path(__file__).resolve().parents[1]
PAGES = sorted([*ROOT.glob("*.md"), *(ROOT / "docs").glob("*.md")])


def text(page: Path) -> str:
    return page.read_text(encoding="utf-8")


def anchors(page: Path) -> set[str]:
    """GitHub が見出しに付ける名前。"""
    headings = re.findall(r"(?m)^#+ (.+)$", re.sub(r"(?s)```.*?```", "", text(page)))
    return {re.sub(r"[^\w\- ]", "", heading.strip().lower()).replace(" ", "-") for heading in headings}


class DocsTest(unittest.TestCase):
    def test_every_link_leads_somewhere(self):
        links = 0
        for page in PAGES:
            for target in re.findall(r"\]\((?!https?://)([^)]+)\)", text(page)):
                with self.subTest(page=page.name, target=target):
                    links += 1
                    path, _, anchor = target.partition("#")
                    found = (page.parent / path).resolve() if path else page
                    self.assertTrue(found.exists())
                    if anchor:
                        self.assertIn(anchor, anchors(found))
        self.assertGreater(links, 40)

    def test_every_page_can_be_found_from_the_readme(self):
        for readme in ("README.md", "README.ja.md"):
            for page in (ROOT / "docs").glob("*.md"):
                self.assertIn(f"(docs/{page.name})", text(ROOT / readme), readme)

    def test_the_commands_in_the_pages_exist(self):
        """手順書のとおりに打って「無い」と言われると、その先へ進めない。"""
        everything = "\n".join(text(page) for page in PAGES)
        for script in set(re.findall(r"\.\\scripts\\([\w-]+\.ps1)", everything)):
            self.assertTrue((ROOT / "scripts" / script).exists(), script)
        for module in set(re.findall(r"python -m ((?:tools|e2e|app)\.[\w.]+)", everything)):
            self.assertTrue((ROOT / (module.replace(".", "/") + ".py")).exists(), module)
        known = re.findall(r'add_parser\(\s*"([\w-]+)"', text(ROOT / "tools/release.py"))
        for command in set(re.findall(r"python -m tools\.release ([\w-]+)", everything)):
            self.assertIn(command, known)

    def test_the_scripts_take_the_options_in_the_pages(self):
        everything = "\n".join(text(page) for page in PAGES)
        for script, options in re.findall(r"\.\\scripts\\([\w-]+\.ps1)((?: -\w+(?: [^\s`-]\S*)?)*)", everything):
            head = text(ROOT / "scripts" / script).split("$ErrorActionPreference", 1)[0]
            for option in re.findall(r" -(\w+)", options):
                self.assertRegex(head, rf"(?i)\]\${option}\b", script)

    def test_the_company_page_names_every_setting_and_every_problem(self):
        """会社の担当者が、画面の「詳細」に出た言葉で引けること。"""
        page = text(ROOT / "docs/COMPANY.ja.md")
        for name in re.findall(r'"(\w+)"', re.search(r"for name in \((.*?)\)", text(ROOT / "app/updates.py")).group(1)):
            self.assertIn(f"/v {name} ", page)
        # 文だけで分かるもの・利用者の側で済むもの。
        elsewhere = {"server", "proxy_error", "not_found", "outdated", "disk", "setup", "unexpected"}
        for kind in set(KINDS) - elsewhere:
            self.assertIn(f"`{kind}`", page)

    def test_a_silent_command_asks_nothing(self):
        """/VERYSILENT だけでは、アプリが開いていると、窓を出して答えを待つ。配布ソフトで流すと、答える人がいない。"""
        silent = re.findall(r".*/VERYSILENT.*", text(ROOT / "docs/COMPANY.ja.md"))
        self.assertGreater(len(silent), 1)
        for line in silent:
            self.assertIn("/SUPPRESSMSGBOXES", line)

    def test_the_install_command_waits_before_it_shows_the_result(self):
        """PowerShell は、窓のあるプログラムを待たない。待たせないと、前に動かしたものの番号（0）が出る。"""
        page = text(ROOT / "docs/COMPANY.ja.md")
        self.assertRegex(page, r"(?m)^\.\\RakuPrint_Setup_\S+ /ALLUSERS .*\| Out-Null\n\$LASTEXITCODE$")


if __name__ == "__main__":
    unittest.main()
