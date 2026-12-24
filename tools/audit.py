"""依存の既知の脆弱性（CVE・GHSA・PYSEC）を調べる。

    python -m tools.audit    # CI（Supply chain）。いまのロックに当たるものがあれば落ちる

コードを触っていない日に見つかるものと、公開中の版のほうは、毎日の見張り（tools/watch.py）が受け持つ。

調べる相手は OSV（https://osv.dev。GitHub Advisory と PyPA の両方が入っている）。見えるのは PyPI の部品として登録された
ものだけで、Qt・MuPDF・Python 本体の中だけの脆弱性は、登録が無ければ出ない（docs/CI.ja.md の 5.）。

通してよいと決めたものは tools/audit_ignore.toml に、理由と期限を付けて書く。期限が切れたら落ちる。
"""

import datetime as dt
import json
import re
import subprocess
import sys
import tempfile
import tomllib
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
IGNORE_FILE = ROOT / "tools" / "audit_ignore.toml"
LOCKS = ["requirements.lock", "tools/requirements.lock"]
# 中身は同じで、名前だけ違う部品。脆弱性は元の名前だけで登録されるので、そのままだと、いつまでも「見つからない」になる。
ALSO_KNOWN_AS = {"pymupdf-lite": "pymupdf"}


@dataclass(frozen=True)
class Finding:
    package: str
    version: str
    id: str
    aliases: tuple[str, ...] = ()
    fixed_in: tuple[str, ...] = ()

    def names(self) -> set[str]:
        return {self.id, *self.aliases}

    def text(self) -> str:
        known_as = ", ".join([self.id, *(name for name in self.aliases if name.startswith("CVE-"))])
        fix = f"fixed in {', '.join(self.fixed_in)}" if self.fixed_in else "no fixed version yet"
        return f"{self.package} {self.version}: {known_as} ({fix})"


@dataclass(frozen=True)
class Ignore:
    id: str
    reason: str
    expires: dt.date


@dataclass
class Verdict:
    findings: list[Finding] = field(default_factory=list)
    ignored: list[Finding] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)


def read_ignores(text: str) -> list[Ignore]:
    ignores = []
    for entry in tomllib.loads(text).get("ignore", []):
        if set(entry) != {"id", "reason", "expires"} or not entry["reason"].strip():
            raise SystemExit(f"audit_ignore.toml: every entry needs id, reason and expires (got {entry})")
        if type(entry["expires"]) is not dt.date:
            raise SystemExit(f"audit_ignore.toml: expires must be a date like 2027-03-31 (got {entry['expires']!r})")
        ignores.append(Ignore(**entry))
    return ignores


def parse_report(report: dict) -> list[Finding]:
    """pip-audit の JSON から、当たったものだけを取り出す。"""
    findings = []
    for package in report["dependencies"]:
        # 調べられなかった部品を「問題なし」に数えない。
        if "skip_reason" in package:
            raise SystemExit(f"pip-audit could not check {package['name']}: {package['skip_reason']}")
        for vuln in package["vulns"]:
            aliases, fixed = tuple(vuln.get("aliases", [])), tuple(vuln.get("fix_versions", []))
            findings.append(Finding(package["name"], package["version"], vuln["id"], aliases, fixed))
    # OS ごとに分かれた行（--universal のロック）は、同じ部品が 2 回出る。
    return list(dict.fromkeys(findings))


def scan(requirements: Path, hashed: bool = True) -> list[Finding]:
    """1 つのロックを調べる。何も入れない（ロックに書いてある名前と版だけを使う）ので、どの OS でも調べられる。"""
    # いまの OS に当てはまらない行（; sys_platform == ...）を、pip-audit は、何も言わずに落とす。条件を外して渡す。
    every_line = re.sub(r"(?m)^([^\s;#]+) *;[^\\\n]*", r"\1 ", requirements.read_text(encoding="utf-8"))
    for name, original in ALSO_KNOWN_AS.items():
        # 次の行へ続く印（\）のあるあいだは、ハッシュの行も写す。
        every_line = re.sub(rf"(?m)^{name}(==(?:.*\\\n)*.*)$", rf"\g<0>\n{original}\1", every_line)
    with tempfile.TemporaryDirectory() as folder:
        copy = Path(folder, "requirements.txt")
        copy.write_text(every_line, encoding="utf-8")
        command = [sys.executable, "-m", "pip_audit", "--requirement", str(copy), "--disable-pip"]
        command += ["--vulnerability-service", "osv", "--format", "json", "--progress-spinner", "off"]
        # v0.3.3 までは、ハッシュの無い requirements.txt しか無い。
        command += ["--require-hashes"] if hashed else ["--no-deps"]
        done = subprocess.run(command, cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    try:
        report = json.loads(done.stdout)
    except json.JSONDecodeError:
        # 一覧を取ってこられなかったときなど。「見つからなかった」にしない。
        raise SystemExit(f"pip-audit failed on {requirements}:\n{done.stderr.strip()}")
    return parse_report(report)


def scan_locks() -> list[Finding]:
    """いまのロックを全部、並べて調べる（1 部品ずつ問い合わせるので、順に回すと遅い）。"""
    with ThreadPoolExecutor() as pool:
        return [finding for found in pool.map(lambda lock: scan(ROOT / lock), LOCKS) for finding in found]


def judge(findings: list[Finding], ignores: list[Ignore], today: dt.date) -> Verdict:
    """見つかったものを、通してよいと決めたものと、そうでないものに分ける。"""
    verdict = Verdict()
    for finding in findings:
        matched = [item for item in ignores if item.id in finding.names()]
        if any(item.expires >= today for item in matched):
            verdict.ignored.append(finding)
        else:
            verdict.findings.append(finding)
    for item in ignores:
        if item.expires < today:
            verdict.problems.append(
                f"audit_ignore.toml: {item.id} expired on {item.expires}; fix it or renew the reason"
            )
        elif not any(item.id in finding.names() for finding in findings):
            verdict.problems.append(f"audit_ignore.toml: {item.id} no longer matches anything; remove it")
    return verdict


def check() -> int:
    findings = scan_locks()
    verdict = judge(findings, read_ignores(IGNORE_FILE.read_text(encoding="utf-8")), dt.date.today())
    for finding in verdict.ignored:
        print(f"::warning::ignored until it expires: {finding.text()}")
    for finding in verdict.findings:
        print(f"::error::{finding.text()}")
    for problem in verdict.problems:
        print(f"::error::{problem}")
    print(f"{len(findings)} known vulnerabilities, {len(verdict.ignored)} ignored")
    return 1 if verdict.findings or verdict.problems else 0


if __name__ == "__main__":
    sys.exit(check())
