"""毎日の見張り（.github/workflows/watch.yml）。見つけたら Issue を立て、直ったら閉じる。

    python -m tools.watch vulnerabilities    # 依存に、新しく見つかった脆弱性がないか（main と、公開中の版）
    python -m tools.watch updates            # いちばん新しい版が、使う人に届く形になっているか（Windows で動かす）
    python -m tools.watch inno-setup         # インストーラーを作る道具に、新しい版が出ていないか
    python -m tools.watch sources            # 配っている部品のソースが、書いた場所にまだあるか
    python -m tools.watch weekly             # 月曜に自動で回した main の検査が、落ちていないか

**どれも、コードを触っていない日に壊れる。** 脆弱性は毎日見つかるし、配布元（GitHub）の番地や証明書も変わる。CI は、
誰かが push した日にしか回らない。しかも、使う人のところで動いているのは main ではなく、公開した版のほう。
"""

import argparse
import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from app.update_assets import is_newer, parse_version
from tools import audit
from tools.audit import ROOT, Finding
from tools.licenses import trouble
from tools.release import SOURCES_HEADING

LABEL = "watch"
TITLES = {
    "vulnerabilities": "依存に既知の脆弱性があります（自動の見張り）",
    "updates": "公開中のアプリが、更新を取りに行けません（自動の見張り）",
    "inno-setup": "Inno Setup に新しい版があります（自動の見張り）",
    "sources": "配っている部品のソースが、見つかりません（自動の見張り）",
    "weekly": "週に 1 回の main の検査が落ちています（自動の見張り）",
}
# ここまでの版には、更新の点検（--check-update）が無い。
LAST_WITHOUT_CHECK = "0.3.3"
INNO_SETUP_SCRIPT = ROOT / "scripts" / "ci" / "install-inno-setup.ps1"


def run(*args: str, check: bool = True, env: dict[str, str] | None = None) -> str | None:
    done = subprocess.run(args, cwd=ROOT, env=env, capture_output=True, text=True, encoding="utf-8")
    if done.returncode == 0:
        return done.stdout
    if check:
        raise SystemExit(f"{' '.join(args[:3])} failed: {done.stderr.strip()}")
    return None


def published_tag() -> str:
    return json.loads(run("gh", "release", "view", "--json", "tagName"))["tagName"]


# ---- Issue --------------------------------------------------------------------------------------------------------


def report(topic: str, found: str, run_url: str) -> str:
    """`found`（見つけたこと）があれば Issue を立てる（もうあれば書き換える）。空なら、開いている Issue を閉じる。"""
    listed = run("gh", "issue", "list", "--label", LABEL, "--state", "open", "--limit", "100", "--json", "number,title")
    numbers = [str(issue["number"]) for issue in json.loads(listed) if issue["title"] == TITLES[topic]]
    if not found:
        for number in numbers:
            run("gh", "issue", "close", number, "--comment", f"直りました。\n\n調べた run: {run_url}")
        return "closed" if numbers else "nothing to report"
    notice = "この Issue は、毎日の見張り（`.github/workflows/watch.yml`）が書き換えます。直ると、自動で閉じます。"
    body = f"{notice}\n\n{found}\n\n調べた run: {run_url}"
    if numbers:
        run("gh", "issue", "edit", numbers[0], "--body", body)
        return "updated"
    run("gh", "label", "create", LABEL, "--force", "--color", "B60205", "--description", "毎日の自動の見張り")
    run("gh", "issue", "create", "--title", TITLES[topic], "--label", LABEL, "--body", body)
    return "opened"


# ---- 依存の脆弱性 ----------------------------------------------------------------------------------------------------


def scan_release(tag: str) -> list[Finding]:
    """公開した版の依存を、そのタグの中のロックで調べる。"""
    text, hashed = run("git", "show", f"{tag}:requirements.lock", check=False), True
    if text is None:
        # v0.3.3 までは、ロックが無い。
        text, hashed = run("git", "show", f"{tag}:requirements.txt"), False
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "requirements.txt"
        path.write_text(text, encoding="utf-8")
        return audit.scan(path, hashed)


def vulnerabilities() -> str:
    ignores = audit.read_ignores(audit.IGNORE_FILE.read_text(encoding="utf-8"))
    tag = published_tag()
    scanned = {"main": audit.scan_locks(), f"公開している最新の版（{tag}）": scan_release(tag)}
    results = {place: audit.judge(found, ignores, dt.date.today()).findings for place, found in scanned.items()}
    if not any(results.values()):
        return ""
    lines = []
    for place, findings in results.items():
        lines += [f"### {place}", ""]
        if not findings:
            lines += ["ありません。", ""]
            continue
        lines += ["| 部品 | 版 | 番号 | 直った版 |", "|---|---|---|---|"]
        for item in findings:
            link = f"[{item.id}](https://osv.dev/vulnerability/{item.id})"
            others = "".join(f"、{name}" for name in item.aliases if name.startswith("CVE-"))
            fixed = "、".join(item.fixed_in) or "まだ無い"
            lines.append(f"| {item.package} | {item.version} | {link}{others} | {fixed} |")
        lines.append("")
    lines += [
        "**直し方**: `requirements.txt` の版を上げるか、間接の依存なら `python tools/lock.py --upgrade` を回す。",
        "公開した版のほうに出ているものは、main で直しただけでは使う人に届かない。次の版を出す（docs/RELEASE.ja.md）。",
    ]
    return "\n".join(lines)


# ---- 更新が届くか ----------------------------------------------------------------------------------------------------


def newest_tag() -> str:
    """いちばん新しい版のタグ。タグは、消せも動かせもしない（.github/rulesets/version-tags.json）。"""
    found = run("gh", "api", "repos/{owner}/{repo}/git/matching-refs/tags/v", "--paginate", "--jq", ".[].ref")
    return max((ref.removeprefix("refs/tags/") for ref in found.split()), key=parse_version)


def without_token() -> dict[str, str]:
    """公開中のアプリを動かすときの環境変数。このリポジトリの Issue に書ける鍵を、渡さない。"""
    return {name: value for name, value in os.environ.items() if name != "GH_TOKEN"}


def updates() -> str:
    tag, newest = published_tag(), newest_tag()
    if is_newer(newest, tag):
        # 「最新」の印を古い版に付け替えるだけで、使う人の全員を、古い版のままにしておける。
        return (
            f"いちばん新しい版は {newest} なのに、「最新」（Latest）の印が付いたリリースは {tag} です。\n"
            f"**使っている人に、{newest} が届いていません。** 公開の途中で止まっているか（承認待ちなど）、誰かが印を"
            f"付け替えています。"
        )
    if not is_newer(tag, LAST_WITHOUT_CHECK):
        print(f"{tag} cannot be checked yet")
        return ""
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as name:
        folder = Path(name)
        run("gh", "release", "download", tag, "--pattern", "RakuPrint_Setup_*.exe", "--dir", str(folder))
        setup = next(folder.glob("*.exe"))
        quiet = ("/VERYSILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/CURRENTUSER")
        run(str(setup), *quiet, f"/DIR={folder / 'app'}", env=without_token())
        for attempt in range(3):
            if attempt:
                # 配布元の一時の不調で、Issue を立てない。
                time.sleep(60)
            result = check_update(folder / "app" / "RakuPrint.exe", folder / "report.json")
            if result["ok"] and f"v{result['latest']}" == tag:
                return ""
    text = json.dumps(result, ensure_ascii=False, indent=2)
    return (
        f"公開中の {tag} を Windows に入れて `--check-update --download` を動かすと、更新を取ってこられません。\n"
        f"**使っている人の全員に、更新が届いていないおそれがあります。**\n\n```json\n{text}\n```"
    )


def check_update(exe: Path, output: Path) -> dict:
    """アプリの更新の点検の結果。書き出す前に落ちたら、それが分かる形にする。"""
    output.unlink(missing_ok=True)
    try:
        # 3 回とも待ち切っても、ジョブの時間切れ（60 分）の前に、Issue を立てられる長さ。
        command = [str(exe), "--check-update", str(output), "--download"]
        done = subprocess.run(command, env=without_token(), timeout=900)
    except subprocess.TimeoutExpired:
        return {"ok": False, "problem": "the app did not finish within 15 minutes"}
    if not output.exists():
        return {"ok": False, "problem": f"no report was written (exit code {done.returncode})"}
    return json.loads(output.read_text(encoding="utf-8"))


# ---- Inno Setup ----------------------------------------------------------------------------------------------------


def inno_setup() -> str:
    """アプリと違い、インストーラーの中身の大半は、この道具がくれるもの。直しが出たら、こちらも作り直して配る。"""
    script = INNO_SETUP_SCRIPT.read_text(encoding="utf-8-sig")
    used = re.search(r'^\$Version = "([\d.]+)"', script, re.MULTILINE)[1]
    tag = run("gh", "api", "repos/jrsoftware/issrc/releases/latest", "--jq", ".tag_name").strip()
    newest = tag.removeprefix("is-").replace("_", ".")
    if not is_newer(newest, used):
        return ""
    return (
        f"いま使っているのは {used}、新しい版は {newest} です（[変更点](https://jrsoftware.org/files/is7-whatsnew.htm)）。"
        f"\n\n**上げ方**: `scripts/ci/install-inno-setup.ps1` の説明のとおり。"
    )


# ---- 部品のソース ----------------------------------------------------------------------------------------------------


def sources() -> str:
    """リリースの説明に書いた、ソースの場所。どれもよその置き場なので、こちらが何もしていない日に消える。"""
    pages = json.loads(run("gh", "api", "repos/{owner}/{repo}/releases?per_page=100", "--paginate", "--slurp"))
    where: dict[str, list[str]] = {}
    for release in (release for page in pages for release in page):
        for link in re.findall(r"\]\((https://[^)\s]+)\)", (release["body"] or "").partition(SOURCES_HEADING)[2]):
            where.setdefault(link, []).append(release["tag_name"])
    lost = dict.fromkeys(where, "")
    for attempt in range(3):
        if attempt:
            # 置き場の一時の不調で、Issue を立てない。
            time.sleep(60)
        with ThreadPoolExecutor(8) as pool:
            lost = {link: reason for link, reason in zip(lost, pool.map(trouble, lost)) if reason}
        if not lost:
            return ""
    listed = "\n".join(f"- {link} … {reason}（{'、'.join(where[link])}）" for link, reason in lost.items())
    return (
        "リリースの説明に書いた、ソースの場所が開けません。\n"
        "**AGPL と LGPL の部品は、配っているあいだ、ソースも手に入るようにしておく決まりです。**\n\n" + listed + "\n\n"
        "**直し方**: 同じ版のソースが置いてある、別の場所を探す（どこからも消えていても、"
        "[Software Heritage](https://archive.softwareheritage.org/) には残っていることがある）。見つけたら、"
        "上の版のリリースの説明と、`licenses/parts.toml` を直す。"
    )


# ---- 週に 1 回の検査 -------------------------------------------------------------------------------------------------


# cancelled は入れない。承認を待つあいだに、新しい run に替わったもの。
RED = ("failure", "timed_out", "startup_failure")


def weekly() -> str:
    """月曜に自動で始めた検査の結果。GitHub は、人が始めていない run が落ちても、誰にも知らせない。"""
    failed = []
    for workflow in ("ci.yml", "codeql.yml"):
        asked = ("--workflow", workflow, "--branch", "main", "--json", "event,conclusion,url")
        for last in json.loads(run("gh", "run", "list", *asked)):  # 新しい順
            if last["conclusion"] == "success":
                break  # 落ちていても、そのあとの直しで通っている
            if last["event"] == "workflow_dispatch" and last["conclusion"] in RED:
                failed.append(f"- [{workflow}]({last['url']})（{last['conclusion']}）")
                break
    if not failed:
        return ""
    return (
        "誰もコードを触っていなくても、GitHub や道具のほうが変わって、作れなくなることがあります。\n"
        "**このままだと、急いで直しを出したい日に、出せません。**\n\n" + "\n".join(failed) + "\n\n"
        "**直し方**: docs/CI.ja.md の「落ちたら」。直したら `gh workflow run ci.yml --ref main -f only_check=true` で"
        "確かめる（CodeQL は `gh workflow run codeql.yml --ref main`）。"
    )


WATCHES = {
    "vulnerabilities": vulnerabilities,
    "updates": updates,
    "inno-setup": inno_setup,
    "sources": sources,
    "weekly": weekly,
}


def main(argv: list[str], env: dict[str, str]) -> int:
    parser = argparse.ArgumentParser(description="Look for trouble that appears without any change to the code.")
    parser.add_argument("topic", choices=WATCHES)
    topic = parser.parse_args(argv).topic
    found = WATCHES[topic]()
    print(found or "nothing found")
    run_url = f"{env['GITHUB_SERVER_URL']}/{env['GITHUB_REPOSITORY']}/actions/runs/{env['GITHUB_RUN_ID']}"
    print(f"issue: {report(topic, found, run_url)}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:], dict(os.environ)))
