"""リリースの道具。版の決まりを確かめ、配るファイルをそろえ、GitHub Release に置く。

    python -m tools.release version              # いまの版（app/version.py）
    python -m tools.release prepare 0.3.4        # 次の版の準備（版を書き換え、リリースノートのひな形を作る）
    python -m tools.release check                # 版とブランチとリリースノートの決まり（CI の Version）
    python -m tools.release assets <置き場>       # チェックサムと部品の一覧を作る（scripts/build.ps1）
    python -m tools.release verify <置き場> --fingerprint <SHA-256>
                                                 # Build が作ったままのファイルか（使うジョブが、受け取ったらすぐに）
    python -m tools.release previous             # 上書き更新の出発点にする、公開中の版（build.yml）
    python -m tools.release sign <置き場>         # 更新の情報（update.json）を作って署名する（release.yml）
    python -m tools.release plan                 # いま公開するか・最新にするか（release.yml）
    python -m tools.release publish <置き場>      # GitHub Release に置いて公開する（release.yml）

版の流れは docs/RELEASE.ja.md。標準ライブラリだけで動く（公開するジョブに、外から取ってきた部品を入れないため）。
ログに出す文は英語にしてある（日本語は、Windows の端末で `gh run view` すると文字化けする）。
"""

import argparse
import hashlib
import http.client
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import urllib.request
import uuid
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

from app import licenses
from app.update_assets import (
    MANIFEST_NAME,
    ManifestProblem,
    Update,
    installer_name,
    parse_version,
    read_manifest,
    sha256_file,
    write_manifest,
)
from app.update_keys import PUBLIC_KEYS
from app.update_signature import SignatureProblem, open_sealed, seal, signed_bytes
from tools import old_apps

ROOT = Path(__file__).resolve().parents[1]
CHECKSUMS_NAME = "SHA256SUMS.txt"
VERSION_FILE = "app/version.py"
KEYS_FILE = "app/update_keys.py"
VERSION_PATTERN = re.compile(r"(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*)")
RELEASE_BRANCH = re.compile(r"release/v(.+)")
TODO = "TODO"
# リリースの説明の、リリースノートのうしろに足すところ。毎日の見張り（tools/watch.py）が、ここから下のリンクを見る。
SOURCES_HEADING = "## ライセンスとソース"
NOTES_TEMPLATE = """# らーく印刷 v{version} リリースノート

## 概要
TODO: 何が変わったかを、使う人の言葉で 1〜2 文

## 修正・改善

- **TODO: 見出し**
  TODO: 何が起きていて、どう変わったか

## アップグレード方法

インストーラー（`RakuPrint_Setup_{version}.exe`）を実行してください。既存の設定はそのまま引き継がれます。
"""


# --- 版 -------------------------------------------------------------------------------------------------------------


def version_in(text: str) -> str:
    """app/version.py の中身から版を読む。"""
    found = re.search(r'^__version__ = "([^"]*)"', text, re.MULTILINE)
    if not found:
        raise SystemExit(f"{VERSION_FILE} has no __version__")
    return found.group(1)


def current_version(root: Path = ROOT) -> str:
    return version_in((root / VERSION_FILE).read_text(encoding="utf-8"))


def notes_path(version: str, root: Path = ROOT) -> Path:
    return root / "RELEASE_NOTES" / f"v{version}.md"


def sbom_name(version: str) -> str:
    """部品の一覧の名前。.exe で終わらず、SHA256 も含まないこと（tools/old_apps.py の選び方を邪魔しない）。"""
    return f"RakuPrint_{version}.sbom.cdx.json"


def built_names(version: str) -> list[str]:
    """scripts/build.ps1 が作るファイル。"""
    return [installer_name(version), CHECKSUMS_NAME, sbom_name(version)]


def asset_names(version: str) -> list[str]:
    """リリースに置くファイル。これより多くても少なくてもいけない。"""
    return [*built_names(version), MANIFEST_NAME]


# --- 版とブランチとリリースノートの決まり ---------------------------------------------------------------------------


@dataclass
class Situation:
    """いま何を確かめているか。GitHub Actions の環境変数と git から作る（situation()）。"""

    version: str
    # push された（手で回した）ブランチかタグ。プルリクエストのときは空。
    branch: str = ""
    tag: str = ""
    # プルリクエストの出し元と入れ先。プルリクエストでないときは空。
    head: str = ""
    base: str = ""
    # 分かれる前の版と、入れ先のいまの版（プルリクエストのとき）。
    version_before: str = ""
    version_at_base: str = ""
    # もうリリースのタグがあるか。タグを push したときは、その commit が main か、その版のリリースブランチにあるか。
    released: bool = False
    tag_is_on_a_known_branch: bool = True
    notes: str | None = None
    # 更新の署名を確かめる公開鍵が、アプリに入っているか。
    can_verify_updates: bool = True


def notes_problems(version: str, notes: str | None, final: bool) -> list[str]:
    name = f"RELEASE_NOTES/v{version}.md"
    if notes is None:
        return [f"{name} is missing (write it like the ones of the earlier versions)"]
    problems = []
    lines = notes.splitlines()
    heading = lines[0] if lines else ""
    if not re.search(rf"\bv{re.escape(version)}(?![\d.])", heading):
        problems.append(f"the first line of {name} must be a heading that names v{version}")
    for other in sorted(set(re.findall(r"RakuPrint_Setup_(\d+\.\d+\.\d+)\.exe", notes)) - {version}):
        problems.append(f"{name} tells users to run the installer of another version ({other})")
    if final and TODO in notes:
        problems.append(f"{name} still contains {TODO}")
    if re.search(r"!\[|<img\b", notes, re.IGNORECASE):
        # app/ui/notes_view.py。
        problems.append(f"{name} has a picture, but the app shows none (link to it instead)")
    return problems


def policy_problems(now: Situation) -> list[str]:
    """版の決まりに合わないところを全部返す。空なら合っている。"""
    version = now.version
    if not VERSION_PATTERN.fullmatch(version):
        # 0.4.0-rc1 のような形は使わない。配ったアプリは版の中の数を全部並べて比べるので、0.4.0-rc1 を (0,4,0,1) と
        # 読み、あとから出る 0.4.0 を「古い」と判断して、更新の知らせが出なくなる。
        return [f"{VERSION_FILE} must be X.Y.Z with plain numbers (got {version!r})"]
    problems = []

    # リリースブランチの名前と版は、いつも同じ（v0.3.3 が release/v0.3.2 から出たことがあり、どのブランチがどの版か
    # 分からなくなった）。
    for branch in filter(None, {now.branch, now.head, now.base}):
        match = RELEASE_BRANCH.fullmatch(branch)
        if match and match.group(1) != version:
            problems.append(f"branch {branch} must hold version {match.group(1)}, but {VERSION_FILE} says {version}")

    if now.base == "main":
        if version != now.version_before:
            if now.head != f"release/v{version}":
                problems.append(
                    f"the version changes from {now.version_before} to {version}; only release/v{version} may do that"
                    f" (this is {now.head})"
                )
            older = parse_version(version) < parse_version(now.version_at_base)
            # 同じ番号をもう一度入れてよいのは、公開する前だけ（承認の前に間違いに気づいて、直したとき。squash で入れた
            # あとは、分かれる前の版が古いままなので、ここに来る）。
            if older or (version == now.version_at_base and now.released):
                problems.append(f"version {version} is not newer than main ({now.version_at_base})")
        elif RELEASE_BRANCH.fullmatch(now.head) and now.released:
            problems.append(f"v{version} is already released; put this change on the next release branch")

    if now.tag:
        if now.tag != f"v{version}":
            problems.append(f"tag {now.tag} does not match {VERSION_FILE} ({version})")
        if not now.tag_is_on_a_known_branch:
            problems.append(f"tag {now.tag} is on neither main nor release/v{version}")

    # 公開鍵の無い版は、更新を 1 つも確かめられず、入れた人は、二度とアプリの中から更新できない。
    if not now.can_verify_updates and (now.tag or (now.base == "main" and version != now.version_before)):
        problems.append(
            "app/update_keys.py has no public key; run scripts/setup-signing.ps1 before the next release"
            " (already done? then commit app/update_keys.py)"
        )

    # ひな形のままのノートは、リリースブランチの上では許し、外へ出る手前（main とタグ）で止める。
    final = bool(now.tag) or "main" in (now.branch, now.base)
    if final or any(RELEASE_BRANCH.fullmatch(branch) for branch in (now.branch, now.head, now.base)):
        problems += notes_problems(version, now.notes, final)
    return problems


def git(*args: str) -> str:
    return subprocess.run(["git", *args], cwd=ROOT, check=True, capture_output=True, text=True, encoding="utf-8").stdout


def git_ok(*args: str) -> bool:
    return subprocess.run(["git", *args], cwd=ROOT, capture_output=True).returncode == 0


def gh(*args: str) -> str:
    done = subprocess.run(["gh", *args], cwd=ROOT, capture_output=True, text=True, encoding="utf-8")
    if done.returncode != 0:
        raise SystemExit(f"gh {' '.join(args[:3])} failed: {done.stderr.strip()}")
    return done.stdout


def open_pull_request(branch: str) -> dict | None:
    """そのブランチから main への、開いているプルリクエスト（無ければ None）。"""
    found = json.loads(gh("pr", "list", "--head", branch, "--base", "main", "--state", "open", "--json", "number"))
    return found[0] if found else None


def situation(env: dict[str, str]) -> Situation:
    version = current_version()
    notes = notes_path(version)
    now = Situation(version=version, notes=notes.read_text(encoding="utf-8") if notes.exists() else None)
    now.can_verify_updates = bool(PUBLIC_KEYS)
    now.released = bool(git("ls-remote", "--tags", "origin", f"refs/tags/v{version}").strip())
    if env.get("GITHUB_EVENT_NAME") == "pull_request":
        now.head, now.base = env["GITHUB_HEAD_REF"], env["GITHUB_BASE_REF"]
    elif env.get("GITHUB_REF", "").startswith("refs/tags/"):
        now.tag = env["GITHUB_REF"].removeprefix("refs/tags/")
        places = ("origin/main", f"origin/release/v{version}")
        now.tag_is_on_a_known_branch = any(git_ok("merge-base", "--is-ancestor", "HEAD", place) for place in places)
    else:
        now.branch = env.get("GITHUB_REF", "").removeprefix("refs/heads/") or git("branch", "--show-current").strip()
        # 手で回した CI（Autofix も使う）の合否は、プルリクエストの Merge gate として数えられる（ci.yml）。だから、
        # そのブランチにプルリクエストがあるなら、プルリクエストと同じ決まりで見る。そうしないと抜け道になる。
        if env.get("GITHUB_EVENT_NAME") == "workflow_dispatch" and now.branch != "main":
            if open_pull_request(now.branch):
                now.head, now.base, now.branch = now.branch, "main", ""
    if now.base:
        start = git("merge-base", f"origin/{now.base}", "HEAD").strip()
        now.version_before = version_in(git("show", f"{start}:{VERSION_FILE}"))
        now.version_at_base = version_in(git("show", f"origin/{now.base}:{VERSION_FILE}"))
    return now


def command_check() -> int:
    now = situation(dict(os.environ))
    problems = policy_problems(now)
    where = now.tag or now.branch or f"{now.head} -> {now.base}"
    print(f"version {now.version} on {where}")
    for problem in problems:
        print(f"::error::{problem}")
    return 1 if problems else 0


# --- 次の版の準備 ---------------------------------------------------------------------------------------------------


def prepare(version: str, root: Path = ROOT) -> list[str]:
    """版を書き換え、リリースノートのひな形を作る。書き換えたファイルを返す。"""
    old = current_version(root)
    if not VERSION_PATTERN.fullmatch(version):
        raise SystemExit(f"the version must be X.Y.Z with plain numbers (got {version!r})")
    if parse_version(version) <= parse_version(old):
        raise SystemExit(f"{version} is not newer than the current version {old}")
    path = root / VERSION_FILE
    text = path.read_bytes().decode("utf-8")
    path.write_bytes(text.replace(f'__version__ = "{old}"', f'__version__ = "{version}"').encode("utf-8"))
    changed = [VERSION_FILE]
    notes = notes_path(version, root)
    if not notes.exists():
        notes.write_text(NOTES_TEMPLATE.format(version=version), encoding="utf-8")
        changed.append(notes.relative_to(root).as_posix())
    return changed


def command_prepare(version: str) -> int:
    for name in prepare(version):
        print(f"written: {name}")
    print("next:")
    print(f"  git switch -c release/v{version}")
    print(f"  (write RELEASE_NOTES/v{version}.md)")
    # 鍵を作った（取り替えた）あとの公開鍵も、入れ忘れないように。変わっていなければ、何も起きない。
    print(f"  git add {VERSION_FILE} {KEYS_FILE} RELEASE_NOTES")
    print(f'  git commit -m "release: prepare v{version}"')
    return 0


# --- 配るファイル ---------------------------------------------------------------------------------------------------


def locked_packages(lock_text: str) -> dict[str, str]:
    return dict(re.findall(r"^([A-Za-z0-9._-]+)==([^\s\\;]+)", lock_text, re.MULTILINE))


def component(part: licenses.Part, locked: dict[str, str]) -> dict:
    """部品の一覧の 1 つ。版は、ロックにあるものはロックに、ほかは、いま入っているものに聞く。"""
    package = re.match(r"pkg:pypi/([^@]+)@", part.purl)
    version = locked[package[1]] if package else part.version()
    about = {
        "type": "library",
        "name": part.name,
        "version": version,
        "purl": part.purl.format(version=version),
        "licenses": [{"expression": part.license}],
        "copyright": part.copyright,
    }
    if part.source:
        about["externalReferences"] = [{"type": "source-distribution", "url": part.link(version)}]
    return {name: value for name, value in about.items() if value}


def sbom(version: str, lock_text: str) -> dict:
    """部品の一覧（CycloneDX）。配るアプリに入っているもの（licenses/parts.toml）の全部と、そのライセンス。

    あとから脆弱性が見つかったときに、「その版のインストーラーに、その部品が入っていたか」を、作り直さずに調べるため。
    リリースの説明に書くソースの場所も、ここから取る（release_text）。
    """
    app, *parts = licenses.load()
    product = {"type": "application", "name": "RakuPrint", "version": version}
    product |= {"licenses": [{"expression": app.license}], "copyright": app.copyright}
    locked = locked_packages(lock_text)
    return {
        "bomFormat": "CycloneDX",
        "specVersion": "1.6",
        # 無くても一覧の決まりには合うが、GitHub の証明を付ける部品（actions/attest）が「一覧ではない」と断る。
        # 断られるのは、承認したあとの、公開する直前。
        "serialNumber": uuid.uuid4().urn,
        "version": 1,
        "metadata": {"component": product},
        "components": [component(part, locked) for part in parts],
    }


def write_assets(folder: Path, version: str, lock_text: str) -> None:
    """インストーラーの隣に、部品の一覧とチェックサムを書く。"""
    installer = folder / installer_name(version)
    if not installer.is_file():
        raise SystemExit(f"{installer} was not built")
    listing = json.dumps(sbom(version, lock_text), ensure_ascii=False, indent=2)
    (folder / sbom_name(version)).write_bytes(listing.encode("utf-8"))
    (folder / CHECKSUMS_NAME).write_bytes(checksum_list(folder, version))


def checksum_list(folder: Path, version: str) -> bytes:
    """チェックサムの一覧。BOM なし・LF で、どの OS で作っても同じバイトになる（理由は tools/old_apps.py）。"""
    names = (installer_name(version), sbom_name(version))
    return "".join(f"{sha256_file(folder / name)}  {name}\n" for name in names).encode("ascii")


def fingerprint_problems(folder: Path, fingerprint: str) -> list[str]:
    """Build が作って、smoke が確かめたファイルのままか（`fingerprint` は、作った直後の SHA256SUMS.txt の SHA-256）。

    成果物は、同じ run のほかのジョブ（外から取ってきた部品を動かすもの）からも差し替えられる。ジョブの出力は、その
    ジョブにしか書けないので、出力で受け取った値と比べる。
    """
    if sha256_file(folder / CHECKSUMS_NAME) != fingerprint:
        return [f"{CHECKSUMS_NAME} is not the one that Build made in this run"]
    return []


def asset_problems(folder: Path, version: str) -> list[str]:
    """ビルドで作ったファイルの不備を全部返す。"""
    missing = [name for name in built_names(version) if not (folder / name).is_file()]
    if missing:
        return [f"missing: {name}" for name in missing]
    if (folder / CHECKSUMS_NAME).read_bytes() != checksum_list(folder, version):
        return [f"{CHECKSUMS_NAME} is not the plain list of these files (changed file, BOM or CRLF)"]
    return old_app_problems([{"name": name} for name in asset_names(version)], version)


def old_app_problems(assets: list[dict], version: str) -> list[str]:
    """もう配ったアプリが、リリースから正しいファイルを選べるか。"""
    problems = []
    if old_apps.pick_installer(assets) != installer_name(version):
        problems.append("the apps already in use would not pick the installer")
    if old_apps.pick_checksums(assets) != CHECKSUMS_NAME:
        problems.append("the apps already in use would not pick the checksum list")
    return problems


def sign(message: bytes, private_key: str) -> bytes:
    """RSA（PKCS#1 v1.5・SHA-256）で署名する。鍵をファイルに置くのは、この関数の中だけ。"""
    with tempfile.TemporaryDirectory(prefix="rakuprint-sign-") as folder:
        key = Path(folder, "key.pem")
        key.touch(mode=0o600)
        key.write_text(private_key, encoding="ascii")
        done = subprocess.run(
            ["openssl", "dgst", "-sha256", "-sign", str(key)], input=message, capture_output=True, cwd=folder
        )
    if done.returncode != 0:
        raise SystemExit("openssl could not sign; UPDATE_SIGNING_KEY must be a PEM private key")
    return done.stdout


def manifest_problems(sealed: bytes, version: str, size: int, sha256: str) -> list[str]:
    """更新の情報を、アプリと同じ手順（署名 → 中身）で確かめ、そのインストーラーのものかを見る。"""
    try:
        update = read_manifest(open_sealed(sealed, PUBLIC_KEYS))
    except (SignatureProblem, ManifestProblem) as error:
        return [f"the app would refuse {MANIFEST_NAME}: {error}"]
    if (update.version, update.size, update.sha256) != (version, size, sha256):
        return [f"{MANIFEST_NAME} describes another installer"]
    return []


def published_keys(tag: str) -> list[int]:
    """その版のアプリが信じている公開鍵（署名を始める前の版なら空）。"""
    if not git_ok("cat-file", "-e", f"{tag}:{KEYS_FILE}"):
        return []
    return [int(key, 16) for key in re.findall(r"0x[0-9A-Fa-f]{256,}", git("show", f"{tag}:{KEYS_FILE}"))]


def locked_out(sealed: bytes, version: str) -> tuple[list[str], str]:
    """この更新を「本物だと確かめられない」と断る、もう配った版の全部と、いま配っている版（無ければ空）。

    鍵の取り替え方を間違えると起きる。配ったアプリが信じる鍵は、あとから変えられないので、出してからでは直せない。
    """
    refused, newest = [], ""
    tags = git("tag", "--list", "v*").split()
    if not tags:
        # タグの無い checkout では、比べる相手が 1 つも無く、黙って通ってしまう。
        raise SystemExit("this checkout has no version tags to compare the key with (fetch-depth: 0)")
    for tag in sorted(tags, key=parse_version):
        keys = published_keys(tag) if parse_version(tag) < parse_version(version) else []
        if not keys:
            continue
        newest = tag
        try:
            open_sealed(sealed, keys)
        except SignatureProblem:
            refused.append(tag)
    return refused, newest


def command_sign(folder: Path, env: dict[str, str]) -> int:
    version = current_version()
    problems = asset_problems(folder, version)
    if problems:
        raise SystemExit("\n".join(problems))
    if not env.get("UPDATE_SIGNING_KEY"):
        raise SystemExit(
            "UPDATE_SIGNING_KEY is empty (scripts/setup-signing.ps1 puts it into the environment 'release')"
        )
    installer = folder / installer_name(version)
    update = Update(
        version=version,
        published_at=datetime.now(timezone.utc).isoformat(timespec="seconds"),
        notes=notes_path(version).read_text(encoding="utf-8-sig"),
        size=installer.stat().st_size,
        sha256=sha256_file(installer),
    )
    payload = write_manifest(update, env["GITHUB_SHA"])
    sealed = seal(payload, sign(signed_bytes(payload), env["UPDATE_SIGNING_KEY"]))
    # リポジトリにある公開鍵（アプリに入っているもの）と、対になる鍵で署名できたか。
    problems = manifest_problems(sealed, version, update.size, update.sha256)
    if problems:
        raise SystemExit("\n".join(problems))
    try:
        open_sealed(sealed, PUBLIC_KEYS[:1])
    except SignatureProblem:
        # 漏れた鍵を予備と取り替えたのに、書き換わった公開鍵を commit し忘れている。予備は前からアプリが知っているので、
        # ほかの確かめは全部通る。出しても、使う人のアプリは、漏れた鍵を信じたままになる。
        raise SystemExit(
            "the key on GitHub is not the usual key (the first one) in app/update_keys.py;"
            " commit the file that scripts/setup-signing.ps1 wrote (docs/RELEASE.ja.md)"
        ) from None
    refused, newest = locked_out(sealed, version)
    if newest in refused:
        raise SystemExit(f"{newest} would refuse this update: it knows none of the keys in use (docs/RELEASE.ja.md)")
    for tag in refused:
        # 鍵を 2 回続けて取り替えると、その前の版には、もう信じられる鍵が残らない。
        print(f"::warning::{tag} cannot verify this update; its users have to install by hand")
    (folder / MANIFEST_NAME).write_bytes(sealed)
    print(f"signed {MANIFEST_NAME} for {installer.name} ({update.size:,} bytes, {update.sha256})")
    return 0


def command_assets(folder: Path) -> int:
    version = current_version()
    # 前の版のインストーラーが残っていても、いまの版の 3 つだけを相手にする。
    write_assets(folder, version, (ROOT / "requirements.lock").read_text(encoding="utf-8"))
    return command_verify(folder, sha256_file(folder / CHECKSUMS_NAME))


def command_verify(folder: Path, fingerprint: str) -> int:
    version = current_version()
    problems = asset_problems(folder, version) or fingerprint_problems(folder, fingerprint)
    for problem in problems:
        print(f"::error::{problem}")
    if not problems:
        for name in built_names(version):
            print(f"{sha256_file(folder / name)}  {(folder / name).stat().st_size:>11,}  {name}")
    return 1 if problems else 0


# --- 公開 -----------------------------------------------------------------------------------------------------------


@dataclass
class Plan:
    publish: bool
    reason: str
    latest: bool = False
    # もう公開してある（この版のすることは、届くかを確かめることだけ）。
    published: bool = False


def decide(ref: str, version: str, tag_exists: bool, releases: list[dict]) -> Plan:
    """いま公開するか・それを「最新」にするかを決める。

    「最新」の印（GitHub の Latest）は、配ったアプリが更新の知らせに使う（releases/latest）。古い版の系列の直し
    （0.4.0 を出したあとの 0.3.5 など）に付けると、0.4.0 の人に知らせが届かなくなり、入れ直した人が古い版へ戻る。
    だから、もう出ているどの版よりも新しいときだけ付ける。
    """
    tag = f"v{version}"
    published = [item for item in releases if not item["draft"]]
    if any(item["tag_name"] == tag for item in published):
        return Plan(False, f"{tag} is already published", published=True)
    if ref == "refs/heads/main":
        if tag_exists:
            return Plan(False, f"tag {tag} already exists (its own run publishes it)")
    elif ref != f"refs/tags/{tag}":
        return Plan(False, f"{ref} is neither main nor tag {tag}")
    tags = [item["tag_name"].removeprefix("v") for item in published if not item["prerelease"]]
    # 版でないタグのリリース（資料の置き場など）の数字とは、比べない。
    latest = all(parse_version(version) > parse_version(other) for other in tags if VERSION_PATTERN.fullmatch(other))
    return Plan(True, f"{tag} is not published yet", latest)


def fetch_releases(repo: str) -> list[dict]:
    """リリースの一覧（下書きは、書き込みの権限があるときだけ見える）。"""
    pages = json.loads(gh("api", "--paginate", "--slurp", f"repos/{repo}/releases?per_page=100"))
    return [item for page in pages for item in page]


def make_plan(repo: str, ref: str) -> Plan:
    version = current_version()
    tag_exists = bool(git("ls-remote", "--tags", "origin", f"refs/tags/v{version}").strip())
    return decide(ref, version, tag_exists, fetch_releases(repo))


def command_plan(env: dict[str, str]) -> int:
    plan = make_plan(env["GITHUB_REPOSITORY"], env["GITHUB_REF"])
    print(f"publish: {plan.publish} ({plan.reason}); latest: {plan.latest}")
    if env.get("GITHUB_OUTPUT"):
        with open(env["GITHUB_OUTPUT"], "a", encoding="utf-8") as f:
            f.write(f"publish={str(plan.publish).lower()}\nversion={current_version()}\n")
    return 0


def previous(version: str, releases: list[dict]) -> str:
    """上書き更新を試すときの、出発点のタグ。公開中で、いま作っている版より新しくないもののうち、いちばん新しいもの。

    いつも「最新」から試すと、古い版の系列の直し（0.4.0 を出したあとの 0.3.5）で、インストーラーに断られる。
    """
    tags = [item["tag_name"] for item in releases if not item["draft"] and not item["prerelease"]]
    return max((tag for tag in tags if parse_version(tag) <= parse_version(version)), key=parse_version)


def uploaded_problems(release: dict, folder: Path, version: str) -> list[str]:
    """GitHub に置けたものが、手元のものと 1 バイトも違わず、余計なものも無いこと。"""
    wanted = {name: f"sha256:{sha256_file(folder / name)}" for name in asset_names(version)}
    actual = {item["name"]: item.get("digest") for item in release["assets"]}
    problems = [f"unexpected file on the release: {name}" for name in sorted(actual.keys() - wanted.keys())]
    problems += [f"not uploaded: {name}" for name in sorted(wanted.keys() - actual.keys())]
    for name in sorted(wanted.keys() & actual.keys()):
        if actual[name] != wanted[name]:
            problems.append(f"{name} on GitHub differs from the file that was tested")
    return problems + old_app_problems(release["assets"], version)


# 途中で切れた受け取り（IncompleteRead）は、OSError ではない。
NOT_YET = (OSError, http.client.HTTPException)


def fetch(url: str, attempts: int = 4) -> bytes:
    """使う人と同じように、認証なしで受け取る。もう公開したあとなので、1 度の途切れで赤くしない。"""
    request = urllib.request.Request(url, headers={"User-Agent": "RakuPrints"})
    while True:
        attempts -= 1
        try:
            with urllib.request.urlopen(request, timeout=120) as response:
                return response.read()
        except NOT_YET:
            if not attempts:
                raise
            time.sleep(5)


def download_problems(repo: str, version: str) -> list[str]:
    """公開したあと、使う人と同じ道で落として、新しいアプリと古いアプリの両方の確かめ方をする。"""
    place = f"https://github.com/{repo}/releases/download/v{version}"
    installer = fetch(f"{place}/{installer_name(version)}")
    digest = hashlib.sha256(installer).hexdigest()
    problems = manifest_problems(fetch(f"{place}/{MANIFEST_NAME}"), version, len(installer), digest)
    if not old_apps.accepts(fetch(f"{place}/{CHECKSUMS_NAME}"), installer_name(version), digest):
        problems.append("the apps already in use would refuse the downloaded installer")
    return problems


def release_text(folder: Path, version: str, repo: str) -> str:
    """リリースの説明。リリースノートのうしろに、ライセンスと、部品のソースの場所を足す。

    AGPL と LGPL の部品を、ネットで落とせるようにして配るときは、そのすぐ隣に、ソースの場所を書いておく決まり。
    リリースノートに書かないのは、アプリの更新の窓が、それをそのまま見せるから。
    """
    place = f"https://github.com/{repo}"
    links = [f"- [らーく印刷 {version}]({place}/tree/v{version})"]
    for part in json.loads((folder / sbom_name(version)).read_text(encoding="utf-8"))["components"]:
        links += [f"- [{part['name']} {part['version']}]({at['url']})" for at in part.get("externalReferences", [])]
    lines = [
        notes_path(version).read_text(encoding="utf-8-sig").rstrip(),
        "",
        SOURCES_HEADING,
        "",
        f"配っているアプリは、全体で [GNU AGPL 3.0]({place}/blob/v{version}/licenses/AGPL-3.0.txt) です。"
        "だれでも使えて、この条件で、直したり配ったりできます。保証はありません。",
        "",
        f"入っている部品と、それぞれのライセンスは、[licenses]({place}/tree/v{version}/licenses) と、"
        "アプリの［ヘルプ］→［このアプリについて］→［ライセンス］にあります。ソースの場所:",
        "",
        *links,
    ]
    return "\n".join(lines) + "\n"


def command_publish(folder: Path, env: dict[str, str]) -> int:
    """下書きを作る → ファイルを置く → 置けたものを確かめる → 公開する → もう一度、使う人の道で確かめる。

    公開は最後の 1 手だけなので、途中で落ちても、使う人には何も見えない。回し直すと、残った下書きの続きから始める。
    """
    repo, ref, sha = env["GITHUB_REPOSITORY"], env["GITHUB_REF"], env["GITHUB_SHA"]
    version = current_version()
    tag = f"v{version}"
    plan = make_plan(repo, ref)
    if not plan.publish:
        # plan のジョブのあとに、ほかの run が公開した。または、公開したあとの確かめで落ちた run の回し直し。
        print(f"nothing to do: {plan.reason}")
        problems = download_problems(repo, version) if plan.published else []
        for problem in problems:
            print(f"::error::{problem}")
        return 1 if problems else 0
    installer = folder / installer_name(version)
    problems = asset_problems(folder, version) or manifest_problems(
        (folder / MANIFEST_NAME).read_bytes(), version, installer.stat().st_size, sha256_file(installer)
    )
    if problems:
        raise SystemExit("\n".join(problems))
    if ref != "refs/heads/main":
        # 承認を待つあいだに別の commit に打ち直されたら、古いほうのビルドを、その名前で公開しない（^{} は、注釈つきの
        # タグの、その先の commit）。
        if sha not in git("ls-remote", "--tags", "origin", f"refs/tags/{tag}", f"refs/tags/{tag}^{{}}").split():
            raise SystemExit(f"tag {tag} no longer points to {sha}, which was built and tested")
    files = [str(folder / name) for name in asset_names(version)]
    text = ["--title", tag, "--notes", release_text(folder, version, repo)]
    # タグがまだ無いとき（main から）は、公開した瞬間に GitHub がこの commit にタグを打つ。
    place = ["--target", sha] if ref == "refs/heads/main" else ["--verify-tag"]
    if any(item["tag_name"] == tag for item in fetch_releases(repo)):
        gh("release", "edit", tag, "--repo", repo, "--draft", *text, *place)
        gh("release", "upload", tag, "--repo", repo, "--clobber", *files)
    else:
        gh("release", "create", tag, "--repo", repo, "--draft", *text, *place, *files)
    draft = find_uploaded(repo, tag)
    problems = uploaded_problems(draft, folder, version)
    if problems:
        raise SystemExit("\n".join(["the draft was not published:", *problems]))
    gh("release", "edit", tag, "--repo", repo, "--draft=false", f"--latest={str(plan.latest).lower()}")
    print(f"published {tag} (latest: {plan.latest})")

    problems = download_problems(repo, version)
    if plan.latest and not becomes_latest(repo, version):
        problems.append(f"releases/latest does not point to {tag}, so the app will not offer this update")
    for problem in problems:
        print(f"::error::{problem}")
    return 1 if problems else 0


def find_uploaded(repo: str, tag: str, attempts: int = 6) -> dict:
    """置いたあとの下書き。GitHub がハッシュ（digest）を計算し終わるまで、少し待つ。"""
    for attempt in range(attempts):
        found = [item for item in fetch_releases(repo) if item["tag_name"] == tag]
        if found and all(asset.get("digest") for asset in found[0]["assets"]):
            return found[0]
        time.sleep(5 if attempt + 1 < attempts else 0)
    if not found:
        raise SystemExit(f"the draft for {tag} disappeared")
    return found[0]


def becomes_latest(repo: str, version: str, attempts: int = 6) -> bool:
    """アプリが「最新」を尋ねる 2 つの口（古いアプリは API、新しいアプリは update.json）が、この版を指すまで待つ。"""
    for attempt in range(attempts):
        tag = json.loads(gh("api", f"repos/{repo}/releases/latest"))["tag_name"]
        try:
            sealed = fetch(f"https://github.com/{repo}/releases/latest/download/{MANIFEST_NAME}", attempts=1)
            offered = read_manifest(open_sealed(sealed, PUBLIC_KEYS)).version
        except (*NOT_YET, SignatureProblem, ManifestProblem):
            # まだ前の版を指している（その版には update.json が無いか、いまの鍵では確かめられない）。
            offered = ""
        if tag == f"v{version}" and offered == version:
            return True
        time.sleep(5 if attempt + 1 < attempts else 0)
    return False


# --- 入口 -----------------------------------------------------------------------------------------------------------


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Version policy, release files and publishing.")
    commands = parser.add_subparsers(dest="command", required=True)
    commands.add_parser("version")
    commands.add_parser("check")
    commands.add_parser("plan")
    commands.add_parser("previous")
    commands.add_parser("prepare").add_argument("version")
    for name in ("assets", "sign", "publish"):
        commands.add_parser(name).add_argument("folder", type=Path)
    verify = commands.add_parser("verify")
    verify.add_argument("folder", type=Path)
    verify.add_argument("--fingerprint", required=True)
    args = parser.parse_args(argv)
    if args.command == "version":
        print(current_version())
        return 0
    if args.command == "check":
        return command_check()
    if args.command == "plan":
        return command_plan(dict(os.environ))
    if args.command == "previous":
        print(previous(current_version(), fetch_releases(os.environ["GITHUB_REPOSITORY"])))
        return 0
    if args.command == "prepare":
        return command_prepare(args.version)
    if args.command == "assets":
        return command_assets(args.folder)
    if args.command == "verify":
        return command_verify(args.folder, args.fingerprint)
    if args.command == "sign":
        return command_sign(args.folder, dict(os.environ))
    return command_publish(args.folder, dict(os.environ))


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
