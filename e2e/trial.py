"""更新を通しで試すための、使い捨ての版を 2 つ作る（更新する前の OLD と、更新したあとの NEW）。

    python -m e2e.trial <置き場>                      # CI（.github/workflows/build.yml）
    python -m e2e.trial <置き場> --trust-unknown-ca   # 手元（会社の証明書を Windows に入れずに試す）

配るものと同じソースを写し、同じ scripts/build.ps1 で作る。違うのは次のところだけ:

- 版と、署名を確かめる鍵（本物の秘密鍵は、公開のときのジョブしか持っていない。鍵は、作るたびに使い捨てる）
- Windows への登録の目印。このパソコンに入っている本物に、触らないため
- インストーラーの圧縮の強さ（時間のため）と、片方だけに入れる詰め物

できるもの: <置き場>/RakuPrint_Setup_<版>.exe が 2 つと、NEW を知らせる <置き場>/update.json。
"""

from __future__ import annotations

import argparse
import re
import secrets
import shutil
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone
from pathlib import Path

from app.update_assets import MANIFEST_NAME, Update, installer_name, sha256_file
from tests.support import ROOT
from tests.update_samples import Key, make_key, make_manifest
from tools.release import notes_path

OLD, NEW = "0.0.1", "0.0.2"
APP_ID = "{RakuPrint-Trial}"
APP_MUTEX, SETUP_MUTEX = "RakuPrintTrialApp", "RakuPrintTrialSetup"
NOTES = "## 直したこと\n\n- 試し"

# WINHTTP_OPTION_SECURITY_FLAGS に SECURITY_FLAG_IGNORE_UNKNOWN_CA。名前と期限は、そのまま確かめる。
_TRUST = """

_trial_init = Request.__init__


def _init_and_trust(self, *arguments):
    _trial_init(self, *arguments)
    _set_number(self._handle, 31, 0x100)


Request.__init__ = _init_and_trust
"""


def _change(folder: Path, name: str, pattern: str, after: str) -> None:
    path = folder / name
    text, count = re.subn(pattern, lambda _match: after, path.read_text(encoding="utf-8"), flags=re.MULTILINE)
    if count != 1:
        raise ValueError(f"{name}: expected one place like {pattern}, found {count}")
    path.write_text(text, encoding="utf-8", newline="\n")


def copy_source(folder: Path) -> None:
    """いまのソースを写す。まだコミットしていないものも。"""
    command = ["git", "ls-files", "-z", "--cached", "--others", "--exclude-standard"]
    listed = subprocess.run(command, cwd=ROOT, capture_output=True, check=True).stdout.decode("utf-8")
    for name in filter(None, listed.split("\0")):
        # 消したがまだコミットしていないものも、一覧に出てくる。
        if (ROOT / name).is_file():
            target = folder / name
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(ROOT / name, target)


def make_trial(folder: Path, version: str, key: Key, trust_unknown_ca: bool) -> None:
    """写したソースを、使い捨ての版にする。"""
    _change(folder, "app/version.py", r'^__version__ = ".*"$', f'__version__ = "{version}"')
    # 自己診断が、この版のリリースノートがあることを見る（scripts/smoke-test.ps1 でも試せるように）。
    notes_path(version, folder).write_text(f"# らーく印刷 v{version} リリースノート\n\n{NOTES}\n", encoding="utf-8")
    _change(
        folder,
        "app/update_keys.py",
        r"^PUBLIC_KEYS: tuple\[int, \.\.\.\] = \([^)]*\)$",
        f"PUBLIC_KEYS = ({key.public},)",
    )
    _change(folder, "app/update_setup.py", r'^APP_ID = ".*"$', f'APP_ID = "{APP_ID}"')
    for python_name, setup_name, value in (
        ("APP_MUTEX", "AppMutexName", APP_MUTEX),
        ("SETUP_MUTEX", "SetupMutexName", SETUP_MUTEX),
    ):
        _change(folder, "app/update_setup.py", rf'^{python_name} = ".*"$', f'{python_name} = "{value}"')
        _change(folder, "installer.iss", rf'^#define {setup_name} ".*"$', f'#define {setup_name} "{value}"')
    _change(folder, "installer.iss", r"^Compression=.*$", "Compression=lzma2/fast")
    # 本物の次の版は、部品の大きさが違う。同じだと、開いたままの前の版が、新しい exe から部品を読んでも、たまたま動く。
    with (folder / "app/__init__.py").open("a", encoding="utf-8", newline="\n") as file:
        file.write(f'\nFILLER = "{secrets.token_hex(8 if version == OLD else 1000)}"\n')
    if trust_unknown_ca:
        with (folder / "app/net/winhttp.py").open("a", encoding="utf-8", newline="\n") as file:
            file.write(_TRUST)


def build(folder: Path) -> None:
    # {{ は、Inno Setup での { の書き方。
    options = ["-Python", sys.executable, "-AppId", "{" + APP_ID]
    log = folder / "build.log"
    with log.open("wb") as file:
        command = ["pwsh", "-NoProfile", "-File", str(folder / "scripts/build.ps1"), *options]
        done = subprocess.run(command, cwd=folder, stdout=file, stderr=subprocess.STDOUT)
    if done.returncode:
        raise SystemExit(f"{log} (exit code {done.returncode}):\n" + log.read_text("utf-8", "replace")[-5000:])


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("folder", type=Path)
    parser.add_argument("--trust-unknown-ca", action="store_true")
    options = parser.parse_args()
    folder: Path = options.folder.resolve()
    folder.mkdir(parents=True)
    key = make_key(secrets.token_hex(16))
    sources = {version: folder / "source" / version for version in (OLD, NEW)}
    for version, source in sources.items():
        copy_source(source)
        make_trial(source, version, key, options.trust_unknown_ca)
    with ThreadPoolExecutor() as pool:
        list(pool.map(build, sources.values()))
    for version, source in sources.items():
        shutil.copyfile(source / "installer_output" / installer_name(version), folder / installer_name(version))
    installer = folder / installer_name(NEW)
    now = datetime.now(timezone.utc).isoformat(timespec="seconds")
    update = Update(NEW, now, NOTES, installer.stat().st_size, sha256_file(installer))
    (folder / MANIFEST_NAME).write_bytes(make_manifest(update, key))
    shutil.rmtree(folder / "source")
    print("\n".join(f"{path.name}: {path.stat().st_size} bytes" for path in sorted(folder.iterdir())))


if __name__ == "__main__":
    main()
