"""更新が届くかを、画面なしで確かめる（`RakuPrint.exe --check-update 結果.json [--download]`）。

社内のネットワークの担当者が、利用者のパソコンでどこに止められているかを調べるため。CI（.github/workflows/watch.yml）も、
公開してある版で毎日動かす。アプリの「更新を確認」と同じ道を通るので、ここで通れば、アプリでも通る。

- `--download` を付けると、インストーラーも最後まで落として確かめる（入れずに捨てる）
- 終わりの値は、いちばん新しい版まで確かめられたら 0、だめなら 1
- 画面が無いので、パスワードは聞かない。アプリで「記憶する」を選んであれば、それを使う
"""

from __future__ import annotations

import json
import logging
import tempfile
import time
from pathlib import Path

from app import updates
from app.app_context import AppContext
from app.net.client import Client
from app.update_assets import is_newer
from app.update_problem import UpdateProblem, describe
from app.version import __version__


def check(download: bool) -> dict:
    """どこまで届いたか。"""
    report: dict = {"ok": False, "version": __version__, "source": "", "latest": "", "problem": "", "detail": ""}
    policy = updates.policy()
    # 結果は人に渡すものなので、プロキシのユーザー名とパスワード（http://taro:password@proxy:8080）は書かない。
    report["policy"] = policy._replace(proxy=policy.proxy.rpartition("@")[2])._asdict()
    started = time.monotonic()
    # 届いたばかりの exe は、ウイルス対策のソフトが開いていて、消せないことがある。それで結果まで失くさない。
    temporary = tempfile.TemporaryDirectory(prefix="rakuprint_update_check_", ignore_cleanup_errors=True)
    with Client(proxy=policy.proxy) as client, temporary as folder:
        try:
            source = updates.current_source()
            report["source"] = source.place
            # アプリと同じように、前に見たものより古い情報は断る（controller/update_manager.py の _newest_seen）。
            seen = AppContext().settings.newest_update_seen
            update = updates.published_update(source, client, seen if is_newer(seen, __version__) else __version__)
            report["latest"], report["published_at"] = update.version, update.published_at
            report["is_newer"] = is_newer(update.version, __version__)
            if download:
                updates.download(update, source, client, Path(folder), lambda _done: None)
                report["downloaded_bytes"] = update.size
            report["ok"] = True
        except Exception as error:
            # アプリの画面と同じ扱い（controller/update_manager.py）。ここで落ちると、結果のファイルが残らない。
            problem = error if isinstance(error, UpdateProblem) else UpdateProblem("unexpected", repr(error))
            report["problem"] = problem.kind
            report["detail"] = describe(problem)
        report["journal"] = client.journal
    report["seconds"] = round(time.monotonic() - started, 1)
    return report


def main(argv: list[str]) -> int:
    paths = [item for item in argv if item != "--download"]
    if len(paths) != 1:
        return 2
    logging.basicConfig(level=logging.WARNING)
    report = check("--download" in argv)
    Path(paths[0]).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if report["ok"] else 1
