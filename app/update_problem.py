"""更新できなかった理由。

**利用者に見せる文は、必ず KINDS のどれかに行き着く。** 以前は例外の文面をそのまま出していて（「certificate verify
failed」など）、会社のパソコンの前の人には、何をすればよいか分からなかった。それぞれの文は app/i18n.py の
`problem_<kind>` にあり、「何が起きたか」と「どうすればよいか」を書く。
"""

from __future__ import annotations

import datetime as dt
import platform
import re
from pathlib import Path

from app.version import __version__

KINDS = (
    # つながらない
    "offline",
    "proxy_unreachable",
    "timeout",
    "interrupted",
    "server",
    "proxy_error",
    # プロキシ・会社の設定に止められた
    "proxy_login",
    "proxy_refused",
    "blocked_page",
    # 安全を確かめられない
    "certificate",
    "clock",
    "untrusted",
    "damaged",
    # そのほか
    "not_found",
    "outdated",
    "source",
    "disk",
    "blocked_here",
    "setup",
    "unexpected",
)
# もう一度やれば、うまくいくかもしれないもの。
PASSING = ("offline", "proxy_unreachable", "timeout", "interrupted", "server", "proxy_error")
# ブラウザーで落として入れる手も、すすめてよいもの。止めているのが、中身ではなく、通り道だと分かっているときだけ。
#
# not_found は入れない。リリースには必ず更新の情報を置くので（tools/release.py）、無いのは、誰かが別の手順でリリースを
# 作ったということ。そのページを開かせると、署名を確かめないまま、そこにあるものを入れさせてしまう。
BROWSER_MAY_HELP = (
    # 会社が、ブラウザーにだけプロキシを教えていることがある。
    "offline",
    "proxy_unreachable",
    "timeout",
    "interrupted",
    "proxy_login",
    "proxy_refused",
    "blocked_page",
)


class UpdateProblem(Exception):
    """`kind` は KINDS のどれか。`detail` は、社内の担当者や開発者に見せるための、細かい記録。

    proxy_login だけに付くもの: `plain` は、入力してもらうパスワードを、プロキシまで暗号化しないで送ることになるか。
    `announced` は、プロキシがこのパソコンに設定したものではなく、つながっているネットワークが言ってきたものか。
    `issuer` は、確かめられなかった証明書を発行したところ（分からなければ空）。
    """

    def __init__(
        self,
        kind: str,
        detail: str,
        *,
        host: str = "",
        proxy: str = "",
        status: int = 0,
        plain: bool = False,
        announced: bool = False,
        issuer: str = "",
    ) -> None:
        super().__init__(f"{kind}: {detail}")
        self.kind = kind
        self.detail = detail
        self.host = host
        self.proxy = proxy
        self.status = status
        self.plain = plain
        self.announced = announced
        self.issuer = issuer


def describe(problem: UpdateProblem) -> str:
    """社内の担当者や開発者に見せる記録（画面の「詳細」と、ログに出す）。"""
    now = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    reached = ", ".join(
        f"{name}={value}"
        for name, value in (("host", problem.host), ("proxy", problem.proxy), ("status", problem.status))
        if value
    )
    text = (
        f"RakuPrint {__version__} / Windows {platform.version()} / {now}\n{problem.kind} ({reached})\n{problem.detail}"
    )
    # 開発元に送ってもらうこともあるので、利用者の名前（フォルダーの場所に入っている）は出さない。例外の文では
    # 「\\」が 2 つずつに、file:// の番地（プロキシの設定のスクリプト）では「/」になっている。
    home = Path.home()
    folder = re.escape(str(home.parent).rstrip("\\") + "\\").replace(r"\\", r"[\\/]{1,2}")
    # %TEMP% などには、8.3 形式の短い名前（C:\Users\TAROYA~1、TARO~1.YAM）で入っていることがある。
    name = rf"(?:{re.escape(home.name)}|[^\\~]{{1,6}}~\d+(?:\.\w{{1,3}})?)"
    return re.sub(folder + name, "%USERPROFILE%", text, flags=re.IGNORECASE)
