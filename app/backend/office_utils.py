"""使い終わった Excel と Word の、終わらせ方。

エクスプローラーやメールから開いた書類は、もう動いている Excel や Word の中で開く。動いているのが、このアプリが窓を
出さずに使っているものだけだと、そこに入ってくる。そのまま終わらせると、打ちかけの書類が、保存するかも聞かれずに消える。

PowerPoint は 1 つしか起動しないので、起こすところから違う（ppt_backend.py）。
"""

from __future__ import annotations

import contextlib
import time
from typing import Callable, TypeVar

import winerror

T = TypeVar("T")

# セルに打っている途中の Excel や、窓を出して返事を待っている Office は、何を頼んでも、この番号で断る。
# 最後の 1 つ（0x800AC472）は Excel だけのもので、winerror に名前が無い。
_BUSY = (winerror.RPC_E_CALL_REJECTED, winerror.RPC_E_SERVERCALL_RETRYLATER, -2146777998)

# 断られたときに、聞き直す長さ（秒）。長い文を 1 つのセルに打ち終えるまでの間。
_PATIENCE = 30


def hand_over(app, printer: str = "", patience: float = _PATIENCE) -> bool:
    """利用者の書類が入ってきていたら、その Excel か Word を利用者に渡して、True を返す。あとは、もう使わない。

    `printer` は、選び直してから渡すプリンター。印刷のために変えたままだと、利用者の次の印刷が、そちらへ出る。
    落ちたか、最後まで断り続けたときは、例外のまま返す。それも、もう使えない。
    """
    if not _until_it_answers(lambda: _in_use(app), patience):
        return False
    _until_it_answers(lambda: _give_back(app, printer), patience)
    return True


def quit_office(app, printer: str = "", patience: float = _PATIENCE) -> bool:
    """使い終わった Excel か Word を終わらせる。中に利用者の書類が無いと確かめられたときだけ、True を返す。"""
    try:
        if hand_over(app, printer, patience):
            return False
    except Exception:
        return False  # 確かめないまま終わらせると、打ちかけの書類ごと消すかもしれない
    with contextlib.suppress(Exception):
        app.Quit()
    return True


def _in_use(app) -> bool:
    if not app.Visible:
        return False
    documents = app.Workbooks if hasattr(app, "Workbooks") else app.Documents
    # 窓が出ているだけなら、書類のマクロなどが出したもの。保護ビュー（メールで届いた書類など）は、書類の数に入らない。
    return documents.Count > 0 or app.ProtectedViewWindows.Count > 0


def _give_back(app, printer: str) -> None:
    app.DisplayAlerts = True  # 止めたままだと、利用者が閉じるときに、保存するかを聞かれない
    with contextlib.suppress(AttributeError):  # Word では変えられない（窓が出ていれば残る）
        app.UserControl = True  # このアプリが手を放しても、終わらない
        app.EnableEvents = True  # 止めたままだと、利用者のブックのマクロが、何も言わずに動かない
    if printer:
        app.ActivePrinter = printer


def _until_it_answers(ask: Callable[[], T], patience: float) -> T:
    """断られたら、答えるまで聞き直す。1 度で諦めると、確認の窓を止めたままの Excel が、利用者の手元に残る。"""
    deadline = time.monotonic() + patience
    while True:
        try:
            return ask()
        except Exception as exc:
            # 名前を引く段で断られると、pywin32 は、番号ではなく「そんな名前は無い」（AttributeError）と言う。
            busy = isinstance(exc, AttributeError) or getattr(exc, "hresult", None) in _BUSY
            if not busy or time.monotonic() >= deadline:
                raise
        time.sleep(0.2)  # 次のセルへ移る、短い間に当たるように、こまめに
