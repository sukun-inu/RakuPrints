"""使い終わった Excel と Word の、終わらせ方。

エクスプローラーやメールから開いた書類は、もう動いている Excel や Word の中で開く。動いているのが、このアプリが窓を
出さずに使っているものだけだと、そこに入ってくる。そのまま終わらせると、打ちかけの書類が、保存するかも聞かれずに消える。

PowerPoint は 1 つしか起動しないので、起こすところから違う（ppt_backend.py）。
"""

from __future__ import annotations

import contextlib


def hand_over(app) -> bool:
    """利用者の書類が入ってきていたら、その Excel か Word を利用者に渡して、True を返す。あとは、もう使わない。"""
    if not app.Visible:
        return False
    documents = app.Workbooks if hasattr(app, "Workbooks") else app.Documents
    # 窓が出ているだけなら、書類のマクロなどが出したもの。保護ビュー（メールで届いた書類など）は、書類の数に入らない。
    if documents.Count == 0 and app.ProtectedViewWindows.Count == 0:
        return False
    with contextlib.suppress(Exception):  # 止めたままだと、利用者が閉じるときに、保存するかを聞かれない
        app.DisplayAlerts = True
    with contextlib.suppress(Exception):  # このアプリが手を放しても、終わらない（Word では変えられず、窓があれば残る）
        app.UserControl = True
    return True


def quit_office(app) -> bool:
    """使い終わった Excel か Word を終わらせる。中に利用者の書類が無いと確かめられたときだけ、True を返す。"""
    try:
        if hand_over(app):
            return False
        ours = True
    except Exception:
        ours = False  # 利用者が字を打っている途中の Excel は、何を聞いても断る（終わるように言っても、断る）
    with contextlib.suppress(Exception):
        app.Quit()
    return ours
