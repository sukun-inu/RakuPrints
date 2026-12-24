"""使い終わった Excel と Word の終わらせ方。"""

TESTS = ["tests.test_office_utils"]
P = "app/backend/office_utils.py"
MUTS = [
    ("終わらせない", P, "        app.Quit()\n", "        pass\n"),
    (
        "終わるのを断られると、印刷まで失敗になる",
        P,
        "    with contextlib.suppress(Exception):\n        app.Quit()",
        "    app.Quit()",
    ),
    ("利用者が開いた書類を見ない", P, " and app.ProtectedViewWindows.Count == 0:", " or True:"),
    ("メールで届いた書類（保護ビュー）を見ない", P, " and app.ProtectedViewWindows.Count == 0:", ":"),
    ("保護ビューしか見ない", P, "documents.Count == 0 and ", ""),
    ("マクロが開いたままにしたブックが、印刷のたびに残る", P, "    if not app.Visible:\n        return False\n", ""),
    (
        "マクロが窓を出しただけで、空の Excel が残る",
        P,
        "    if documents.Count == 0 and app.ProtectedViewWindows.Count == 0:\n        return False\n",
        "",
    ),
    ("渡した Excel が、保存するかを聞かずに閉じる", P, "        app.DisplayAlerts = True\n", "        pass\n"),
    ("渡した Excel が、手を放したとたんに終わる", P, "        app.UserControl = True\n", "        pass\n"),
    (
        "UserControl を変えられない Word を、渡さずに終わらせる",
        P,
        "    with contextlib.suppress(Exception):  # このアプリが",
        "    with contextlib.nullcontext():  # このアプリが",
    ),
    (
        "渡したことを、呼んだ側に言わない",
        P,
        "            return False\n        ours",
        "            return True\n        ours",
    ),
    ("答えない Excel を、自分だけのものと言う", P, "        ours = False  #", "        ours = True  #"),
]
