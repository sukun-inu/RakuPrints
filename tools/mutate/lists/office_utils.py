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
    ("利用者が開いた書類を見ない", P, "    return documents.Count > 0 or app.Prot", "    return False and app.Prot"),
    ("メールで届いた書類（保護ビュー）を見ない", P, " or app.ProtectedViewWindows.Count > 0", ""),
    ("保護ビューしか見ない", P, "documents.Count > 0 or ", ""),
    ("マクロが開いたままにしたブックが、印刷のたびに残る", P, "    if not app.Visible:\n        return False\n", ""),
    (
        "マクロが窓を出しただけで、空の Excel が残る",
        P,
        "    return documents.Count > 0 or app.ProtectedViewWindows.Count > 0\n",
        "    return True\n",
    ),
    ("渡した Excel が、保存するかを聞かずに閉じる", P, "    app.DisplayAlerts = True  #", "    pass  #"),
    ("渡した Excel が、手を放したとたんに終わる", P, "        app.UserControl = True  #", "        pass  #"),
    ("渡した Excel で、利用者のマクロが動かない", P, "        app.EnableEvents = True  #", "        pass  #"),
    (
        "UserControl を変えられない Word を、断られたと思って、30 秒待つ",
        P,
        '    if not hasattr(app, "Documents"):',
        "    if True:",
    ),
    (
        "名前を引く段で断られると、手を放したとたんに終わる Excel を渡す",
        P,
        '    if not hasattr(app, "Documents"):',
        "    with contextlib.suppress(AttributeError):",
    ),
    (
        "プリンターを戻すのを断られると、この印刷のプリンターのまま渡す",
        P,
        "    if printer:\n        app.ActivePrinter = printer\n",
        "    if printer:\n        with contextlib.suppress(Exception):\n            app.ActivePrinter = printer\n",
    ),
    (
        "この印刷のプリンターを選んだまま渡す",
        P,
        "    if printer:\n        app.ActivePrinter = printer\n",
        "",
    ),
    ("何も選んでいないのに、プリンターを選び直す", P, "    if printer:\n", "    if True:\n"),
    (
        "プリンターを選び直せないと、確認の窓を止めたまま渡す",
        P,
        "    app.DisplayAlerts = True  #",
        "    if printer:\n        app.ActivePrinter = printer\n    app.DisplayAlerts = True  #",
    ),
    (
        "渡したことを、呼んだ側に言わない",
        P,
        "        if hand_over(app, printer, patience):\n            return False\n",
        "        if hand_over(app, printer, patience):\n            return True\n",
    ),
    (
        "答えない Excel を、自分だけのものと言う",
        P,
        "        return False  # 確かめない",
        "        return True  # 確かめない",
    ),
    ("答えない Excel に、終わるように言う", P, "        return False  # 確かめない", "        pass  # 確かめない"),
    # --- 断られたとき ---
    ("打っている途中の Excel を、1 度で諦める", P, "            if not busy or time.", "            if True or time."),
    ("答えない Excel を、いつまでも待つ", P, "if not busy or time.monotonic() >= deadline:", "if not busy:"),
    ("落ちた Word を、1 件ごとに 30 秒待つ", P, "            if not busy or time.", "            if time."),
    ("名前を引く段で断られると、そこで諦める", P, "isinstance(exc, AttributeError) or ", ""),
    ("「断る」の番号を知らない", P, "(winerror.RPC_E_CALL_REJECTED, ", "("),
    ("「あとで」の番号を知らない", P, "winerror.RPC_E_SERVERCALL_RETRYLATER, ", ""),
    ("Excel だけの番号を知らない", P, "RETRYLATER, -2146777998)", "RETRYLATER)"),
    ("休まずに聞き続ける", P, "time.sleep(0.2)", "time.sleep(0)"),
    ("次のセルへ移る、短い間をのがす", P, "time.sleep(0.2)", "time.sleep(2)"),
    (
        "確認の窓を戻すのを断られると、そこで諦める",
        P,
        "    _until_it_answers(lambda: _give_back(app, printer), patience)\n",
        "    _give_back(app, printer)\n",
    ),
]
