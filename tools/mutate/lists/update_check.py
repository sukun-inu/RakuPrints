"""画面なしの更新の点検（--check-update）。社内のネットワークの担当者が、結果のファイルだけを見て調べる。"""

FILE = "app/update_check.py"

TESTS = ["tests.test_update_check"]
MUTS = [
    ("届かないのに、0 で終わる", FILE, 'return 0 if report["ok"] else 1', "return 0"),
    ("届いているのに、だめだったことになる", FILE, '            report["ok"] = True\n', ""),
    ("だめだったのに、届いたと書く", FILE, 'report: dict = {"ok": False,', 'report: dict = {"ok": True,'),
    ("書く先が無くても、確かめたことになる", FILE, "        return 2\n", "        return 0\n"),
    ("頼んでいないのに、インストーラーまで落とす", FILE, "            if download:\n", "            if True:\n"),
    ("頼んでも、インストーラーを落とさない", FILE, 'check("--download" in argv)', "check(False)"),
    ("会社のプロキシを通らずに確かめる", FILE, "Client(proxy=policy.proxy)", "Client()"),
    (
        "落としたインストーラーを、消さずに残す",
        FILE,
        'prefix="rakuprint_update_check_"',
        'prefix="rakuprint_update_check_", delete=False',
    ),
    ("会社が何を決めているかを書かない", FILE, '    report["policy"] = policy.', "    _unused = policy."),
    ("どの置き場を見たかを書かない", FILE, '            report["source"] = source.place\n', ""),
    (
        "どの版が見つかったかを書かない",
        FILE,
        'report["latest"], report["published_at"] = update.version, update.published_at',
        "pass",
    ),
    (
        "新しい版かどうかを、逆に書く",
        FILE,
        "is_newer(update.version, __version__)",
        "is_newer(__version__, update.version)",
    ),
    ("どれだけ落とせたかを書かない", FILE, '                report["downloaded_bytes"] = update.size\n', ""),
    ("だめだった理由で、結果を書かずに落ちる", FILE, 'report["problem"] = problem.kind', "raise"),
    ("だめだった理由の種類を書かない", FILE, '            report["problem"] = problem.kind\n', ""),
    ("だめだった理由の詳細を書かない", FILE, '            report["detail"] = describe(problem)\n', ""),
    ("どの道を通ったかの記録を書かない", FILE, '        report["journal"] = client.journal\n', ""),
    ("かかった時間を書かない", FILE, '    report["seconds"] = round(time.monotonic() - started, 1)\n', ""),
    ("日本語が読めない書き方になる", FILE, "ensure_ascii=False", "ensure_ascii=True"),
    ("日本語が文字化けする", FILE, 'encoding="utf-8")', 'encoding="cp932")'),
]
