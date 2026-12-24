"""更新できなかった理由の分け方と、担当者や開発者に見せる記録。"""

FILE = "app/update_problem.py"
# BROWSER_MAY_HELP の終わり（KINDS にも "blocked_page" があるので、その前の行も含めて、1 か所に決める）。
OFFERED = '    "proxy_refused",\n    "blocked_page",\n)\n'

TESTS = ["tests.test_update_dialogs.ProblemTextTest"]
MUTS = [
    # ---- ブラウザーで落として入れる手を、すすめてよいか ----
    *(
        (f"{what}のに、ブラウザーで入れるようすすめる", FILE, OFFERED, OFFERED.replace("\n)", f'\n    "{kind}",\n)'))
        for kind, what in {
            "untrusted": "更新の情報が偽物な",
            "damaged": "インストーラーが配布元のものと違う",
            "certificate": "間に入ったところが名乗りをごまかしている",
            "clock": "証明書の期限が切れている",
            "not_found": "署名つきの情報の無いリリースな",
            "outdated": "古い版を押しつけられている",
            "unexpected": "何が起きたか分からない",
        }.items()
    ),
    ("ブラウザーなら通る会社で、その手を教えない", FILE, OFFERED, '    "proxy_refused",\n)\n'),
    ("プロキシに断られたとき、ブラウザーの手を教えない", FILE, OFFERED, '    "blocked_page",\n)\n'),
    ("説明の文が無い理由を作る", FILE, '    "setup",\n', '    "setup",\n    "strange",\n'),
    ("画面に出す文のある理由を、使わなくする", FILE, '    "clock",\n', ""),
    # ---- 記録 ----
    (
        "利用者の名前が、記録に残る",
        FILE,
        '"%USERPROFILE%", text',
        'r"\\g<0>", text',
    ),
    ("大文字と小文字が違うだけで、利用者の名前が残る", FILE, ", flags=re.IGNORECASE", ""),
    ("例外の文の中の、利用者の名前が残る", FILE, r'r"[\\/]{1,2}"', r'r"[\\/]"'),
    ("file:// の番地の中の、利用者の名前が残る", FILE, r'r"[\\/]{1,2}"', r'r"\\{1,2}"'),
    ("短い形（TAROYA~1）の、利用者の名前が残る", FILE, r"|[^\\~]{{1,6}}~\d+(?:\.\w{{1,3}})?", ""),
    ("短い形のうち、点のあるもの（TARO~1.YAM）が残る", FILE, r"(?:\.\w{{1,3}})?", ""),
    ("どの版で起きたか分からない", FILE, "RakuPrint {__version__} / ", "RakuPrint / "),
    ("どの Windows で起きたか分からない", FILE, "{platform.version()}", "{platform.system()}"),
    ("いつ起きたか分からない", FILE, " / {now}\\n", "\\n"),
    ("どの国の時刻か分からない", FILE, "dt.datetime.now().astimezone()", "dt.datetime.now()"),
    ("何が起きたか、種類を書かない", FILE, "\\n{problem.kind} (", "\\n("),
    ("どのプロキシか分からない", FILE, '("proxy", problem.proxy), ', ""),
    ("どのサーバーか分からない", FILE, '("host", problem.host), ', ""),
    ("返事の番号が分からない", FILE, ', ("status", problem.status))', ")"),
    ("分からないものまで「status=0」と書く", FILE, "        if value\n", ""),
    ("したことの記録が無い", FILE, "({reached})\\n{problem.detail}", "({reached})"),
]
