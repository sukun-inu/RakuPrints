"""更新の画面: 待っているあいだの表示と、うまくいかなかったときの説明。"""

FILE = "app/ui/update_dialogs.py"

TESTS = ["tests.test_update_dialogs.ProblemDialogTest", "tests.test_update_dialogs.WaitDialogTest"]
MUTS = [
    # ---- 文 ----
    (
        "プロキシの名前に入れた細工が、本物のリンクになる",
        FILE,
        "setTextFormat(QtCore.Qt.PlainText)",
        "setTextFormat(QtCore.Qt.RichText)",
    ),
    ("細工があるときだけ、HTML として読む", FILE, "    label.setTextFormat(QtCore.Qt.PlainText)\n", ""),
    ("長い説明が 1 行になり、「閉じる」が画面の外に出る", FILE, "    label.setWordWrap(True)\n", ""),
    # ---- 待っているあいだ ----
    ("始めたばかりなのに、止まって見える", FILE, "self.bar.setRange(0, 0)", "self.bar.setRange(0, 100)"),
    (
        "大きなインストーラーで落ちる",
        FILE,
        "        self.bar.setRange(0, 1000)\n        self.bar.setValue(done * 1000 // size)\n",
        "        self.bar.setRange(0, size)\n        self.bar.setValue(done)\n",
    ),
    ("進み具合の棒が動かない", FILE, "self.bar.setValue(done * 1000 // size)", "self.bar.setValue(0)"),
    ("何 MB 届いたかが出ない", FILE, "        self.label.setText(text)\n", ""),
    (
        "中止を押しても、止まらない",
        FILE,
        "self.cancel_button.clicked.connect(self.reject)",
        "self.cancel_button.clicked.connect(self.accept)",
    ),
    ("少しずつしか届かないとき、理由を言わない", FILE, "_FLOWING = 1_000_000", "_FLOWING = 1"),
    (
        "ふつうに届いているのに「検査を待っています」と出る",
        FILE,
        "self.note.setVisible(self.arrived < _FLOWING)",
        "self.note.show()",
    ),
    ("待っている理由が出ない", FILE, "        timer.start(milliseconds)\n", ""),
    (
        "待っている理由が、流れ始めても消えない",
        FILE,
        "        if done >= _FLOWING:\n            self.note.hide()\n",
        "",
    ),
    (
        "待ち始めたとたんに、理由が出る",
        FILE,
        "        self.note.hide()\n        layout.addWidget(self.note)\n",
        "        layout.addWidget(self.note)\n",
    ),
    # ---- うまくいかなかったとき ----
    ("どのサーバーのことか分からない", FILE, "host=problem.host, proxy", 'host="", proxy'),
    ("どのプロキシのことか分からない", FILE, "proxy=problem.proxy, status", 'proxy="", status'),
    ("間に入っているのが誰かを言わない", FILE, "        if problem.issuer:\n", "        if False:\n"),
    ("発行元が分からないのに「発行元:」と出る", FILE, "        if problem.issuer:\n", "        if True:\n"),
    ("偽物を断ったのに、ブラウザーで入れるようすすめる", FILE, "problem.kind in BROWSER_MAY_HELP", "True"),
    ("ブラウザーなら通る会社で、その手を教えない", FILE, "problem.kind in BROWSER_MAY_HELP", "False"),
    ("会社がまだ配っていない版を、GitHub から入れるようすすめる", FILE, " and not from_company", ""),
    (
        "ボタンだけ出して、何のためかを言わない",
        FILE,
        "for widget in (self.manual, self.page_button):",
        "for widget in (self.page_button,):",
    ),
    (
        "ダウンロードのページが、開くボタンを押しても出ない",
        FILE,
        "        self.page_button.clicked.connect(self._open_page)\n",
        "",
    ),
    ("難しい記録が、はじめから開いている", FILE, "        self.details.hide()\n", ""),
    ("詳細を押しても、開かない", FILE, "        self.details_button.toggled.connect(self.details.setVisible)\n", ""),
    ("外へ出してはいけない記録だと断らない", FILE, "{t('details_private')}\\n\\n", ""),
    ("詳細に、したことの記録が無い", FILE, "{describe(problem)}", ""),
    ("詳細をコピーできない", FILE, "        self.copy_button.clicked.connect(self._copy)\n", ""),
    ("「もう一度」を押しても、閉じるだけ", FILE, "        self.retry = True\n", ""),
    (
        "「もう一度」を選んでも、説明が残る",
        FILE,
        "        self.retry = True\n        self.accept()\n",
        "        self.retry = True\n",
    ),
    (
        "「閉じる」で、もう一度始まる",
        FILE,
        "self.close_button.clicked.connect(self.reject)",
        "self.close_button.clicked.connect(self._retry)",
    ),
    (
        "うっかり押した Enter で、もう一度始まる",
        FILE,
        "            widget.setVisible(problem.kind in BROWSER_MAY_HELP and not from_company)\n",
        "            widget.setVisible(problem.kind in BROWSER_MAY_HELP and not from_company)\n"
        "        self.retry_button.setFocus()\n",
    ),
    (
        "うっかり押した Enter で、ブラウザーが開く",
        FILE,
        "            widget.setVisible(problem.kind in BROWSER_MAY_HELP and not from_company)\n",
        "            widget.setVisible(problem.kind in BROWSER_MAY_HELP and not from_company)\n"
        "        self.page_button.setFocus()\n",
    ),
]
