"""アプリの見た目（色・字・部品の形）。"""

P = "app/ui/theme.py"
TESTS = ["tests.test_theme"]
MUTS = [
    (
        "「OSに合わせる」で Windows と逆になる",
        P,
        'return "light" if value == 1 else "dark"',
        'return "dark" if value == 1 else "light"',
    ),
    (
        "Windows の設定が読めないと起動しない",
        P,
        '            return "light" if value == 1 else "dark"\n    except Exception:\n',
        '            return "light" if value == 1 else "dark"\n    except KeyError:\n',
    ),
    ("選んだ明るさより Windows に合わせる", P, '    if mode == "system":\n', "    if True:\n"),
    ("暗いほうを選んでも明るいまま", P, '    if mode in ("light", "dark"):\n        return mode\n', ""),
    (
        "知らない値で暗くなる",
        P,
        '        return mode\n    return "light"\n',
        '        return mode\n    return "dark"\n',
    ),
    ("Windows の色の赤と青が入れ替わる", P, "return QtGui.QColor(r, g, b)", "return QtGui.QColor(b, g, r)"),
    ("色が決まっていないと、選んだ行が見えない", P, '        return "#0078D4"\n', '        return "#FFFFFF"\n'),
    ("選んだ行が Windows の色にならない", P, "    accent = _accent_hex()\n", '    accent = "#0078D4"\n'),
    (
        "暗い画面の文字が黒い",
        P,
        'text="#F3F2F1",\n    soft_text="#C8C6C4"',
        'text="#323130",\n    soft_text="#C8C6C4"',
    ),
    ("暗い画面で、一覧だけ白く残る", P, 'base="#292827"', 'base="#FFFFFF"'),
    ("一覧の 1 行おきの色で文字が読めない", P, 'alternate="#2F2E2D"', 'alternate="#F3F2F1"'),
    (
        "明るい画面の選択肢が、白地に白になる",
        P,
        "            background: {_mix(accent, c.button, c.selected)};\n            color: {c.text};\n",
        "            background: {_mix(accent, c.button, c.selected)};\n            color: {on_accent};\n",
    ),
    (
        "押せないボタンが押せるように見える",
        P,
        "        (role.ButtonText, colors.off_text),\n",
        "        (role.ButtonText, colors.text),\n",
    ),
    ("パレットを当てない", P, "    app.setPalette(_palette(colors, accent))\n", ""),
    (
        "一覧が、パレットと違う色になる",
        P,
        "            gridline-color: {c.line};\n            background: {c.base};\n",
        "            gridline-color: {c.line};\n            background: {c.header};\n",
    ),
    (
        "窓の地の色が、パレットと違う",
        P,
        "QMainWindow {{ background: {c.window}; }}",
        "QMainWindow {{ background: {c.card}; }}",
    ),
    ("小さな窓だけ、地の色が違う", P, "QDialog {{ background: {c.window}; }}", "QDialog {{ background: {c.card}; }}"),
    (
        "別の場所から読んだ Windows の色の、赤と青が入れ替わる",
        P,
        "return QtGui.QColor.fromRgb(int(value) & 0xFFFFFF)",
        "pass",
    ),
    ("明るいアクセントカラーの上で、白い字が読めない", P, "> 150 else", "> 999 else"),
    ("濃いアクセントカラーの上で、黒い字が読めない", P, "> 150 else", "> 0 else"),
    # --- 選んだ行と、状態の色 ---
    (
        "選んだ行の色が濃くて、「失敗」の赤が読めない",
        P,
        "    selected = _mix(accent, c.base, c.selected)\n",
        "    selected = accent\n",
    ),
    ("選んだ行と、選んでいない行の区別がつかない", P, "    selected=0.2,\n", "    selected=0.0,\n"),
    ("暗い画面でも、状態の色が明るい画面用のまま", P, "_STATUS_COLORS[status][is_dark()]", "_STATUS_COLORS[status][0]"),
    (
        "失敗が、完了と同じ緑で出る",
        P,
        'JobStatus.FAILED: ("#B3261E", "#FF9C96")',
        'JobStatus.FAILED: ("#0E6B0E", "#74D166")',
    ),
    # --- 字 ---
    (
        "言語を変えても、字が日本語用のまま",
        P,
        '_FONTS.get(current_language(), "Segoe UI")',
        '"Yu Gothic UI"',
    ),
    ("メニューと表の字だけ、小さいまま残る", P, "    for kind in _OWN_FONT:\n        app.setFont(font, kind)\n", ""),
    ("表の字だけを、直し忘れる", P, '"QStatusBar", "QAbstractItemView")', '"QStatusBar")'),
    # --- 矢印とチェック ---
    (
        "配る exe に、矢印とチェックの絵が入らない",
        "RakuPrint.spec",
        "        ('app/ui/icons', 'app/ui/icons'),\n",
        "",
    ),
    (
        "矢印とチェックの絵を、どこからも読まない",
        P,
        "    QtCore.QDir.setSearchPaths(_ICONS, [str(ICONS_FOLDER)])\n",
        "",
    ),
    (
        "選ぶ欄に、矢印が無い",
        P,
        'QComboBox::down-arrow {{ width: 12px; height: 12px; {icon(f"down-{ink}")}; }}',
        "QComboBox::down-arrow {{ width: 12px; height: 12px; }}",
    ),
    ("数の欄に、上の矢印が無い", P, '        QSpinBox::up-arrow {{ {icon(f"up-{ink}")}; }}\n', ""),
    ("暗い画面の矢印が、黒くて見えない", P, '    ink = "dark" if dark else "light"\n', '    ink = "light"\n'),
    (
        "明るい色の上のチェックが、白くて見えない",
        P,
        '    check = "white" if on_accent == "#FFFFFF" else "black"\n',
        '    check = "white"\n',
    ),
    (
        "暗い画面で、続きのボタンの矢印に、黒い矢印が重なる",
        P,
        "            qproperty-icon: ",
        "            image: ",
    ),
    (
        "印刷中も、一覧のチェックが青いまま",
        P,
        "        QCheckBox::indicator:disabled, QAbstractItemView::indicator:disabled {{\n",
        "        QCheckBox::indicator:disabled {{\n",
    ),
    (
        "印刷中も、選んだプリンターの丸が青いまま",
        P,
        "        QRadioButton::indicator:disabled {{ border-color: {c.edge}; background: {c.off_base}; }}\n"
        "        QRadioButton::indicator:checked:disabled {{ border-color: {c.off_text}; }}\n",
        "",
    ),
    ("印刷中も、補足の文だけ濃い", P, "        QLabel#softText:disabled {{ color: {c.off_text}; }}\n", ""),
    (
        "暗い画面で、メニューの区切りが見えない",
        P,
        "margin: 4px 8px; background: {c.edge}; }}",
        "margin: 4px 8px; background: {c.line}; }}",
    ),
    ("チェックの枠が、薄くて見えない", P, '    mark="#797775",\n', '    mark="#E1DFDD",\n'),
    (
        "ボタンだけ、隣の欄より背が高い",
        P,
        "            padding: 4px 12px;\n",
        "            padding: 5px 12px;\n",
    ),
    (
        "「はい・いいえ」の窓で、Enter で押せるボタンが分からない",
        P,
        '    "QMessageBox QPushButton:default",\n',
        "",
    ),
    ("種類を足す窓で、Enter で押せるボタンが分からない", P, '    "QInputDialog QPushButton:default",\n', ""),
    ("上の [印刷開始] に、色が付かない", P, '    "QToolButton#mainButton",\n', ""),
    ("数の欄だけ、隣の欄より背が高い", P, "QSpinBox {{ max-height: 20px; padding-right", "QSpinBox {{ padding-right"),
]
