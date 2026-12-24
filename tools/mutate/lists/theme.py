"""明るい・暗いの切り替え。"""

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
        '"text": "#F3F2F1",\n            "base": "#292827"',
        '"text": "#323130",\n            "base": "#292827"',
    ),
    ("暗い画面で、一覧だけ白く残る", P, '"base": "#292827"', '"base": "#FFFFFF"'),
    ("一覧の 1 行おきの色で文字が読めない", P, '"alternate": "#323130"', '"alternate": "#F3F2F1"'),
    ("明るい画面の選択肢が、白地に白になる", P, '        combo_selection_text = colors["text"]\n', ""),
    (
        "押せないボタンが押せるように見える",
        P,
        'QtGui.QPalette.ButtonText, QtGui.QColor(colors["disabled_text"])',
        'QtGui.QPalette.ButtonText, QtGui.QColor(colors["text"])',
    ),
    ("パレットを当てない", P, "    app.setPalette(palette)\n", ""),
    (
        "一覧が、パレットと違う色になる",
        P,
        "            background: {colors['base']};\n            border: 1px solid {colors['grid']};\n        }}\n        QHeaderView",
        "            background: {colors['card']};\n            border: 1px solid {colors['grid']};\n        }}\n        QHeaderView",
    ),
    (
        "窓の地の色が、パレットと違う",
        P,
        "QMainWindow {{ background: {colors['window']}; }}",
        "QMainWindow {{ background: {colors['card']}; }}",
    ),
    (
        "別の場所から読んだ Windows の色の、赤と青が入れ替わる",
        P,
        "return QtGui.QColor.fromRgb(int(value) & 0xFFFFFF)",
        "pass",
    ),
    ("明るいアクセントカラーの上で、白い字が読めない", P, "> 150 else", "> 999 else"),
    ("濃いアクセントカラーの上で、黒い字が読めない", P, "> 150 else", "> 0 else"),
    (
        "暗い画面だけ、選んだ行の字が読めない",
        P,
        '"menu_hover": "#2F2E2D"',
        '"menu_hover": "#2F2E2D", "highlight_text": "#FFFFFF"',
    ),
]
