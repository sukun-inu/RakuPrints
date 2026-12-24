"""右側の設定。"""

P = "app/ui/settings_panel.py"
TESTS = ["tests.test_settings_panel"]
MUTS = [
    # --- 触ったことを知らせる ---
    ("部数を変えても伝わらない", P, "        self.copies_spin.valueChanged.connect(self.copies_changed)\n", ""),
    (
        "回転を外すとセンタリングが変わる",
        P,
        "self.pdf_auto_rotate_check.toggled.connect(self.pdf_auto_rotate_changed)",
        "self.pdf_auto_rotate_check.toggled.connect(self.pdf_center_changed)",
    ),
    (
        "「余白テスト印刷」で縮小率が消える",
        P,
        "self.pdf_test_button.clicked.connect(self.pdf_test_page_requested)",
        "self.pdf_test_button.clicked.connect(self.pdf_scale_reset_requested)",
    ),
    ("「既定のプリンター」に戻しても伝わらない", P, "            self.use_default_changed.emit(True)\n", ""),
    ("「プリンターを指定」にしても伝わらない", P, "            self.use_default_changed.emit(False)\n", ""),
    (
        "両面を変えても、しないのまま伝わる",
        P,
        "        value = str(self.duplex_combo.currentData() or default_value)\n",
        "        value = default_value\n",
    ),
    (
        "「確認してから」が「自動」として伝わる",
        P,
        "        self.excel_orientation_mode_changed.emit(mode)\n",
        '        self.excel_orientation_mode_changed.emit("auto")\n',
    ),
    (
        "用紙を変えても、いつも既定として伝わる",
        P,
        "        self.paper_size_changed.emit(value)\n",
        '        self.paper_size_changed.emit("")\n',
    ),
    # --- 選択肢の名前と中身 ---
    (
        "「長辺とじ」を選ぶと短辺とじになる",
        P,
        '(t("duplex_long"), "長辺とじ"),\n            (t("duplex_short"), "短辺とじ")',
        '(t("duplex_long"), "短辺とじ"),\n            (t("duplex_short"), "長辺とじ")',
    ),
    (
        "「しない」と「自動」の向きが入れ替わる",
        P,
        '(t("settings_excel_auto"), "auto")',
        '(t("settings_excel_none"), "auto")',
    ),
    (
        "「原寸」を選ぶと縮小される",
        P,
        '(t("pdf_scale_shrink"), "shrink"),\n            (t("pdf_scale_none"), "none")',
        '(t("pdf_scale_shrink"), "none"),\n            (t("pdf_scale_none"), "shrink")',
    ),
    (
        "「ダーク」を選ぶと明るくなる",
        P,
        '(t("settings_theme_light"), "light"),\n            (t("settings_theme_dark"), "dark")',
        '(t("settings_theme_light"), "dark"),\n            (t("settings_theme_dark"), "light")',
    ),
    ("言語が、名前ではなく番号で並ぶ", P, "*((name, code) for", "*((code, code) for"),
    (
        "言語を変えると、選んであったものが先頭に戻る",
        P,
        "            combo.setCurrentIndex(max(0, combo.findData(chosen)))\n",
        "",
    ),
    (
        "言語を変えただけで、選び直したことになる",
        P,
        "            combo.setCurrentIndex(max(0, combo.findData(chosen)))\n",
        "        combo.setCurrentIndex(max(0, combo.findData(chosen)))\n",
    ),
    (
        "用紙の「プリンターの既定」が選べない",
        P,
        '            self.paper_combo.addItem(t("paper_size_default"), "")\n',
        "",
    ),
    ("窓が出る前に測ると、右がはみ出す幅になる", P, "            group.layout().activate()\n", "            pass\n"),
    # --- 設定を映す ---
    ("映しただけで部数が変わったことになる", P, "            QtCore.QSignalBlocker(self.copies_spin),\n", ""),
    ("映しただけで両面が変わったことになる", P, "            QtCore.QSignalBlocker(self.duplex_combo),\n", ""),
    (
        "映しただけで用紙が変わったことになる",
        P,
        "        with QtCore.QSignalBlocker(self.paper_combo):\n",
        "        if True:\n",
    ),
    (
        "映しただけで縮小率が変わったことになる",
        P,
        "        with QtCore.QSignalBlocker(self.pdf_scale_spin):\n",
        "        if True:\n",
    ),
    ("保存した部数を見せない", P, "            self.copies_spin.setValue(copies)\n", ""),
    (
        "保存した両面を見せない",
        P,
        "            duplex_index = self.duplex_combo.findData(duplex)\n",
        "            duplex_index = 0\n",
    ),
    (
        "保存した用紙を見せない",
        P,
        "            index = self.paper_combo.findData(current)\n",
        "            index = 0\n",
    ),
    (
        "見切れ警告の有無を逆に見せる",
        P,
        "self.pdf_warn_clip_check.setChecked(pdf_warn_clip)",
        "self.pdf_warn_clip_check.setChecked(not pdf_warn_clip)",
    ),
    (
        "知らない用紙の名前で、空欄になる",
        P,
        "                self.paper_combo.setCurrentIndex(0)\n",
        "                self.paper_combo.setCurrentIndex(-1)\n",
    ),
    (
        "今のプリンターの名前が違う",
        P,
        "printer = default_printer if use_default else selected_printer",
        "printer = default_printer",
    ),
    (
        "既定を使う間も、プリンターを選べる",
        P,
        "            self.select_printer_button.setEnabled(not use_default)\n",
        "            self.select_printer_button.setEnabled(True)\n",
    ),
    (
        "言葉を変えても、見出しが前の言葉のまま",
        P,
        '        self.printer_group.setTitle(t("settings_printer_group"))\n',
        "",
    ),
    # --- 数の範囲 ---
    ("0 部にできる", P, "        self.copies_spin.setMinimum(1)\n", "        self.copies_spin.setMinimum(0)\n"),
    (
        "打ち間違いの 9999 部が通る",
        P,
        "        self.copies_spin.setMaximum(999)\n",
        "        self.copies_spin.setMaximum(9999)\n",
    ),
    ("0% にできる", P, "        self.pdf_scale_spin.setMinimum(10)\n", "        self.pdf_scale_spin.setMinimum(0)\n"),
    (
        "戻すものが無いのに「既定に戻す」が押せる",
        P,
        "self.pdf_scale_reset_button.setEnabled(enabled and has_override)",
        "self.pdf_scale_reset_button.setEnabled(enabled)",
    ),
    # --- ルールの表 ---
    (
        "外してあるプリンターを、黙って「自動」に戻す",
        P,
        "                combo.addItem(current_printer, current_printer)\n                index = combo.findData(current_printer)\n",
        "                pass\n",
    ),
    (
        "1 つの種類を変えると、最後の種類が変わる",
        P,
        '                lambda _text, ext=ext, combo=combo: self.rule_printer_changed.emit(ext, str(combo.currentData() or ""))\n',
        '                lambda _text: self.rule_printer_changed.emit(ext, str(combo.currentData() or ""))\n',
    ),
    (
        "プリンターを選んでも「自動」として伝わる",
        P,
        'self.rule_printer_changed.emit(ext, str(combo.currentData() or ""))',
        'self.rule_printer_changed.emit(ext, "")',
    ),
    (
        "前のルールの行が残る",
        P,
        "        while self.rules_table.rowCount() > 0:\n            self.rules_table.removeRow(0)\n",
        "",
    ),
    (
        "「自動」の実際の出し先が読めない",
        P,
        '                combo.setToolTip(t("rules_auto_tooltip_fmt", printer=auto_printer_label))\n',
        "                pass\n",
    ),
    ("点を付けずに足した種類が、効かない", P, '            ext = f".{ext}"\n', "            pass\n"),
    ("大文字で足した種類が、効かない", P, "        ext = text.strip().lower()\n", "        ext = text.strip()\n"),
    ("空のまま OK で、名前の無い種類が増える", P, "        if not ext:\n            return\n", ""),
    (
        "足すのをやめても増える",
        P,
        '            t("rules_add_prompt"),\n        )\n        if not ok:\n            return\n',
        '            t("rules_add_prompt"),\n        )\n',
    ),
    (
        "2 つ選んで消しても、1 つしか消えない",
        P,
        "        for row in rows:\n            item = self.rules_table.item(row, 0)\n",
        "        for row in rows[:1]:\n            item = self.rules_table.item(row, 0)\n",
    ),
    (
        "消した種類と違うものが消える",
        P,
        "            item = self.rules_table.item(row, 0)\n",
        "            item = self.rules_table.item(0, 0)\n",
    ),
    ("種類をダブルクリックしてもプリンター選びが開く", P, "        if index.column() != 1:\n            return\n", ""),
    (
        "ルールのプリンター選びをやめても変わる",
        P,
        "        if ok:\n            self.rule_printer_changed.emit(ext_item.text(), selected)\n",
        "        self.rule_printer_changed.emit(ext_item.text(), selected)\n",
    ),
    # --- 直したところ ---
    ("「*.pdf」と打ったルールが、効かないまま残る", P, '.replace("*", "")', ""),
    ("全角で打ったルールが、効かないまま残る", P, 'unicodedata.normalize("NFKC", text)', "text"),
]
