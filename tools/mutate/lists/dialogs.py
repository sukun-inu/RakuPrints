"""小さな窓（進み具合・プリンター選び・PDF の指定・シート選び・Excel の向き・ログの要約・使い方など）。"""

TESTS = ["tests.test_dialogs"]
PROGRESS = "app/ui/progress_dialog.py"
PRINTER = "app/ui/printer_selector.py"
PDF = "app/ui/pdf_options_dialog.py"
SHEETS = "app/ui/excel_sheet_selector.py"
ORIENTATION = "app/ui/excel_orientation_dialog.py"
LOG = "app/ui/log_summary_dialog.py"
ABOUT = "app/ui/about_dialog.py"
USAGE = "app/ui/usage_dialog.py"
PREVIEW = "app/ui/preview_window.py"
MUTS = [
    # --- 進み具合 ---
    (
        "印刷を止めるボタンが効かない",
        PROGRESS,
        "        self.cancel_button.clicked.connect(self._cancel)\n",
        "",
    ),
    ("何件目かが進まない", PROGRESS, "        self.progress_bar.setValue(completed)\n", ""),
    ("全部の件数を 1 つ前のまま見せる", PROGRESS, "        self.progress_bar.setMaximum(total)\n", ""),
    ("はじめに全部の件数を見せない", PROGRESS, "        self._show_count(0, total)\n", "        pass\n"),
    (
        "どのファイルを印刷しているのか出ない",
        PROGRESS,
        't("progress_printing_fmt", current=current)',
        't("progress_printing")',
    ),
    ("止めたのに「完了しました」と出る", PROGRESS, 't("progress_cancelled")', 't("progress_done")'),
    ("終わったあとも止めるボタンが押せる", PROGRESS, "        self.cancel_button.setEnabled(False)\n", ""),
    ("印刷中に後ろの画面を触れる", PROGRESS, "        self.setModal(True)\n", ""),
    (
        "Enter を 2 度押すと、始めたばかりの印刷が止まる",
        PROGRESS,
        "        self.cancel_button.setAutoDefault(False)\n",
        "",
    ),
    ("あと何件なのかが分からない", PROGRESS, 'setText(f"{completed} / {total}")', 'setText(f"{completed}")'),
    (
        "件数が増えるたびに、帯の長さが変わる",
        PROGRESS,
        "        self.count_label.setMinimumWidth(",
        "        self.count_label.setMaximumWidth(",
    ),
    (
        "ファイルの名前の長さで、窓が伸び縮みする",
        PROGRESS,
        "        self.status_label.setFixedWidth(440)\n",
        "",
    ),
    # --- プリンター選び ---
    ("プリンターが 1 台しか出ない", PRINTER, "addItems(printers)", "addItems(printers[:1])"),
    (
        "今のプリンターに印が付かない",
        PRINTER,
        "                self.printer_list.setCurrentItem(matches[0])\n",
        "                pass\n",
    ),
    ("名前が似た別のプリンターに印が付く", PRINTER, "QtCore.Qt.MatchExactly", "QtCore.Qt.MatchContains"),
    (
        "印の無いときに、いちばん上のプリンターを選んだことにする",
        PRINTER,
        'return next((item.text() for item in self.printer_list.selectedItems()), "")',
        "return (self.printer_list.currentItem() or self.printer_list.item(0)).text()",
    ),
    (
        "やめても選んだことになる",
        PRINTER,
        "return dialog.selected_printer(), result == QtWidgets.QDialog.Accepted",
        "return dialog.selected_printer(), True",
    ),
    (
        "プリンターの一覧が読めないとき、何も言わない",
        PRINTER,
        '            QtWidgets.QMessageBox.warning(self, t("title_printer"), error_text(exc))\n',
        "",
    ),
    (
        "プリンターの一覧が読めない理由が、数字の並びで出る",
        PRINTER,
        't("title_printer"), error_text(exc)',
        't("title_printer"), str(exc)',
    ),
    (
        "プリンターの一覧が読めないと落ちる",
        PRINTER,
        "        except Exception as exc:\n",
        "        except KeyError as exc:\n",
    ),
    ("[キャンセル] が効かない", PRINTER, "        self.button_box.rejected.connect(self.reject)\n", ""),
    (
        "何も選んでいないのに、OK を押せる",
        PRINTER,
        "        self._allow_ok()\n        self.retranslate()\n",
        "        self.retranslate()\n",
    ),
    (
        "プリンターを選んでも、OK を押せない",
        PRINTER,
        "        self.printer_list.itemSelectionChanged.connect(self._allow_ok)\n",
        "",
    ),
    (
        "2 回押しても、プリンターが決まらない",
        PRINTER,
        "        self.printer_list.itemDoubleClicked.connect(lambda _item: self.ok_button.click())\n",
        "",
    ),
    # --- PDF の指定 ---
    (
        "開いて OK を押しただけで、前の拡大縮小の指定が消える",
        PDF,
        '        self.scale_mode_combo.addItem(t("pdf_options_keep"), "keep")\n',
        "",
    ),
    (
        "開いて OK を押しただけで、前の倍率の指定が消える",
        PDF,
        '        self.scale_percent_combo.addItem(t("pdf_options_keep"), "keep")\n',
        "",
    ),
    ("「用紙に合わせる」が選べない", PDF, '        self.scale_mode_combo.addItem(t("pdf_scale_fit"), "fit")\n', ""),
    (
        "「縮小のみ」と「原寸」を取り違える",
        PDF,
        'addItem(t("pdf_scale_shrink"), "shrink")',
        'addItem(t("pdf_scale_none"), "shrink")',
    ),
    (
        "回転の「有効」と「無効」が逆",
        PDF,
        'self.auto_rotate_combo.addItem(t("pdf_options_on"), "on")\n        self.auto_rotate_combo.addItem(t("pdf_options_off"), "off")',
        'self.auto_rotate_combo.addItem(t("pdf_options_off"), "on")\n        self.auto_rotate_combo.addItem(t("pdf_options_on"), "off")',
    ),
    (
        "回転とセンタリングを取り違えて返す",
        PDF,
        'auto_rotate=str(self.auto_rotate_combo.currentData() or "keep")',
        'auto_rotate=str(self.center_combo.currentData() or "keep")',
    ),
    ("入れた倍率が返らない", PDF, "scale_percent=int(self.scale_percent_spin.value())", "scale_percent=100"),
    (
        "「カスタム」でなくても倍率を入れられる",
        PDF,
        'self.scale_percent_spin.setEnabled(mode == "custom")',
        "self.scale_percent_spin.setEnabled(True)",
    ),
    (
        "0% にできる",
        PDF,
        "        self.scale_percent_spin.setMinimum(10)\n",
        "        self.scale_percent_spin.setMinimum(0)\n",
    ),
    (
        "やめても指定したことになる",
        PDF,
        "        ok = dialog.exec() == QtWidgets.QDialog.Accepted\n",
        "        dialog.exec()\n        ok = True\n",
    ),
    (
        "何件に効くのか分からない",
        PDF,
        't("pdf_options_target_fmt", count=job_count)',
        't("pdf_options_target_fmt", count=1)',
    ),
    # --- シート選び ---
    ("前に選んだシートに印が付かない", SHEETS, "if not self._selected or name in self._selected:", "if True:"),
    (
        "はじめは 1 つも印が付いていない",
        SHEETS,
        "if not self._selected or name in self._selected:",
        "if name in self._selected:",
    ),
    (
        "印を外したシートも返す",
        SHEETS,
        "            if item.checkState() == QtCore.Qt.Checked:\n",
        "            if True:\n",
    ),
    ("1 つも選ばずに OK できる（全シートの意味になる）", SHEETS, "        if not selected:\n", "        if False:\n"),
    (
        "1 つも選ばなかったとき、何も言わない",
        SHEETS,
        '            QtWidgets.QMessageBox.information(self, t("title_excel"), t("msg_excel_sheet_required"))\n',
        "",
    ),
    (
        "「全て選択」で全部外れる",
        SHEETS,
        "self.select_all_button.clicked.connect(self._select_all)",
        "self.select_all_button.clicked.connect(self._clear_all)",
    ),
    ("「全て解除」が効かない", SHEETS, "        self.clear_button.clicked.connect(self._clear_all)\n", ""),
    (
        "シート選びをやめても選んだことになる",
        SHEETS,
        "return dialog.selected_sheets(), result == QtWidgets.QDialog.Accepted",
        "return dialog.selected_sheets(), True",
    ),
    (
        "どのブックのシートなのか出ない",
        SHEETS,
        't("excel_sheet_prompt_fmt", file=self._file_name)',
        't("excel_sheet_prompt_fmt", file="")',
    ),
    (
        "シート選びで Enter を押すと、外した印が戻る",
        SHEETS,
        "        layout.addWidget(buttons)\n        main_button(buttons.button(QtWidgets.QDialogButtonBox.Ok))\n",
        "        main_button(buttons.button(QtWidgets.QDialogButtonBox.Ok))\n        layout.addWidget(buttons)\n",
    ),
    ("窓の［OK］から、色が抜ける", "app/ui/widgets.py", "    button.style().polish(button)", "    pass"),
    # --- Excel の向き ---
    (
        "向きの確認で Enter を押すと、外した印が戻る",
        ORIENTATION,
        "        layout.addWidget(buttons)\n        main_button(buttons.button(QtWidgets.QDialogButtonBox.Ok))\n",
        "        main_button(buttons.button(QtWidgets.QDialogButtonBox.Ok))\n        layout.addWidget(buttons)\n",
    ),
    (
        "印を外したブックも向きを変える",
        ORIENTATION,
        "            if item and item.checkState() == QtCore.Qt.Checked:\n",
        "            if item:\n",
    ),
    (
        "どのシートが横向きになるのか、読めない",
        ORIENTATION,
        "            self.table.setItem(row, 1, QtWidgets.QTableWidgetItem(sheets))\n",
        '            self.table.setItem(row, 1, QtWidgets.QTableWidgetItem(""))\n',
    ),
    (
        "ファイルの列に、シートの名前が出る",
        ORIENTATION,
        "self.table.setItem(row, 0, QtWidgets.QTableWidgetItem(file_name))",
        "self.table.setItem(row, 0, QtWidgets.QTableWidgetItem(sheets))",
    ),
    (
        "はじめに印が付いていない",
        ORIENTATION,
        "            checkbox.setCheckState(QtCore.Qt.Checked)\n",
        "            checkbox.setCheckState(QtCore.Qt.Unchecked)\n",
    ),
    (
        "Space を押しても、印が変わらない",
        ORIENTATION,
        "self.table.setCurrentCell(0, 2,",
        "self.table.setCurrentCell(0, 1,",
    ),
    (
        "印が、列の左の端に付く",
        ORIENTATION,
        "        self.table.setItemDelegateForColumn(2, CheckColumn(self.table))\n",
        "",
    ),
    ("向きの「全て解除」が効かない", ORIENTATION, "        self.clear_button.clicked.connect(self._clear_all)\n", ""),
    (
        "向きの「全て適用」が効かない",
        ORIENTATION,
        "        self.select_all_button.clicked.connect(self._select_all)\n",
        "",
    ),
    (
        "向きの質問をやめても、答えたことになる",
        ORIENTATION,
        "return dialog.selected_job_ids(), result == QtWidgets.QDialog.Accepted",
        "return dialog.selected_job_ids(), True",
    ),
    # --- ログの要約・使い方・このアプリについて・プレビューの窓 ---
    (
        "失敗が無いときに、空の表だけを見せる",
        LOG,
        '            item = QtWidgets.QTableWidgetItem(t("log_no_errors"))\n',
        '            item = QtWidgets.QTableWidgetItem("")\n',
    ),
    (
        "失敗の理由と詳細の列が逆",
        LOG,
        "            self.table.setItem(row_index, 1, QtWidgets.QTableWidgetItem(summary))\n            self.table.setItem(row_index, 2, QtWidgets.QTableWidgetItem(detail))\n",
        "            self.table.setItem(row_index, 1, QtWidgets.QTableWidgetItem(detail))\n            self.table.setItem(row_index, 2, QtWidgets.QTableWidgetItem(summary))\n",
    ),
    ("ログのファイルが開かない", LOG, "        self.open_log_button.clicked.connect(self._open_log)\n", ""),
    (
        "日本語や空白の入った場所のログが開かない",
        LOG,
        "QtCore.QUrl.fromLocalFile(self._log_path)",
        "QtCore.QUrl(self._log_path)",
    ),
    ("ログの要約が [閉じる] で閉じない", LOG, "        self.close_button.clicked.connect(self.accept)\n", ""),
    ("Enter を押すと、閉じずにログのファイルが開く", LOG, "        main_button(self.close_button)\n", ""),
    ("動いている版が分からない", ABOUT, "version=__version__", 'version="-"'),
    (
        "「このアプリについて」が、Esc でも × でも閉じない",
        ABOUT,
        "QtWidgets.QMessageBox.RejectRole",
        "QtWidgets.QMessageBox.ActionRole",
    ),
    ("リリースノートが開かない", ABOUT, "        self._release_button.clicked.connect(self._open_release_notes)\n", ""),
    (
        "［ライセンス］を押しても、何も開かない",
        ABOUT,
        "        self._licenses_button.clicked.connect(self._open_licenses)\n",
        "",
    ),
    (
        "［ライセンス］を押すと、リリースノートが開く",
        ABOUT,
        "dialog = LicensesDialog(self)",
        "dialog = ReleaseNotesDialog(self)",
    ),
    ("保証が無いことを、画面で知らせない", "app/i18n.py", "配ったりできます。保証はありません。", "配ったりできます。"),
    ("ライセンスの文の読み方を、画面で知らせない", "app/i18n.py", '\\nFor details, see "Licenses".', ""),
    (
        "使い方が記号のまま出る",
        USAGE,
        'self.body_view.setMarkdown(t("usage_body"))',
        'self.body_view.setPlainText(t("usage_body"))',
    ),
    (
        "使い方の、違う所が太字になる",
        "app/i18n.py",
        "**原始尺寸**。勾选**居中**时，“自动”按原来的大小打印",
        "**原始尺寸**。**自动（仅在超出时缩小）**按原来的大小打印",
    ),
    ("使い方が [閉じる] で閉じない", USAGE, "        self.close_button.clicked.connect(self.accept)\n", ""),
    ("プレビューを × で閉じても、本体に知らせない", PREVIEW, "        self.closed.emit()\n", ""),
    # --- 進み具合の窓の Esc と × ---
    (
        "Esc を押すと、窓だけが消えて印刷が止まらない",
        PROGRESS,
        "            self._cancel()\n            return\n",
        "            pass\n",
    ),
    ("印刷が終わっても、窓を閉じられない", PROGRESS, "        super().reject()\n", "        pass\n"),
    (
        "［キャンセル］を押しても、窓が何も変わらない",
        PROGRESS,
        '        self.status_label.setText(t("progress_cancelling"))\n',
        "",
    ),
    (
        "［キャンセル］の返事が、すぐに「印刷中」へ戻る",
        PROGRESS,
        "        if self._cancelling:\n            return\n",
        "",
    ),
    ("印の外れたまま閉じて、空のプリンターに決まる", PRINTER, "self.ok_button.click()", "self.accept()"),
]
