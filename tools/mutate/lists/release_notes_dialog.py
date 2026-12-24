"""リリースノートの窓。"""

FILE = "app/ui/release_notes_dialog.py"

TESTS = ["tests.test_release_notes_dialog"]
MUTS = [
    (
        "0.3.10 が、0.3.9 より古いことになる",
        FILE,
        "key=lambda note: parse_version(note.version)",
        "key=lambda note: note.version",
    ),
    ("いちばん古い版が、はじめに出る", FILE, ", reverse=True)", ")"),
    ("版の名前が「vv0.3.10」になる", FILE, '.removeprefix("v")', ""),
    ("版のノートでないものまで並ぶ", FILE, 'glob("v*.md")', 'glob("*.md")'),
    ("英語の Windows で、日本語が文字化けする", FILE, 'encoding="utf-8-sig"', 'encoding="cp1252", errors="replace"'),
    (
        "同梱したものとは別の場所を見て、空の窓が開く",
        FILE,
        'parents[2] / "RELEASE_NOTES"',
        'parents[1] / "RELEASE_NOTES"',
    ),
    (
        "exe に、リリースノートを入れ忘れる",
        "RakuPrint.spec",
        "('RELEASE_NOTES', 'RELEASE_NOTES')",
        "('RELEASE_NOTES', 'NOTES')",
    ),
    (
        "開いただけで、ノートの中の絵を取りに行く",
        FILE,
        "self.body_view = NotesView()",
        "self.body_view = QtWidgets.QTextBrowser()",
    ),
    ("開いたとき、何も出ていない", FILE, "        self.list_widget.setCurrentRow(0)\n", ""),
    ("版を選んでも、文が変わらない", FILE, "        self.list_widget.currentRowChanged.connect(self._show)\n", ""),
    ("別の版の文が出る", FILE, "self._notes[row].text", "self._notes[0].text"),
    ("別の版のページが開く", FILE, "self._notes[self.list_widget.currentRow()].version", "self._notes[0].version"),
    (
        "「GitHubで開く」を押しても、何も起きない",
        FILE,
        "        self.open_browser_button.clicked.connect(self._open_in_browser)\n",
        "",
    ),
    ("「閉じる」を押しても、閉じない", FILE, "        self.close_button.clicked.connect(self.accept)\n", ""),
    ("ボタンに、文字が無い", FILE, '        self.close_button.setText(t("btn_close"))\n', ""),
    ("窓に、題名が無い", FILE, '        self.setWindowTitle(t("release_notes_title"))\n', ""),
]
