"""「新しい版があります。更新しますか」の画面。"""

FILE = "app/ui/update_prompt_dialog.py"

TESTS = [
    "tests.test_dialogs.UpdatePromptTest",
    "tests.test_notes_view.NotesViewTest",
    "tests.test_update_dialogs.PromptKeysTest",
]
MUTS = [
    ("× で閉じただけで、更新が始まる", FILE, "self._update_now = False", "self._update_now = True"),
    ("「今すぐ更新」を押しても、始まらない", FILE, "        self._update_now = True\n", ""),
    (
        "「あとで」を押すと、更新が始まる",
        FILE,
        "self.cancel_button.clicked.connect(self.reject)",
        "self.cancel_button.clicked.connect(self._on_update_now)",
    ),
    (
        "Enter を押すと、ブラウザーが開く",
        FILE,
        "self.update_button.setDefault(True)",
        "self.open_browser_button.setDefault(True)",
    ),
    ("どの版になるのか分からない", FILE, 't("msg_update_available_fmt", version=update.version)', 't("title_update")'),
    (
        "何が変わるのかを見せない",
        FILE,
        '        self.notes_view.setMarkdown(update.notes or t("release_notes_empty"))\n',
        "",
    ),
    ("何が変わるのかが、記号だらけで読めない", FILE, "self.notes_view.setMarkdown(", "self.notes_view.setPlainText("),
    ("内容の無い版で、空の欄だけが出る", FILE, 'update.notes or t("release_notes_empty")', "update.notes"),
    (
        "開いただけで、ノートの中の絵を取りに行く",
        FILE,
        "self.notes_view = NotesView()",
        "self.notes_view = QtWidgets.QTextBrowser()",
    ),
    (
        "断ると、いつまた聞かれるのか分からない",
        FILE,
        "        layout.addWidget(self.later_hint)\n",
        '        self.later_hint.setText("")\n',
    ),
    ("ブラウザーで、別の版のページが開く", FILE, "release_page(self._update.version)", 'release_page("0.0.1")'),
    (
        "ブラウザーのボタンを押しても、何も起きない",
        FILE,
        "        self.open_browser_button.clicked.connect(self._open_in_browser)\n",
        "",
    ),
]
