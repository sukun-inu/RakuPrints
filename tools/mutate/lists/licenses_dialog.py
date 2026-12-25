"""［ライセンス］の窓。使う人がここで読めることが、アプリを配ってよい条件になっている。"""

FILE = "app/ui/licenses_dialog.py"
QUOTED = '"```", licenses.read_text(name).expandtabs().rstrip(), "```"'

TESTS = ["tests.test_licenses_dialog"]
MUTS = [
    ("開いたとき、何も出ていない", FILE, "        self.list_widget.setCurrentRow(0)\n", ""),
    ("部品を選んでも、文が変わらない", FILE, "        self.list_widget.currentRowChanged.connect(self._show)\n", ""),
    ("別の部品の文が出る", FILE, "part = self._parts[row]", "part = self._parts[0]"),
    ("著作権を出さない", FILE, ', "", f"- {part.copyright}"]', "]"),
    ("ライセンスの名前を出さない", FILE, ": {part.license.removeprefix('LicenseRef-')}", ""),
    ("ライセンスの文を出さない", FILE, QUOTED, '""'),
    ("文の中の記号が、飾りになって消える", FILE, QUOTED, "licenses.read_text(name).expandtabs().rstrip()"),
    ("古い文の見出しが、左に寄る", FILE, ".expandtabs()", ""),
    ("ソースの場所を出さない", FILE, "        if link:\n", "        if False:\n"),
    ("ソースの場所を、押しても開かない", FILE, "[{link}]({link})", "{link}"),
    ("版の分からない部品に、空の「バージョン」が出る", FILE, "        if version:\n", "        if True:\n"),
    ("英語の画面でも、アプリの名前だけ日本語で出る", FILE, '[t("app_title"), ', "[self._parts[0].name, "),
    (
        "開いただけで、文の中の絵を取りに行く",
        FILE,
        "self.body_view = NotesView()",
        "self.body_view = QtWidgets.QTextBrowser()",
    ),
    ("「閉じる」を押しても、閉じない", FILE, "        self.close_button.clicked.connect(self.accept)\n", ""),
    ("ボタンに、文字が無い", FILE, '        self.close_button.setText(t("btn_close"))\n', ""),
    ("窓に、題名が無い", FILE, '        self.setWindowTitle(t("licenses_title"))\n', ""),
]
