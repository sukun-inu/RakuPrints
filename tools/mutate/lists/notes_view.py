"""リリースノートの文を見せる部品。見ただけで、外へ何かを送ったり、始めたりしないこと。"""

FILE = "app/ui/notes_view.py"
PICTURE = "        return QtGui.QImage(1, 1, QtGui.QImage.Format.Format_ARGB32)\n"

TESTS = ["tests.test_notes_view"]
MUTS = [
    ("絵を取りに行き、ログイン情報が送られる", FILE, "    def loadResource(", "    def load_resource("),
    ("空を返して、Qt に取りに行かせる", FILE, PICTURE, "        return None\n"),
    (
        "絵だけを止めて、スタイルシートは取りに行く",
        FILE,
        PICTURE,
        f"        if _kind != 2:\n            return super().loadResource(_kind, _name)\n{PICTURE}",
    ),
    (
        "このパソコンの中のファイルなら、読んで見せる",
        FILE,
        PICTURE,
        f"        if _name.isLocalFile():\n            return super().loadResource(_kind, _name)\n{PICTURE}",
    ),
    ("囲んだところ（ライセンスの文）が、細くて読みにくい字で出る", FILE, "if quoted or part", "if part"),
    ("`Ctrl+O` のような語が、細くて読みにくい字で出る", FILE, " or part.charFormat().fontFixedPitch()]", "]"),
    ("長い文を、1 行ずつ並べ直して待たせる", FILE, "        cursor.beginEditBlock()\n", ""),
    ("リンクを押すと、Qt が中身を読みに行く", FILE, "self.setOpenLinks(False)", "self.setOpenLinks(True)"),
    ("リンクを押すと、Windows に何でも開かせる", FILE, "self.setOpenLinks(False)", "self.setOpenExternalLinks(True)"),
    ("リンクを押しても、何も開かない", FILE, "        self.anchorClicked.connect(self._open)\n", ""),
    ("押しただけで、よそのプログラムが始まる", FILE, 'if link.scheme() == "https":', "if True:"),
    (
        "よそのプログラムだけを止めて、設定の画面などは開く",
        FILE,
        'if link.scheme() == "https":',
        'if link.scheme() != "file":',
    ),
    ("暗号化していないページを開く", FILE, 'if link.scheme() == "https":', 'if link.scheme() in ("http", "https"):'),
]
