"""長い説明（リリースノートと使い方）を見せる部品。"""

from __future__ import annotations

from PySide6 import QtCore, QtGui, QtWidgets


class _NoPicture(QtGui.QPyTextObject):
    """絵の代わりに、何も置かない。

    Qt にまかせると、画面を拡大しているとき（ノート PC はたいてい 125% 以上）、`x.png` の隣に `x@2x.png` があるかを、
    loadResource を通らずに自分で見に行く。
    """

    def intrinsicSize(self, *_about: object) -> QtCore.QSizeF:
        return QtCore.QSizeF()

    def drawObject(self, *_about: object) -> None:
        pass


class NotesView(QtWidgets.QTextBrowser):
    """絵は出さず、https のリンクだけをブラウザーで開く。

    QTextBrowser をそのまま使うと、本文に `![絵](//server/x.png)` とあるだけで、開いた人の Windows のログイン情報を、
    そのサーバーへ送る。`file://server/x.exe` へのリンクは、押すと、そのプログラムを始めようとする。
    """

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self._no_picture = _NoPicture(self)
        pictures = QtGui.QTextFormat.ObjectTypes.ImageObject
        self.document().documentLayout().registerHandler(pictures, self._no_picture)
        self.setOpenLinks(False)
        self.anchorClicked.connect(self._open)
        self.document().setDocumentMargin(12)

    def setMarkdown(self, text: str) -> None:
        super().setMarkdown(text)
        code = QtGui.QTextCharFormat()
        code.setFontFamilies(["Consolas", *self.font().families()])
        pieces = []
        block = self.document().begin()
        while block.isValid():
            if block.blockFormat().headingLevel():
                self._make_room(block)
            quoted = block.blockFormat().hasProperty(QtGui.QTextFormat.BlockCodeFence)
            parts = [part.fragment() for part in block]
            pieces += [part for part in parts if quoted or part.charFormat().fontFixedPitch()]
            block = block.next()
        # `Ctrl+O` のような語と、``` で囲んだ行。Qt は、細くて読みにくい古い字（Courier New）で出す。
        cursor = QtGui.QTextCursor(self.document())
        # まとめて替える。1 つずつだと、そのたびに全部を並べ直して、長いライセンスの文を出すのに 0.4 秒かかる。
        cursor.beginEditBlock()
        for piece in pieces:
            cursor.setPosition(piece.position())
            cursor.setPosition(piece.position() + piece.length(), QtGui.QTextCursor.KeepAnchor)
            cursor.mergeCharFormat(code)
        cursor.endEditBlock()

    @staticmethod
    def _make_room(heading: QtGui.QTextBlock) -> None:
        """見出しの上を空ける。Qt のままだと、前の段落の続きに見える。"""
        room = heading.blockFormat()
        room.setTopMargin(16 if heading.blockNumber() else 0)
        room.setBottomMargin(6)
        QtGui.QTextCursor(heading).setBlockFormat(room)

    def loadResource(self, _kind: int, _name: QtCore.QUrl) -> QtGui.QImage:
        # 空（None）を返すと、Qt が自分で取りに行ってしまう。
        return QtGui.QImage(1, 1, QtGui.QImage.Format.Format_ARGB32)

    def _open(self, link: QtCore.QUrl) -> None:
        if link.scheme() == "https":
            QtGui.QDesktopServices.openUrl(link)
