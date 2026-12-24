"""リリースノートの文を見せる部品。"""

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

    def loadResource(self, _kind: int, _name: QtCore.QUrl) -> QtGui.QImage:
        # 空（None）を返すと、Qt が自分で取りに行ってしまう。
        return QtGui.QImage(1, 1, QtGui.QImage.Format.Format_ARGB32)

    def _open(self, link: QtCore.QUrl) -> None:
        if link.scheme() == "https":
            QtGui.QDesktopServices.openUrl(link)
