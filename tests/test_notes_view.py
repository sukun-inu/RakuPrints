"""リリースノートの文を見せる部品（app/ui/notes_view.py）。

文を書くのは配布元だが、プルリクエストで直してもらうこともある。見ただけで、外へ何かを送ったり、始めたりしないこと。
"""

import unittest

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.ui.notes_view import NotesView
from app.ui.update_prompt_dialog import UpdatePromptDialog
from tests.test_main_window_fixtures import UiTestCase
from tests.update_samples import make_update


class NotesViewTest(UiTestCase):
    def setUp(self):
        super().setUp()
        self.view = NotesView()
        self.addCleanup(self.discard, self.view)
        self.opened: list[str] = []
        self.patch(QtGui.QDesktopServices, "openUrl", lambda url: self.opened.append(url.toString()))

    def show(self, view: QtWidgets.QTextBrowser, text: str) -> QtGui.QTextDocument:
        view.setMarkdown(text)
        view.resize(100, 100)
        view.show()
        self.process_events()
        return view.document()

    def width(self, view: QtWidgets.QTextBrowser, text: str) -> float:
        return self.show(view, text).size().width()

    def color(self, view: QtWidgets.QTextBrowser, text: str) -> str:
        """いちばんうしろの文字の色。"""
        cursor = QtGui.QTextCursor(self.show(view, text))
        cursor.movePosition(QtGui.QTextCursor.MoveOperation.End)
        return cursor.charFormat().foreground().color().name()

    def click(self, address: str) -> None:
        """文のはじめに置いたリンクを、本当に押す。"""
        document = self.show(self.view, f"[押す]({address})")
        where = self.view.cursorRect(QtGui.QTextCursor(document)).center() + QtCore.QPoint(5, 0)
        self.assertEqual(self.view.anchorAt(where), address)
        no_key = QtCore.Qt.KeyboardModifier.NoModifier
        QtTest.QTest.mouseClick(self.view.viewport(), QtCore.Qt.LeftButton, no_key, where)

    def test_keys_and_headings_are_easy_to_find(self):
        """使い方の `Ctrl+O` のような語は、細くて読みにくい字で出ていた。見出しは、前の段落の続きに見えていた。"""
        document = self.show(self.view, "# はじめ\n\n本文と `Ctrl+O` です。\n\n## 次の話\n\n続き。")
        blocks = {}
        block = document.begin()
        while block.isValid():
            blocks[block.text()] = block
            block = block.next()
        families = {
            part.fragment().text(): part.fragment().charFormat().font().families()[0]
            for part in blocks["本文と Ctrl+O です。"]
        }
        self.assertEqual(families["Ctrl+O"], "Consolas")
        self.assertNotIn("Consolas", (families["本文と "], families[" です。"]))
        self.assertEqual(blocks["はじめ"].blockFormat().topMargin(), 0)
        self.assertGreaterEqual(blocks["次の話"].blockFormat().topMargin(), 12)
        self.assertEqual(blocks["次の話"].blockFormat().headingLevel(), 2, "見出しのまま")

    def test_a_long_quoted_text_is_easy_to_read_and_quick_to_show(self):
        """ライセンスの文は、800 行をまるごと囲んで出す。1 行ずつ並べ直すと、選ぶたびに 0.4 秒待たされる。"""
        changes = []
        self.view.document().contentsChange.connect(lambda *about: changes.append(about))
        document = self.show(self.view, "```\n" + "MIT License\n" * 100 + "```")
        for number in (0, 99):
            cursor = QtGui.QTextCursor(document.findBlockByNumber(number))
            cursor.movePosition(QtGui.QTextCursor.MoveOperation.EndOfBlock)
            self.assertEqual(cursor.block().text(), "MIT License")
            self.assertEqual(cursor.charFormat().font().families()[0], "Consolas")
        self.assertLess(len(changes), 10)

    def test_a_picture_is_never_fetched(self):
        """`![絵](//server/x.png)` を取りに行くと、Windows のログイン情報がそのサーバーへ送られる。"""
        picture = self.folder / "wide.png"
        QtGui.QImage(900, 10, QtGui.QImage.Format.Format_RGB32).save(str(picture))
        text = f"![絵]({QtCore.QUrl.fromLocalFile(str(picture)).toString()})"
        plain = QtWidgets.QTextBrowser()
        self.addCleanup(self.discard, plain)
        # 何もしなければ、取りに行ってしまう（この確かめ方が、効いていること）。
        self.assertGreater(self.width(plain, text), 800)
        self.assertLess(self.width(self.view, text), 200)

    def test_a_style_sheet_is_never_fetched_either(self):
        """絵でなくても、取りに行けば、同じようにログイン情報が送られる。"""
        sheet = self.folder / "red.css"
        sheet.write_text("p { color: #ff0000; }", encoding="utf-8")
        text = f"<style>@import url('{QtCore.QUrl.fromLocalFile(str(sheet)).toString()}');</style><p>本文</p>"
        plain = QtWidgets.QTextBrowser()
        self.addCleanup(self.discard, plain)
        self.assertEqual(self.color(plain, text), "#ff0000")
        self.assertNotEqual(self.color(self.view, text), "#ff0000")
        self.assertEqual(self.view.toPlainText(), "本文")

    def test_only_web_pages_can_be_opened(self):
        """`file://server/x.exe` へのリンクは、押すと、そのプログラムを始めようとする。"""
        for address in ("file://server/x.exe", "ms-settings:about", "http://example.com/", "https://example.com/a"):
            self.click(address)
            # Qt が自分で開こうとすると、いまの文が消える。
            self.assertEqual(self.view.toPlainText(), "押す", address)
        self.assertEqual(self.opened, ["https://example.com/a"])

    def test_the_offer_of_an_update_uses_it(self):
        dialog = UpdatePromptDialog(make_update(b"x", notes="[詳しく](https://example.com/)"))
        self.addCleanup(self.discard, dialog)
        self.assertIsInstance(dialog.notes_view, NotesView)

    def test_a_sharper_picture_is_not_looked_for_either(self):
        """画面を拡大していると、Qt は、隣に `x@2x.png` があるかを自分で見に行く。それだけでログイン情報が送られる。"""
        asked: list[str] = []

        class Watched(NotesView):
            def loadResource(self, kind, name):
                asked.append(name.fileName())
                return super().loadResource(kind, name)

        for name in ("x.png", "x@2x.png"):
            QtGui.QImage(9, 9, QtGui.QImage.Format.Format_RGB32).save(str(self.folder / name))
        view = Watched()
        self.addCleanup(self.discard, view)
        document = self.show(view, f"![絵]({(self.folder / 'x.png').as_posix()})")
        # 200% に拡大した画面に描く。x@2x.png を頼むのは、あることを、もう確かめたあと。
        screen = QtGui.QImage(200, 200, QtGui.QImage.Format.Format_ARGB32)
        screen.setDevicePixelRatio(2)
        painter = QtGui.QPainter(screen)
        document.drawContents(painter)
        painter.end()
        self.assertNotIn("x@2x.png", asked)


if __name__ == "__main__":
    unittest.main()
