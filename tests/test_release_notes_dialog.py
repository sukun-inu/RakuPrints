"""リリースノートの窓（app/ui/release_notes_dialog.py）。同梱のファイルから見せ、通信はしない。"""

import re
import unittest

from PySide6 import QtCore, QtGui, QtTest

from app.ui import release_notes_dialog
from app.ui.notes_view import NotesView
from app.ui.release_notes_dialog import NOTES_FOLDER, ReleaseNotesDialog, load_notes
from tests.support import ROOT
from tests.test_main_window_fixtures import UiTestCase


class LoadNotesTest(unittest.TestCase):
    def test_every_version_is_there_newest_first(self):
        """文字として並べると、v0.1.10 が v0.1.9 より古いことになる。"""
        versions = [note.version for note in load_notes()]
        self.assertEqual(
            versions, sorted(versions, key=lambda text: [int(part) for part in text.split(".")], reverse=True)
        )
        self.assertEqual(len(versions), len(list(NOTES_FOLDER.glob("*.md"))))

    def test_the_packaged_app_carries_the_files(self):
        """RakuPrint.spec が入れ忘れると、配った先で空の窓が開く（自己診断も見る。app/selfcheck.py）。"""
        self.assertEqual(NOTES_FOLDER, ROOT / "RELEASE_NOTES")
        self.assertRegex((ROOT / "RakuPrint.spec").read_text("utf-8"), re.escape("('RELEASE_NOTES', 'RELEASE_NOTES')"))


class ReleaseNotesDialogTest(UiTestCase):
    def setUp(self):
        super().setUp()
        for name, text in {
            "v0.3.9": "# 0.3.9\n\n- 余白",
            "v0.3.10": "\ufeff# 0.3.10\n\n- [詳しく](https://example.com/)",
            # 書き方のメモなど、版のノートではないもの。
            "README": "見せない",
        }.items():
            (self.folder / f"{name}.md").write_text(text, encoding="utf-8")
        real = load_notes
        self.patch(release_notes_dialog, "load_notes", lambda: real(self.folder))
        self.opened: list[str] = []
        self.patch(QtGui.QDesktopServices, "openUrl", lambda url: self.opened.append(url.toString()))
        self.dialog = ReleaseNotesDialog()
        self.addCleanup(self.discard, self.dialog)

    def test_the_newest_version_is_shown_first(self):
        """開いたらすぐ、いちばん新しい版の内容が読める。"""
        rows = [self.dialog.list_widget.item(row).text() for row in range(self.dialog.list_widget.count())]
        self.assertEqual(rows, ["v0.3.10", "v0.3.9"])
        self.assertEqual(self.dialog.body_view.toPlainText().split("\n"), ["0.3.10", "詳しく"])
        self.assertIsInstance(self.dialog.body_view, NotesView)

    def test_every_note_in_the_app_can_be_read(self):
        """同梱しているもの全部を、本当に開いてみる。"""
        self.patch(release_notes_dialog, "load_notes", load_notes)
        dialog = ReleaseNotesDialog()
        self.addCleanup(self.discard, dialog)
        shown = set()
        for row in range(dialog.list_widget.count()):
            dialog.list_widget.setCurrentRow(row)
            shown.add(dialog.body_view.toPlainText().strip())
        # どの版も、空ではなく、別の版の文でもない。
        self.assertEqual(len(shown - {""}), len(load_notes()))

    def test_choosing_another_version_shows_it(self):
        self.dialog.list_widget.setCurrentRow(1)
        self.assertEqual(self.dialog.body_view.toPlainText().split("\n"), ["0.3.9", "余白"])
        self.dialog.open_browser_button.click()
        self.assertEqual(self.opened, ["https://github.com/sukun-inu/RakuPrints/releases/tag/v0.3.9"])

    def test_the_window_closes_and_has_words(self):
        self.assertEqual(self.dialog.windowTitle(), "リリースノート")
        self.assertEqual(
            (self.dialog.open_browser_button.text(), self.dialog.close_button.text()), ("GitHubで開く", "閉じる")
        )
        self.dialog.show()
        self.dialog.close_button.click()
        self.assertFalse(self.dialog.isVisible())

    def test_enter_does_not_open_the_browser(self):
        """版を選んで Enter を押しただけの人を、ブラウザーへ飛ばさない。"""
        self.dialog.show()
        self.process_events()
        QtTest.QTest.keyClick(self.dialog.list_widget, QtCore.Qt.Key_Return)
        self.assertEqual(self.opened, [])


if __name__ == "__main__":
    unittest.main()
