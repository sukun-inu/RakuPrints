"""［ライセンス］の窓（app/ui/licenses_dialog.py）。使う人が、ここで全部を読めることが、アプリを配ってよい条件になっている。"""

import unittest

from app import licenses
from app.i18n import set_language
from app.ui.licenses_dialog import LicensesDialog
from app.ui.notes_view import NotesView
from tests.test_main_window_fixtures import UiTestCase


class LicensesDialogTest(UiTestCase):
    def setUp(self):
        super().setUp()
        self.dialog = LicensesDialog()
        self.addCleanup(self.discard, self.dialog)

    def test_every_part_shows_who_made_it_on_what_terms_and_where_its_source_is(self):
        parts = licenses.load()
        self.assertEqual(self.dialog.list_widget.count(), len(parts))
        for row, part in enumerate(parts):
            with self.subTest(part.name):
                self.dialog.list_widget.setCurrentRow(row)
                version = part.version()
                link = part.link(version)
                expected = [
                    part.name,
                    part.copyright,
                    *([f"バージョン: {version}"] if version else []),
                    f"ライセンス: {part.license.removeprefix('LicenseRef-')}",
                    *([f"ソース: {link}"] if link else []),
                    "",  # 文との間の線
                ]
                # 1 行ずつ比べる。分からないものの行が、空のまま残っていても気づくように。
                self.assertEqual(self.dialog.body_view.toPlainText().split("\n")[: len(expected)], expected)
                self.assertEqual(f'href="{link}"' in self.dialog.body_view.toHtml(), bool(link))

    def test_the_texts_are_shown_word_for_word(self):
        """記号の並びが飾りとして読まれて消えたり、途中で切れたりしない。"""
        for row, part in enumerate(licenses.load()):
            self.dialog.list_widget.setCurrentRow(row)
            shown = self.dialog.body_view.toPlainText()
            for name in part.texts:
                text = licenses.read_text(name).expandtabs().rstrip()
                self.assertTrue(text in shown, f"{part.name}: {name}")

    def test_the_app_itself_comes_first(self):
        """まず、アプリの全体が AGPL であることと、保証が無いことを読める。"""
        self.assertEqual(self.dialog.list_widget.currentRow(), 0)
        text = self.dialog.body_view.toPlainText()
        for words in ("AGPL-3.0-only", "保証はありません", "There is no warranty", "MIT License"):
            self.assertIn(words, text)

    def test_the_app_is_named_in_the_language_of_the_user(self):
        set_language("en")
        dialog = LicensesDialog()
        self.addCleanup(self.discard, dialog)
        self.assertEqual([dialog.list_widget.item(row).text() for row in range(2)], ["Raku Print", "MuPDF"])

    def test_the_window_closes_and_has_words(self):
        self.assertEqual((self.dialog.windowTitle(), self.dialog.close_button.text()), ("ライセンス", "閉じる"))
        self.assertIsInstance(self.dialog.body_view, NotesView)
        self.dialog.show()
        self.dialog.close_button.click()
        self.assertFalse(self.dialog.isVisible())


if __name__ == "__main__":
    unittest.main()
