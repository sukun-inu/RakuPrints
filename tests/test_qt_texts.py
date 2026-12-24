"""Qt が自分で出す文を、アプリの言語に合わせる（app/ui/qt_texts.py）。"""

import unittest

from PySide6 import QtCore, QtWidgets

from app.i18n import set_language
from app.ui import qt_texts
from app.ui.main_window import MainWindow
from tests.support import AppTestCase


class QtTextsTest(AppTestCase):
    def setUp(self):
        super().setUp()
        # ほかのテストに、日本語のほかの文を残さない。
        self.addCleanup(qt_texts.follow_language)
        self.addCleanup(set_language, "ja")

    def buttons(self) -> list[str]:
        """「はい・いいえ・キャンセル」で聞く画面のボタン。"""
        kinds = QtWidgets.QMessageBox
        box = kinds(kinds.Icon.Question, "", "", kinds.Yes | kinds.No | kinds.Cancel)
        self.addCleanup(box.deleteLater)
        return [box.button(kind).text() for kind in (kinds.Yes, kinds.No, kinds.Cancel)]

    def test_the_buttons_of_a_question_speak_the_language_of_the_app(self):
        """行ったり来たりしても、前の言語が残らない。"""
        for language, expected in (
            ("ja", ["はい(&Y)", "いいえ(&N)", "キャンセル"]),
            ("en", ["&Yes", "&No", "Cancel"]),
            ("ko", ["예(&Y)", "아니요(&N)", "취소"]),
            ("zh", ["是(&Y)", "否(&N)", "取消"]),
            ("en", ["&Yes", "&No", "Cancel"]),
        ):
            with self.subTest(language=language):
                set_language(language)
                self.assertTrue(qt_texts.follow_language())
                self.assertEqual(self.buttons(), expected)

    def test_without_the_file_the_buttons_stay_english(self):
        self.patch(QtCore.QLibraryInfo, "path", lambda _which: str(self.folder))
        self.assertFalse(qt_texts.follow_language())
        self.assertEqual(self.buttons()[0], "&Yes")

    def test_the_window_switches_them_with_its_own_texts(self):
        from app.controller.job_manager import JobManager

        window = MainWindow(self.context, JobManager(self.context))
        self.addCleanup(window.deleteLater)
        self.assertEqual(self.buttons()[0], "はい(&Y)")
        window._on_language_changed("en")
        self.assertEqual(self.buttons()[0], "&Yes")


if __name__ == "__main__":
    unittest.main()
