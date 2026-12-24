"""「新しい版があります。更新しますか」の画面。"""

from __future__ import annotations

from PySide6 import QtCore, QtGui, QtWidgets

from app.i18n import t
from app.ui.notes_view import NotesView
from app.update_assets import Update
from app.updates import release_page


class UpdatePromptDialog(QtWidgets.QDialog):
    def __init__(self, update: Update, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self._update = update
        self._update_now = False
        self.setWindowTitle(t("title_update"))
        self.setModal(True)
        self.resize(740, 520)

        layout = QtWidgets.QVBoxLayout(self)

        header = QtWidgets.QLabel(t("msg_update_available_fmt", version=update.version))
        header.setWordWrap(True)
        layout.addWidget(header)

        layout.addWidget(QtWidgets.QLabel(t("update_release_notes")))
        self.notes_view = NotesView()
        self.notes_view.setMarkdown(update.notes or t("release_notes_empty"))
        layout.addWidget(self.notes_view, 1)

        self.later_hint = QtWidgets.QLabel(t("update_later_hint"))
        self.later_hint.setWordWrap(True)
        layout.addWidget(self.later_hint)

        buttons = QtWidgets.QHBoxLayout()
        buttons.addStretch(1)
        self.open_browser_button = QtWidgets.QPushButton(t("btn_open_browser"))
        self.open_browser_button.clicked.connect(self._open_in_browser)
        buttons.addWidget(self.open_browser_button)
        self.update_button = QtWidgets.QPushButton(t("btn_update_now"))
        self.update_button.setDefault(True)
        self.update_button.clicked.connect(self._on_update_now)
        buttons.addWidget(self.update_button)
        self.cancel_button = QtWidgets.QPushButton(t("btn_update_no"))
        self.cancel_button.clicked.connect(self.reject)
        buttons.addWidget(self.cancel_button)
        layout.addLayout(buttons)

    def _on_update_now(self) -> None:
        self._update_now = True
        self.accept()

    def _open_in_browser(self) -> None:
        QtGui.QDesktopServices.openUrl(QtCore.QUrl(release_page(self._update.version)))

    @staticmethod
    def get_result(update: Update, parent: QtWidgets.QWidget | None = None) -> bool:
        """「今すぐ更新」が選ばれたか。"""
        dialog = UpdatePromptDialog(update, parent)
        dialog.exec()
        return dialog._update_now
