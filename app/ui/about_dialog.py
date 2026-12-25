from __future__ import annotations

from PySide6 import QtWidgets

from app.i18n import t
from app.version import __version__
from app.ui.licenses_dialog import LicensesDialog
from app.ui.release_notes_dialog import ReleaseNotesDialog


class AboutDialog(QtWidgets.QMessageBox):
    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setIconPixmap(QtWidgets.QApplication.windowIcon().pixmap(64, 64))
        self._licenses_button = self.addButton(t("licenses_title"), QtWidgets.QMessageBox.ActionRole)
        self._licenses_button.clicked.connect(self._open_licenses)
        self._release_button = self.addButton(t("btn_release_notes"), QtWidgets.QMessageBox.ActionRole)
        self._release_button.clicked.connect(self._open_release_notes)
        # 閉じるボタンがあると分かる形（RejectRole）にしないと、Esc と × が効かない。
        self._close_button = self.addButton(t("btn_close"), QtWidgets.QMessageBox.RejectRole)
        self.setDefaultButton(self._close_button)
        self.retranslate()

    def retranslate(self) -> None:
        self.setWindowTitle(t("about_title"))
        name, about = t("about_text").split("\n")
        self.setText(f'<p style="font-size: 15pt; font-weight: 600; margin: 0">{name}</p><p>{about}</p>')
        self.setInformativeText(t("about_info", version=__version__))
        self._licenses_button.setText(t("licenses_title"))
        self._release_button.setText(t("btn_release_notes"))
        self._close_button.setText(t("btn_close"))

    def _open_licenses(self) -> None:
        dialog = LicensesDialog(self)
        dialog.exec()

    def _open_release_notes(self) -> None:
        dialog = ReleaseNotesDialog(self)
        dialog.exec()
