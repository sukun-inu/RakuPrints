from __future__ import annotations

from PySide6 import QtWidgets

from app.i18n import t
from app.ui.notes_view import NotesView
from app.ui.widgets import button_row, dialog_layout, main_button


class UsageDialog(QtWidgets.QDialog):
    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.resize(760, 560)

        layout = dialog_layout(self)
        self.body_view = NotesView()
        layout.addWidget(self.body_view, 1)

        self.close_button = QtWidgets.QPushButton()
        self.close_button.clicked.connect(self.accept)
        main_button(self.close_button)
        layout.addLayout(button_row(None, self.close_button))

        self.retranslate()

    def retranslate(self) -> None:
        self.setWindowTitle(t("usage_title"))
        self.body_view.setMarkdown(t("usage_body"))
        self.close_button.setText(t("btn_close"))
