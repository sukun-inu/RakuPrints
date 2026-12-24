"""リリースノート。この版までの全部を、アプリに入れてある RELEASE_NOTES/ から見せる。

通信はしない。以前は GitHub に取りに行っていて、会社のプロキシの内側では、見られないか、同じ会社のほかの人の分で回数の
上限を使い切っていた。これから出る版のノートは、更新の知らせ（update_prompt_dialog.py）に、署名つきの情報から出る。
"""

from __future__ import annotations

from pathlib import Path
from typing import NamedTuple

from PySide6 import QtCore, QtGui, QtWidgets

from app.i18n import t
from app.ui.notes_view import NotesView
from app.update_assets import parse_version
from app.updates import release_page

# 固めた exe でも、RakuPrint.spec が同じ並びで入れる。
NOTES_FOLDER = Path(__file__).resolve().parents[2] / "RELEASE_NOTES"


class ReleaseNote(NamedTuple):
    version: str
    text: str


def load_notes(folder: Path = NOTES_FOLDER) -> list[ReleaseNote]:
    """新しい版から順に。"""
    notes = [
        ReleaseNote(path.stem.removeprefix("v"), path.read_text(encoding="utf-8-sig")) for path in folder.glob("v*.md")
    ]
    return sorted(notes, key=lambda note: parse_version(note.version), reverse=True)


class ReleaseNotesDialog(QtWidgets.QDialog):
    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.resize(860, 520)
        self._notes = load_notes()
        layout = QtWidgets.QVBoxLayout(self)

        splitter = QtWidgets.QSplitter(QtCore.Qt.Horizontal)
        self.list_widget = QtWidgets.QListWidget()
        self.list_widget.addItems([f"v{note.version}" for note in self._notes])
        self.list_widget.currentRowChanged.connect(self._show)
        splitter.addWidget(self.list_widget)
        self.body_view = NotesView()
        splitter.addWidget(self.body_view)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([160, 700])
        layout.addWidget(splitter, 1)

        buttons = QtWidgets.QHBoxLayout()
        buttons.addStretch(1)
        self.open_browser_button = QtWidgets.QPushButton()
        self.open_browser_button.clicked.connect(self._open_in_browser)
        buttons.addWidget(self.open_browser_button)
        self.close_button = QtWidgets.QPushButton()
        self.close_button.clicked.connect(self.accept)
        buttons.addWidget(self.close_button)
        layout.addLayout(buttons)
        # 決めておかないと、Qt は、はじめのボタン（ブラウザーを開く）を Enter で押す。
        self.close_button.setDefault(True)

        self.retranslate()
        self.list_widget.setCurrentRow(0)

    def retranslate(self) -> None:
        self.setWindowTitle(t("release_notes_title"))
        self.open_browser_button.setText(t("btn_open_browser"))
        self.close_button.setText(t("btn_close"))

    def _show(self, row: int) -> None:
        self.body_view.setMarkdown(self._notes[row].text)

    def _open_in_browser(self) -> None:
        version = self._notes[self.list_widget.currentRow()].version
        QtGui.QDesktopServices.openUrl(QtCore.QUrl(release_page(version)))
