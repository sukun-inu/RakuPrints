"""ライセンス。アプリに入っている部品の全部について、著作権・条件・ソースの場所と、ライセンスの文を見せる。

見せるだけの画面ではない。AGPL と LGPL は、使う人がここを見られることを、配る条件にしている（中身は app/licenses.py）。
"""

from __future__ import annotations

from PySide6 import QtCore, QtWidgets

from app import licenses
from app.i18n import t
from app.ui.notes_view import NotesView
from app.ui.widgets import ListBox, button_row, dialog_layout, main_button


class LicensesDialog(QtWidgets.QDialog):
    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.resize(940, 560)
        self._parts = licenses.load()
        layout = dialog_layout(self)

        splitter = QtWidgets.QSplitter(QtCore.Qt.Horizontal)
        self.list_widget = ListBox()
        # アプリの名前だけは、言語で変わる。
        self.list_widget.addItems([t("app_title"), *(part.name for part in self._parts[1:])])
        self.list_widget.currentRowChanged.connect(self._show)
        splitter.addWidget(self.list_widget)
        self.body_view = NotesView()
        splitter.addWidget(self.body_view)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([240, 700])
        splitter.setHandleWidth(8)
        layout.addWidget(splitter, 1)

        self.close_button = QtWidgets.QPushButton()
        self.close_button.clicked.connect(self.accept)
        main_button(self.close_button)
        layout.addLayout(button_row(None, self.close_button))

        self.retranslate()
        self.list_widget.setCurrentRow(0)

    def retranslate(self) -> None:
        self.setWindowTitle(t("licenses_title"))
        self.close_button.setText(t("btn_close"))

    def _show(self, row: int) -> None:
        part = self._parts[row]
        version = part.version()
        link = part.link(version)
        lines = [f"## {self.list_widget.item(row).text()}", "", f"- {part.copyright}"]
        if version:
            lines.append(f"- {t('licenses_version')}: {version}")
        lines.append(f"- {t('licenses_license')}: {part.license.removeprefix('LicenseRef-')}")
        if link:
            # 場所をそのまま書けば、Qt が、押すと開くようにする。
            lines.append(f"- {t('licenses_source')}: {link}")
        for name in part.texts:
            # 囲みの中は、文のとおりの行と字下げで出る。タブだけは、古い文が 8 桁のつもりなのに、Qt が 4 桁に詰める。
            lines += ["", "---", "", "```", licenses.read_text(name).expandtabs().rstrip(), "```"]
        self.body_view.setMarkdown("\n".join(lines))
