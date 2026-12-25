from __future__ import annotations

from typing import Iterable, Tuple

from PySide6 import QtCore, QtWidgets

from app.i18n import t
from app.ui.widgets import CheckColumn, TextTable, button_row, dialog_layout, main_button


class ExcelOrientationDialog(QtWidgets.QDialog):
    def __init__(
        self,
        items: Iterable[Tuple[str, str, str]],
        parent: QtWidgets.QWidget | None = None,
    ) -> None:
        """`items` は、ジョブの番号・ファイルの名前・横向きにするシートの名前。"""
        super().__init__(parent)
        self.resize(640, 380)

        self._items = list(items)

        layout = dialog_layout(self)
        self.label = QtWidgets.QLabel()
        self.label.setWordWrap(True)
        layout.addWidget(self.label)

        self.table = TextTable(QtWidgets.QHeaderView.Stretch, QtWidgets.QHeaderView.Stretch, None)
        self.table.setItemDelegateForColumn(2, CheckColumn(self.table))
        layout.addWidget(self.table)

        self._populate()

        self.select_all_button = QtWidgets.QPushButton()
        self.clear_button = QtWidgets.QPushButton()
        layout.addLayout(button_row(self.select_all_button, self.clear_button, None))

        self.select_all_button.clicked.connect(self._select_all)
        self.clear_button.clicked.connect(self._clear_all)

        buttons = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        layout.addWidget(buttons)
        main_button(buttons.button(QtWidgets.QDialogButtonBox.Ok))
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)

        self.retranslate()

    def retranslate(self) -> None:
        self.setWindowTitle(t("excel_orientation_title"))
        self.label.setText(t("excel_orientation_prompt"))
        self.table.setHorizontalHeaderLabels(
            [
                t("excel_orientation_file"),
                t("excel_orientation_sheets"),
                t("excel_orientation_apply"),
            ]
        )
        self.select_all_button.setText(t("excel_orientation_select_all"))
        self.clear_button.setText(t("excel_orientation_clear"))

    def _populate(self) -> None:
        self.table.setRowCount(0)
        for row, (_job_id, file_name, sheets) in enumerate(self._items):
            self.table.insertRow(row)
            self.table.setItem(row, 0, QtWidgets.QTableWidgetItem(file_name))
            self.table.setItem(row, 1, QtWidgets.QTableWidgetItem(sheets))
            checkbox = QtWidgets.QTableWidgetItem("")
            checkbox.setFlags(checkbox.flags() | QtCore.Qt.ItemIsUserCheckable)
            checkbox.setCheckState(QtCore.Qt.Checked)
            self.table.setItem(row, 2, checkbox)
        # Space で印を変えられるのは、この列だけ。矢印キーで選ぶ人が、列を探さなくて済むように、ここから始める。
        self.table.setCurrentCell(0, 2, QtCore.QItemSelectionModel.NoUpdate)

    def _select_all(self) -> None:
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 2)
            if item:
                item.setCheckState(QtCore.Qt.Checked)

    def _clear_all(self) -> None:
        for row in range(self.table.rowCount()):
            item = self.table.item(row, 2)
            if item:
                item.setCheckState(QtCore.Qt.Unchecked)

    def selected_job_ids(self) -> list[str]:
        selected: list[str] = []
        for row, (job_id, _file, _sheets) in enumerate(self._items):
            item = self.table.item(row, 2)
            if item and item.checkState() == QtCore.Qt.Checked:
                selected.append(job_id)
        return selected

    @staticmethod
    def get_selection(
        items: Iterable[Tuple[str, str, str]],
        parent: QtWidgets.QWidget | None = None,
    ) -> tuple[list[str], bool]:
        dialog = ExcelOrientationDialog(items, parent)
        result = dialog.exec()
        return dialog.selected_job_ids(), result == QtWidgets.QDialog.Accepted
