from __future__ import annotations

from PySide6 import QtCore, QtWidgets

from app.backend.printer_utils import list_printers
from app.error_text import error_text
from app.i18n import t
from app.ui.widgets import ListBox, dialog_layout, main_button


class PrinterSelectorDialog(QtWidgets.QDialog):
    def __init__(self, current_printer: str = "", parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.resize(420, 400)

        layout = dialog_layout(self)
        self.printer_list = ListBox()
        layout.addWidget(self.printer_list)

        self.button_box = QtWidgets.QDialogButtonBox(QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel)
        self.ok_button = self.button_box.button(QtWidgets.QDialogButtonBox.Ok)
        main_button(self.ok_button)
        layout.addWidget(self.button_box)

        self.button_box.accepted.connect(self.accept)
        self.button_box.rejected.connect(self.reject)
        self.printer_list.itemSelectionChanged.connect(self._allow_ok)
        # Ctrl を押しながらの 2 度押しは、選んだものを外す。窓だけが閉じて、空のプリンターが伝わらないように。
        self.printer_list.itemDoubleClicked.connect(lambda _item: self.ok_button.click())

        self._load_printers(current_printer)
        self._allow_ok()
        self.retranslate()

    def _allow_ok(self) -> None:
        """選ぶまで、OK は押せない。"""
        self.ok_button.setEnabled(bool(self.selected_printer()))

    def retranslate(self) -> None:
        self.setWindowTitle(t("printer_select_title"))

    def _load_printers(self, current_printer: str) -> None:
        try:
            printers = list_printers()
        except Exception as exc:
            QtWidgets.QMessageBox.warning(self, t("title_printer"), error_text(exc))
            printers = []

        self.printer_list.addItems(printers)
        if current_printer:
            matches = self.printer_list.findItems(current_printer, QtCore.Qt.MatchExactly)
            if matches:
                self.printer_list.setCurrentItem(matches[0])

    def selected_printer(self) -> str:
        # currentItem は使わない。開いただけで、Qt が先頭のものにする（色は付かず、選んだようには見えない）。
        return next((item.text() for item in self.printer_list.selectedItems()), "")

    @staticmethod
    def get_printer(parent: QtWidgets.QWidget | None = None, current_printer: str = "") -> tuple[str, bool]:
        """選んだプリンターと、OK で閉じたか。OK なら、名前は空にならない。"""
        dialog = PrinterSelectorDialog(current_printer=current_printer, parent=parent)
        result = dialog.exec()
        return dialog.selected_printer(), result == QtWidgets.QDialog.Accepted
