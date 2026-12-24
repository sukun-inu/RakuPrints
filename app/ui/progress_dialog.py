from __future__ import annotations

from PySide6 import QtCore, QtWidgets

from app.i18n import t
from app.ui.widgets import NameLabel, dialog_layout


class ProgressDialog(QtWidgets.QDialog):
    cancel_requested = QtCore.Signal()

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setModal(True)

        layout = dialog_layout(self)
        layout.setSizeConstraint(QtWidgets.QLayout.SetFixedSize)
        self.status_label = NameLabel()
        self.status_label.setFixedWidth(440)
        layout.addWidget(self.status_label)

        self.progress_bar = QtWidgets.QProgressBar()
        self.progress_bar.setMinimum(0)
        # 何件のうちの何件か。割合だけでは、あと何件かが分からない。帯の上に書くと、色の付いたところで読めなくなる。
        self.progress_bar.setTextVisible(False)
        self.count_label = QtWidgets.QLabel()
        self.count_label.setAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
        bar_row = QtWidgets.QHBoxLayout()
        bar_row.addWidget(self.progress_bar, 1)
        bar_row.addWidget(self.count_label)
        layout.addLayout(bar_row)

        self.cancel_button = QtWidgets.QPushButton()
        # 印刷を始めるときに Enter を押した人の、2 度押しや押しっぱなしで、始めたばかりの印刷が止まる。
        self.cancel_button.setAutoDefault(False)
        self.cancel_button.clicked.connect(self._cancel)
        self._cancelling = False
        layout.addWidget(self.cancel_button, 0, QtCore.Qt.AlignRight)

        self.retranslate()

    def retranslate(self) -> None:
        self.setWindowTitle(t("progress_title"))
        self.status_label.setText(t("progress_preparing"))
        self.cancel_button.setText(t("progress_cancel"))

    def set_total(self, total: int) -> None:
        self._show_count(0, total)

    def _show_count(self, completed: int, total: int) -> None:
        self.progress_bar.setMaximum(total)
        self.progress_bar.setValue(completed)
        self.count_label.setText(f"{completed} / {total}")
        # 桁が増えるたびに、帯の長さが変わらないように。
        self.count_label.setMinimumWidth(self.count_label.fontMetrics().horizontalAdvance(f"{total} / {total}"))

    def update_progress(self, completed: int, total: int, current: str) -> None:
        self._show_count(completed, total)
        if self._cancelling:
            return
        if current:
            self.status_label.setText(t("progress_printing_fmt", current=current))
        else:
            self.status_label.setText(t("progress_printing"))

    def set_finished(self, cancelled: bool) -> None:
        if cancelled:
            self.status_label.setText(t("progress_cancelled"))
        else:
            self.status_label.setText(t("progress_done"))
        self.cancel_button.setEnabled(False)

    def _cancel(self) -> None:
        """止まるのは、いま送っている分のあと。画面が何も変わらないと、効いていないと思って、何度も押す。

        プリンターは、たいてい、こちらより何件か遅れている。もう渡した分が出てくることも、ここで言っておく。
        """
        self._cancelling = True
        self.status_label.setText(t("progress_cancelling"))
        self.cancel_requested.emit()

    def reject(self) -> None:
        """Esc と × は、[キャンセル] と同じ。窓だけが消えると、印刷を止める手段が無くなる。"""
        if self.cancel_button.isEnabled():
            self._cancel()
            return
        super().reject()
