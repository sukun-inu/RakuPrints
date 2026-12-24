"""更新の画面: 待っているあいだの表示と、うまくいかなかったときの説明。

いつ出すかは controller/update_manager.py が決める。会社のプロキシのパスワードを聞く画面は、ここには作らない
（Windows の画面を使う。app/net/proxy_login.py）。
"""

from __future__ import annotations

from PySide6 import QtCore, QtGui, QtWidgets

from app.i18n import t
from app.update_problem import BROWSER_MAY_HELP, UpdateProblem, describe
from app.updates import DOWNLOAD_PAGE

_TEXT_WIDTH = 520
# これだけ届けば、もう流れている（検査しながら 1 バイトずつ渡してくるプロキシもある）。
_FLOWING = 1_000_000


def _paragraph(text: str) -> QtWidgets.QLabel:
    """折り返して読める文。プロキシの名前など、外から来た文字が混ざるので、HTML としては読まない。"""
    label = QtWidgets.QLabel(text)
    label.setTextFormat(QtCore.Qt.PlainText)
    label.setTextInteractionFlags(QtCore.Qt.TextSelectableByMouse)
    label.setWordWrap(True)
    label.setMinimumWidth(_TEXT_WIDTH)
    return label


class UpdateWaitDialog(QtWidgets.QDialog):
    """通信が終わるのを待つあいだの表示。中止（Esc・×も同じ）は `rejected` で知らせる。"""

    def __init__(self, text: str, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("title_update"))
        self.setModal(True)
        # 届いた大きさ（バイト）。`done` という名前は、Qt が使っている。
        self.arrived = 0
        layout = QtWidgets.QVBoxLayout(self)
        layout.setSizeConstraint(QtWidgets.QLayout.SetFixedSize)
        self.label = _paragraph(text)
        layout.addWidget(self.label)
        self.bar = QtWidgets.QProgressBar()
        # 0〜0 は「どれだけかかるか分からない」の表示。
        self.bar.setRange(0, 0)
        self.bar.setTextVisible(False)
        layout.addWidget(self.bar)
        self.note = _paragraph("")
        self.note.hide()
        layout.addWidget(self.note)
        self.cancel_button = QtWidgets.QPushButton(t("btn_cancel"))
        # 「今すぐ更新」を Enter で選んだ人の、2 度押しや押しっぱなしで、始めたばかりの更新が止まる。
        self.cancel_button.setAutoDefault(False)
        self.cancel_button.clicked.connect(self.reject)
        layout.addWidget(self.cancel_button, 0, QtCore.Qt.AlignRight)

    def explain_silence(self, text: str, milliseconds: int) -> None:
        """それだけ待ってもほとんど届かなければ、流れ始めるまで、この文を添える。"""
        self.note.setText(text)
        timer = QtCore.QTimer(self)
        timer.setSingleShot(True)
        timer.timeout.connect(lambda: self.note.setVisible(self.arrived < _FLOWING))
        timer.start(milliseconds)

    def show_progress(self, text: str, done: int, size: int) -> None:
        self.arrived = done
        self.label.setText(text)
        if done >= _FLOWING:
            self.note.hide()
        # 大きさをそのまま渡すと、2 GB で数があふれる。
        self.bar.setRange(0, 1000)
        self.bar.setValue(done * 1000 // size)


class UpdateProblemDialog(QtWidgets.QDialog):
    """うまくいかなかった理由と、どうすればよいか。`retry` は「もう一度」が選ばれたか。

    会社が置き場を決めているとき（`from_company`）は、GitHub のページをすすめない。会社がまだ配っていない版が入る。
    """

    def __init__(
        self, problem: UpdateProblem, parent: QtWidgets.QWidget | None = None, from_company: bool = False
    ) -> None:
        super().__init__(parent)
        self.retry = False
        self.setWindowTitle(t("title_update"))
        self.setModal(True)
        layout = QtWidgets.QVBoxLayout(self)
        layout.setSizeConstraint(QtWidgets.QLayout.SetFixedSize)
        text = t(f"problem_{problem.kind}", host=problem.host, proxy=problem.proxy, status=problem.status)
        if problem.issuer:
            text += "\n\n" + t("problem_issuer_fmt", issuer=problem.issuer)
        self.text = _paragraph(text)
        layout.addWidget(self.text)
        self.manual = _paragraph(t("problem_manual"))
        layout.addWidget(self.manual)

        self.details = QtWidgets.QPlainTextEdit(f"{t('details_private')}\n\n{describe(problem)}")
        self.details.setReadOnly(True)
        self.details.setLineWrapMode(QtWidgets.QPlainTextEdit.NoWrap)
        self.details.setFixedHeight(180)
        self.details.hide()
        layout.addWidget(self.details)

        buttons = QtWidgets.QHBoxLayout()
        self.details_button = QtWidgets.QPushButton(t("btn_details"))
        self.details_button.setCheckable(True)
        self.details_button.toggled.connect(self.details.setVisible)
        buttons.addWidget(self.details_button)
        self.copy_button = QtWidgets.QPushButton(t("btn_copy_details"))
        self.copy_button.clicked.connect(self._copy)
        buttons.addWidget(self.copy_button)
        buttons.addStretch(1)
        self.page_button = QtWidgets.QPushButton(t("btn_open_download_page"))
        self.page_button.clicked.connect(self._open_page)
        buttons.addWidget(self.page_button)
        self.retry_button = QtWidgets.QPushButton(t("btn_retry"))
        self.retry_button.clicked.connect(self._retry)
        buttons.addWidget(self.retry_button)
        self.close_button = QtWidgets.QPushButton(t("btn_close"))
        self.close_button.setDefault(True)
        self.close_button.clicked.connect(self.reject)
        buttons.addWidget(self.close_button)
        layout.addLayout(buttons)
        # Tab の順のはじめがボタンでないと（ここでは、選べる文）、Qt は setDefault のボタンを選ばずに開く。
        self.close_button.setFocus()

        for widget in (self.manual, self.page_button):
            widget.setVisible(problem.kind in BROWSER_MAY_HELP and not from_company)

    def _copy(self) -> None:
        QtGui.QGuiApplication.clipboard().setText(self.details.toPlainText())

    def _open_page(self) -> None:
        QtGui.QDesktopServices.openUrl(QtCore.QUrl(DOWNLOAD_PAGE))

    def _retry(self) -> None:
        self.retry = True
        self.accept()
