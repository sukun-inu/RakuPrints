"""いくつもの窓で使う部品。

長さの決まっていない文字（プリンター・用紙・ファイルの名前）を、Qt の部品は途中で切り落とす。どのプリンターか読めない
まま選ばせないように、「…」で短くし、全部は、吹き出しと、開いた一覧で読めるようにする。
"""

from __future__ import annotations

import html

from PySide6 import QtCore, QtGui, QtWidgets

Style = QtWidgets.QStyle
Key = QtCore.Qt.Key


def tip(text: str) -> str:
    """吹き出しの文。ただの文字のまま渡すと、Qt は折り返さず、長い文が画面の外まで伸びる。"""
    return f"<qt>{html.escape(text).replace(chr(10), '<br>')}</qt>" if text else ""


def dialog_layout(dialog: QtWidgets.QDialog) -> QtWidgets.QVBoxLayout:
    """小さい窓の、縦の並び。Qt の決めている余白は、いまの字の大きさには狭い。"""
    layout = QtWidgets.QVBoxLayout(dialog)
    layout.setContentsMargins(16, 16, 16, 16)
    layout.setSpacing(12)
    return layout


def button_row(*buttons: QtWidgets.QPushButton | None) -> QtWidgets.QHBoxLayout:
    """ボタンの並び。None のところが伸びる。間隔は、Qt が並べる「OK」と「キャンセル」にそろえる。"""
    row = QtWidgets.QHBoxLayout()
    row.setSpacing(6)
    for button in buttons:
        if button is None:
            row.addStretch(1)
        else:
            row.addWidget(button)
    return row


def main_button(button: QtWidgets.QPushButton) -> None:
    """その窓で、いちばん押すボタン。色が付き、ほかのボタンに移っていなければ、Enter で押せる。

    色を、Qt の「いま Enter で押せるボタン」（:default）に付けると、ほかのボタンを押したとたんに、色がそちらへ移る。

    QDialogButtonBox のボタンは、窓に入れてから渡す。先に渡すと、窓に伝わらず、Enter で、いちばん上のボタンが押される。
    """
    button.setObjectName("mainButton")
    button.style().polish(button)  # 窓に入れたときに、もう見た目が決まっている。決め直さないと、色が付かない
    button.setDefault(True)


def center_check(option: QtWidgets.QStyleOptionViewItem) -> None:
    """印だけの升目で、四角を真ん中へ寄せる（Qt は左端に描く）。押せるところも、一緒に動く。"""
    box = option.widget.style().subElementRect(Style.SE_ItemViewItemCheckIndicator, option, option.widget)
    rect = option.rect
    rect.setLeft(rect.left() + max(0, rect.center().x() - box.center().x()))
    option.rect = rect


class KeyboardMark:
    """キーボードで動かしているあいだだけ、いまの升目を枠で囲む一覧（描くのは Cell）。

    矢印キーは、行を選ばずに位置だけを動かすことがある。見えないと、Space で、どの行の印が変わるのか分からない。
    マウスで押したところには付けない。
    """

    _MOVES = (Key.Key_Up, Key.Key_Down, Key.Key_Left, Key.Key_Right)
    _JUMPS = (Key.Key_Home, Key.Key_End, Key.Key_PageUp, Key.Key_PageDown)
    by_keyboard = False

    def focusInEvent(self, event: QtGui.QFocusEvent) -> None:
        # 窓が開いたときも、Qt は「Tab で来た」と言う。本当に Tab を押したかは、窓が覚えている。
        came_by_tab = event.reason() in (QtCore.Qt.TabFocusReason, QtCore.Qt.BacktabFocusReason)
        if came_by_tab and self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):
            self.by_keyboard = True
        super().focusInEvent(event)

    def keyPressEvent(self, event: QtGui.QKeyEvent) -> None:
        if event.key() in self._MOVES + self._JUMPS:
            self.by_keyboard = True
        super().keyPressEvent(event)

    def mousePressEvent(self, event: QtGui.QMouseEvent) -> None:
        self.leave_keyboard()
        super().mousePressEvent(event)

    def leave_keyboard(self) -> None:
        if self.by_keyboard:
            self.by_keyboard = False
            self.viewport().update()


class Cell(QtWidgets.QStyledItemDelegate):
    """KeyboardMark の一覧の、1 つの升目。"""

    def paint(self, painter: QtGui.QPainter, option: QtWidgets.QStyleOptionViewItem, index: QtCore.QModelIndex) -> None:
        super().paint(painter, option, index)
        if option.state & Style.State_HasFocus and option.widget.by_keyboard:
            painter.save()
            # 一覧の色（option.palette）には、選んだ行の、うすい色が入っている。
            painter.setPen(QtGui.QPen(QtWidgets.QApplication.palette().color(QtGui.QPalette.Highlight), 2))
            painter.drawRect(option.rect.adjusted(1, 1, -1, -1))
            painter.restore()

    def helpEvent(
        self,
        event: QtGui.QHelpEvent,
        view: QtWidgets.QAbstractItemView,
        option: QtWidgets.QStyleOptionViewItem,
        index: QtCore.QModelIndex,
    ) -> bool:
        """「…」になっている名前は、全部を吹き出しに出す。"""
        if event.type() != QtCore.QEvent.ToolTip or not index.isValid() or index.data(QtCore.Qt.ToolTipRole):
            return super().helpEvent(event, view, option, index)
        cut = QtWidgets.QStyledItemDelegate.sizeHint(self, option, index).width() > option.rect.width()
        QtWidgets.QToolTip.showText(event.globalPos(), tip(index.data() or "") if cut else "", view)
        return True


class CheckColumn(Cell):
    """印だけの列。"""

    def initStyleOption(self, option: QtWidgets.QStyleOptionViewItem, index: QtCore.QModelIndex) -> None:
        super().initStyleOption(option, index)
        center_check(option)


class TextTable(KeyboardMark, QtWidgets.QTableWidget):
    """文を読ませる表。長い文は折り返して、全部見せる（行の高さは、中身に合わせて伸びる）。

    columns は列ごとの幅: 数 = はじめの幅（あとで動かせる）、None = 中身に合わせる、Stretch = 余りをもらう。
    """

    def __init__(self, *columns: QtWidgets.QHeaderView.ResizeMode | int | None) -> None:
        super().__init__(0, len(columns))
        self.setObjectName("textTable")  # 升目の余白は、見た目（theme.py）が取る。
        self.setItemDelegate(Cell(self))
        self.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
        self.setTabKeyNavigation(False)  # 表の既定では、Tab が升目を巡るだけで、窓のボタンへ出られない。
        self.setTextElideMode(QtCore.Qt.ElideMiddle)  # 折り返せない名前。後ろのほうが見分けに効く。
        header = self.horizontalHeader()
        header.setDefaultAlignment(QtCore.Qt.AlignLeft | QtCore.Qt.AlignVCenter)
        header.setHighlightSections(False)
        for column, width in enumerate(columns):
            if isinstance(width, QtWidgets.QHeaderView.ResizeMode):
                header.setSectionResizeMode(column, width)
            elif width is None:
                header.setSectionResizeMode(column, QtWidgets.QHeaderView.ResizeToContents)
            else:
                self.setColumnWidth(column, width)
        self.verticalHeader().setVisible(False)
        self.verticalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeToContents)


class _ListRow(Cell):
    def sizeHint(self, option: QtWidgets.QStyleOptionViewItem, index: QtCore.QModelIndex) -> QtCore.QSize:
        # 行の幅は、一覧の幅にまかせる。文字の幅を言うと、長い名前の行は一覧からはみ出し、「…」も無しに切れる。
        return QtCore.QSize(0, super().sizeHint(option, index).height())


class ListBox(KeyboardMark, QtWidgets.QListWidget):
    """1 行ずつ並ぶ一覧。長い名前は、真ん中を「…」にする（後ろのほうが見分けに効く）。"""

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setItemDelegate(_ListRow(self))
        self.setTextElideMode(QtCore.Qt.ElideMiddle)
        # 中身より先に、見た目を当てる。あとから当たると、Qt は行の高さだけを直し、位置を直さない（行が重なる）。
        self.ensurePolished()


class _FramedWords:
    """Tab で来たときだけ、字を囲む。Qt の囲みは、暗い画面ではほとんど見えない。マウスだけの人には、何も出さない。"""

    def paintEvent(self, event: QtGui.QPaintEvent) -> None:
        super().paintEvent(event)
        if self.hasFocus() and self.window().testAttribute(QtCore.Qt.WA_KeyboardFocusChange):
            painter = QtGui.QPainter(self)
            painter.setPen(QtGui.QPen(QtWidgets.QApplication.palette().color(QtGui.QPalette.Highlight), 2))
            # 字の前には、印（16）とすき間（8）がある（theme.py）。
            painter.drawRect(20, 1, self.fontMetrics().horizontalAdvance(self.text()) + 8, self.height() - 2)


class TickBox(_FramedWords, QtWidgets.QCheckBox):
    pass


class RadioChoice(_FramedWords, QtWidgets.QRadioButton):
    pass


class ChoiceBox(QtWidgets.QComboBox):
    """選ぶ欄。欄が狭くても文字は「…」で終わり、開いた一覧は、いちばん長い名前まで広がる。"""

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setSizePolicy(QtWidgets.QSizePolicy.Expanding, QtWidgets.QSizePolicy.Fixed)

    def minimumSizeHint(self) -> QtCore.QSize:
        """長い名前が 1 つあるだけで、右の設定の全体が広がらないように。"""
        size = super().minimumSizeHint()
        return QtCore.QSize(min(size.width(), 12 * self.fontMetrics().height()), size.height())

    def showPopup(self) -> None:
        view = self.view()
        room = 2 * view.frameWidth() + view.verticalScrollBar().sizeHint().width()
        view.setMinimumWidth(min(view.sizeHintForColumn(0) + room, self.screen().availableSize().width() // 2))
        super().showPopup()

    def paintEvent(self, _event: QtGui.QPaintEvent) -> None:
        option = QtWidgets.QStyleOptionComboBox()
        self.initStyleOption(option)
        field = self.style().subControlRect(Style.CC_ComboBox, option, Style.SC_ComboBoxEditField, self)
        option.currentText = option.fontMetrics.elidedText(option.currentText, QtCore.Qt.ElideRight, field.width())
        painter = QtWidgets.QStylePainter(self)
        painter.drawComplexControl(Style.CC_ComboBox, option)
        painter.drawControl(Style.CE_ComboBoxLabel, option)


class NameLabel(QtWidgets.QLabel):
    """名前を 1 行で出す。入り切らないときは真ん中を「…」にして（後ろのほうが見分けに効く）、全部は吹き出しに出す。"""

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setTextFormat(QtCore.Qt.PlainText)

    def minimumSizeHint(self) -> QtCore.QSize:
        size = super().minimumSizeHint()
        return QtCore.QSize(min(size.width(), 6 * self.fontMetrics().height()), size.height())

    def shown_text(self) -> str:
        return self.fontMetrics().elidedText(self.text(), QtCore.Qt.ElideMiddle, self.contentsRect().width())

    def paintEvent(self, _event: QtGui.QPaintEvent) -> None:
        painter = QtWidgets.QStylePainter(self)
        self.style().drawItemText(
            painter,
            self.contentsRect(),
            int(self.alignment()),
            self.palette(),
            self.isEnabled(),
            self.shown_text(),
            self.foregroundRole(),
        )

    def event(self, event: QtCore.QEvent) -> bool:
        if event.type() == QtCore.QEvent.ToolTip:
            hidden = self.shown_text() != self.text()
            QtWidgets.QToolTip.showText(event.globalPos(), tip(self.text()) if hidden else "", self)
            return True
        return super().event(event)
