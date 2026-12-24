"""いくつもの窓で使う部品（app/ui/widgets.py）: 長い名前でも、どれのことか分かるように出す。"""

import unittest
from unittest import mock

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.ui import widgets
from app.ui.widgets import (
    CheckColumn,
    ChoiceBox,
    ListBox,
    NameLabel,
    RadioChoice,
    TextTable,
    TickBox,
    button_row,
    main_button,
)
from tests.test_main_window_fixtures import UiTestCase

LONG = "複合機（本社 3 階 総務部 カラー 両面 ホチキス止め 用）2 号機"
Style = QtWidgets.QStyle


class WidgetTestCase(UiTestCase):
    def setUp(self):
        super().setUp()
        self.dress()

    def put(self, widget: QtWidgets.QWidget, width: int, height: int):
        """窓の中に置いて、出す。"""
        window = QtWidgets.QWidget()
        self.addCleanup(self.discard, window)
        window.resize(width + 40, height + 40)
        widget.setParent(window)
        widget.setGeometry(20, 20, width, height)
        window.show()
        self.process_events()
        return widget

    def hint(self, widget: QtWidgets.QWidget, where: QtCore.QPoint) -> str:
        """そこにマウスを置いたときに出る吹き出し。"""
        shown: list[str] = []
        with mock.patch.object(
            widgets.QtWidgets.QToolTip, "showText", lambda _where, text, _widget: shown.append(text)
        ):
            event = QtGui.QHelpEvent(QtCore.QEvent.ToolTip, where, widget.mapToGlobal(where))
            QtWidgets.QApplication.sendEvent(widget, event)
        return shown.pop()

    @staticmethod
    def dark(image: QtGui.QImage) -> set[tuple[int, int]]:
        """字の描かれている点。"""
        gray = image.convertToFormat(QtGui.QImage.Format_Grayscale8)
        bits, step = bytes(gray.constBits()), gray.bytesPerLine()
        return {(x, y) for y in range(gray.height()) for x in range(gray.width()) if bits[y * step + x] < 128}


class TipTest(unittest.TestCase):
    def test_a_name_is_shown_as_it_is(self):
        """「<重要>見積.pdf」のような名前から、かっこの中が消えない。改行は残り、空なら出さない。"""
        shown = widgets.tip("<重要>見積 & 控え.pdf\n2 行目")
        self.assertTrue(QtGui.Qt.mightBeRichText(shown), "ただの文字だと、長い文が画面の外まで伸びる")
        plain = QtGui.QTextDocumentFragment.fromHtml(shown).toPlainText()
        self.assertEqual(plain, "<重要>見積 & 控え.pdf\n2 行目")
        self.assertEqual(widgets.tip(""), "")


class ButtonsTest(WidgetTestCase):
    def test_the_main_button_keeps_its_color(self):
        """[全解除] を押しただけで、[OK] から色が抜けて [全解除] に付くと、次に押すものを間違える。"""
        main, other = QtWidgets.QPushButton("OK"), QtWidgets.QPushButton("全解除")
        window = QtWidgets.QDialog()
        self.addCleanup(self.discard, window)
        window.setLayout(button_row(other, None, main))
        main_button(main)
        window.show()
        self.process_events()
        accent = main.palette().color(QtGui.QPalette.Highlight)
        spot = QtCore.QPoint(6, 6)

        def colored() -> list[bool]:
            return [button.grab().toImage().pixelColor(spot) == accent for button in (main, other)]

        self.assertEqual(colored(), [True, False])
        pressed = []
        main.clicked.connect(lambda: pressed.append("OK"))
        other.clicked.connect(lambda: pressed.append("全解除"))
        QtTest.QTest.keyClick(window, QtCore.Qt.Key_Return)
        QtTest.QTest.mouseClick(other, QtCore.Qt.LeftButton)
        self.assertEqual(colored(), [True, False])
        QtTest.QTest.keyClick(other, QtCore.Qt.Key_Return)
        self.assertEqual(pressed, ["OK", "全解除", "全解除"], "Enter は、いまいるボタンを押す（Windows の習慣）")

    def test_the_gaps_are_the_same_as_those_of_qt(self):
        """同じ窓の中で、[全選択] [全解除] の間隔と、[OK] [キャンセル] の間隔が違うと、ずれて見える。"""
        roles = QtWidgets.QDialogButtonBox
        window = QtWidgets.QWidget()
        rows = QtWidgets.QVBoxLayout(window)
        pair = QtWidgets.QPushButton("全選択"), QtWidgets.QPushButton("全解除")
        rows.addLayout(button_row(*pair, None))
        box = roles(roles.Ok | roles.Cancel)
        rows.addWidget(box)
        self.put(window, 500, 120)
        gaps = []
        for left, right in (pair, (box.button(roles.Ok), box.button(roles.Cancel))):
            gaps.append(right.mapTo(window, QtCore.QPoint()).x() - left.mapTo(window, left.rect().topRight()).x())
        self.assertEqual(gaps[0], gaps[1])


class FramedWordsTest(WidgetTestCase):
    def test_a_box_is_framed_only_when_the_tab_key_was_used(self):
        """Tab で設定を進む人が、いまどこにいるのか分からない（ボタンや欄は、枠の色が変わる）。"""
        accent = self.app.palette().color(QtGui.QPalette.Highlight)
        for kind in (TickBox, RadioChoice):
            with self.subTest(kind=kind.__name__):
                button, box = QtWidgets.QPushButton("前"), kind("自動回転")
                window = self.put(QtWidgets.QWidget(), 300, 100)
                rows = QtWidgets.QVBoxLayout(window)
                rows.addWidget(button)
                rows.addWidget(box)

                def frame(box=box) -> list[QtCore.QPoint]:
                    self.process_events()
                    image = box.grab().toImage()
                    points = [QtCore.QPoint(x, y) for x in range(18, image.width()) for y in range(image.height())]
                    return [point for point in points if image.pixelColor(point) == accent]

                box.setFocus(QtCore.Qt.MouseFocusReason)
                self.assertEqual(frame(), [], "マウスで押しただけの人には、何も付けない")
                button.setFocus()
                QtTest.QTest.keyClick(button, QtCore.Qt.Key_Tab)
                self.assertTrue(box.hasFocus())
                around = QtGui.QPolygon(frame()).boundingRect()
                words = box.fontMetrics().horizontalAdvance(box.text())
                self.assertEqual((around.top(), around.bottom()), (0, box.height() - 1))
                self.assertLess(around.left(), 24, "字の左")
                self.assertGreater(around.right(), 24 + words, "字の右")
                QtTest.QTest.keyClick(box, QtCore.Qt.Key_Backtab)
                self.assertTrue(button.hasFocus())
                self.assertEqual(frame(), [], "ほかへ移ったあと")


class KeyboardMarkTest(WidgetTestCase):
    """矢印キーは、行を選ばずに位置だけを動かすことがある。見えないと、Space で、どの行の印が変わるのか分からない。"""

    def setUp(self):
        super().setUp()
        rows, table = ListBox(), TextTable(100, 100)
        rows.addItems(list("ABCD"))
        rows.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        table.setRowCount(4)
        for row in range(4):
            table.setItem(row, 0, QtWidgets.QTableWidgetItem("ABCD"[row]))
        self.views = (rows, table)

    def framed(self, view: QtWidgets.QAbstractItemView) -> list[int]:
        """枠の付いている行。"""
        self.process_events()
        accent = self.app.palette().color(QtGui.QPalette.Highlight)
        image = view.viewport().grab().toImage()
        cells = [view.visualRect(view.model().index(row, 0)) for row in range(4)]
        return [row for row, cell in enumerate(cells) if image.pixelColor(cell.center().x(), cell.top()) == accent]

    def test_the_place_is_framed_only_while_the_keyboard_is_used(self):
        for view in self.views:
            with self.subTest(view=type(view).__name__):
                self.put(view, 300, 200)
                view.setFocus(QtCore.Qt.MouseFocusReason)
                self.assertEqual(self.framed(view), [])
                for key, row in ((QtCore.Qt.Key_Down, 1), (QtCore.Qt.Key_Down, 2), (QtCore.Qt.Key_PageDown, 3)):
                    view.leave_keyboard()  # どのキーも、それだけで枠を出す。
                    view.setCurrentIndex(view.model().index(row - 1, 0))
                    QtTest.QTest.keyClick(view, key)
                    self.assertEqual(self.framed(view), [row])
                where = view.visualRect(view.model().index(1, 0)).center()
                QtTest.QTest.mouseClick(view.viewport(), QtCore.Qt.LeftButton, QtCore.Qt.NoModifier, where)
                self.assertEqual(self.framed(view), [], "マウスで押した行には、枠を付けない")

    def test_coming_with_the_tab_key_shows_the_place(self):
        """窓が開いただけのときは、付けない（Qt は、どちらも「Tab で来た」と言う）。"""
        for view in self.views:
            with self.subTest(view=type(view).__name__):
                window = QtWidgets.QDialog()
                self.addCleanup(self.discard, window)
                button = QtWidgets.QPushButton("閉じる")
                rows = QtWidgets.QVBoxLayout(window)
                rows.addWidget(view)
                rows.addWidget(button)
                window.resize(300, 300)
                view.setFocus()  # 開く前に決めておくと、Qt は、開いたときに「Tab で来た」と言う。
                window.show()
                self.process_events()
                self.assertTrue(view.hasFocus())
                self.assertEqual(self.framed(view), [])
                QtTest.QTest.keyClick(view, QtCore.Qt.Key_Backtab)
                view.setCurrentIndex(view.model().index(2, 0))
                button.setFocus()
                QtTest.QTest.keyClick(button, QtCore.Qt.Key_Tab)
                self.assertTrue(view.hasFocus())
                self.assertEqual(self.framed(view), [2])

    def test_the_tab_key_goes_on_to_the_next_part(self):
        """表の既定では、Tab が升目を巡るだけで、キーボードの人は、窓のボタンへ、いつまでも着かない。"""
        for view in self.views:
            with self.subTest(view=type(view).__name__):
                window, button = QtWidgets.QDialog(), QtWidgets.QPushButton("閉じる")
                self.addCleanup(self.discard, window)
                rows = QtWidgets.QVBoxLayout(window)
                rows.addWidget(view)
                rows.addWidget(button)
                window.show()
                view.setFocus()
                QtTest.QTest.keyClick(view, QtCore.Qt.Key_Tab)
                self.assertIs(window.focusWidget(), button)


class ListBoxTest(WidgetTestCase):
    def test_both_ends_of_a_long_name_stay_readable(self):
        """似た名前のプリンターは、後ろの番号で見分ける。端で切れても、「…」で終わっても、どちらか分からない。"""
        rows = ListBox()
        rows.addItems([LONG, "複合機"])
        self.put(rows, 220, 200)
        self.assertEqual(rows.textElideMode(), QtCore.Qt.ElideMiddle)
        # 行が文字の幅まで広がると、Qt は「入り切っている」と思い、「…」にせず、一覧の端で切り落とす。
        places = [rows.visualItemRect(rows.item(row)) for row in range(2)]
        self.assertEqual({place.width() for place in places}, {rows.viewport().width()})
        self.assertFalse(rows.horizontalScrollBar().isVisible())
        self.assertLess(max(x for x, _y in self.dark(rows.viewport().grab(places[0]).toImage())), 210)
        self.assertEqual(self.hint(rows.viewport(), places[0].center()), widgets.tip(LONG))
        self.assertEqual(self.hint(rows.viewport(), places[1].center()), "", "読めている名前には、出さない")

    def test_the_rows_do_not_lie_on_top_of_each_other(self):
        """中身を入れてから窓に置くと、見た目があとから当たり、名前が重なって読めなかった。"""
        window = QtWidgets.QDialog()
        self.addCleanup(self.discard, window)
        rows = ListBox()
        rows.addItems(["複合機", "伝票プリンター", "カラー機", "倉庫"])
        QtWidgets.QVBoxLayout(window).addWidget(rows)
        rows.setCurrentRow(2)
        window.show()
        self.process_events()
        places = [rows.visualItemRect(rows.item(row)) for row in range(4)]
        for upper, lower in zip(places, places[1:]):
            self.assertGreaterEqual(upper.height(), 22)
            self.assertEqual(lower.top(), upper.bottom() + 1)


class ChoiceBoxTest(WidgetTestCase):
    def setUp(self):
        super().setUp()
        self.box = ChoiceBox()
        self.box.addItems(["A4", LONG])

    def painted(self) -> QtGui.QImage:
        return self.box.grab().toImage()

    def test_a_name_that_is_too_long_ends_in_dots(self):
        """途中で切れただけだと、そういう名前なのか、続きがあるのか、分からない。

        字の無いパソコンでは、どの字も同じ四角になる。幅を 1 点ずつ変えて、半端な四角が出ないことまで見る。
        """
        self.put(self.box, 160, 30)
        self.box.setCurrentIndex(1)
        option = QtWidgets.QStyleOptionComboBox()
        for width in range(150, 166):
            with self.subTest(width=width):
                self.box.resize(width, 30)
                self.box.setItemText(1, LONG)
                drawn = self.painted()
                self.box.initStyleOption(option)
                field = self.box.style().subControlRect(Style.CC_ComboBox, option, Style.SC_ComboBoxEditField, self.box)
                shown = self.box.fontMetrics().elidedText(LONG, QtCore.Qt.ElideRight, field.width())
                self.assertTrue(shown.endswith("…"))
                self.box.setItemText(1, shown)
                self.assertEqual(drawn, self.painted(), "「…」で終わる、短くした名前と同じ絵になる")

    def test_a_long_name_does_not_ask_for_a_wide_window(self):
        """長い名前のプリンターが 1 台あるだけで、設定の欄が広がり、一覧が狭くなる。"""
        self.assertGreater(self.box.sizeHint().width(), 300)
        self.assertLess(self.box.minimumSizeHint().width(), 220)
        short = ChoiceBox()
        short.addItem("A4")
        self.assertEqual(short.minimumSizeHint(), QtWidgets.QComboBox.minimumSizeHint(short))

    def test_the_open_list_shows_the_whole_name(self):
        """欄では短くしても、選ぶときには、全部読めないと違うものを選ぶ。"""
        self.box.setItemText(1, LONG[:20])
        self.put(self.box, 120, 30)
        self.box.showPopup()
        self.addCleanup(self.box.hidePopup)
        self.process_events()
        view = self.box.view()
        self.assertGreater(view.sizeHintForColumn(0), 200)
        self.assertGreaterEqual(view.viewport().width(), view.sizeHintForColumn(0))


class NameLabelTest(WidgetTestCase):
    def setUp(self):
        super().setUp()
        self.label = self.put(NameLabel(), 200, 24)

    def hover(self) -> str:
        return self.hint(self.label, QtCore.QPoint(5, 5))

    def test_both_ends_of_a_long_name_stay_readable(self):
        """似た名前のプリンターは、後ろの番号で見分ける。前だけ出しても、どちらか分からない。"""
        self.label.setText(LONG)
        shown = self.label.shown_text()
        self.assertIn("…", shown)
        self.assertTrue(LONG.startswith(shown.split("…")[0]) and LONG.endswith(shown.split("…")[1]))
        self.assertGreater(min(map(len, shown.split("…"))), 2)
        self.assertLessEqual(self.label.fontMetrics().horizontalAdvance(shown), 200)
        self.assertEqual(self.hover(), widgets.tip(LONG))

    def test_a_short_name_is_left_alone(self):
        """読めているものに、同じ文の吹き出しを出さない。"""
        self.label.setText("複合機")
        self.assertEqual(self.label.shown_text(), "複合機")
        self.assertEqual(self.hover(), "")

    def test_what_is_drawn_is_the_short_form(self):
        """右端で字が半分に切れて見えないように。"""
        self.label.setText(LONG)
        cut = self.label.grab().toImage()
        self.label.setText(self.label.shown_text())
        self.assertEqual(self.label.grab().toImage(), cut)

    def test_the_signs_in_a_name_are_not_taken_for_formatting(self):
        """「<b>太字</b>」という名前なら、そのまま出す。書式だと思うと、いる幅を短く見積もり、「…」で切れる。"""
        name = "<b>太字</b>"
        self.label.setText(name)
        self.assertGreaterEqual(self.label.sizeHint().width(), self.label.fontMetrics().horizontalAdvance(name))

    def test_a_long_name_does_not_ask_for_a_wide_window(self):
        self.label.setText(LONG)
        self.assertLess(self.label.minimumSizeHint().width(), 120)


class TextTableTest(WidgetTestCase):
    def table(self) -> TextTable:
        table = TextTable(QtWidgets.QHeaderView.Stretch, 90, None)
        table.setRowCount(2)
        table.setItem(0, 0, QtWidgets.QTableWidgetItem("短い"))
        table.setItem(1, 0, QtWidgets.QTableWidgetItem("長い文。" * 40))
        for row in range(2):
            check = QtWidgets.QTableWidgetItem()
            check.setCheckState(QtCore.Qt.Unchecked)
            table.setItem(row, 2, check)
        table.setHorizontalHeaderLabels(["ファイル", "結果", "縦と横を入れ替える"])
        table.setItemDelegateForColumn(2, CheckColumn(table))
        return self.put(table, 420, 260)

    def drawn(self, table: TextTable) -> set[tuple[int, int]]:
        """長い文の升目に、描かれているもの（升目の線は除く）。"""
        cell = table.visualRect(table.model().index(1, 0)).adjusted(0, 0, -2, -2)
        return self.dark(table.viewport().grab(cell).toImage())

    def test_a_long_reason_can_be_read_to_the_end(self):
        """失敗の理由が途中で「…」になると、どう直せばよいのかが、いちばん知りたいところで切れる。

        行の高さは、幅を変えるたびに Qt が数える。数え違えるのは、最後の行にちょうど 1、2 字がはみ出す幅だけ。
        """
        table = self.table()
        self.assertGreater(table.rowHeight(1), 60)
        for width in range(400, 420, 3):
            with self.subTest(width=width):
                table.verticalHeader().setSectionResizeMode(QtWidgets.QHeaderView.ResizeToContents)
                table.resize(width, 260)
                self.process_events()
                self.assertGreater(table.rowHeight(1), 60)
                self.assertLess(table.rowHeight(0), 40, "短い行まで、つられて高くならない")
                shown = len(self.drawn(table))
                table.verticalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Fixed)
                table.resize(width, 700)
                table.setRowHeight(1, 600)
                self.process_events()
                self.assertEqual(len(self.drawn(table)), shown, "行をいくら高くしても、出てくる文は増えない")

    def test_the_words_do_not_touch_the_lines(self):
        """何行にもなる文が、上と下の線に付いていると、どこまでが 1 件なのか分かりにくい。"""
        table = self.table()
        height = table.rowHeight(1)
        self.assertEqual([y for _x, y in self.drawn(table) if y < 3 or y > height - 5], [])

    def test_a_name_that_cannot_be_broken_can_be_read_in_the_tip(self):
        """「2026_12_estimate_final.pdf」のように切れ目の無い名前は、折り返せず、「…」で終わる。"""
        table = self.table()
        name = "2026_12_estimate_final_checked_by_sales" * 2 + ".pdf"
        table.setItem(0, 0, QtWidgets.QTableWidgetItem(name))
        self.process_events()
        cells = [table.visualRect(table.model().index(row, 0)).center() for row in range(2)]
        self.assertEqual(self.hint(table.viewport(), cells[0]), widgets.tip(name))
        self.assertEqual(self.hint(table.viewport(), cells[1]), "", "折り返して全部読めるものには、出さない")

    def test_the_columns_fill_the_window(self):
        table = self.table()
        self.assertEqual(table.columnWidth(1), 90)
        self.assertEqual(sum(map(table.columnWidth, range(3))), table.viewport().width())
        self.assertFalse(table.verticalHeader().isVisible(), "行の番号に、意味は無い")

    def test_the_box_can_be_clicked_where_it_is_drawn(self):
        """真ん中に描いた四角を押しても、左端でしか効かなければ、壊れて見える。"""
        table = self.table()
        index = table.model().index(0, 2)
        cell = table.visualRect(index)
        QtTest.QTest.mouseClick(table.viewport(), QtCore.Qt.LeftButton, QtCore.Qt.NoModifier, cell.center())
        self.assertEqual(table.item(0, 2).checkState(), QtCore.Qt.Checked)
        option = QtWidgets.QStyleOptionViewItem()
        table.initViewItemOption(option)
        option.rect = cell
        table.itemDelegateForColumn(2).initStyleOption(option, index)
        box = table.style().subElementRect(Style.SE_ItemViewItemCheckIndicator, option, table)
        self.assertLessEqual(abs(box.center().x() - cell.center().x()), 1)


if __name__ == "__main__":
    unittest.main()
