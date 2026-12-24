"""ファイルの一覧（app/ui/file_list_view.py）: 何が並び、どう見え、クリックとキーで何が起きるか。"""

import itertools
import os
import subprocess
import sys
import unittest

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.app_context import AppContext
from app.i18n import set_language, t
from app.model.print_job import JobStatus
from app.ui import file_list_view, theme
from app.ui.file_list_view import (
    CHECK,
    KIND,
    LABEL,
    NAME,
    PAGES,
    PLACE,
    PRINTER,
    SHEETS,
    STATUS,
    FileListView,
    JobTableModel,
)
from tests.support import wait_until
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, No, UiTestCase, Yes, drop, file_urls

Key = QtCore.Qt.Key
Alt = QtCore.Qt.AltModifier
Ctrl = QtCore.Qt.ControlModifier
NoKey = QtCore.Qt.NoModifier
Left = QtCore.Qt.LeftButton


class FileListTestCase(UiTestCase):
    FILES = ("C:/書類/a.pdf", "C:/書類/b.docx", "C:/書類/c.xlsx", "C:/書類/d.pptx")

    def setUp(self):
        super().setUp()
        self.manager.add_files(list(self.FILES))
        self.view = FileListView(self.manager)
        self.addCleanup(self.discard, self.view)
        self.view.resize(1200, 400)
        self.view.show()
        self.process_events()

    def cell(self, file_name: str, column: int, role=QtCore.Qt.DisplayRole):
        return self.view.model().index(self.file_names().index(file_name), column).data(role)

    def tip(self, file_name: str, column: int) -> str | None:
        """吹き出しを、目に見える文にして返す。出ないなら None。"""
        shown = self.cell(file_name, column, QtCore.Qt.ToolTipRole)
        if shown is None:
            return None
        self.assertTrue(QtGui.Qt.mightBeRichText(shown), "ただの文字だと、長い文が画面の外まで伸びる")
        return QtGui.QTextDocumentFragment.fromHtml(shown).toPlainText()

    @staticmethod
    def near(one: QtGui.QColor, other: QtGui.QColor) -> bool:
        """同じ色に見えるか（透けているところは、違う色）。"""
        return one.alpha() > 128 and all(abs(a - b) < 40 for a, b in zip(one.getRgb()[:3], other.getRgb()[:3]))

    def where(self, file_name: str, column: int = NAME) -> QtCore.QPoint:
        index = self.view.model().index(self.file_names().index(file_name), column)
        self.view.scrollTo(index)
        return self.view.visualRect(index).center()

    def click(self, file_name: str, column: int = NAME) -> None:
        QtTest.QTest.mouseClick(self.view.viewport(), Left, NoKey, self.where(file_name, column))

    def select(self, *file_names: str) -> None:
        self.view.clearSelection()
        for name in file_names:
            self.click(name)

    def selected(self) -> list[str]:
        return sorted(job.file_name for job in self.view.selected_jobs())

    def ticked(self) -> list[str]:
        return [job.file_name for job in self.manager.jobs() if job.enabled]

    def press(self, key, modifiers=NoKey) -> None:
        QtTest.QTest.keyClick(self.view, key, modifiers)
        self.process_events()


class WhatTheTableShowsTest(FileListTestCase):
    def test_each_row_shows_the_file_and_where_it_will_be_printed(self):
        """印刷する前に、名前・種類・プリンターを目で確かめる場所。違うものが出ると、確かめようがない。"""
        self.manager.set_job_printer(self.job("b.docx").id, SLIPS)
        rows = [[self.cell(name, column) for column in range(NAME, STATUS + 1)] for name in self.file_names()]
        self.assertEqual([row[0] for row in rows], ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])
        self.assertEqual([row[1] for row in rows], [r"C:\書類"] * 4)
        self.assertEqual([row[2] for row in rows], ["PDF", "Word", "Excel", "PowerPoint"])
        self.assertEqual([row[3] for row in rows], ["PDF資料", "Word文書", "Excel表", "PowerPoint資料"])
        self.assertEqual([row[4] for row in rows], ["", "", "全シート", ""])
        self.assertEqual([row[6] for row in rows], [DEFAULT, SLIPS, DEFAULT, DEFAULT])
        self.assertEqual([row[7] for row in rows], ["待機"] * 4)

    def test_the_old_and_macro_formats_are_the_same_kinds(self):
        """取引先から届く .doc や .xls が「不明」と出ると、印刷できないファイルに見える。"""
        names = ("e.DOC", "f.xls", "g.xlsm", "h.ppt")
        self.manager.add_files([f"C:/書類/{name}" for name in names])
        self.assertEqual([self.cell(name, KIND) for name in names], ["Word", "Excel", "Excel", "PowerPoint"])
        labels = ["Word文書", "Excel表", "Excel表", "PowerPoint資料"]
        self.assertEqual([self.cell(name, LABEL) for name in names], labels)

    def test_a_file_without_a_printer_says_automatic(self):
        """空欄だと、出し先が決まっていないように見える。"""
        self.manager.set_job_printer(self.job("a.pdf").id, "")
        self.assertEqual(self.cell("a.pdf", PRINTER), "自動")

    def test_the_page_count_goes_from_counting_to_the_number_or_a_dash(self):
        """「数えている途中」と「数えられなかった」を同じに見せない。"""
        worker = self.manager._page_count_worker
        self.assertEqual(self.cell("a.pdf", PAGES), "...")
        worker.page_count_ready.emit(self.job("a.pdf").id, 12, 1)
        worker.page_count_failed.emit(self.job("b.docx").id, 1)
        self.assertEqual(self.cell("a.pdf", PAGES), "12")
        self.assertEqual(self.cell("b.docx", PAGES), "-")

    def test_chosen_sheets_are_listed_and_a_long_list_is_shortened(self):
        """何枚も選んだときに、表が横に伸びて他の列が見えなくならない。全部は吹き出しで読める。"""
        self.manager.set_job_sheets(self.job("c.xlsx").id, ["売上", "仕入"])
        self.assertEqual(self.cell("c.xlsx", SHEETS), "売上, 仕入")
        names = [f"{month}月の売上" for month in range(1, 13)]
        self.manager.set_job_sheets(self.job("c.xlsx").id, names)
        self.assertEqual(self.cell("c.xlsx", SHEETS), "1月の売上, 2月の売上, 3月の...")
        self.assertEqual(self.tip("c.xlsx", SHEETS), "\n".join(names))

    def test_what_a_narrow_column_hides_can_be_read_in_the_tip(self):
        """場所の列に出るのは、フォルダーだけ。同じ名前のファイルや、似た名前のプリンターを、見分けられる。"""
        self.assertEqual(self.tip("a.pdf", NAME), r"C:\書類\a.pdf")
        self.assertEqual(self.tip("a.pdf", PLACE), r"C:\書類\a.pdf")
        self.assertEqual(self.tip("a.pdf", PRINTER), DEFAULT)
        self.assertIsNone(self.tip("a.pdf", KIND))
        self.manager.set_job_printer(self.job("a.pdf").id, "")
        self.assertIsNone(self.tip("a.pdf", PRINTER), "「自動」としか言えないなら、出さない")

    def test_the_label_column_is_out_of_the_way(self):
        """「Word」の隣にもう一度「Word文書」と並べても、場所を取るだけ。"""
        shown = [column for column in range(9) if not self.view.isColumnHidden(column)]
        self.assertEqual(shown, [CHECK, NAME, PLACE, KIND, SHEETS, PAGES, PRINTER, STATUS])

    def test_the_status_says_what_happened(self):
        """失敗だけは、理由まで一覧に出す。色と印でも見分けがつく。"""
        job = self.job("a.pdf")
        texts, colors = {}, set()
        for status in JobStatus:
            self.manager.set_job_status(job.id, status, "")
            texts[status] = self.cell("a.pdf", STATUS)
            colors.add(self.cell("a.pdf", STATUS, QtCore.Qt.ForegroundRole).name())
            self.assertFalse(self.cell("a.pdf", STATUS, QtCore.Qt.DecorationRole).isNull())
        self.assertEqual(list(texts.values()), ["待機", "印刷中", "完了", "失敗", "キャンセル", "スキップ"])
        self.assertEqual(len(colors), 5, "キャンセルとスキップだけが同じ色")
        self.manager.set_job_status(job.id, JobStatus.FAILED, "ファイルが見つかりません。C:/a.pdf")
        self.assertEqual(self.cell("a.pdf", STATUS), "失敗: ファイルが見つかりません。")
        self.assertEqual(self.tip("a.pdf", STATUS), "ファイルが見つかりません。C:/a.pdf")
        self.assertIsNone(self.tip("b.docx", STATUS))

    def test_the_marks_differ_in_shape_and_follow_the_theme(self):
        """色の見分けにくい人にも分かるように、印の形も変える。暗い画面に替えたら、色も明るいほうになる。"""
        self.addCleanup(self.app.setPalette, QtGui.QPalette(self.app.palette()))
        shapes, colors = set(), set()
        for window in ("white", "black"):
            self.app.setPalette(QtGui.QPalette(QtGui.QColor(window)))
            for status in (
                JobStatus.WAITING,
                JobStatus.PRINTING,
                JobStatus.SUCCESS,
                JobStatus.FAILED,
                JobStatus.SKIPPED,
            ):
                self.manager.set_job_status(self.job("a.pdf").id, status, "")
                image = self.cell("a.pdf", STATUS, QtCore.Qt.DecorationRole).pixmap(14, 14).toImage()
                ink = self.cell("a.pdf", STATUS, QtCore.Qt.ForegroundRole)
                self.assertEqual(ink, theme.status_color(status))
                points = [self.near(image.pixelColor(x, y), ink) for x in range(14) for y in range(14)]
                self.assertTrue(any(points), "印の色は、いつも字と同じ")
                shapes.add(tuple(points))
                colors.add((status, ink.name()))
        self.assertEqual(len(colors), 10)
        self.assertGreaterEqual(len(shapes), 5)

    def test_the_headers_follow_the_language(self):
        """見出しだけ前の言葉で残らない。"""
        model = self.view.model()
        before = [model.headerData(column, QtCore.Qt.Horizontal) for column in range(model.columnCount())]
        self.assertEqual(before[:5], ["印刷", "ファイル名", "場所", "種類", "ラベル"])
        self.assertEqual(before[5:], ["シート", "ページ数", "プリンター", "状態"])
        set_language("en")
        self.view.retranslate()
        self.process_events()
        after = [model.headerData(column, QtCore.Qt.Horizontal) for column in range(model.columnCount())]
        self.assertFalse(set(before) & set(after))
        self.assertEqual(self.cell("a.pdf", STATUS), "Waiting")
        self.assertIsNone(model.headerData(0, QtCore.Qt.Vertical))

    def test_the_icon_of_a_kind_of_file_is_looked_up_once(self):
        """共有フォルダーの何百件もの絵を Windows に 1 件ずつ聞くと、一覧を動かすたびに固まる。"""
        asked = []

        class Provider:
            def icon(self, info):
                asked.append(info.fileName())
                image = QtGui.QPixmap(16, 16)
                image.fill(QtCore.Qt.red)
                return QtGui.QIcon() if info.suffix() == "docx" else QtGui.QIcon(image)

        self.patch(file_list_view.QtWidgets, "QFileIconProvider", Provider)
        self.manager.add_files(["C:/書類/e.pdf", "C:/書類/f.PDF"])
        model = JobTableModel(self.manager)
        icons = [model.index(row, NAME).data(QtCore.Qt.DecorationRole) for row in range(6)]
        self.assertEqual(self.file_names()[4:], ["e.pdf", "f.PDF"])
        self.assertEqual(asked, ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])
        self.assertIsNone(icons[1], "絵が無い種類は、空のまま")
        self.assertEqual(len({icons[row].cacheKey() for row in (0, 4, 5)}), 1)

    def test_an_invalid_place_in_the_table_is_empty(self):
        """行の無いところを聞かれても落ちない（Qt は、行が消えた直後にも聞いてくる）。"""
        model = self.view.model()
        nowhere = QtCore.QModelIndex()
        self.assertIsNone(model.data(nowhere))
        self.assertFalse(model.setData(nowhere, QtCore.Qt.Checked, QtCore.Qt.CheckStateRole))
        self.assertFalse(model.setData(model.index(0, NAME), "別の名前", QtCore.Qt.EditRole))
        self.assertEqual(model.flags(nowhere), QtCore.Qt.ItemIsDropEnabled)


class SelectingAndTickingTest(FileListTestCase):
    def test_clicking_rows_adds_them_to_the_selection_and_clicking_again_removes_them(self):
        """マウスだけで何行でも選べる（使い方にもそう書いてある）。"""
        self.select("a.pdf", "c.xlsx")
        self.assertEqual(self.selected(), ["a.pdf", "c.xlsx"])
        self.click("a.pdf")
        self.assertEqual(self.selected(), ["c.xlsx"])

    def test_clicking_the_box_ticks_and_unticks_that_file(self):
        """印刷しないものを外す、いちばん多い操作。1 回押したら 1 回だけ切り替わる。"""
        self.click("b.docx", CHECK)
        self.assertEqual(self.ticked(), ["a.pdf", "c.xlsx", "d.pptx"])
        self.assertEqual(self.cell("b.docx", CHECK, QtCore.Qt.CheckStateRole), QtCore.Qt.Unchecked)
        self.assertEqual(self.selected(), ["b.docx"])
        self.click("b.docx", CHECK)
        self.assertEqual(self.ticked(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])

    def test_clicking_the_box_of_a_selected_row_changes_the_whole_selection(self):
        """選んでおいてまとめて外す。選んでいない行は変わらない。"""
        self.select("a.pdf", "b.docx", "c.xlsx")
        self.click("b.docx", CHECK)
        self.assertEqual(self.ticked(), ["d.pptx"])

    def test_clicking_the_box_of_another_row_leaves_the_selection_out_of_it(self):
        """選んでいない行の印を押したのに、選んである行の印まで外れない。"""
        self.select("a.pdf", "b.docx")
        self.click("d.pptx", CHECK)
        self.assertEqual(self.ticked(), ["a.pdf", "b.docx", "c.xlsx"])

    def test_a_hand_that_slips_on_the_box_selects_no_other_rows(self):
        """印を押した手が、離す前に少し滑っただけで、前に押した行からそこまでが全部選ばれ、次の操作が全部に効く。"""
        self.click("a.pdf")
        self.drag("d.pptx", CHECK, to="b.docx")
        self.assertEqual((self.selected(), self.ticked()), (["d.pptx"], ["a.pdf", "b.docx", "c.xlsx"]))
        # 印を押したあとも、名前の上を引っ張れば、これまでどおり、まとめて選べる。
        self.view.setDragEnabled(False)
        self.view.clearSelection()
        self.drag("a.pdf", NAME, to="c.xlsx")
        self.assertEqual(self.selected(), ["a.pdf", "b.docx", "c.xlsx"])

    def drag(self, file_name: str, column: int, to: str) -> None:
        view, start, end = self.view.viewport(), self.where(file_name, column), self.where(to, column)
        QtTest.QTest.mousePress(view, Left, NoKey, start)
        for place in (start + QtCore.QPoint(0, 3 if end.y() > start.y() else -3), end):
            where = QtCore.QPointF(place)
            kind, none = QtCore.QEvent.MouseMove, QtCore.Qt.NoButton
            self.app.sendEvent(view, QtGui.QMouseEvent(kind, where, view.mapToGlobal(where), none, Left, NoKey))
            self.process_events()
        QtTest.QTest.mouseRelease(view, Left, NoKey, end)

    def test_the_space_key_ticks_the_selection_together(self):
        """1 つでも外れていれば全部入れ、全部入っていれば全部外す。"""
        self.manager.set_job_enabled(self.job("a.pdf").id, False)
        self.select("a.pdf", "b.docx")
        self.press(Key.Key_Space)
        self.assertEqual(self.ticked(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])
        self.select("a.pdf", "b.docx")
        self.press(Key.Key_Space)
        self.assertEqual(self.ticked(), ["c.xlsx", "d.pptx"])

    def test_the_box_can_be_set_through_the_table_itself(self):
        """Qt や画面の読み上げソフトは、押す代わりに値を渡してくる。別の行の印を変えない。"""
        model = self.view.model()
        box = model.index(1, CHECK)
        self.assertTrue(model.flags(box) & QtCore.Qt.ItemIsUserCheckable)
        self.assertTrue(model.setData(box, QtCore.Qt.Unchecked, QtCore.Qt.CheckStateRole))
        self.assertEqual(self.ticked(), ["a.pdf", "c.xlsx", "d.pptx"])
        self.assertTrue(model.setData(box, QtCore.Qt.Checked, QtCore.Qt.CheckStateRole))
        self.assertEqual(self.ticked(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])

    def test_control_a_selects_everything(self):
        """何百件もまとめて扱うための操作。"""
        self.view.clearSelection()
        self.press(Key.Key_A, Ctrl)
        self.assertEqual(len(self.selected()), 4)

    def test_double_clicking_asks_for_a_printer_only_on_the_printer_column(self):
        """名前をダブルクリックしただけで、プリンター選びが開かない。"""
        asked = []
        self.view.printer_requested.connect(asked.append)
        for column in (NAME, PRINTER):
            QtTest.QTest.mouseClick(self.view.viewport(), Left, NoKey, self.where("b.docx", column))
            QtTest.QTest.mouseDClick(self.view.viewport(), Left, NoKey, self.where("b.docx", column))
        self.view.doubleClicked.emit(QtCore.QModelIndex())
        self.assertEqual(asked, [self.job("b.docx").id])

    def test_the_space_key_ticks_the_row_under_the_cursor_on_and_off(self):
        """矢印キーで動いて Space を押す人も、外した印を付け直せる。付けたつもりの 1 件が、印刷されずに残る。"""
        self.view.clearSelection()
        self.press(Key.Key_Down)
        cursor = self.view.currentIndex()
        self.assertEqual((cursor.column(), self.selected()), (CHECK, []))
        name = self.file_names()[cursor.row()]
        seen = []
        for _ in range(3):
            self.press(Key.Key_Space)
            seen.append(name in self.ticked())
        self.assertEqual(seen, [False, True, False])

    def test_the_space_key_ticks_the_framed_row_and_not_another_one(self):
        """枠で囲まれた行の印を外したつもりが、前に選んだ別の行が外れると、違うファイルが印刷されずに残る。"""
        self.click("a.pdf")
        for _ in range(2):
            self.press(Key.Key_Down)
        everything = self.ticked()
        for expected in (["a.pdf", "b.docx", "d.pptx"], everything):
            self.press(Key.Key_Space)
            self.assertEqual((self.ticked(), self.view.currentIndex().row()), (expected, 2))
        self.assertEqual(self.selected(), ["a.pdf"])

    def test_the_space_key_after_sorting_changes_every_selected_row(self):
        """並べ替えると、枠はどの行にも無い。いちばん下の 1 件だけが変わると、外したつもりのものが全部印刷される。"""
        self.view.clearSelection()
        self.press(Key.Key_Down)
        self.view.sortByColumn(NAME, QtCore.Qt.AscendingOrder)
        self.press(Key.Key_A, Ctrl)
        self.press(Key.Key_Space)
        self.assertEqual(self.ticked(), [])

    def test_the_space_key_after_the_mouse_changes_the_selected_rows(self):
        """マウスで選ぶのをやめた行にも、Qt の「いまの行」は残る。枠は出していないので、変わるのは選んである行だけ。"""
        self.select("a.pdf", "b.docx", "c.xlsx")
        self.click("c.xlsx")
        self.press(Key.Key_Space)
        self.assertEqual(self.ticked(), ["c.xlsx", "d.pptx"])

    def test_the_space_key_changes_nothing_that_is_not_marked(self):
        """選ぶのをやめても、Qt は最後に触った行を覚えている。色も枠も無いのに、その 1 件の印が外れて、印刷されない。"""
        self.select("a.pdf", "b.docx")
        self.view.clearSelection()
        self.press(Key.Key_Space)
        self.assertEqual((self.selected(), len(self.ticked())), ([], 4))

    def test_the_space_key_changes_nothing_that_is_out_of_sight(self):
        """長い一覧。まとめて付けた・外したあとの枠は先頭にある。もう 1 度押すと、見えない先頭の 1 件だけが変わる。"""
        self.manager.add_files([f"C:/書類/{number:03}.pdf" for number in range(36)])
        self.process_events()
        for _ in range(2):
            self.press(Key.Key_PageDown)
        self.press(Key.Key_A, Ctrl)
        for _ in range(2):
            self.press(Key.Key_Space)
            self.assertEqual(self.ticked(), [])
        # 選んだ行があれば、変わるのは、その行。
        self.press(Key.Key_Down)
        self.view.verticalScrollBar().setValue(20)
        self.click("030.pdf")
        self.press(Key.Key_Down)
        self.view.verticalScrollBar().setValue(0)
        self.press(Key.Key_Space)
        self.assertEqual(self.ticked(), ["030.pdf"])

    def test_holding_the_space_key_changes_the_tick_once(self):
        """少し長く押しただけで、付いたり外れたりを繰り返すと、離したときに、どちらで止まるか分からない。"""
        self.view.clearSelection()
        self.press(Key.Key_Down)
        self.press(Key.Key_Space)
        again = QtGui.QKeyEvent(QtCore.QEvent.KeyPress, Key.Key_Space, NoKey, " ", True)
        for _ in range(2):
            QtWidgets.QApplication.sendEvent(self.view, again)
            self.assertEqual(len(self.ticked()), 3)

    def test_unticking_one_file_after_another_leaves_the_ones_before_alone(self):
        """クリックは、選ぶ行を足す。前の行が混ざると「1 つでも外れていれば全部入れる」になり、外した印が、また付く。"""
        for name in ("a.pdf", "b.docx"):
            self.click(name)
            self.press(Key.Key_Space)
        self.assertEqual(self.ticked(), ["c.xlsx", "d.pptx"])

    def test_a_few_of_many_files_can_be_ticked(self):
        """全部外してから、要る分だけ付ける。選ばれたままだと、1 つ付けただけで全部がまた付き、全部が印刷される。"""
        everything = [job.id for job in self.manager.jobs()]
        down, space = (lambda: self.press(Key.Key_Down)), (lambda: self.press(Key.Key_Space))
        for (start, untick_all), (way, steps) in itertools.product(
            (("スペース", space), ("四角", lambda: self.click("a.pdf", CHECK))),
            (
                ("四角", (lambda: self.click("b.docx", CHECK), lambda: self.click("d.pptx", CHECK))),
                ("クリックとスペース", (lambda: self.click("b.docx"), space, lambda: self.click("d.pptx"), space)),
                ("矢印とスペース", (down, space, down, down, space)),
            ),
        ):
            with self.subTest(untick_all=start, tick=way):
                self.manager.set_jobs_enabled(everything, True)
                self.press(Key.Key_A, Ctrl)
                untick_all()
                self.assertEqual((self.selected(), self.ticked()), ([], []))
                for step in steps:
                    step()
                self.assertEqual(self.ticked(), ["b.docx", "d.pptx"])

    def test_the_tab_key_leaves_the_list(self):
        """升目を 1 つずつ巡るだけだと、キーボードの人は、部数にも［印刷開始］にも、いつまでも着かない。"""
        window, view, button = QtWidgets.QWidget(), FileListView(self.manager), QtWidgets.QPushButton("次")
        self.addCleanup(self.discard, window)
        layout = QtWidgets.QVBoxLayout(window)
        layout.addWidget(view)
        layout.addWidget(button)
        window.show()
        view.setFocus()
        QtTest.QTest.keyClick(view, Key.Key_Tab)
        self.assertIs(window.focusWidget(), button)

    def test_the_selection_survives_changes_to_the_list(self):
        """部数を変えたり、ファイルを足したりするたびに選択が消えると、何十件も選び直しになり、選び間違いが出る。"""
        for what, change in (
            ("部数など", self.manager.apply_settings_to_jobs),
            ("ルール", self.manager.apply_rules),
            ("並び順", lambda: self.manager.move_jobs_down([self.job("b.docx").id])),
            ("追加", lambda: self.manager.add_files(["C:/書類/e.pdf"])),
            ("ほかの行の削除", lambda: self.manager.remove_jobs([self.job("d.pptx").id])),
        ):
            with self.subTest(what):
                self.select("a.pdf", "b.docx")
                change()
                self.assertEqual(self.selected(), ["a.pdf", "b.docx"])
        self.manager.remove_jobs([self.job("a.pdf").id])
        self.assertEqual(self.selected(), ["b.docx"])

    def test_the_list_stays_where_it_is_when_a_box_further_down_is_clicked(self):
        """前に選んだ行まで一覧が戻ると、押し直した印が別のファイルに付き、そのファイルだけ、知らないうちに印刷されない。"""
        self.manager.add_files([f"C:/書類/{number:03}.pdf" for number in range(36)])
        self.process_events()
        self.select("a.pdf")
        self.view.verticalScrollBar().setValue(20)
        box = self.view.visualRect(self.view.model().index(25, CHECK)).center()
        for left in (39, 40):
            QtTest.QTest.mouseClick(self.view.viewport(), Left, NoKey, box)
            self.process_events()
            self.assertEqual((self.view.verticalScrollBar().value(), len(self.ticked())), (20, left))


class OrderTest(FileListTestCase):
    def test_alt_and_the_arrows_move_the_selection_and_keep_it_selected(self):
        """何段も動かすたびに選び直させない。"""
        self.select("c.xlsx", "d.pptx")
        self.press(Key.Key_Up, Alt)
        self.assertEqual(self.file_names(), ["a.pdf", "c.xlsx", "d.pptx", "b.docx"])
        self.assertEqual(self.selected(), ["c.xlsx", "d.pptx"])
        self.press(Key.Key_Up, Alt)
        self.assertEqual(self.file_names(), ["c.xlsx", "d.pptx", "a.pdf", "b.docx"])
        self.press(Key.Key_Down, Alt)
        self.assertEqual(self.file_names(), ["a.pdf", "c.xlsx", "d.pptx", "b.docx"])
        self.assertEqual(self.view.currentIndex().row(), 1)

    def test_a_row_stays_in_sight_while_it_is_moved(self):
        """何段も下げていくうちに見えなくなると、どこまで動いたのか分からない。"""
        self.manager.add_files([f"C:/書類/{number:03}.pdf" for number in range(36)])
        self.process_events()
        self.select("a.pdf")
        for _ in range(20):
            self.press(Key.Key_Down, Alt)
        row = self.view.visualRect(self.view.model().index(20, NAME))
        self.assertEqual(self.selected(), ["a.pdf"])
        self.assertTrue(self.view.viewport().rect().contains(row.center()))

    def test_moving_nothing_is_harmless(self):
        """何も選ばずに押しても、順番が変わらない。"""
        self.view.clearSelection()
        self.press(Key.Key_Up, Alt)
        self.view._restore_selection([])
        self.assertEqual(self.file_names(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])

    def test_the_view_knows_whether_the_selection_can_move(self):
        """いちばん上のものを「上へ」、いちばん下のものを「下へ」とは言えない。"""
        for names, expected in (
            ((), (False, False)),
            (("a.pdf",), (False, True)),
            (("b.docx",), (True, True)),
            (("d.pptx",), (True, False)),
            (("a.pdf", "b.docx"), (False, True)),
            (("c.xlsx", "d.pptx"), (True, False)),
            (("a.pdf", "b.docx", "c.xlsx", "d.pptx"), (False, False)),
        ):
            with self.subTest(selected=names):
                self.select(*names)
                self.assertEqual(self.view.can_move_selected(), expected)

    def test_clicking_a_header_sorts_and_clicking_again_reverses(self):
        """名前順に並べて印刷する。もう一度押すと逆順。"""
        header = self.view.horizontalHeader()
        orders = []
        for _ in range(2):
            x = header.sectionViewportPosition(NAME) + header.sectionSize(NAME) // 2
            QtTest.QTest.mouseClick(header.viewport(), Left, NoKey, QtCore.QPoint(x, header.height() // 2))
            orders.append(self.file_names())
        ascending = ["a.pdf", "b.docx", "c.xlsx", "d.pptx"]
        self.assertCountEqual(orders, [ascending, ascending[::-1]])

    def test_the_arrow_goes_when_the_sorted_column_changes(self):
        """ページ数を数え終える前に並べ替えると、数があとから届く。並んでいないのに矢印が残り、次に押すと逆順になる。"""
        header, job = self.view.horizontalHeader(), self.job("a.pdf")
        for column, change in (
            (PAGES, lambda: self.manager._on_page_count_ready(job.id, 12, job.page_count_revision)),
            (STATUS, lambda: self.manager.set_job_status(job.id, JobStatus.SUCCESS)),
            (STATUS, self.manager.reset_statuses),
            (CHECK, lambda: self.manager.set_job_enabled(job.id, False)),
            (CHECK, lambda: self.manager.set_jobs_enabled([job.id], True)),
        ):
            with self.subTest(column=column):
                self.view.sortByColumn(column, QtCore.Qt.AscendingOrder)
                self.assertEqual(header.sortIndicatorSection(), column)
                change()
                self.assertEqual(header.sortIndicatorSection(), -1)

    def test_the_arrow_is_there_only_while_the_order_is_true(self):
        """足したり動かしたりしたあとも矢印が残ると、「名前順のはず」と思って、違う順に印刷してしまう。"""
        header = self.view.horizontalHeader()
        self.assertEqual(header.sortIndicatorSection(), -1, "はじめは、足した順")
        for what, change, stays in (
            ("印を外す", lambda: self.manager.set_job_enabled(self.job("a.pdf").id, False), True),
            ("印刷が進む", lambda: self.manager.set_job_status(self.job("a.pdf").id, JobStatus.SUCCESS, ""), True),
            ("1 件を外す", lambda: self.manager.remove_jobs([self.job("b.docx").id]), True),
            ("動かす", lambda: self.manager.move_jobs_down([self.job("a.pdf").id]), False),
            ("足す", lambda: self.manager.add_files(["C:/書類/0.pdf"]), False),
        ):
            with self.subTest(what):
                self.view.sortByColumn(NAME, QtCore.Qt.AscendingOrder)
                self.assertEqual(self.file_names(), sorted(self.file_names()))
                change()
                self.assertEqual(header.sortIndicatorSection(), NAME if stays else -1)
        before, changed = self.file_names(), []
        self.manager.jobs_changed.connect(lambda: changed.append(True))
        self.view.model().sort(-1)
        self.assertEqual((self.file_names(), changed), (before, []), "矢印を消しただけで、並べ直さない")


class DroppingTest(FileListTestCase):
    def setUp(self):
        super().setUp()
        self.dropped: list[list[str]] = []
        self.view.files_dropped.connect(self.dropped.append)
        self.copy = QtCore.Qt.CopyAction

    def test_files_from_the_explorer_are_passed_on(self):
        """落とした数だけ、落とした順に渡る。"""
        self.assertTrue(drop(self.view, file_urls("C:/x.pdf", "D:/y 1.docx"), QtCore.QPoint(30, 30), self.copy))
        self.assertEqual(self.dropped, [["C:/x.pdf", "D:/y 1.docx"]])

    def test_the_originals_are_never_taken_away(self):
        """Shift を押したまま落とした人に「移動した」と答えると、エクスプローラーが、元のファイルを消してしまう。"""
        every, move = self.copy | QtCore.Qt.MoveAction | QtCore.Qt.LinkAction, QtCore.Qt.MoveAction
        place, files, shift = QtCore.QPoint(30, 30), file_urls("C:/x.pdf"), QtCore.Qt.ShiftModifier
        for event in (
            QtGui.QDragEnterEvent(place, every, files, Left, shift),
            QtGui.QDragMoveEvent(place, every, files, Left, shift),
            QtGui.QDropEvent(QtCore.QPointF(place), every, files, Left, shift),
        ):
            self.assertEqual(event.proposedAction(), move)
            QtWidgets.QApplication.sendEvent(self.view.viewport(), event)
            self.assertEqual((event.isAccepted(), event.dropAction()), (True, self.copy), type(event).__name__)
        self.assertEqual(self.dropped, [["C:/x.pdf"]])
        self.assertFalse(drop(self.view, files, place, move), "移動しかできないもの（ごみ箱の中など）は断る")

    def test_web_links_are_not_files(self):
        """ブラウザーのリンクを落としても、開けないものを一覧に足さない。"""
        data = QtCore.QMimeData()
        data.setUrls([QtCore.QUrl("https://example.com/a.pdf")])
        drop(self.view, data, QtCore.QPoint(30, 30), self.copy)
        self.assertEqual(self.dropped, [])

    def test_other_things_are_refused(self):
        """文字などを落とそうとしたら、受け取れないことがカーソルで分かる。"""
        data = QtCore.QMimeData()
        data.setText("ただの文字")
        self.assertFalse(drop(self.view, data, QtCore.QPoint(30, 30), self.copy))
        self.assertEqual(self.dropped, [])
        self.assertEqual(len(self.file_names()), 4)

    def test_a_row_dropped_below_the_last_one_goes_to_the_end(self):
        """一覧の下の空いたところへ落としたら、最後に印刷される。"""
        data = self.view.model().mimeData([self.view.model().index(0, column) for column in (NAME, PLACE)])
        below = QtCore.QPoint(30, self.view.viewport().height() - 5)
        self.assertTrue(drop(self.view, data, below, QtCore.Qt.MoveAction))
        self.assertEqual(self.file_names(), ["b.docx", "c.xlsx", "d.pptx", "a.pdf"])

    def test_a_row_put_between_two_others_lands_there(self):
        """Qt が「この行の前」と言ってきたら、その行の前に入る（上へも下へも）。"""
        model = self.view.model()
        for moved, before_row, expected in (
            ("a.pdf", 2, ["b.docx", "a.pdf", "c.xlsx", "d.pptx"]),
            ("d.pptx", 0, ["d.pptx", "b.docx", "a.pdf", "c.xlsx"]),
        ):
            data = model.mimeData([model.index(self.file_names().index(moved), NAME)])
            model.dropMimeData(data, QtCore.Qt.MoveAction, before_row, 0, QtCore.QModelIndex())
            self.assertEqual(self.file_names(), expected)

    def test_rows_dropped_together_are_shown_once(self):
        """1 行ごとに表を作り直すと、100 行をまとめて動かしただけで、画面が何分も固まる。"""
        shown = []
        self.manager.jobs_changed.connect(lambda: shown.append(self.file_names()))
        model = self.view.model()
        rows = model.mimeData([model.index(row, NAME) for row in (1, 2, 3)])
        self.assertTrue(model.dropMimeData(rows, QtCore.Qt.MoveAction, 0, 0, QtCore.QModelIndex()))
        self.assertEqual(shown, [["b.docx", "c.xlsx", "d.pptx", "a.pdf"]])

    def test_a_drop_that_changes_nothing_is_not_a_move(self):
        """元の場所へ戻した・無視と言われた・別のアプリのもの、では順番が変わらない。"""
        model, nowhere = self.view.model(), QtCore.QModelIndex()
        row = model.mimeData([model.index(1, NAME)])
        self.assertFalse(model.dropMimeData(row, QtCore.Qt.MoveAction, 1, 0, nowhere))
        self.assertFalse(model.dropMimeData(row, QtCore.Qt.MoveAction, 2, 0, nowhere))
        three = model.mimeData([model.index(number, NAME) for number in range(3)])
        self.assertFalse(model.dropMimeData(three, QtCore.Qt.MoveAction, 3, 0, nowhere), "まとめて戻しても同じ")
        self.assertTrue(model.dropMimeData(row, QtCore.Qt.IgnoreAction, 0, 0, nowhere))
        self.assertFalse(model.dropMimeData(QtCore.QMimeData(), QtCore.Qt.MoveAction, 0, 0, nowhere))
        self.assertFalse(model.mimeData([]).hasFormat(model.mimeTypes()[0]))
        self.assertEqual(self.file_names(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])

    def drag(self, grabbed: str, target: str, lower_half: bool) -> None:
        """行をマウスでつかみ、別の行の、まん中のすぐ上かすぐ下で離す（境目を狙わなくてよいことも、これで確かめる）。"""
        window, viewport = self.view.windowHandle(), self.view.viewport()
        row = self.view.visualRect(self.view.model().index(self.file_names().index(target), NAME))
        height = row.center().y() + (3 if lower_half else -3)
        start = viewport.mapTo(self.view, self.where(grabbed))
        end = viewport.mapTo(self.view, QtCore.QPoint(row.left() + 40, height))
        QtTest.QTest.mousePress(window, Left, NoKey, start)
        # 動かすとドラッグが始まり、離すまで Qt は戻ってこない。続きは、その中でタイマーが 1 つずつ進める。
        for step in (
            lambda: QtTest.QTest.mouseMove(window, end - QtCore.QPoint(1, 0)),
            lambda: QtTest.QTest.mouseMove(window, end),
            lambda: QtTest.QTest.mouseRelease(window, Left, NoKey, end),
        ):
            QtCore.QTimer.singleShot(0, step)
        QtTest.QTest.mouseMove(window, start + QtCore.QPoint(20, 0))
        self.process_events()

    def test_dragged_rows_land_where_they_are_dropped(self):
        """行の上半分に落とせばその行の前、下半分なら後ろに入り、選んだ行はそろって動く。並び順は、紙の出てくる順。

        offscreen の Qt はドラッグを始めないので、同じく窓の出ない minimal の別プロセスで、このテスト自身を回す。
        """
        self.assertFalse(self.view.dragDropOverwriteMode(), "動かしたあとに、Qt が、元の行の中身を消しに来る")
        if self.app.platformName() != "minimal":
            command = [sys.executable, "-m", "unittest", self.id()]
            minimal = {**os.environ, "QT_QPA_PLATFORM": "minimal", "PYTHONUTF8": "1"}
            done = subprocess.run(command, env=minimal, capture_output=True, text=True, encoding="utf-8", timeout=60)
            self.assertEqual(done.returncode, 0, done.stderr)
            return
        self.app.setDoubleClickInterval(0)
        for names, target, lower_half, expected in (
            (["d.pptx"], "b.docx", False, ["a.pdf", "d.pptx", "b.docx", "c.xlsx"]),
            (["a.pdf"], "b.docx", True, ["b.docx", "a.pdf", "c.xlsx", "d.pptx"]),
            (["a.pdf", "c.xlsx"], "d.pptx", True, ["b.docx", "d.pptx", "a.pdf", "c.xlsx"]),
            (["c.xlsx", "d.pptx"], "a.pdf", False, ["c.xlsx", "d.pptx", "a.pdf", "b.docx"]),
            (["a.pdf", "c.xlsx"], "b.docx", False, ["a.pdf", "c.xlsx", "b.docx", "d.pptx"]),
        ):
            with self.subTest(moved=names, onto=target, lower_half=lower_half):
                self.manager.sort_jobs(NAME)
                self.select(*names)
                self.drag(names[-1], target, lower_half)
                self.assertEqual(self.file_names(), expected)
                self.assertEqual(self.ticked(), expected, "動かしただけで、印が外れない")
        self.manager.sort_jobs(NAME)
        self.view.clearSelection()
        self.drag("a.pdf", "b.docx", lower_half=True)
        self.drag("d.pptx", "b.docx", lower_half=False)
        self.assertEqual(self.file_names(), ["d.pptx", "b.docx", "a.pdf", "c.xlsx"], "前に動かした行は、付いてこない")
        self.select("a.pdf", "b.docx")
        self.drag("a.pdf", "c.xlsx", lower_half=False)
        self.assertEqual(self.selected(), ["a.pdf", "b.docx"], "元の場所に戻しただけなら、選びかけのまま")


class DeletingTest(FileListTestCase):
    def test_the_delete_key_asks_and_removes_only_the_selection(self):
        """並べた一覧を、キー 1 つで失わない。消えるのは一覧からだけで、選んだものだけ。"""
        self.select("b.docx", "c.xlsx")
        self.reply = No
        self.press(Key.Key_Delete)
        self.assertEqual(
            self.messages, [("question", "選択した 2 件を一覧から外しますか？\nファイルそのものは消えません。")]
        )
        self.assertEqual(len(self.file_names()), 4)
        self.reply = Yes
        self.press(Key.Key_Delete)
        self.assertEqual(self.file_names(), ["a.pdf", "d.pptx"])

    def test_the_delete_key_without_a_selection_asks_nothing(self):
        """「0 件を削除しますか」と聞かれても困る。"""
        self.view.clearSelection()
        self.press(Key.Key_Delete)
        self.assertEqual(self.messages, [])


class ContextMenuTest(FileListTestCase):
    """右クリックのメニュー。`choose(文字)` が、出たメニューからその項目を選ぶ。"""

    def setUp(self):
        super().setUp()
        test = self
        self.offered: dict[str, bool] = {}
        self.wanted = ""

        class ChosenMenu(QtWidgets.QMenu):
            def exec(self, _where):
                items = [action for action in self.actions() if not action.isSeparator()]
                test.offered = {action.text(): action.isEnabled() for action in items}
                [chosen] = [action for action in items if action.text() == test.wanted] or [None]
                if chosen is not None and not chosen.isEnabled():
                    raise AssertionError(f"{test.wanted} cannot be chosen now")
                return chosen

        self.patch(file_list_view.QtWidgets, "QMenu", ChosenMenu)
        self.sent: list[tuple[str, object]] = []
        for name in (
            "print_selected_requested",
            "printer_selected_requested",
            "pdf_options_requested",
            "excel_sheets_requested",
        ):
            getattr(self.view, name).connect(lambda value, name=name: self.sent.append((name, value)))

    def choose(self, text: str) -> None:
        """選んである行の上で右クリックする。選んだ行が無ければ、一覧の下の空いたところで。"""
        names = [job.file_name for job in self.view.selected_jobs()]
        where = self.where(names[0]) if names else QtCore.QPoint(30, self.view.viewport().height() - 5)
        self.wanted = text
        self.view.customContextMenuRequested.emit(where)
        self.process_events()

    def ids(self, *names: str) -> list[str]:
        return [self.job(name).id for name in names]

    def test_each_item_acts_on_the_selection(self):
        """押したものと違うことが起きるのが、いちばん困る（印刷のつもりが削除、など）。"""
        for text, signal in (
            ("選択印刷", "print_selected_requested"),
            ("プリンター指定", "printer_selected_requested"),
            ("PDFオプション", "pdf_options_requested"),
        ):
            with self.subTest(text):
                self.sent.clear()
                self.select("a.pdf", "b.docx")
                self.choose(text)
                self.assertEqual(self.sent, [(signal, self.ids("a.pdf", "b.docx"))])
                self.assertEqual(self.messages, [])

    def test_the_sheets_item_names_the_one_workbook(self):
        """シート選びは、その 1 ファイルのために開く。"""
        self.select("c.xlsx")
        self.choose("Excelシート")
        self.assertEqual(self.sent, [("excel_sheets_requested", self.job("c.xlsx").id)])

    def test_moving_ticking_and_deleting(self):
        """メニューからでも、キーやボタンと同じ結果になる。"""
        self.select("b.docx")
        self.choose("上へ")
        self.assertEqual(self.file_names(), ["b.docx", "a.pdf", "c.xlsx", "d.pptx"])
        self.choose("下へ")
        self.assertEqual(self.file_names(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])
        self.select("b.docx")
        self.choose("チェックを外す")
        self.assertEqual((self.selected(), self.ticked()), ([], ["a.pdf", "c.xlsx", "d.pptx"]))
        self.select("b.docx")
        self.choose("チェックを付ける")
        self.assertEqual(len(self.ticked()), 4)
        self.select("b.docx")
        self.choose("削除")
        self.assertEqual(self.file_names(), ["a.pdf", "c.xlsx", "d.pptx"])
        self.assertEqual(self.sent, [])

    def test_items_that_make_no_sense_are_greyed_out(self):
        """選べるのに何も起きない項目を出さない。"""
        self.view.clearSelection()
        self.choose("")
        self.assertEqual([text for text, enabled in self.offered.items() if enabled], [])
        self.assertEqual(len(self.offered), 9)
        self.select("b.docx")
        self.choose("")
        off = {text for text, enabled in self.offered.items() if not enabled}
        self.assertEqual(off, {"Excelシート", "PDFオプション"})
        self.manager.add_files(["C:/書類/e.xls"])
        self.select("c.xlsx", "e.xls")
        self.choose("")
        self.assertFalse(self.offered["Excelシート"], "シートは 1 冊ずつ選ぶ")
        self.select("a.pdf")
        self.choose("")
        self.assertEqual({text for text, enabled in self.offered.items() if not enabled}, {"Excelシート", "上へ"})

    def test_closing_the_menu_does_nothing(self):
        """メニューの外を押して閉じただけで、何かが起きない。"""
        self.select("a.pdf")
        self.choose("")
        self.assertEqual((self.sent, self.messages, len(self.ticked())), ([], [], 4))

    def test_a_right_click_on_another_row_is_about_that_row(self):
        """c.xlsx を右クリックして「選択印刷」を選んだのに、前に選んであった a.pdf が出てくる。削除も同じ。"""
        self.wanted = "選択印刷"

        def right_click(name: str) -> None:
            where = self.view.viewport().mapTo(self.view, self.where(name))
            QtTest.QTest.mouseClick(self.view.windowHandle(), QtCore.Qt.RightButton, NoKey, where)

        self.select("a.pdf")
        right_click("c.xlsx")
        self.assertEqual(self.sent, [("print_selected_requested", self.ids("c.xlsx"))])
        self.assertEqual(self.selected(), ["c.xlsx"])
        self.select("a.pdf", "b.docx")
        right_click("b.docx")
        both = self.ids("a.pdf", "b.docx")
        self.assertEqual(self.sent[-1], ("print_selected_requested", both), "選んだ行の上なら、選んだもの全部")


class ColumnWidthsTest(FileListTestCase):
    def setUp(self):
        super().setUp()
        self.told: list[list[int]] = []
        self.view.column_widths_changed.connect(self.told.append)

    def test_the_columns_fit_their_contents_until_the_user_decides(self):
        """最初は中身に合わせる。人が決めたあとは、ファイルを足しても勝手に動かさない。"""
        self.view._column_width_timer.setInterval(0)
        widths = [self.view.columnWidth(NAME)]
        for length in (6, 12):
            self.manager.add_files(["C:/書類/" + "長い名前" * length + ".pdf"])
            self.process_events()
            widths.append(self.view.columnWidth(NAME))
        self.assertGreater(widths[1], widths[0] + 100)
        self.assertGreater(widths[2], widths[1] + 100, "2 回目からも合わせ直す")
        self.manager.add_files(["C:/書類/z.pdf"])
        self.process_events()
        self.assertEqual(self.view.columnWidth(NAME), widths[2], "いちばん長い名前に合わせる")
        self.assertEqual(self.told, [], "自動で合わせた幅は、利用者の設定として残さない")

        self.view.setColumnWidth(NAME, 111)
        wait_until(lambda: bool(self.told))
        self.assertEqual(self.told[-1][NAME], 111)
        self.manager.add_files(["C:/書類/" + "もっと長い名前" * 10 + ".pdf"])
        self.view.retranslate()
        self.process_events()
        self.manager.set_job_status(self.manager.jobs()[-1].id, JobStatus.FAILED, "用紙サイズに対応していません。")
        self.assertEqual(self.view.columnWidth(NAME), 111)

    def shown(self) -> dict[int, int]:
        return {column: self.view.columnWidth(column) for column in range(9) if self.view.columnWidth(column)}

    def test_the_result_is_in_sight_whatever_the_names_are(self):
        """長い名前が 1 つあるだけで、印刷できたかどうかの列が窓の外へ出ると、失敗に気づかない。"""
        self.win32print.printers.append("複合機（本社 3 階 総務部 カラー 両面 ホチキス止め 用）" * 2)
        folder = "C:/" + "2026 年度/営業部/共有/" * 6
        self.manager.add_files([folder + "とても長い名前の見積書" * 8 + ".pdf"])
        job = self.manager.jobs()[-1]
        self.manager.set_job_printer(job.id, self.win32print.printers[-1])
        self.manager.set_job_status(job.id, JobStatus.FAILED, "とても長い理由" * 20)
        self.manager.set_job_sheets(self.job("c.xlsx").id, ["とても長いシートの名前" * 2])
        for width in (960, 1500, 3000):
            with self.subTest(width=width):
                self.view.resize(width, 400)
                self.process_events()
                self.assertEqual(sum(self.shown().values()), self.view.viewport().width(), "余りも、はみ出しも無い")
                for column, narrowest in ((NAME, 160), (PRINTER, 130), (STATUS, 130), (PLACE, 80), (SHEETS, 80)):
                    self.assertGreaterEqual(self.view.columnWidth(column), narrowest, column)
        self.assertLessEqual(self.view.columnWidth(PRINTER), 240)
        self.view.resize(600, 400)
        self.process_events()
        self.assertGreater(sum(self.shown().values()), 600, "これより狭ければ、読めない幅にはせず、横に送らせる")

    def test_a_failure_makes_room_for_its_reason(self):
        """印刷のあいだ、一覧は作り直されない。「待機」に合わせた幅のままだと、理由が「失敗…」としか読めない。"""
        job, before = self.job("a.pdf"), self.shown()
        for status in (JobStatus.PRINTING, JobStatus.SUCCESS, JobStatus.CANCELLED, JobStatus.SKIPPED):
            self.manager.set_job_status(job.id, status)
            self.assertEqual(self.shown(), before, "1 件ごとに、列が行ったり来たりしない")
        self.manager.set_job_status(job.id, JobStatus.FAILED, "用紙サイズに対応していません。")
        needed = self.view.sizeHintForColumn(STATUS)
        self.assertGreater(needed, 300)
        self.assertEqual(self.view.columnWidth(STATUS), needed, "場所が余っていれば、理由は全部見せる")
        self.assertEqual(sum(self.shown().values()), self.view.viewport().width())
        self.manager.set_job_status(job.id, JobStatus.WAITING)
        self.assertEqual(self.view.columnWidth(STATUS), needed, "印刷の途中では、縮めない")
        self.manager.set_jobs_enabled([job.id], True)
        self.process_events()
        self.assertEqual(self.shown(), before)

    def test_the_less_important_columns_give_up_their_room_first(self):
        """狭い窓で、ほとんど空の「シート」が場所を取り、失敗の理由が「失敗…」としか読めない、とならない。"""
        self.manager.set_job_status(self.job("a.pdf").id, JobStatus.FAILED, "用紙サイズに対応していません。")
        self.manager.set_job_sheets(self.job("c.xlsx").id, ["売上と仕入の控え"])
        self.manager.set_job_printer(self.job("d.pptx").id, "複合機（本社 3 階 総務部）")
        self.manager.add_files(["C:/2026 年度/営業部/" + "見積書" * 9 + ".pdf"])
        self.process_events()
        wishes = {column: self.view.sizeHintForColumn(column) for column in range(9)}
        wishes[STATUS] = 300
        order = ((PLACE, 80), (SHEETS, 80), (PRINTER, 130), (STATUS, 130), (NAME, 160))
        partly = set()
        for width in range(700, 1500, 20):
            self.view.resize(width, 400)
            self.process_events()
            shown = self.shown()
            for number, (column, _) in enumerate(order):
                if shown[column] < wishes[column]:
                    partly.add(column)
                    self.assertEqual({one: shown[one] for one, _ in order[:number]}, dict(order[:number]), width)
        self.assertEqual(partly, {column for column, _ in order})

    def test_many_files_do_not_slow_the_window_down(self):
        """何百ものファイルを入れて窓の端を動かすと、1 歩ごとに全部の升目を測り直して、画面がつかえていた。"""
        self.manager.add_files([f"C:/書類/{number:03}.pdf" for number in range(300)])
        measured = []
        ask = self.view.sizeHintForIndex
        self.patch(self.view, "sizeHintForIndex", lambda index: measured.append(index.row()) or ask(index))
        self.process_events()
        self.assertEqual(len(measured), 8, "増えたら、列ごとに、いちばん長い 1 つだけを測る")
        for width in (900, 1000, 1100):
            self.view.resize(width, 400)
            self.process_events()
        self.assertEqual(len(measured), 8, "窓の大きさが変わっても、測り直さない")

    def test_larger_letters_get_wider_columns(self):
        """言葉を変えると、字も変わる。前の字に合わせた幅のままだと、見出しが切れる。"""
        before = self.shown()
        font = self.view.font()
        font.setPointSize(font.pointSize() * 2)
        self.view.setFont(font)
        self.process_events()
        self.assertGreater(self.view.columnWidth(KIND), before[KIND] * 1.4)

    def test_what_is_left_over_goes_to_the_place(self):
        """広い画面で、右が空いたままにならない。広げて役に立つのは、フォルダーの名前。"""
        before = self.shown()
        self.view.resize(1700, 400)
        self.process_events()
        after = self.shown()
        self.assertEqual({column for column in after if after[column] != before[column]}, {PLACE})
        self.assertEqual(after[PLACE] - before[PLACE], 500)

    def test_a_right_click_on_the_header_goes_back_to_automatic(self):
        """一度でも幅を動かすと、それきり自動に戻せなかった。"""
        offered = []

        class ChosenMenu(QtWidgets.QMenu):
            def exec(self, _where):
                [action] = self.actions()
                offered.append((action.text(), action.isEnabled()))
                return action if action.isEnabled() else None

        self.patch(file_list_view.QtWidgets, "QMenu", ChosenMenu)
        header = self.view.horizontalHeader()
        automatic = self.shown()
        header.customContextMenuRequested.emit(QtCore.QPoint(5, 5))
        self.view.setColumnWidth(NAME, 555)
        header.customContextMenuRequested.emit(QtCore.QPoint(5, 5))
        self.assertEqual(offered, [(t("list_fit_columns"), False), (t("list_fit_columns"), True)])
        self.assertEqual(self.shown(), automatic)
        self.assertEqual(self.told, [[]], "決めた幅は、もう無い（次に開いたときも自動）")
        self.view.flush_column_widths()
        self.assertEqual(self.told, [[]], "動かしたときの幅を、あとから知らせない")

    def test_the_widths_that_are_saved_can_be_read_again(self):
        """隠した列の幅は 0 と返る。0 が 1 つ混ざると、読み込むときに捨てられ、残りの幅まで元に戻る。"""
        self.view.setColumnWidth(NAME, 222)
        self.view.flush_column_widths()
        [widths] = self.told
        self.assertEqual((len(widths), min(widths) > 0), (9, True))
        self.context.update_setting(file_list_column_widths=widths)
        self.assertEqual(AppContext().settings.file_list_column_widths, widths)

    def test_closing_tells_a_width_that_was_just_set_and_nothing_else(self):
        """直してすぐ閉じた幅は残す。触っていない幅まで残すと、次からは、長い名前を足しても列が広がらない。"""
        self.view.flush_column_widths()
        self.assertEqual(self.told, [])
        self.view.setColumnWidth(NAME, 111)
        self.view.flush_column_widths()
        self.assertEqual([widths[NAME] for widths in self.told], [111])

    def test_saved_widths_are_applied_without_being_saved_again(self):
        """読み込んだだけで「変わった」と言わない。"""
        self.view._column_width_timer.setInterval(0)
        self.view.apply_column_widths([50, 200, 0, 60, 70, 80, 90, 100, 110])
        self.process_events()
        self.assertEqual(self.view.columnWidth(NAME), 200)
        self.assertEqual(self.view.columnWidth(STATUS), 110)
        self.assertGreater(self.view.columnWidth(PLACE), 0, "幅 0 で保存されていても、列を消さない")
        self.assertEqual(self.told, [])

    def test_widths_from_another_version_are_ignored(self):
        """列の数が変わった版から上げたときに、ずれた幅を当てない。"""
        self.view.apply_column_widths(None)
        fitted = self.view.columnWidth(NAME)
        self.view.apply_column_widths([10, 500])
        self.assertEqual(self.view.columnWidth(NAME), fitted)


class DrawingTest(FileListTestCase):
    """描いたものを、画面の点で確かめる。"""

    def setUp(self):
        super().setUp()
        self.addCleanup(self.app.setPalette, QtGui.QPalette(self.app.palette()))
        self.app.setPalette(QtGui.QPalette(QtGui.QColor("white")))

    def image(self) -> QtGui.QImage:
        self.process_events()
        return self.view.viewport().grab().toImage()

    def test_an_empty_list_says_what_to_do_first(self):
        """真っ白な表だけだと、初めての人は、何をすればよいのか分からない。1 件でも並んだら消える。"""
        self.view.setAlternatingRowColors(False)
        self.view.setShowGrid(False)
        self.manager.remove_jobs([job.id for job in self.manager.jobs()])
        middle = QtCore.QRect(200, 100, 800, 200)

        def ink() -> int:
            image = self.image().copy(middle)
            points = [image.pixelColor(x, y) for x in range(image.width()) for y in range(image.height())]
            return sum(point.lightness() < 160 for point in points)

        self.assertGreater(ink(), 500)
        self.manager.add_files(["C:/書類/a.pdf"])
        self.assertEqual(ink(), 0)

    def test_a_row_keeps_the_color_of_its_result(self):
        """選んだとたんに「失敗」の赤が消えると、選んで消すときに、どれが失敗だったのか分からない。

        印刷中（一覧に触れないあいだ）も同じ。いちばん見られるときに、印だけが灰色になっていた。
        """
        self.manager.set_job_status(self.job("a.pdf").id, JobStatus.FAILED, "")
        red = theme.status_color(JobStatus.FAILED)
        cell = self.view.visualRect(self.view.model().index(0, STATUS))

        def reds() -> int:
            image = self.image()
            points = [
                image.pixelColor(x, y)
                for x in range(cell.left(), cell.right())
                for y in range(cell.top(), cell.bottom())
            ]
            return sum(self.near(point, red) for point in points)

        before = reds()
        self.assertGreater(before, 60)
        for enabled, chosen in ((True, True), (False, True), (False, False)):
            with self.subTest(enabled=enabled, chosen=chosen):
                self.select(*(["a.pdf"] if chosen else []))
                self.view.setEnabled(enabled)
                self.assertGreater(reds(), before * 0.8)

    def test_a_name_that_does_not_fit_is_shortened_where_it_matters_least(self):
        """「請求書_2026年12月_株式会社…」とだけ出ると、どの会社のものか分からない。後ろも残す。"""
        delegate = self.view.itemDelegate()
        modes = {}
        for column in range(9):
            option = QtWidgets.QStyleOptionViewItem()
            option.widget = self.view
            option.rect = self.view.visualRect(self.view.model().index(0, column))
            delegate.initStyleOption(option, self.view.model().index(0, column))
            modes[column] = option.textElideMode
        middle, left, right = QtCore.Qt.ElideMiddle, QtCore.Qt.ElideLeft, QtCore.Qt.ElideRight
        self.assertEqual([modes[column] for column in (NAME, PRINTER, PLACE)], [middle, middle, left])
        self.assertEqual({modes[column] for column in (KIND, SHEETS, PAGES, STATUS)}, {right})
        self.assertFalse(self.view.wordWrap(), "折り返すと、2 行目が隠れて、「…」も出ない")

    def test_the_arrow_does_not_cover_the_name_of_the_column(self):
        """右にそろえた「ページ数」で並べ替えると、矢印が「数」に重なって、どちらも読めなかった。"""
        self.dress()
        header, ink = self.view.horizontalHeader(), QtGui.QColor(theme.look().text)
        for column in (CHECK, KIND, PAGES):
            with self.subTest(column=column):
                self.view.setColumnWidth(column, 60)
                self.view.sortByColumn(column, QtCore.Qt.AscendingOrder)
                place = QtCore.QRect(header.sectionViewportPosition(column), 0, 60, header.height())
                images = []
                for shown in (False, True):
                    header.setSortIndicatorShown(shown)
                    self.process_events()
                    images.append(header.viewport().grab(place).toImage())
                plain, marked = images
                self.assertNotEqual(plain, marked, "矢印は出ている")
                points = itertools.product(range(place.width()), range(place.height()))
                letters = [point for point in points if self.near(plain.pixelColor(*point), ink)]
                self.assertGreater(len(letters), 20)
                changed = [point for point in letters if plain.pixelColor(*point) != marked.pixelColor(*point)]
                self.assertEqual(changed, [])

    def test_the_keyboard_shows_where_it_is(self):
        """矢印キーは、行を選ばずに位置だけを動かす。見えないと、Space で、どのファイルの印が変わるのか分からない。

        （枠の付け方は test_widgets.py。ここでは、この一覧でも、クリックとキーの扱いを変えたあとで効くことを見る。）
        """
        accent = self.view.palette().color(QtGui.QPalette.Highlight)
        self.view.setFocus(QtCore.Qt.MouseFocusReason)

        def framed() -> list[tuple[int, int]]:
            image, found = self.image(), []
            for row, column in itertools.product(range(len(self.FILES)), (CHECK, NAME)):
                cell = self.view.visualRect(self.view.model().index(row, column))
                if self.near(image.pixelColor(cell.center().x(), cell.top()), accent):
                    found.append((row, column))
            return found

        self.assertEqual(framed(), [])
        for column in (CHECK, NAME):
            for _ in range(2):
                self.press(Key.Key_Down)
                place = self.view.currentIndex()
                self.assertEqual(framed(), [(place.row(), place.column())])
            self.view.selectAll()  # 印の四角は、選んだ行の上で押したときに、「いまの升目」になる。
            self.click("a.pdf", column)
            self.view.clearSelection()  # 選んだ行の色と、枠の色を、取り違えないように。
            self.assertEqual(framed(), [], "マウスに持ち替えたら、枠は消える（印の四角を押したときも）")

    def test_the_box_is_in_the_middle_of_its_column(self):
        """左に寄っていると、隣の「印刷」の見出しとずれて見える。"""
        cell = self.view.visualRect(self.view.model().index(0, CHECK))
        option = QtWidgets.QStyleOptionViewItem()
        self.view.initViewItemOption(option)
        option.rect = cell
        self.view.itemDelegate().initStyleOption(option, self.view.model().index(0, CHECK))
        box = self.view.style().subElementRect(QtWidgets.QStyle.SE_ItemViewItemCheckIndicator, option, self.view)
        self.assertLessEqual(abs(box.center().x() - cell.center().x()), 1)


class PrinterColumnTest(FileListTestCase):
    def test_a_change_to_one_row_is_drawn(self):
        """プリンターを替えたのに表示が前のままだと、もう一度替えてしまう。"""
        changed = []
        self.view.model().dataChanged.connect(lambda first, last, _roles: changed.append((first.row(), last.column())))
        self.manager.set_job_printer(self.job("c.xlsx").id, COLOR)
        self.assertEqual(changed, [(2, STATUS)])
        self.assertEqual(self.cell("c.xlsx", PRINTER), COLOR)


if __name__ == "__main__":
    unittest.main()
