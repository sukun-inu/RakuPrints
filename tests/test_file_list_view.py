"""ファイルの一覧（app/ui/file_list_view.py）: 何が並び、どう見え、クリックとキーで何が起きるか。"""

import os
import subprocess
import sys
import unittest

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.i18n import set_language
from app.model.print_job import JobStatus
from app.ui import file_list_view
from app.ui.file_list_view import FileListView, JobTableModel
from tests.support import wait_until
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, No, UiTestCase, Yes, drop, file_urls

Key = QtCore.Qt.Key
Alt = QtCore.Qt.AltModifier
Ctrl = QtCore.Qt.ControlModifier
NoKey = QtCore.Qt.NoModifier
Left = QtCore.Qt.LeftButton

CHECK, NAME, PLACE, KIND, LABEL, SHEETS, PAGES, PRINTER, STATUS = range(9)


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
        self.assertEqual(rows[0][1], self.job("a.pdf").file_path)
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
        self.assertEqual(self.cell("c.xlsx", SHEETS, QtCore.Qt.ToolTipRole), "\n".join(names))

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
        self.assertEqual(self.cell("a.pdf", STATUS, QtCore.Qt.ToolTipRole), "ファイルが見つかりません。C:/a.pdf")
        self.assertIsNone(self.cell("b.docx", STATUS, QtCore.Qt.ToolTipRole))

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

    def test_the_selection_survives_changes_to_the_list(self):
        """印を付け外ししたり部数を変えたりするたびに選択が消えると、何十件も選び直しになり、選び間違いが出る。"""
        for what, change in (
            ("スペース", lambda: self.press(Key.Key_Space)),
            ("チェック", lambda: self.click("b.docx", CHECK)),
            ("部数など", self.manager.apply_settings_to_jobs),
            ("プリンター", lambda: self.manager.set_jobs_printer([self.job("a.pdf").id], SLIPS)),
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


class DeletingTest(FileListTestCase):
    def test_the_delete_key_asks_and_removes_only_the_selection(self):
        """並べた一覧を、キー 1 つで失わない。消えるのは一覧からだけで、選んだものだけ。"""
        self.select("b.docx", "c.xlsx")
        self.reply = No
        self.press(Key.Key_Delete)
        self.assertEqual(self.messages, [("question", "選択した 2 件を削除しますか？")])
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
                test.offered = {action.text(): action.isEnabled() for action in self.actions()}
                [chosen] = [action for action in self.actions() if action.text() == test.wanted] or [None]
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
            ("選択行のみ印刷", "print_selected_requested"),
            ("プリンター個別指定", "printer_selected_requested"),
            ("PDF印刷オプション", "pdf_options_requested"),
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
        self.choose("Excelシートを選ぶ")
        self.assertEqual(self.sent, [("excel_sheets_requested", self.job("c.xlsx").id)])

    def test_moving_ticking_and_deleting(self):
        """メニューからでも、キーやボタンと同じ結果になる。"""
        self.select("b.docx")
        self.choose("上へ移動")
        self.assertEqual(self.file_names(), ["b.docx", "a.pdf", "c.xlsx", "d.pptx"])
        self.choose("下へ移動")
        self.assertEqual(self.file_names(), ["a.pdf", "b.docx", "c.xlsx", "d.pptx"])
        self.choose("選択を無効にする")
        self.assertEqual(self.ticked(), ["a.pdf", "c.xlsx", "d.pptx"])
        self.select("b.docx")
        self.choose("選択を有効にする")
        self.assertEqual(len(self.ticked()), 4)
        self.select("b.docx")
        self.choose("選択を削除")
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
        self.assertEqual(off, {"Excelシートを選ぶ", "PDF印刷オプション"})
        self.manager.add_files(["C:/書類/e.xls"])
        self.select("c.xlsx", "e.xls")
        self.choose("")
        self.assertFalse(self.offered["Excelシートを選ぶ"], "シートは 1 冊ずつ選ぶ")
        self.select("a.pdf")
        self.choose("")
        self.assertEqual(
            {text for text, enabled in self.offered.items() if not enabled}, {"Excelシートを選ぶ", "上へ移動"}
        )

    def test_closing_the_menu_does_nothing(self):
        """メニューの外を押して閉じただけで、何かが起きない。"""
        self.select("a.pdf")
        self.choose("")
        self.assertEqual((self.sent, self.messages, len(self.ticked())), ([], [], 4))

    def test_a_right_click_on_another_row_is_about_that_row(self):
        """c.xlsx を右クリックして「選択行のみ印刷」を選んだのに、前に選んであった a.pdf が出てくる。削除も同じ。"""
        self.wanted = "選択行のみ印刷"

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
        for length in (10, 20):
            self.manager.add_files(["C:/書類/" + "長い名前" * length + ".pdf"])
            self.process_events()
            widths.append(self.view.columnWidth(NAME))
        self.assertGreater(widths[1], widths[0] + 100)
        self.assertGreater(widths[2], widths[1] + 100, "2 回目からも合わせ直す")
        self.assertEqual(self.told, [], "自動で合わせた幅は、利用者の設定として残さない")

        self.view.setColumnWidth(NAME, 111)
        wait_until(lambda: bool(self.told))
        self.assertEqual(self.told[-1][NAME], 111)
        self.manager.add_files(["C:/書類/" + "もっと長い名前" * 10 + ".pdf"])
        self.view.retranslate()
        self.process_events()
        self.assertEqual(self.view.columnWidth(NAME), 111)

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
