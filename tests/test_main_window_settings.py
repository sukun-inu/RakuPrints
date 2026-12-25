"""メイン画面（app/ui/main_window.py）の設定: 画面で変えたものが、並んでいるファイルに効き、次に開いたときも残る。"""

import copy
import json
import unittest

from PySide6 import QtCore, QtTest, QtWidgets

from app import i18n
from app.app_context import AppContext
from app.controller.job_manager import JobManager
from app.i18n import current_language
from app.ui import main_window
from app.ui.main_window import MainWindow
from app.ui.printer_selector import PrinterSelectorDialog
from tests.support import wait_until
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, MainWindowTestCase


class SettingsTestCase(MainWindowTestCase):
    def saved(self) -> dict:
        return json.loads(self.context.settings_path.read_text(encoding="utf-8"))

    def reopen(self) -> MainWindow:
        """アプリを終わらせて、もう一度起動する（設定ファイルから読み直す）。"""
        self.assertTrue(self.window.close())
        self.context = AppContext()
        self.manager = JobManager(self.context)
        return self.open_window()


class SurvivingARestartTest(SettingsTestCase):
    def test_everything_set_on_the_panel_is_there_again_after_a_restart(self):
        """設定が 1 つでも戻ると、次の日の朝の印刷が、昨日と違う出方をする。"""
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(COLOR))
        self.panel.select_printer_radio.click()
        self.panel.copies_spin.setValue(4)
        self.pick(self.panel.duplex_combo, "短辺とじ")
        self.pick(self.panel.paper_combo, "A3")
        self.pick(self.panel.excel_orientation_combo, "none")
        self.pick(self.panel.pdf_scale_mode_combo, "shrink")
        self.panel.pdf_scale_spin.setValue(93)
        self.panel.pdf_auto_rotate_check.click()
        self.panel.pdf_center_check.click()
        self.panel.pdf_warn_clip_check.click()
        self.panel.update_check_box.click()
        self.panel.auto_update_box.click()

        self.reopen()
        self.assertTrue(self.panel.select_printer_radio.isChecked())
        self.assertIn(COLOR, self.panel.printer_label.text())
        self.assertEqual(self.panel.copies_spin.value(), 4)
        self.assertEqual(self.panel.duplex_combo.currentData(), "短辺とじ")
        self.assertEqual(self.panel.paper_combo.currentData(), "A3")
        self.assertEqual(self.panel.excel_orientation_combo.currentData(), "none")
        self.assertEqual(self.panel.pdf_scale_mode_combo.currentData(), "shrink")
        self.assertEqual(self.panel.pdf_scale_spin.value(), 93)
        self.assertFalse(self.panel.pdf_auto_rotate_check.isChecked())
        self.assertFalse(self.panel.pdf_center_check.isChecked())
        self.assertFalse(self.panel.pdf_warn_clip_check.isChecked())
        self.assertTrue(self.panel.update_check_box.isChecked())
        self.assertTrue(self.panel.auto_update_box.isChecked())

        self.manager.add_files(["C:/a.pdf"])
        job = self.job("a.pdf")
        self.assertEqual((job.printer_name, job.copies, job.duplex.value, job.paper_size), (COLOR, 4, "短辺とじ", "A3"))

    def test_opening_and_closing_does_not_touch_the_settings(self):
        """起動しただけで設定が書き換わると、いつ変わったのか誰にも分からない。"""
        self.context.update_setting(copies=7, paper_size="B5", theme_mode="dark", language_mode="ja")
        before = self.saved()
        self.open_window()
        self.window.close()
        self.assertEqual(self.saved(), before)

    def test_the_column_widths_are_restored(self):
        """長いファイル名が見えるように広げた列が、起動のたびに戻らない。"""
        window = self.open_window()
        self.files.setColumnWidth(1, 321)
        wait_until(lambda: bool(self.context.settings.file_list_column_widths))
        self.assertEqual(self.saved()["file_list_column_widths"][1], 321)
        files = self.reopen().file_list
        self.assertIsNot(window.file_list, files)
        self.assertEqual(files.columnWidth(1), 321)
        self.manager.add_files(["C:/" + "長い名前" * 30 + ".pdf"])
        self.process_events()
        self.assertEqual(files.columnWidth(1), 321, "ファイルを足しても、決めた幅のまま")

    def test_a_broken_line_in_the_rules_does_not_keep_the_app_from_opening(self):
        """rules.json の 1 行が壊れているだけで窓が開かないと、その日は何も印刷できない。残りのルールは効く。"""
        rules = {".doc": SLIPS, ".pdf": {"printer": SLIPS}, ".ppt": None, ".xls": {"printer": 5}}
        self.context.rules_path.write_text(json.dumps(rules), encoding="utf-8")
        self.context = AppContext()
        self.manager = JobManager(self.context)
        self.open_window()
        table = self.panel.rules_table
        shown = {table.item(row, 0).text(): table.cellWidget(row, 1).currentData() for row in range(table.rowCount())}
        self.assertEqual(shown[".pdf"], SLIPS)
        self.manager.add_files(["C:/a.pdf", "C:/b.doc", "C:/c.xls"])
        # プリンターの名前だけを書いた行（.doc）は、書いた人の望みどおりに効かせる。
        self.assertEqual(self.printers(), {"a.pdf": SLIPS, "b.doc": SLIPS, "c.xls": DEFAULT})

    def test_a_width_set_just_before_closing_is_remembered(self):
        """列の幅を直してすぐに閉じると、次の起動で元に戻っていて、毎朝直すことになる。"""
        window = self.open_window()
        self.files.setColumnWidth(1, 333)
        window.close()
        self.assertEqual(self.saved()["file_list_column_widths"][1], 333)


class CommonSettingsTest(SettingsTestCase):
    def test_the_pages_are_counted_again_when_sheets_are_turned_or_not(self):
        """「自動で調整」から変えると、横向きになるはずだったシートの枚数が変わる。ほかの 2 つは、枚数が同じ。"""
        again = self.patch(self.manager, "count_excel_again")
        self.open_window()
        counts = []
        for mode in ("ask", "none", "auto"):
            again.side_effect = lambda: counts.append(self.context.settings.excel_orientation_mode)
            self.pick(self.panel.excel_orientation_combo, mode)
        self.assertEqual(counts, ["ask", "auto"], "新しい設定を覚えてから、数える")

    def test_copies_duplex_and_paper_reach_files_already_in_the_list(self):
        """並べたあとで部数を変えるのは、いつもの使い方。古い部数のまま出てはいけない。"""
        self.manager.add_files(["C:/a.pdf", "C:/b.docx"])
        self.open_window()
        for change, expected in (
            (lambda: self.panel.copies_spin.setValue(5), (5, "しない", "")),
            (lambda: self.pick(self.panel.duplex_combo, "長辺とじ"), (5, "長辺とじ", "")),
            (lambda: self.pick(self.panel.paper_combo, "B5"), (5, "長辺とじ", "B5")),
        ):
            change()
            for job in self.manager.jobs():
                self.assertEqual((job.copies, job.duplex.value, job.paper_size), expected)

    def test_an_unknown_duplex_value_means_single_sided(self):
        """知らない値で落ちたり、勝手に両面になったりしない。"""
        self.manager.add_files(["C:/a.pdf"])
        self.open_window()
        self.pick(self.panel.duplex_combo, "長辺とじ")
        self.panel.duplex_changed.emit("斜めとじ")
        self.assertEqual(self.job("a.pdf").duplex.value, "しない")

    def test_scrolling_the_panel_does_not_change_what_is_under_the_pointer(self):
        """下の設定を見ようとホイールを回しただけで、部数・両面・用紙・ルールの出し先が変わる。刷り上がるまで気付けない。"""
        self.open_window()
        [area] = self.panel.findChildren(QtWidgets.QScrollArea)
        before = (copy.deepcopy(self.context.settings), copy.deepcopy(self.context.rules))
        moved = {}
        for name, find in (
            ("部数", lambda: self.panel.copies_spin),
            ("両面", lambda: self.panel.duplex_combo),
            ("用紙", lambda: self.panel.paper_combo),
            ("Excel の向き", lambda: self.panel.excel_orientation_combo),
            ("PDF の大きさ", lambda: self.panel.pdf_scale_mode_combo),
            ("PDF の縮小率", lambda: self.panel.pdf_scale_spin),
            ("ルールのプリンター", lambda: self.panel.rules_table.cellWidget(0, 1)),
        ):
            for notch in (120, -120):
                box = find()
                area.ensureWidgetVisible(box)
                self.process_events()
                self.assertTrue(box.visibleRegion().contains(box.rect().center()), name)
                place, start = box.mapTo(self.window, box.rect().center()), area.verticalScrollBar().value()
                QtTest.QTest.wheelEvent(self.window.windowHandle(), QtCore.QPointF(place), QtCore.QPoint(0, notch))
                self.process_events()
                self.assertEqual((self.context.settings, self.context.rules), before, name)
                self.assertFalse(find().hasFocus(), "通っただけで選ばれると、次に押した矢印キーで値が変わる")
                moved[name] = area.verticalScrollBar().value() - start
        self.assertGreater(moved["部数"], 0, "値の代わりに、画面が動く")


class PaperSizeTest(SettingsTestCase):
    def offered(self) -> list[str]:
        combo = self.panel.paper_combo
        return [combo.itemText(index) for index in range(combo.count())]

    def test_the_sizes_are_those_of_the_printer_in_use(self):
        """そのプリンターに無い用紙を選べると、印刷の段になって失敗する。"""
        self.open_window()
        self.assertEqual(self.offered(), ["プリンターの既定", "A3", "A4", "B5"])
        self.assertTrue(self.panel.paper_combo.isEnabled())
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.offered(), ["プリンターの既定", "A5"])

    def test_a_size_the_new_printer_lacks_goes_back_to_the_printer_default(self):
        """A4 のまま A5 しか無いプリンターへ替えると、全部が「用紙サイズが違う」で失敗する。"""
        self.manager.add_files(["C:/a.pdf"])
        self.open_window()
        self.pick(self.panel.paper_combo, "A4")
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.panel.paper_combo.currentText(), "プリンターの既定")
        self.assertEqual(self.job("a.pdf").paper_size, "")
        self.assertEqual(self.saved()["paper_size"], "")

    def test_the_same_size_under_another_name_is_kept(self):
        """「A4」と「A4 210 x 297 mm」は同じ紙。メーカーごとの書き方の違いで、設定を消さない。"""
        self.manager.add_files(["C:/a.pdf"])
        self.open_window()
        self.pick(self.panel.paper_combo, "A4")
        self.answer(PrinterSelectorDialog, self.choose_printer(COLOR))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.job("a.pdf").paper_size, "A4")

    def test_a_printer_that_does_not_tell_its_sizes_keeps_the_setting(self):
        """用紙の一覧を返さない（電源が切れている）だけで、決めてあった用紙を消さない。選べない理由も出す。"""
        self.context.settings.paper_size = "A3"
        self.win32print.papers = {}
        self.open_window()
        self.assertEqual(self.panel.paper_combo.toolTip(), "このプリンターから用紙サイズを取得できません。")
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.context.settings.paper_size, "A3")

    def test_a_default_printer_that_changes_by_itself_does_not_take_the_paper_with_it(self):
        """Windows の既定は、ほかのアプリで伝票を 1 枚出しただけで変わる。A3 と決めた図面が、翌日から A4 で出る。"""
        self.context.update_setting(paper_size="A3")
        self.manager.add_files(["C:/図面.pdf"])
        self.win32print.default = SLIPS  # A5 しか無い
        self.open_window()
        self.assertEqual(self.panel.paper_combo.currentText(), "A3", "効いている用紙は、いつも見せる")
        self.panel.copies_spin.setValue(2)
        self.assertEqual((self.saved()["paper_size"], self.job("図面.pdf").paper_size), ("A3", "A3"))
        self.win32print.default = DEFAULT
        self.reopen()
        self.assertEqual(self.offered(), ["プリンターの既定", "A3", "A4", "B5"])
        self.assertEqual(self.panel.paper_combo.currentText(), "A3")

    def test_the_paper_in_effect_is_shown_and_can_be_given_up_while_the_printer_is_off(self):
        """電源の切れたプリンターは、用紙を答えない。「プリンターの既定」と見せて A4 で出すと、確かめようがない。

        欄が灰色だと、A4 でない書類が「用紙サイズが違う」と断られても、直しようがない。
        """
        self.context.settings.paper_size = "A4"
        self.win32print.papers[DEFAULT] = []
        self.open_window()
        self.assertEqual((self.offered(), self.panel.paper_combo.currentText()), (["プリンターの既定", "A4"], "A4"))
        self.assertTrue(self.panel.paper_combo.isEnabled())
        self.pick(self.panel.paper_combo, "")
        self.assertEqual((self.saved()["paper_size"], self.offered()), ("", ["プリンターの既定"]))
        self.assertFalse(self.panel.paper_combo.isEnabled())

    def test_only_the_sizes_that_can_really_be_used_are_offered(self):
        """「はがき」を選んでも PDF は A4 に、「SRA3」や「A3ノビ」は A3 に、何も言わずに出てしまう。"""
        usable = ["A4", "A4R", "ISO A3", "JIS B5", "Letter (8.5 x 11 in)"]
        others = ["はがき", "A3ノビ", "SRA3", "A3+", "A4 Extra", "封筒 B5", "B5 (ISO)", "Tabloid"]
        self.win32print.papers[DEFAULT] = usable + others
        self.win32print.papers[SLIPS] = ["はがき"]
        self.manager.add_files(["C:/a.pdf"])
        self.open_window()
        self.assertEqual(self.offered(), ["プリンターの既定", *usable])
        self.pick(self.panel.paper_combo, "A4")
        # 使える用紙が 1 つも無いプリンターへ替えたら、A4 の指定も外す（残すと、全部が失敗して直しようがない）。
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual((self.offered(), self.job("a.pdf").paper_size), (["プリンターの既定"], ""))

    def test_the_size_in_force_is_shown_under_the_name_the_new_printer_uses(self):
        """中では A4 のままなのに「プリンターの既定」と出る。既定に戻したくても、同じ項目は選び直せない。"""
        self.manager.add_files(["C:/a.pdf"])
        self.open_window()
        self.pick(self.panel.paper_combo, "A4")
        self.answer(PrinterSelectorDialog, self.choose_printer(COLOR))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.panel.paper_combo.currentText(), "A4 210 x 297 mm")
        self.pick(self.panel.paper_combo, "")
        self.assertEqual((self.context.settings.paper_size, self.job("a.pdf").paper_size), ("", ""))


class PdfScalePerPrinterTest(SettingsTestCase):
    def test_each_printer_remembers_its_own_scale(self):
        """縮小率は、機械ごとの余白に合わせて決めるもの。1 台で変えたら全部変わる、では困る。"""
        self.open_window()
        self.panel.pdf_scale_spin.setValue(97)
        self.assertIn(DEFAULT, self.panel.pdf_scale_spin.toolTip())
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.panel.pdf_scale_spin.value(), 100)
        self.assertFalse(self.panel.pdf_scale_reset_button.isEnabled())
        self.panel.pdf_scale_spin.setValue(80)
        self.assertEqual(self.saved()["pdf_printer_scale"], {DEFAULT: 97, SLIPS: 80})

        self.panel.pdf_scale_reset_button.click()
        self.assertEqual(self.panel.pdf_scale_spin.value(), 100)
        self.assertEqual(self.saved()["pdf_printer_scale"], {DEFAULT: 97}, "ほかのプリンターのぶんは残す")
        self.panel.use_default_radio.click()
        self.assertEqual(self.panel.pdf_scale_spin.value(), 97)
        self.assertTrue(self.panel.pdf_scale_reset_button.isEnabled())

    def test_without_a_printer_the_scale_is_shown_but_cannot_be_reset(self):
        """どのプリンターのことか決まらないうちは、触らせない。"""
        self.win32print.default = ""
        self.context.settings.pdf_scale_percent = 90
        self.open_window()
        self.assertEqual(self.panel.pdf_scale_spin.value(), 90)
        self.assertFalse(self.panel.pdf_scale_spin.isEnabled())
        self.assertFalse(self.panel.pdf_scale_reset_button.isEnabled())
        self.panel.pdf_scale_reset_requested.emit()
        self.panel.pdf_scale_percent_changed.emit(85)
        self.assertEqual((self.context.settings.pdf_scale_percent, self.context.settings.pdf_printer_scale), (85, {}))

    def test_resetting_a_printer_that_was_never_changed_is_harmless(self):
        """決めていないものを消そうとして止まらない。"""
        self.open_window()
        self.panel.pdf_scale_reset_requested.emit()
        self.assertEqual(self.context.settings.pdf_printer_scale, {})


class LanguageTest(SettingsTestCase):
    def test_the_whole_window_changes_at_once_and_stays_that_way(self):
        """言葉が混ざった画面だと、日本語を読まない社員が使えない。"""
        self.manager.add_files(["C:/a.pdf"])
        window = self.open_window()
        self.pick(self.panel.language_combo, "en")
        self.assertEqual(window.windowTitle(), "Raku Print")
        self.assertEqual(window.file_menu.title(), "File")
        self.assertEqual(window.start_print_action.text(), "Start Printing")
        self.assertEqual(window.statusBar().currentMessage(), "Jobs: 1 | Done: 0 | Failed: 0")
        self.assertEqual(self.panel.copies_label.text(), "Copies:")
        header = self.files.model().headerData(1, QtCore.Qt.Horizontal)
        self.assertEqual(header, i18n.TRANSLATIONS["en"]["table_file"])
        self.assertEqual(self.saved()["language_mode"], "en")
        self.reopen()
        self.assertEqual(self.panel.language_combo.currentData(), "en")

    def test_changing_the_language_keeps_the_settings_and_the_list(self):
        """言葉を変えただけで、部数や両面が初期値に戻ると、気づかないまま印刷する。"""
        self.manager.add_files(["C:/a.pdf"])
        self.manager.set_job_printer(self.job("a.pdf").id, COLOR)
        self.open_window()
        self.panel.copies_spin.setValue(2)
        self.pick(self.panel.duplex_combo, "短辺とじ")
        self.pick(self.panel.paper_combo, "A3")
        self.pick(self.panel.excel_orientation_combo, "ask")
        self.pick(self.panel.pdf_scale_mode_combo, "none")
        before = self.saved()
        for language in ("en", "ko", "zh", "ja"):
            with self.subTest(language=language):
                self.pick(self.panel.language_combo, language)
                self.assertEqual(self.saved(), before | {"language_mode": language})
                self.assertEqual(self.panel.duplex_combo.currentData(), "短辺とじ")
                self.assertEqual(self.panel.paper_combo.currentData(), "A3")
                self.assertEqual(self.panel.excel_orientation_combo.currentData(), "ask")
                self.assertEqual(self.panel.pdf_scale_mode_combo.currentData(), "none")
        job = self.job("a.pdf")
        self.assertEqual((job.printer_name, job.copies, job.duplex.value, job.paper_size), (COLOR, 2, "短辺とじ", "A3"))

    def test_follow_system_uses_the_language_of_windows(self):
        """「OSに合わせる」が、いつも日本語になってしまわない。"""
        self.context.settings.language_mode = "ja"
        self.patch(i18n, "detect_system_language", return_value="ko")
        self.open_window()
        self.pick(self.panel.language_combo, "system")
        self.assertEqual(current_language(), "ko")
        self.assertEqual(self.saved()["language_mode"], "system")

    def test_an_open_preview_window_is_translated_too(self):
        """プレビューの窓だけ、前の言葉で残らない。"""
        window = self.open_window()
        window.preview_toggle_action.trigger()
        self.pick(self.panel.language_combo, "en")
        self.assertEqual(window._preview_window.windowTitle(), i18n.TRANSLATIONS["en"]["preview_title"])


class ThemeTest(SettingsTestCase):
    def test_the_theme_changes_at_once_and_is_remembered(self):
        """暗い画面を選んだのに、次の起動で白く戻らない（色そのものは test_theme.py が確かめる）。"""
        applied = self.patch(main_window, "apply_theme")
        self.open_window()
        self.pick(self.panel.theme_combo, "dark")
        applied.assert_called_once_with(self.app, "dark")
        self.assertEqual(self.saved()["theme_mode"], "dark")
        self.reopen()
        self.assertEqual(self.panel.theme_combo.currentData(), "dark")

    def test_the_letters_change_together_with_the_language(self):
        """字の形は、見た目（apply_theme）が言語に合わせて決める。言語だけ替えると、次の起動まで、前の言語の字で出る。"""
        applied = self.patch(main_window, "apply_theme", side_effect=lambda *_args: seen.append(current_language()))
        seen: list[str] = []
        self.open_window()
        self.pick(self.panel.theme_combo, "dark")
        self.pick(self.panel.language_combo, "zh")
        applied.assert_called_with(self.app, "dark")
        self.assertEqual(seen, ["ja", "zh"])


if __name__ == "__main__":
    unittest.main()
