"""メイン画面（app/ui/main_window.py）: ファイルを足す・プリンターを決める・ダイアログを開く・プレビュー。

印刷そのものは test_main_window_printing.py、設定の保存は test_main_window_settings.py。
"""

import json
import os
import re
import unittest
from pathlib import Path

import pywintypes
from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.backend.excel_backend import ExcelBackend
from app.controller import update_manager
from app.i18n import set_language, t
from app.model.print_job import JobStatus
from app.ui import document_preview_panel, main_window
from app.ui.about_dialog import AboutDialog
from app.ui.excel_sheet_selector import ExcelSheetSelectorDialog
from app.ui.log_summary_dialog import LogSummaryDialog
from app.ui.main_window import MainWindow
from app.ui.pdf_options_dialog import PdfOptionsDialog
from app.ui.preview_window import PreviewWindow
from app.ui.printer_selector import PrinterSelectorDialog
from app.ui.usage_dialog import UsageDialog
from tests.support import WindowsShown
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, Button, MainWindowTestCase, No, Yes, drop, file_urls


class StartingTest(MainWindowTestCase):
    def test_only_the_main_window_appears(self):
        """起動の途中で、ほかの窓が一瞬でも見えると、使う人には「何か変なものが出た」になる。"""
        shown = WindowsShown(self.app)
        self.addCleanup(shown.stop)
        window = self.open_window()
        self.assertEqual(shown.seen, [window])


class AddingFilesTest(MainWindowTestCase):
    def test_files_dropped_on_the_list_are_added(self):
        """いちばん使われる入り口。落としたのに並ばないと、何も印刷できない。"""
        window = self.open_window()
        dropped = file_urls("C:/書類/見積.pdf", "C:/書類/表.xlsx")
        self.assertTrue(drop(self.files, dropped, QtCore.QPoint(20, 20), QtCore.Qt.CopyAction))
        self.process_events()
        self.assertEqual((self.file_names(), self.messages), (["見積.pdf", "表.xlsx"], []))
        self.assertEqual(window.statusBar().currentMessage(), "ジョブ数: 2 | 完了: 0 | 失敗: 0")

    def test_the_files_chosen_in_the_dialog_are_added(self):
        """「ファイル追加」で選んだものが、選んだとおりに並ぶ。"""
        chosen = self.patch(QtWidgets.QFileDialog, "getOpenFileNames", return_value=(["C:/a.pdf", "C:/b.docx"], ""))
        self.open_window().add_files_action.trigger()
        self.assertEqual(self.file_names(), ["a.pdf", "b.docx"])
        offered = chosen.call_args.args[3]
        for extension in ("pdf", "doc", "docx", "xls", "xlsx", "xlsm", "ppt", "pptx"):
            self.assertIn(f"*.{extension}", re.split(r"[ ()]", offered))

    def test_a_folder_is_added_with_everything_below_it(self):
        """フォルダーごと足したとき、下の階層のぶんが抜けると、印刷漏れに気づけない。"""
        (self.folder / "書類" / "4月").mkdir(parents=True)
        for name in ("書類/a.pdf", "書類/4月/b.xlsx", "書類/4月/メモ.txt"):
            (self.folder / name).write_bytes(b"")
        self.patch(QtWidgets.QFileDialog, "getExistingDirectory", return_value=str(self.folder / "書類"))
        self.open_window().add_folder_action.trigger()
        self.assertEqual(sorted(self.file_names()), ["a.pdf", "b.xlsx"])

    def test_cancelling_the_file_dialogs_changes_nothing(self):
        """選ぶのをやめただけで、並べてあったものが変わってはいけない。"""
        self.patch(QtWidgets.QFileDialog, "getOpenFileNames", return_value=([], ""))
        self.patch(QtWidgets.QFileDialog, "getExistingDirectory", return_value="")
        self.manager.add_files(["C:/a.pdf"])
        window = self.open_window()
        window.add_files_action.trigger()
        window.add_folder_action.trigger()
        self.process_events()
        self.assertEqual((self.file_names(), self.messages), (["a.pdf"], []))

    def test_a_folder_dropped_on_the_list_is_added_with_its_files(self):
        """使い方の画面は「フォルダー追加（ドラッグ&ドロップでも可）」と言うのに、落としても何も起きない。"""
        for name in ("書類/a.pdf", "書類/4月/b.xlsx", "2024.pdf/c.docx"):
            (self.folder / name).parent.mkdir(parents=True, exist_ok=True)
            (self.folder / name).write_bytes(b"")
        self.open_window()
        dropped = file_urls(str(self.folder / "書類"), str(self.folder / "2024.pdf"), "C:/d.pdf")
        self.assertTrue(drop(self.files, dropped, QtCore.QPoint(20, 20), QtCore.Qt.CopyAction))
        self.assertCountEqual(self.file_names(), ["a.pdf", "b.xlsx", "c.docx", "d.pdf"])

    def test_what_cannot_be_printed_is_told(self):
        """落としても何も起きないと、落とし方が悪いのかと、何度もやり直す。

        落とした側（エクスプローラー）は、こちらが返事をするまで固まるので、知らせるのは、受け取ったあと。
        """
        self.open_window()
        names = [f"写真{number:02}.jpg" for number in range(12)]
        for given, told in (
            (["C:/a.pdf", "C:/メモ.txt"], "メモ.txt"),
            ([f"C:/{name}" for name in names[:10]], "\n".join(names[:10])),
            ([f"C:/{name}" for name in names], "\n".join([*names[:10], "ほか 2 件"])),
        ):
            with self.subTest(given=given):
                self.messages.clear()
                self.assertTrue(drop(self.files, file_urls(*given), QtCore.QPoint(20, 20), QtCore.Qt.CopyAction))
                self.assertEqual(self.messages, [])
                self.process_events()
                kinds = ".pdf .doc .docx .xls .xlsx .xlsm .ppt .pptx"
                reason = "印刷できるファイルが見つからず、一覧に足しませんでした:"
                text = f"{reason}\n\n{told}\n\n印刷できるファイルの種類:\n{kinds}"
                self.assertEqual(self.messages, [("information", text)])
        self.assertEqual(self.file_names(), ["a.pdf"])

    def test_a_folder_without_anything_to_print_is_told(self):
        """フォルダーを選んだのに一覧が空のままだと、選べていないと思う。"""
        (self.folder / "写真").mkdir()
        self.patch(QtWidgets.QFileDialog, "getExistingDirectory", return_value=str(self.folder / "写真"))
        self.open_window().add_folder_action.trigger()
        self.process_events()
        [(_kind, text)] = self.messages
        self.assertIn("\n\n写真\n\n", text)

    def test_the_file_dialog_speaks_the_chosen_language(self):
        """英語や韓国語の画面で、選べるファイルの種類だけが日本語で出る。"""
        ask = self.patch(QtWidgets.QFileDialog, "getOpenFileNames", return_value=([], ""))
        window = self.open_window()
        labels = []
        for language in ("ja", "en", "ko", "zh"):
            set_language(language)
            window.add_files_action.trigger()
            labels.append(ask.call_args.args[3].split(" (")[0])
        self.assertEqual(labels[0], "印刷できるファイル")
        self.assertEqual(len(set(labels)), 4)


class SelectionActionsTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.manager.add_files(["C:/a.pdf", "C:/b.xlsx", "C:/c.xlsx"])
        self.open_window()

    def enabled(self) -> set[str]:
        names = "print_selected printer_selected pdf_options excel_sheets move_up move_down delete".split()
        return {name for name in names if getattr(self.window, f"{name}_action").isEnabled()}

    def test_the_buttons_follow_what_is_selected(self):
        """押せるのに何も起きないボタン・押したいのに押せないボタンがあると、壊れたように見える。"""
        always = {"print_selected", "printer_selected", "delete"}
        self.files.clearSelection()
        self.assertEqual(self.enabled(), set())
        self.select("a.pdf")
        self.assertEqual(self.enabled(), always | {"pdf_options", "move_down"})
        self.select("b.xlsx")
        self.assertEqual(self.enabled(), always | {"excel_sheets", "move_up", "move_down"})
        self.select("b.xlsx", "c.xlsx")
        self.assertEqual(self.enabled(), always | {"move_up"}, "シート選びは 1 ファイルずつ")

    def test_the_shortcuts_in_the_usage_work(self):
        """使い方のとおりに押したのに、何も起きない（別のことが起きる）と、書いていないより悪い。"""
        for language in ("ja", "en", "ko", "zh"):
            self.window._on_language_changed(language)
            told = {name: keys for keys, name in re.findall(r"^- `(.+)`: \*\*([^*]+)\*\*$", t("usage_body"), re.M)}
            self.assertEqual(
                told.pop(t("action_delete_selected")), "Delete"
            )  # 一覧が受け取る（test_file_list_view.py）
            actions = [action for action in self.window.findChildren(QtGui.QAction) if action.shortcuts()]
            works = {action.iconText(): [keys.toString() for keys in action.shortcuts()] for action in actions}
            with self.subTest(language=language):
                self.assertEqual({name: keys[0] for name, keys in works.items()}, told)
        self.assertEqual(works[t("button_start_printing")], ["Ctrl+Enter", "Ctrl+Return"])

    def test_the_move_buttons_change_the_printing_order(self):
        """並び順は、そのまま紙の出てくる順になる。"""
        self.select("b.xlsx")
        self.window.move_up_action.trigger()
        self.assertEqual(self.file_names(), ["b.xlsx", "a.pdf", "c.xlsx"])
        self.process_events()
        self.window.move_down_action.trigger()
        self.assertEqual(self.file_names(), ["a.pdf", "b.xlsx", "c.xlsx"])

    def test_the_delete_button_asks_first(self):
        """並べ直した一覧を、押し間違いで消さない。"""
        self.select("a.pdf", "b.xlsx")
        self.reply = No
        self.window.delete_action.trigger()
        self.assertEqual(
            self.messages, [("question", "選択した 2 件を一覧から外しますか？\nファイルそのものは消えません。")]
        )
        self.assertEqual(len(self.file_names()), 3)
        self.reply = Yes
        self.window.delete_action.trigger()
        self.assertEqual(self.file_names(), ["c.xlsx"])

    def test_the_window_fits_on_the_screen_of_a_notebook(self):
        """Full HD のノートは、Windows の標準（150 %）だと 1280x720。はみ出すと、右の設定も下の件数も見えない。"""
        screen = self.patch(MainWindow, "screen").return_value
        for room, expected in (((1280, 672), (1264, 632)), ((1920, 1032), (1366, 768))):
            with self.subTest(room=room):
                screen.availableSize.return_value = QtCore.QSize(*room)
                window = self.open_window()
                self.assertEqual(window.size().toTuple(), expected)
                window.resize(100, 100)
                self.assertEqual(window.size().toTuple(), expected)

    def test_every_button_fits_in_the_smallest_window(self):
        """いちばん長い英語でも、どのボタンも「»」の中に隠れない。文を少し長くしただけで隠れても、作った人は気付かない。"""
        # 画面を出さないテストには字が無く、幅が本物とまるで違う。どの Windows にもある英語の字だけ、読み込む。
        font = QtGui.QFontDatabase.addApplicationFont(str(Path(os.environ["SystemRoot"], "Fonts", "segoeui.ttf")))
        self.addCleanup(QtGui.QFontDatabase.removeApplicationFont, font)
        self.assertEqual(QtGui.QFontDatabase.applicationFontFamilies(font), ["Segoe UI"])
        set_language("en")
        self.dress()
        screen = self.patch(MainWindow, "screen").return_value
        screen.availableSize.return_value = QtCore.QSize(1280, 672)
        window = self.open_window()
        self.process_events()
        self.assertEqual(window.width(), 1264)
        bar = window.command_bar
        self.assertEqual([action.text() for action in bar.actions() if not bar.widgetForAction(action).isVisible()], [])

    def test_the_counts_stay_after_using_a_menu(self):
        """メニューを開いただけで「完了・失敗」の数が消えると、失敗があったのかどうか、次に何か変わるまで分からない。"""
        window = self.window
        window.file_menu.popup(window.mapToGlobal(QtCore.QPoint(10, 30)))
        window.file_menu.setActiveAction(window.add_files_action)
        self.process_events()
        window.file_menu.close()
        self.process_events()
        self.assertEqual(window.statusBar().currentMessage(), "ジョブ数: 3 | 完了: 0 | 失敗: 0")


class ChoosingAPrinterTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.manager.add_files(["C:/a.pdf", "C:/b.docx", "C:/c.docx"])

    def test_double_clicking_the_printer_column_changes_only_that_row(self):
        """1 件だけ別のプリンターに出す。ほかの行まで変わると、全部が違うプリンターから出る。"""
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        where = self.files.visualRect(self.files.model().index(1, 7)).center()
        self.files.scrollTo(self.files.model().index(1, 7))
        where = self.files.visualRect(self.files.model().index(1, 7)).center()
        QtTest.QTest.mouseClick(self.files.viewport(), QtCore.Qt.LeftButton, QtCore.Qt.NoModifier, where)
        QtTest.QTest.mouseDClick(self.files.viewport(), QtCore.Qt.LeftButton, QtCore.Qt.NoModifier, where)
        self.assertEqual(self.printers(), {"a.pdf": DEFAULT, "b.docx": SLIPS, "c.docx": DEFAULT})
        self.assertEqual(self.files.model().index(1, 7).data(), SLIPS)

    def test_the_printer_of_the_row_is_already_marked_in_the_dialog(self):
        """開いてすぐ OK を押しても、今のプリンターのままになる。"""
        self.open_window()
        self.manager.set_job_printer(self.job("b.docx").id, COLOR)

        def just_ok(dialog):
            self.assertEqual(dialog.selected_printer(), COLOR)
            self.press(dialog, Button.Ok)

        self.answer(PrinterSelectorDialog, just_ok)
        self.files.printer_requested.emit(self.job("b.docx").id)
        self.assertEqual(self.job("b.docx").printer_name, COLOR)

    def test_cancelling_leaves_the_printer_alone(self):
        """見るだけ見てやめたときに、指定が変わらない。"""
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(None))
        self.files.printer_requested.emit(self.job("a.pdf").id)
        self.select("a.pdf")
        self.window.printer_selected_action.trigger()
        self.assertEqual(len(self.asked), 2)
        self.assertEqual(set(self.printers().values()), {DEFAULT})
        self.assertFalse(self.job("a.pdf").manual_printer)

    def test_a_row_that_has_gone_is_ignored(self):
        """一覧から消えた行の合図が遅れて届いても、止まらない。"""
        self.open_window()
        self.files.printer_requested.emit("もう無い")
        self.files.excel_sheets_requested.emit("もう無い")
        self.assertEqual(self.asked, [])

    def test_the_toolbar_sets_the_printer_of_every_selected_row(self):
        """選んだ行には全部、選んでいない行には 1 つも、指定が効かないこと。"""
        self.open_window()
        self.select("a.pdf", "c.docx")
        self.answer(PrinterSelectorDialog, self.choose_printer(COLOR))
        self.window.printer_selected_action.trigger()
        self.assertEqual(self.printers(), {"a.pdf": COLOR, "b.docx": DEFAULT, "c.docx": COLOR})

    def test_the_row_before_keeps_the_printer_it_was_given(self):
        """1 行ずつ決めていくとき、前の行が選ばれたままだと、次の行のプリンターが前の行にも付き、違う部屋で出る。"""
        self.open_window()
        for name, printer in (("a.pdf", SLIPS), ("b.docx", COLOR)):
            self.click(name)
            self.answer(PrinterSelectorDialog, self.choose_printer(printer))
            self.window.printer_selected_action.trigger()
        self.assertEqual(self.printers(), {"a.pdf": SLIPS, "b.docx": COLOR, "c.docx": DEFAULT})

    def test_giving_up_in_the_dialog_keeps_the_selection(self):
        """やめただけなら、選んだ行はそのまま。何十件も選び直しにしない。"""
        self.open_window()
        self.select("a.pdf", "c.docx")
        self.answer(PrinterSelectorDialog, lambda dialog: self.press(dialog, Button.Cancel))
        self.window.printer_selected_action.trigger()
        self.assertEqual(len(self.files.selected_job_ids()), 2)

    def test_nothing_is_asked_without_a_selection(self):
        """選んでいないのにプリンター選びが開くと、どこに効くのか分からない。"""
        self.open_window()
        self.files.clearSelection()
        self.window._on_printer_selected_action()
        self.window._on_pdf_options_action()
        self.window._on_excel_sheets_action()
        self.files.printer_selected_requested.emit([])
        self.assertEqual(self.asked, [])

    def test_switching_away_from_the_default_asks_which_printer_and_uses_it(self):
        """「プリンターを指定する」に変えたら、並んでいるものも全部そのプリンターへ出る。"""
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual(set(self.printers().values()), {SLIPS})
        self.assertIn(SLIPS, self.panel.printer_label.text())
        self.assertEqual(self.context.settings.selected_printer, SLIPS)
        self.assertFalse(self.context.settings.use_default_printer)

        self.panel.use_default_radio.click()
        self.assertEqual(set(self.printers().values()), {DEFAULT})
        self.assertEqual(len(self.asked), 1, "もう選んであるなら、もう一度は聞かない")
        self.panel.select_printer_radio.click()
        self.assertEqual(set(self.printers().values()), {SLIPS})
        self.assertEqual(len(self.asked), 1, "もう選んであるなら、もう一度は聞かない")

    def test_the_printer_button_changes_the_chosen_printer(self):
        """指定するプリンターをあとから変えたら、並んでいるものにも効く。キャンセルなら変わらない。"""
        self.context.settings.use_default_printer = False
        self.context.settings.selected_printer = SLIPS
        self.manager.apply_rules()
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(None))
        self.panel.select_printer_button.click()
        self.assertEqual(self.context.settings.selected_printer, SLIPS)
        self.answer(PrinterSelectorDialog, self.choose_printer(COLOR))
        self.panel.select_printer_button.click()
        self.assertEqual(set(self.printers().values()), {COLOR})

    def test_a_printer_set_by_hand_survives_a_change_of_the_common_printer(self):
        """手で決めた 1 件が、全体の設定を変えたとたんに戻ると、違うプリンターから出る。"""
        self.manager.set_job_printer(self.job("b.docx").id, COLOR)
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(SLIPS))
        self.panel.select_printer_radio.click()
        self.assertEqual(self.printers(), {"a.pdf": SLIPS, "b.docx": COLOR, "c.docx": SLIPS})

    def test_ok_without_choosing_keeps_the_printer(self):
        """電源の切れたプリンターは一覧に出ず、印が付かない。そのまま OK で指定が消え、全部が既定の 1 台から出る。"""
        self.context.settings.use_default_printer = False
        self.context.settings.selected_printer = SLIPS
        self.manager.apply_rules()
        self.win32print.printers.remove(SLIPS)
        self.open_window()
        self.answer(PrinterSelectorDialog, lambda dialog: self.press(dialog, Button.Ok))
        self.panel.select_printer_button.click()
        self.assertEqual(self.context.settings.selected_printer, SLIPS)
        self.assertEqual(set(self.printers().values()), {SLIPS})

    def test_choosing_no_printer_goes_back_to_the_default(self):
        """「プリンターを指定」に替えて何も選ばずに閉じたら、元の「既定」に戻る。出し先の無いまま印刷させない。"""
        self.open_window()
        self.answer(PrinterSelectorDialog, self.choose_printer(None))
        self.panel.select_printer_radio.click()
        self.assertTrue(self.panel.use_default_radio.isChecked())
        self.assertTrue(self.context.settings.use_default_printer)
        self.assertEqual(set(self.printers().values()), {DEFAULT})

    def test_the_panel_names_the_printer_that_new_files_really_go_to(self):
        """ほかのアプリで印刷しただけで、Windows の既定が変わることがある。前の名前を信じて、大量に刷ってしまう。"""
        self.open_window()
        self.win32print.default = COLOR
        self.manager.add_files(["C:/new.pdf"])
        self.assertEqual(self.job("new.pdf").printer_name, COLOR)
        self.assertIn(COLOR, self.panel.printer_label.text())


class RulesTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.manager.add_files(["C:/a.pdf", "C:/b.docx"])
        self.open_window()

    def rule_combo(self, extension: str) -> QtWidgets.QComboBox:
        table = self.panel.rules_table
        [row] = [row for row in range(table.rowCount()) if table.item(row, 0).text() == extension]
        return table.cellWidget(row, 1)

    def saved_rules(self) -> dict:
        return json.loads(self.context.rules_path.read_text(encoding="utf-8"))

    def test_choosing_a_printer_for_a_kind_of_file_applies_and_is_saved(self):
        """「PDF は伝票プリンター」が、今の一覧にも、次に開いたときにも効く。"""
        self.pick(self.rule_combo(".pdf"), SLIPS)
        self.assertEqual(self.printers(), {"a.pdf": SLIPS, "b.docx": DEFAULT})
        self.assertEqual(self.saved_rules()[".pdf"], {"printer": SLIPS})
        self.assertEqual(self.rule_combo(".pdf").currentText(), SLIPS)

    def test_a_new_kind_of_file_starts_without_a_printer(self):
        """足しただけで、どこかのプリンターに決まってしまわない。"""
        self.patch(QtWidgets.QInputDialog, "getText", return_value=("ODS", True))
        self.panel.rule_add_button.click()
        self.assertEqual(self.saved_rules()[".ods"], {"printer": ""})
        self.assertEqual(self.rule_combo(".ods").currentText(), "自動")

    def test_adding_a_kind_that_exists_keeps_its_printer(self):
        """同じ拡張子をもう一度足しても、決めてあったプリンターが消えない。"""
        self.pick(self.rule_combo(".pdf"), SLIPS)
        self.patch(QtWidgets.QInputDialog, "getText", return_value=("pdf", True))
        self.panel.rule_add_button.click()
        self.assertEqual(self.messages, [("information", "すでに追加されています。")])
        self.assertEqual(self.saved_rules()[".pdf"], {"printer": SLIPS})
        self.assertEqual(self.job("a.pdf").printer_name, SLIPS)

    def test_removing_rules_sends_those_files_back_to_the_common_printer(self):
        """消したルールが、並んでいるファイルに残らない。"""
        self.pick(self.rule_combo(".pdf"), SLIPS)
        self.panel.rule_remove_requested.emit([".pdf", ".doc"])
        self.assertNotIn(".pdf", self.saved_rules())
        self.assertNotIn(".doc", self.saved_rules())
        self.assertIn(".docx", self.saved_rules())
        self.assertEqual(self.job("a.pdf").printer_name, DEFAULT)

    def test_after_removing_a_rule_the_keyboard_stays_in_the_table(self):
        """［削除］は、消したあと、押せなくなる。キーボードが隣の［追加］へ移ると、もう一度押した人に、足す窓が開く。"""
        self.rule_combo(".pdf").setFocus()
        self.panel.rule_remove_button.setFocus()
        QtTest.QTest.keyClick(self.panel.rule_remove_button, QtCore.Qt.Key_Space)
        self.process_events()
        self.assertNotIn(".pdf", self.context.rules)
        self.assertIs(self.window.focusWidget(), self.panel.rules_table)

    def test_removing_nothing_changes_nothing(self):
        """空の削除で、一覧のプリンターが割り当て直されない。"""
        self.manager.set_job_printer(self.job("a.pdf").id, COLOR)
        self.panel.rule_remove_requested.emit([])
        self.assertEqual(self.job("a.pdf").printer_name, COLOR)

    def test_the_two_menu_items_differ_in_what_they_do_to_rows_set_by_hand(self):
        """「手動は保護」と「全部上書き」が逆になると、手で決めたプリンターが黙って消える。"""
        self.pick(self.rule_combo(".pdf"), SLIPS)
        self.manager.set_job_printer(self.job("a.pdf").id, COLOR)
        self.window.apply_rules_action.trigger()
        self.assertEqual(self.job("a.pdf").printer_name, COLOR)
        self.window.apply_rules_force_action.trigger()
        self.assertEqual(self.job("a.pdf").printer_name, SLIPS)

    def test_removing_a_rule_leaves_printers_set_by_hand_alone(self):
        """関係のない種類のルールを消しただけで、手で決めておいた伝票が、いつものプリンターから出てしまう。"""
        self.manager.set_job_printer(self.job("b.docx").id, SLIPS)
        self.panel.rule_remove_requested.emit([".ppt"])
        self.assertEqual(self.job("b.docx").printer_name, SLIPS)
        self.assertTrue(self.job("b.docx").manual_printer)

    def test_the_rules_table_stays_put_while_a_printer_is_chosen(self):
        """矢印キーで選ぶと、1 つ動いたところで欄が消えて先へ進めない。マウスでも、選ぶたびに表が先頭へ戻る。"""
        for number in range(10):
            self.panel.rule_add_requested.emit(f".a{number}")
        table = self.panel.rules_table
        last = table.rowCount() - 1
        table.cellWidget(last, 1).setFocus()
        table.scrollToBottom()
        bars = (table.verticalScrollBar(), self.panel._scroll_area.verticalScrollBar())
        self.panel._scroll_area.ensureWidgetVisible(table.cellWidget(last, 1))
        self.process_events()
        positions = [bar.value() for bar in bars]
        self.assertGreater(min(positions), 0)
        for expected in (COLOR, SLIPS):
            table.cellWidget(last, 1).setFocus()
            QtTest.QTest.keyClick(table.cellWidget(last, 1), QtCore.Qt.Key_Down)
            self.process_events()
            self.assertEqual(self.context.rules[".xlsx"], {"printer": expected})
            self.assertIs(self.app.focusWidget(), table.cellWidget(last, 1), "続けて押せる")
            self.assertEqual([bar.value() for bar in bars], positions)


class ExcelSheetsTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.sheets = self.patch(ExcelBackend, "list_sheets", return_value=["売上", "仕入", "控え"])
        self.manager.add_files(["C:/表.xlsx", "C:/b.pdf"])
        self.open_window()
        self.select("表.xlsx")

    def test_only_the_ticked_sheets_are_kept_for_the_file(self):
        """印刷しないシートを外したつもりが、全部出てしまわない。"""

        def untick(dialog):
            dialog.list_widget.item(2).setCheckState(QtCore.Qt.Unchecked)
            self.press(dialog, Button.Ok)

        self.answer(ExcelSheetSelectorDialog, untick)
        self.window.excel_sheets_action.trigger()
        self.sheets.assert_called_once_with(str(Path("C:/表.xlsx")))
        self.assertEqual(self.job("表.xlsx").excel_sheets, ["売上", "仕入"])

        opened = []
        self.answer(ExcelSheetSelectorDialog, lambda dialog: opened.append(dialog.selected_sheets()))
        self.select("表.xlsx")
        self.window.excel_sheets_action.trigger()
        self.assertEqual(opened, [["売上", "仕入"]], "もう一度開くと、前に選んだものに印が付いている")

    def test_cancelling_keeps_the_sheets(self):
        """やめたときに、選んであったシートが変わらない。"""
        self.job("表.xlsx").excel_sheets = ["控え"]
        self.answer(ExcelSheetSelectorDialog, lambda dialog: (dialog.select_all_button.click(), dialog.reject()))
        self.window.excel_sheets_action.trigger()
        self.assertEqual(self.job("表.xlsx").excel_sheets, ["控え"])

    def test_a_workbook_that_cannot_be_read_is_reported(self):
        """パスワード付きや壊れたファイルで、何も言わずに終わらない。"""
        details = (0, "Microsoft Excel", "開けません", None, 0, -2146827284)
        self.sheets.side_effect = pywintypes.com_error(-2147352567, "例外が発生しました。", details, None)
        self.window.excel_sheets_action.trigger()
        self.assertEqual(self.messages, [("warning", "開けません")])
        self.assertEqual(self.job("表.xlsx").excel_sheets, [])

    def test_ticking_every_sheet_means_the_whole_workbook(self):
        """選ぶ画面に、グラフだけのシートは並ばない。全部選んだのに名前で覚えると、グラフだけが黙って抜ける。"""
        self.job("表.xlsx").excel_sheets = ["控え"]

        def tick_all(dialog):
            dialog.select_all_button.click()
            self.press(dialog, Button.Ok)

        self.answer(ExcelSheetSelectorDialog, tick_all)
        self.window.excel_sheets_action.trigger()
        self.assertEqual(self.job("表.xlsx").excel_sheets, [])

    def test_choosing_sheets_refreshes_the_preview(self):
        """シートを選び直しても、行を選び直すまで、プレビューには前のシートが出たままになる。"""
        shown = self.patch(self.window.preview_panel, "set_jobs")
        self.window.preview_toggle_action.trigger()
        shown.reset_mock()
        self.answer(ExcelSheetSelectorDialog, lambda dialog: self.press(dialog, Button.Ok))
        self.window.excel_sheets_action.trigger()
        shown.assert_called_with([self.job("表.xlsx")])


class PdfOptionsTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.manager.add_files(["C:/a.pdf", "C:/b.docx", "C:/c.pdf"])
        self.open_window()

    def options(self, name: str) -> tuple:
        job = self.job(name)
        return job.pdf_scale_mode, job.pdf_scale_percent, job.pdf_auto_rotate, job.pdf_center

    def set_options(self, *options, **more):
        self.select("a.pdf", "b.docx")
        self.press_options(*options, **more)

    def press_options(self, mode: str, percent: str, rotate: str, center: str, value: int = 100, button=Button.Ok):
        def fill(dialog):
            self.pick(dialog.scale_mode_combo, mode)
            self.pick(dialog.scale_percent_combo, percent)
            dialog.scale_percent_spin.setValue(value)
            self.pick(dialog.auto_rotate_combo, rotate)
            self.pick(dialog.center_combo, center)
            self.press(dialog, button)

        self.answer(PdfOptionsDialog, fill)
        self.window.pdf_options_action.trigger()

    def test_the_options_go_to_the_selected_pdfs_only(self):
        """選んだ PDF にだけ効く。選んでいない PDF の大きさまで変わってはいけない。"""
        self.set_options("none", "custom", "off", "off", value=85)
        self.assertEqual(self.options("a.pdf"), ("none", 85, False, False))
        self.assertEqual(self.options("b.docx"), (None, None, None, None))
        self.assertEqual(self.options("c.pdf"), (None, None, None, None))

    def test_the_file_before_keeps_the_options_it_was_given(self):
        """1 つずつ決めていくとき、前のファイルが選ばれたままだと、次のファイルの大きさが、前のファイルにも付く。"""
        for name, value in (("a.pdf", 70), ("c.pdf", 85)):
            self.click(name)
            self.press_options("none", "custom", "keep", "keep", value=value)
        self.assertEqual([self.options(name)[1] for name in ("a.pdf", "c.pdf")], [70, 85])

    def test_keep_changes_nothing_and_default_goes_back_to_the_common_setting(self):
        """「変更しない」で前の指定が消えたり、「共通設定に従う」で残ったりしない。"""
        self.set_options("fit", "custom", "on", "on", value=70)
        self.set_options("keep", "keep", "keep", "keep")
        self.assertEqual(self.options("a.pdf"), ("fit", 70, True, True))
        self.set_options("default", "default", "default", "default")
        self.assertEqual(self.options("a.pdf"), (None, None, None, None))

    def test_cancelling_changes_nothing(self):
        """いじってからやめた指定が、印刷に効かない。"""
        self.set_options("none", "custom", "off", "off", value=50, button=Button.Cancel)
        self.assertEqual(self.options("a.pdf"), (None, None, None, None))

    def test_a_selection_without_a_pdf_is_explained(self):
        """Word だけ選んでいるときに、効かない設定画面を出さない。"""
        self.files.pdf_options_requested.emit([self.job("b.docx").id])
        self.assertEqual(self.messages, [("information", "選択された行がありません。")])
        self.assertEqual(self.asked, [])


class HelpTest(MainWindowTestCase):
    def test_the_log_summary_lists_what_failed_and_why(self):
        """「なぜ出なかったのか」を、利用者が自分で見られるただ 1 つの場所。"""
        self.manager.add_files(["C:/a.pdf", "C:/b.pdf", "C:/c.pdf"])
        self.manager.set_job_status(self.job("b.pdf").id, JobStatus.FAILED, "ファイルが見つかりません。C:/b.pdf")
        self.manager.set_job_status(self.job("c.pdf").id, JobStatus.FAILED, "")
        self.job("c.pdf").summary = ""
        shown = []

        def read(dialog):
            table = dialog.table
            for row in range(table.rowCount()):
                shown.append(tuple(table.item(row, column).text() for column in range(3)))

        self.answer(LogSummaryDialog, read)
        self.open_window().log_summary_action.trigger()
        self.assertEqual(
            shown,
            [
                ("b.pdf", "ファイルが見つかりません。", "C:/b.pdf"),
                ("c.pdf", "印刷に失敗しました。", ""),
            ],
        )

    def test_the_help_menu_opens_the_usage_and_about_windows(self):
        """困ったときに開くところが、開かないままにならない。"""
        for kind in (UsageDialog, AboutDialog):
            self.answer(kind, lambda dialog: None)
        window = self.open_window()
        window.usage_action.trigger()
        window.about_action.trigger()
        self.assertEqual([type(dialog) for dialog in self.asked], [UsageDialog, AboutDialog])

    def test_check_for_updates_answers_even_when_there_is_nothing_new(self):
        """自分で「更新を確認」を押したときは、無いなら無いと返す。"""
        check = self.patch(update_manager.UpdateManager, "check_for_updates")
        self.open_window().check_updates_action.trigger()
        check.assert_called_once_with(manual=True)

    def test_news_about_updates_is_a_quiet_line_that_can_be_clicked(self):
        """仕事を止めずに知らせる。言葉を変えても、消えずに訳される。"""
        check = self.patch(update_manager.UpdateManager, "check_for_updates")
        window = self.open_window()
        self.assertFalse(window.update_notice.isVisible())
        window._update_manager._set_notice(lambda: t("update_notice_available_fmt", version="9.9.9"))
        self.assertTrue(window.update_notice.isVisible())
        self.assertEqual(window.update_notice.text(), "新しいバージョン 9.9.9 があります")
        window.update_notice.click()
        check.assert_called_once_with(manual=True)
        window._on_language_changed("en")
        self.assertEqual(window.update_notice.text(), "Version 9.9.9 is available")
        window._update_manager._set_notice(lambda: "")
        self.assertFalse(window.update_notice.isVisible())

    def test_an_update_waits_for_the_printing(self):
        window = self.open_window()
        self.assertFalse(window._update_manager._printing())
        self.manager.add_files(["C:/a.pdf"])
        self.backends.block_on = "a.pdf"
        window.start_print_action.trigger()
        self.assertTrue(self.backends.blocked.wait(10))
        self.assertTrue(window._update_manager._printing())
        self.backends.release.set()
        self.wait_for_printing()
        self.assertFalse(window._update_manager._printing())

    def test_updates_are_checked_soon_after_the_window_opens(self):
        """これが動かないと、直したものが利用者に届かない。"""
        check = self.patch(update_manager.UpdateManager, "check_on_startup")
        self.open_window()
        check.assert_called_once_with()


class PrinterPropertiesTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.opened = self.patch(main_window, "open_printer_properties")

    def test_the_properties_of_the_printer_in_use_are_opened(self):
        """別のプリンターの設定画面が開くと、関係のないプリンターの設定を変えてしまう。"""
        self.context.settings.selected_printer = SLIPS
        self.open_window()
        self.panel.printer_settings_button.click()
        self.opened.assert_called_once_with(DEFAULT)
        self.panel.select_printer_radio.click()
        self.panel.printer_settings_button.click()
        self.opened.assert_called_with(SLIPS)

    def test_a_failure_is_shown(self):
        """押しても何も起きない、で終わらせない。"""
        self.opened.side_effect = pywintypes.error(1801, "OpenPrinter", "プリンター名が無効です。")
        self.open_window()
        self.panel.printer_settings_button.click()
        self.assertEqual(self.messages, [("warning", "プリンター名が無効です。")])

    def test_a_pc_without_a_printer_is_told_so(self):
        """プリンターの無いパソコンでも窓は開き、何が足りないかを言う。"""
        self.win32print.printers = []
        self.win32print.default = ""
        self.open_window()
        self.assertEqual(self.panel.printer_label.text(), "印刷先: -")
        self.assertFalse(self.panel.paper_combo.isEnabled())
        self.panel.printer_settings_button.click()
        self.panel.pdf_test_button.click()
        self.assertEqual(self.messages, [("information", "プリンターが選ばれていません。")] * 2)
        self.opened.assert_not_called()

    def test_a_broken_print_spooler_does_not_stop_the_window_from_opening(self):
        """印刷スプーラーが止まっているだけで、アプリごと起動しなくなってはいけない。"""

        def broken(*_args):
            raise RuntimeError("RPC サーバーを利用できません。")

        self.patch(main_window, "list_printers", broken)
        self.patch(main_window, "get_default_printer_name", broken)
        window = self.open_window()
        self.assertTrue(window.isVisible())
        self.assertEqual(self.panel.printer_label.text(), "印刷先: -")


class TestPageTest(MainWindowTestCase):
    """「余白テスト印刷」。本物の QPrinter を、プリンターではなく PDF ファイルへ向けて使う。"""

    def setUp(self):
        super().setUp()
        self.target = self.folder / "余白テスト.pdf"
        self.names: list[str] = []
        real = main_window.QtPrintSupport.QPrinter
        target, names, windows = self.target, self.names, self.win32print

        class PdfFilePrinter(real):
            def __init__(self, mode) -> None:
                super().__init__(mode)
                self.setOutputFormat(real.PdfFormat)
                self.setOutputFileName(str(target))

            def setPrinterName(self, name: str) -> None:
                names.append(name)

            def printerName(self) -> str:  # 本物の Qt は、もう無い名前を無視して、既定のプリンターのままにする
                return names[-1] if names[-1] in windows.printers else windows.default

        self.patch(main_window.QtPrintSupport, "QPrinter", PdfFilePrinter)

    def test_the_page_shows_the_paper_and_the_printable_area_of_the_printer_in_use(self):
        """見切れるかどうかを確かめる紙。違うプリンター・違う用紙で出ると、確かめたことにならない。"""
        import pymupdf

        self.context.settings.paper_size = "A3"
        self.open_window()
        self.panel.pdf_test_button.click()
        self.assertEqual(self.names, [DEFAULT])
        self.assertEqual(self.messages, [])
        with pymupdf.open(str(self.target)) as document:
            self.assertEqual(document.page_count, 1)
            page = document[0]
            self.assertAlmostEqual(page.rect.width, 842, delta=2)
            self.assertAlmostEqual(page.rect.height, 1191, delta=2)
            frames = [one for one in page.get_drawings() if one["color"] and one["rect"].width > 500]
        dashed = [one for one in frames if one["dashes"] != "[] 0"]
        red = [one for one in frames if one["color"][0] > 0.8 and one["color"][1] < 0.3]
        self.assertEqual((len(dashed), len(red)), (1, 1))
        self.assertLess(red[0]["rect"].width, dashed[0]["rect"].width, "印字できる範囲は、紙より狭い")

    def test_a_printer_that_cannot_start_is_reported(self):
        """プリンターの電源が切れているときに、出たのかどうか分からないままにしない。"""
        self.target.mkdir()
        self.open_window()
        self.panel.pdf_test_button.click()
        self.assertEqual(self.messages, [("warning", t("pdf_refused_start", printer=DEFAULT))])

    def test_the_red_frame_is_exactly_where_the_printer_can_print(self):
        """枠がずれて右と下が切れると、「このプリンターは見切れる」と思って、要らない縮小をかけてしまう。"""
        import pymupdf

        def wide_edges(printer, _paper_size) -> bool:
            left_top_right_bottom = QtCore.QMarginsF(15, 10, 5, 20)
            printer.setPageLayout(
                QtGui.QPageLayout(
                    QtGui.QPageSize(QtGui.QPageSize.A4),
                    QtGui.QPageLayout.Portrait,
                    left_top_right_bottom,
                    QtGui.QPageLayout.Millimeter,
                )
            )
            return True

        self.patch(main_window, "apply_qt_paper_size", wide_edges)
        self.context.settings.paper_size = "A4"
        self.open_window()
        self.panel.pdf_test_button.click()
        with pymupdf.open(str(self.target)) as document:
            lines = [one for one in document[0].get_drawings() if one["color"] and one["rect"].width > 400]
        [red] = [one["rect"] for one in lines if one["color"][0] > 0.8 and one["color"][1] < 0.3]
        self.assertEqual([round(value / 72 * 25.4) for value in red], [15, 10, 205, 277], "A4 は 210 x 297 mm")

    def test_a_printer_that_is_gone_is_reported_instead_of_using_the_usual_one(self):
        """外したプリンターを選んだままだと、いつものプリンターの余白を見て、関係のない倍率を直し始める。"""
        self.context.settings.use_default_printer = False
        self.context.settings.selected_printer = "外したプリンター"
        self.open_window()
        self.panel.pdf_test_button.click()
        self.assertEqual(self.messages, [("warning", t("pdf_refused_printer", printer="外したプリンター"))])
        self.assertFalse(self.target.exists())

    def test_a_paper_the_printer_does_not_have_is_reported_instead_of_using_another_one(self):
        """はがきの余白を確かめたつもりが、出てくるのは A4 の枠。はがきの端が切れるかどうかは、分からないまま。"""
        self.win32print.papers[DEFAULT] = []  # 用紙の一覧を答えないプリンターでは、前に選んだ用紙が残っている
        self.context.settings.paper_size = "はがき"
        self.open_window()
        self.panel.pdf_test_button.click()
        self.assertEqual(self.messages, [("warning", t("pdf_refused_paper", printer=DEFAULT, paper="はがき"))])
        self.assertFalse(self.target.exists())


class PreviewTest(MainWindowTestCase):
    def setUp(self):
        super().setUp()
        self.rendered: list[list[str]] = []
        rendered = self.rendered

        class NoRendering(QtCore.QObject):
            """プレビューの絵を作らない（Office のファイルだと、本物の Office を起動してしまう）。"""

            thumbnail_ready = QtCore.Signal(str, object, object, int)
            finished = QtCore.Signal()

            def __init__(self, requests, _token, _edge) -> None:
                super().__init__()
                rendered.append([request.file_path for request in requests])

            def start(self) -> None:
                pass

            def isRunning(self) -> bool:
                return False

        self.patch(document_preview_panel, "PdfPreviewWorker", NoRendering)
        self.manager.add_files(["C:/a.pdf", "C:/b.docx"])

    def previewed(self) -> list[str]:
        listing = self.window.preview_panel.preview_list
        return [listing.item(row).toolTip() for row in range(listing.count())]

    def preview_window(self) -> PreviewWindow:
        [found] = self.window.findChildren(PreviewWindow)
        return found

    def test_the_preview_shows_what_is_selected(self):
        """違うファイルの中身を見て「これで合っている」と印刷してしまわない。"""
        self.open_window()
        self.select("a.pdf")
        self.assertEqual(self.previewed(), [], "開いていない間は、絵を作らない")
        self.window.preview_toggle_action.trigger()
        self.assertTrue(self.preview_window().isVisible())
        self.assertEqual(self.previewed(), [self.job("a.pdf").file_path])
        self.select("b.docx")
        self.assertEqual(self.previewed(), [self.job("b.docx").file_path])

    def test_removing_the_selected_file_empties_the_preview(self):
        """もう一覧に無いファイルの絵が残らない。"""
        self.open_window()
        self.window.preview_toggle_action.trigger()
        self.select("a.pdf")
        self.window.delete_action.trigger()
        self.assertEqual(self.previewed(), [])

    def test_the_preview_can_be_closed_from_its_own_window_and_opened_again(self):
        """× で閉じたのにボタンが「表示中」のままだと、次に押しても開かない。"""
        self.open_window()
        toggle = self.window.preview_toggle_action
        toggle.trigger()
        self.preview_window().close()
        self.assertFalse(toggle.isChecked())
        self.assertFalse(self.context.settings.preview_visible)
        toggle.trigger()
        self.assertTrue(self.preview_window().isVisible())
        self.assertTrue(self.context.settings.preview_visible)
        toggle.trigger()
        self.assertFalse(self.preview_window().isVisible())

    def test_closing_the_main_window_closes_the_preview_too(self):
        """プレビューだけが残ると、アプリが終わらず、次に起動できないように見える。"""
        window = self.open_window()
        window.preview_toggle_action.trigger()
        preview = self.preview_window()
        window.exit_action.trigger()
        self.assertFalse(window.isVisible())
        self.assertFalse(preview.isVisible())

    def test_the_window_is_gone_before_the_previews_are_cleaned_up(self):
        """作りかけのプレビューを待つ何秒かの間、押しても動かない窓が残ると、「応答なし」に見える。"""
        window = self.open_window()
        visible = []
        self.patch(window.preview_panel, "release_cached_previews", lambda **_: visible.append(window.isVisible()))
        window.exit_action.trigger()
        self.assertEqual(visible, [False])

    def test_the_preview_is_closed_at_the_next_start(self):
        """起動のたびに Office を立ち上げて待たせない（閉じたときに開いていても、閉じた状態から始まる）。"""
        self.context.settings.preview_visible = True
        window = self.open_window()
        self.assertFalse(window.preview_toggle_action.isChecked())
        self.assertFalse(any(preview.isVisible() for preview in window.findChildren(PreviewWindow)))

    def test_the_zoom_is_remembered(self):
        """毎回、見やすい大きさに合わせ直させない。"""
        window = self.open_window()
        self.pick(window.preview_panel.mode_combo, "custom")
        window.preview_panel.zoom_spin.setValue(150)
        saved = json.loads(self.context.settings_path.read_text(encoding="utf-8"))
        self.assertEqual((saved["preview_zoom_mode"], saved["preview_zoom_percent"]), ("custom", 150))

    def test_a_setting_does_not_draw_the_same_files_again(self):
        """部数を 1 文字打つたび、印を付けるたびに描き直すと、Word のファイルでは、そのたびに「生成中」で待たされる。"""
        window = self.open_window()
        window.preview_toggle_action.trigger()
        self.select("a.pdf")
        self.assertEqual(self.rendered, [[self.job("a.pdf").file_path]])
        self.panel.copies_spin.setValue(3)
        self.manager.set_job_enabled(self.job("a.pdf").id, False)
        self.pick(window.preview_panel.mode_combo, "custom")
        window.preview_panel.zoom_spin.setValue(150)
        self.process_events()
        self.assertEqual((self.previewed(), len(self.rendered)), ([self.job("a.pdf").file_path], 1))

    def test_the_number_of_pages_comes_back_to_the_preview_once_it_is_counted_again(self):
        """「Excelの向き」を変えると、数え直す。選び直すまで枚数が消えたままだと、数えられなかったように見える。"""
        self.manager.add_files(["C:/帳票.xlsx"])
        window = self.open_window()
        window.preview_toggle_action.trigger()
        self.select("帳票.xlsx")
        job, card = self.job("帳票.xlsx"), window.preview_panel.preview_list.item(0)
        for mode, pages in (("ask", 2), ("auto", 3)):
            self.pick(self.panel.excel_orientation_combo, mode)
            self.assertEqual(card.text(), f"帳票.xlsx\n{t('label_excel')}")
            self.manager._on_page_count_ready(job.id, pages, job.page_count_revision)
            self.assertEqual(card.text(), f"帳票.xlsx\n{t('label_excel')}・{pages} ページ")
        self.assertEqual(len(self.rendered), 1)

    def test_typing_the_number_of_copies_is_not_interrupted_by_the_preview(self):
        """プレビューを開いたまま「25」部と打つと、「2」で窓が前に出て「5」が届かず、2 部だけ印刷される。"""
        self.open_window()
        self.window.preview_toggle_action.trigger()
        self.window.activateWindow()
        self.panel.copies_spin.setFocus()
        self.panel.copies_spin.selectAll()
        self.process_events()
        for digit in "25":
            QtTest.QTest.keyClick(QtWidgets.QApplication.focusWidget(), digit)
            self.process_events()
        self.assertEqual(self.context.settings.copies, 25)
        self.assertTrue(self.preview_window().isVisible())


if __name__ == "__main__":
    unittest.main()
