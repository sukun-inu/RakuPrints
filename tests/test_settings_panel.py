"""右側の設定（app/ui/settings_panel.py）: 触ったら知らせる。設定を映しただけなら知らせない。"""

import unittest

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.i18n import set_language, t
from app.ui.printer_selector import PrinterSelectorDialog
from app.ui.settings_panel import SettingsPanel
from app.ui.widgets import RadioChoice, TickBox, tip
from tests.test_main_window_fixtures import COLOR, DEFAULT, SLIPS, UiTestCase

SETTINGS = {
    "use_default": True,
    "copies": 1,
    "duplex": "しない",
    "theme_mode": "system",
    "selected_printer": "",
    "default_printer": DEFAULT,
    "excel_orientation_mode": "auto",
    "pdf_scale_mode": "auto",
    "pdf_auto_rotate": True,
    "pdf_center": True,
    "pdf_warn_clip": True,
    "language_mode": "system",
    "update_check_enabled": True,
    "auto_update_enabled": False,
}
OTHERS = {
    "use_default": False,
    "copies": 9,
    "duplex": "短辺とじ",
    "theme_mode": "dark",
    "selected_printer": SLIPS,
    "default_printer": DEFAULT,
    "excel_orientation_mode": "ask",
    "pdf_scale_mode": "none",
    "pdf_auto_rotate": False,
    "pdf_center": False,
    "pdf_warn_clip": False,
    "language_mode": "ko",
    "update_check_enabled": False,
    "auto_update_enabled": True,
}


class SettingsPanelTestCase(UiTestCase):
    def setUp(self):
        super().setUp()
        self.panel = SettingsPanel()
        self.addCleanup(self.discard, self.panel)
        self.panel.retranslate()
        self.panel.set_settings(**SETTINGS)
        self.sent: list[tuple] = []
        for name in dir(SettingsPanel):
            if isinstance(getattr(SettingsPanel, name), QtCore.Signal) and name.endswith(
                ("_changed", "_clicked", "_requested")
            ):
                getattr(self.panel, name).connect(lambda *values, name=name: self.sent.append((name, *values)))

    @staticmethod
    def pick(combo: QtWidgets.QComboBox, value: str) -> None:
        combo.setCurrentIndex(combo.findData(value))

    def take(self) -> list[tuple]:
        sent, self.sent = self.sent, []
        return sent


class SettingsPanelTest(SettingsPanelTestCase):
    def test_each_control_reports_its_own_change(self):
        """部数を変えたら部数が変わる。つなぎ間違いがあると、触っていない設定が変わる。"""
        panel = self.panel
        for action, expected in (
            (lambda: panel.copies_spin.setValue(12), ("copies_changed", 12)),
            (lambda: self.pick(panel.duplex_combo, "長辺とじ"), ("duplex_changed", "長辺とじ")),
            (lambda: self.pick(panel.duplex_combo, "短辺とじ"), ("duplex_changed", "短辺とじ")),
            (lambda: self.pick(panel.excel_orientation_combo, "ask"), ("excel_orientation_mode_changed", "ask")),
            (lambda: self.pick(panel.pdf_scale_mode_combo, "none"), ("pdf_scale_mode_changed", "none")),
            (lambda: panel.pdf_scale_spin.setValue(77), ("pdf_scale_percent_changed", 77)),
            (panel.pdf_auto_rotate_check.click, ("pdf_auto_rotate_changed", False)),
            (panel.pdf_center_check.click, ("pdf_center_changed", False)),
            (panel.pdf_warn_clip_check.click, ("pdf_warn_clip_changed", False)),
            (lambda: self.pick(panel.theme_combo, "dark"), ("theme_changed", "dark")),
            (lambda: self.pick(panel.language_combo, "zh"), ("language_changed", "zh")),
            (panel.auto_update_box.click, ("auto_update_changed", True)),
            (panel.update_check_box.click, ("update_check_changed", False)),
            (panel.select_printer_radio.click, ("use_default_changed", False)),
            (panel.use_default_radio.click, ("use_default_changed", True)),
        ):
            with self.subTest(expected=expected):
                action()
                self.assertEqual(self.take(), [expected])

    def test_downloading_ahead_needs_the_check(self):
        """確認しないのに「先にダウンロードしておく」だけを選べると、何も起きないのに、新しくなると思って待つ。"""
        check, ahead = self.panel.update_check_box, self.panel.auto_update_box
        for enabled in (False, True):
            with self.subTest(enabled=enabled):
                self.panel.set_settings(**SETTINGS | {"update_check_enabled": enabled, "auto_update_enabled": True})
                self.assertEqual((ahead.isEnabled(), ahead.isChecked()), (enabled, True))
                check.click()
                self.assertEqual((ahead.isEnabled(), ahead.isChecked()), (not enabled, True), "印は、消えない")

    def test_each_choice_does_what_its_name_says(self):
        """「長辺とじ」を選んだのに短辺とじで出る、は、刷り上がるまで気付けない。"""
        panel = self.panel
        for combo, expected in (
            (panel.duplex_combo, {"しない": "しない", "長辺とじ": "長辺とじ", "短辺とじ": "短辺とじ"}),
            (panel.excel_orientation_combo, {"自動で調整": "auto", "確認してから": "ask", "変更しない": "none"}),
            (
                panel.pdf_scale_mode_combo,
                {
                    "自動（はみ出し時のみ縮小）": "auto",
                    "用紙に合わせる": "fit",
                    "縮小のみ（拡大しない）": "shrink",
                    "原寸": "none",
                },
            ),
            (panel.theme_combo, {"OSに合わせる": "system", "ライト": "light", "ダーク": "dark"}),
        ):
            with self.subTest(choices=list(expected)):
                self.assertEqual({combo.itemText(row): combo.itemData(row) for row in range(combo.count())}, expected)

    def test_a_paper_size_is_reported_by_name_and_the_default_as_nothing(self):
        """A3 を選んだのに A4 のまま出たり、「プリンターの既定」が用紙の名前として伝わったりしない。"""
        self.panel.set_paper_sizes(["A4", "A3"], "", True)
        combo = self.panel.paper_combo
        self.assertEqual([combo.itemText(row) for row in range(combo.count())], ["プリンターの既定", "A4", "A3"])
        self.assertEqual(self.take(), [])
        for choice, expected in (("A3", "A3"), ("プリンターの既定", ""), ("A4", "A4")):
            combo.setCurrentText(choice)
            self.assertEqual(self.take(), [("paper_size_changed", expected)])

    def test_each_button_asks_for_its_own_thing(self):
        """「余白テスト印刷」を押したら「既定に戻す」が動く、では困る。"""
        self.panel.select_printer_radio.click()
        self.panel.set_pdf_scale(90, enabled=True, has_override=True)
        self.take()
        for button, expected in (
            (self.panel.select_printer_button, "select_printer_clicked"),
            (self.panel.printer_settings_button, "printer_settings_clicked"),
            (self.panel.pdf_scale_reset_button, "pdf_scale_reset_requested"),
            (self.panel.pdf_test_button, "pdf_test_page_requested"),
        ):
            button.click()
            self.assertEqual(self.take(), [(expected,)])

    def test_showing_the_settings_is_not_a_change(self):
        """映しただけで「変わった」と言うと、起動のたびに設定が書き換わり、いつまでも呼び合う。"""
        self.panel.set_settings(**OTHERS)
        self.panel.set_paper_sizes(["A4", "A3"], "A3", True)
        self.panel.set_pdf_scale(55, enabled=True, has_override=True)
        self.panel.set_printers([DEFAULT, SLIPS])
        self.panel.set_rules({".pdf": {"printer": SLIPS}}, DEFAULT)
        self.assertEqual(self.sent, [])
        panel = self.panel
        shown = {
            "use_default": panel.use_default_radio.isChecked(),
            "copies": panel.copies_spin.value(),
            "duplex": panel.duplex_combo.currentData(),
            "theme_mode": panel.theme_combo.currentData(),
            "excel_orientation_mode": panel.excel_orientation_combo.currentData(),
            "pdf_scale_mode": panel.pdf_scale_mode_combo.currentData(),
            "pdf_auto_rotate": panel.pdf_auto_rotate_check.isChecked(),
            "pdf_center": panel.pdf_center_check.isChecked(),
            "pdf_warn_clip": panel.pdf_warn_clip_check.isChecked(),
            "language_mode": panel.language_combo.currentData(),
            "update_check_enabled": panel.update_check_box.isChecked(),
            "auto_update_enabled": panel.auto_update_box.isChecked(),
        }
        self.assertEqual(shown, {name: OTHERS[name] for name in shown})
        self.assertEqual((panel.paper_combo.currentData(), panel.pdf_scale_spin.value()), ("A3", 55))

    def test_updates_kept_by_the_company_cannot_be_changed_here(self):
        """変えても何も起きないものを、変えられるように見せない。"""
        self.assertTrue(self.panel.update_check_box.isEnabled())
        self.panel.set_settings(**SETTINGS, updates_managed=True)
        self.assertFalse(self.panel.update_check_box.isEnabled() or self.panel.auto_update_box.isEnabled())
        self.assertIn("会社の担当者", self.panel.update_group.toolTip())
        self.panel.set_settings(**SETTINGS)
        self.assertEqual((self.panel.auto_update_box.isEnabled(), self.panel.update_group.toolTip()), (True, ""))

    def test_unknown_values_leave_the_choices_as_they_are(self):
        """新しい版の設定ファイルを古い版で読んでも、空欄の選択肢にならない。"""
        unknown = {name: "知らない" for name in ("duplex", "theme_mode", "excel_orientation_mode", "pdf_scale_mode")}
        self.panel.set_settings(**{**SETTINGS, **unknown, "language_mode": "xx"})
        self.assertEqual(self.panel.duplex_combo.currentData(), "しない")
        self.assertEqual(self.panel.theme_combo.currentData(), "system")
        self.assertEqual(self.panel.excel_orientation_combo.currentData(), "auto")
        self.assertEqual(self.panel.pdf_scale_mode_combo.currentData(), "auto")
        self.assertEqual(self.panel.language_combo.currentData(), "system")

    def test_the_paper_in_effect_is_shown_even_if_the_printer_does_not_have_it(self):
        """「プリンターの既定」と見せておいて A3 のまま印刷すると、なぜ断られるのか、画面のどこにも無い。"""
        self.panel.set_paper_sizes(["A4"], "A3", True)
        self.assertEqual(self.panel.paper_combo.currentData(), "A3")

    def test_the_printer_in_use_can_be_read(self):
        """印刷する前に、今どこへ出るのかが読める。既定のプリンターを使う間は、選ぶボタンは押せない。"""
        self.assertEqual(self.panel.printer_label.text(), f"印刷先: {DEFAULT}")
        self.assertFalse(self.panel.select_printer_button.isEnabled())
        self.panel.set_settings(**{**SETTINGS, "use_default": False, "selected_printer": SLIPS})
        self.assertEqual(self.panel.printer_label.text(), f"印刷先: {SLIPS}")
        self.assertTrue(self.panel.select_printer_button.isEnabled())
        self.panel.set_settings(**{**SETTINGS, "use_default": False})
        self.assertEqual(self.panel.printer_label.text(), "印刷先: -")
        self.panel.use_default_radio.click()
        self.assertFalse(self.panel.select_printer_button.isEnabled())

    def test_nothing_is_cut_off_at_the_narrowest_in_any_language(self):
        """横には送れないので、右へはみ出したボタンや文字は、二度と見えない。

        はじめの言語の幅は、起動したときと同じく、窓が出る前に測る。
        """
        for language in ("ja", "en", "ko", "zh"):
            set_language(language)
            self.dress()
            self.panel.set_printers([])
            self.panel.retranslate()
            narrowest = self.panel.minimumWidth()
            printer = "複合機（本社 3 階 総務部 カラー 両面 ホチキス止め 用）" * 3
            self.panel.set_printers([printer])
            self.panel.set_rules({".pdf": {"printer": printer}})
            self.panel.set_paper_sizes(["とても長い名前の用紙 210 x 297 mm（ふちなし・厚紙・手差し）" * 2], "", True)
            self.panel.show_printer(True, "", printer)
            self.panel.retranslate()
            self.assertEqual(self.panel.minimumWidth(), narrowest, "名前が長いだけで、一覧の場所を取らない")
            self.panel.resize(narrowest, 700)
            self.panel.show()
            self.process_events()
            QtCore.QCoreApplication.sendPostedEvents(None, QtCore.QEvent.DeferredDelete)  # 表から外した、前の欄
            self.assertEqual(self.panel.width(), narrowest)
            room = self.panel._scroll_area.viewport()
            texts = (QtWidgets.QLabel, QtWidgets.QPushButton, QtWidgets.QCheckBox, QtWidgets.QRadioButton)
            for kind in (*texts, QtWidgets.QComboBox, QtWidgets.QSpinBox):
                for widget in self.panel.findChildren(kind):
                    with self.subTest(language=language, widget=kind.__name__, text=getattr(widget, "text", str)()):
                        right = widget.mapTo(room, QtCore.QPoint(widget.width(), 0)).x()
                        self.assertLessEqual(right, room.width())
                        if kind in texts:  # 選ぶ欄は、狭ければ「…」で短くなる
                            self.assertGreaterEqual(widget.width(), widget.minimumSizeHint().width())

    def test_copies_and_scale_stay_within_sensible_limits(self):
        """0 部や 0% を入れられると、何も出ない。打ち間違いの 10000 部も止める。"""
        spin, scale = self.panel.copies_spin, self.panel.pdf_scale_spin
        self.assertEqual((spin.minimum(), spin.maximum()), (1, 999))
        self.assertEqual((scale.minimum(), scale.maximum()), (10, 200))

    def test_the_language_can_be_changed_without_losing_the_choices(self):
        """選択肢の言葉だけが変わり、選んであったものは変わらない。"""
        self.panel.set_settings(**OTHERS)
        set_language("en")
        self.panel.retranslate()
        self.assertEqual(self.panel.duplex_combo.currentData(), "短辺とじ")
        self.assertEqual(self.panel.theme_combo.currentData(), "dark")
        self.assertEqual(self.panel.excel_orientation_combo.currentData(), "ask")
        self.assertEqual(self.panel.pdf_scale_mode_combo.currentData(), "none")
        self.assertEqual(self.panel.printer_group.title(), "Printer Settings")
        self.assertNotEqual(self.panel.duplex_combo.currentText(), "短辺とじ")

    def test_there_is_a_way_back_from_a_language_one_cannot_read(self):
        """間違えて韓国語を選んでも、「日本語」は「日本語」と出ている。"""
        for language in ("ja", "ko"):
            set_language(language)
            self.panel.retranslate()
            combo = self.panel.language_combo
            names = {combo.itemData(row): combo.itemText(row) for row in range(combo.count())}
            self.assertEqual(names.pop("system"), t("settings_follow_system"))
            self.assertEqual(names, {"ja": "日本語", "en": "English", "ko": "한국어", "zh": "简体中文"})

    def test_new_words_are_not_taken_for_a_choice(self):
        """言語が変わると、選択肢を入れ直す。それを選び直したものと取り違えると、途中の値が設定に残る。"""
        self.panel.set_settings(**OTHERS)
        chosen = []
        for combo in self.panel.findChildren(QtWidgets.QComboBox):
            combo.currentIndexChanged.connect(lambda _index, combo=combo: chosen.append(combo.currentData()))
        set_language("en")
        self.panel.retranslate()
        self.assertEqual(chosen, [])

    def test_the_reset_button_is_only_for_printers_with_their_own_scale(self):
        """戻すものが無いのに押せると、何が起きたのか分からない。"""
        for enabled, has_override, expected in ((True, True, True), (True, False, False), (False, True, False)):
            self.panel.set_pdf_scale(90, enabled=enabled, has_override=has_override, tooltip="適用先: 複合機")
            self.assertEqual(self.panel.pdf_scale_reset_button.isEnabled(), expected)
            self.assertEqual(self.panel.pdf_scale_spin.isEnabled(), enabled)
            self.assertEqual(self.panel.pdf_scale_spin.toolTip(), "適用先: 複合機")


class KeyboardTest(SettingsPanelTestCase):
    def test_every_box_shows_when_the_keyboard_is_there(self):
        """Qt のままのチェックと丸は、暗い画面で Tab を押しても、いまどこにいるのか見えない。"""
        kinds = ((QtWidgets.QRadioButton, RadioChoice, 2), (QtWidgets.QCheckBox, TickBox, 5))
        for plain, ours, count in kinds:
            boxes = self.panel.findChildren(plain)
            self.assertEqual([type(box) for box in boxes], [ours] * count)


class RulesTableTest(SettingsPanelTestCase):
    """拡張子ごとのプリンターの表。"""

    def setUp(self):
        super().setUp()
        self.panel.set_printers([DEFAULT, SLIPS])
        self.panel.set_rules({".xlsx": {"printer": ""}, ".pdf": {"printer": SLIPS}, ".doc": {}}, DEFAULT)

    def rows(self) -> list[tuple[str, str]]:
        table = self.panel.rules_table
        return [(table.item(row, 0).text(), table.cellWidget(row, 1).currentText()) for row in range(table.rowCount())]

    def test_each_kind_of_file_shows_its_printer(self):
        """決めた組み合わせが、そのまま読める。決めていないものは「自動」。"""
        self.assertEqual(self.rows(), [(".doc", "自動"), (".pdf", SLIPS), (".xlsx", "自動")])
        self.panel.set_rules({".pdf": {"printer": SLIPS}})
        self.assertEqual(self.rows(), [(".pdf", SLIPS)], "前の行が残らない")

    def test_the_tooltip_names_the_printer_that_is_really_used(self):
        """決めてある種類にまで「自動: いつものプリンター」と出ると、そちらから出ると思う。長い名前も、ここで読める。"""
        boxes = [self.panel.rules_table.cellWidget(row, 1) for row in range(3)]
        automatic = tip(f"自動（既定）: {DEFAULT}")
        self.assertEqual([box.toolTip() for box in boxes], [automatic, tip(SLIPS), automatic])
        boxes[0].setCurrentText(SLIPS)
        boxes[1].setCurrentText("自動")
        self.assertEqual([box.toolTip() for box in boxes], [tip(SLIPS), automatic, automatic])
        self.panel.set_rules({".pdf": {}})
        self.assertEqual(self.panel.rules_table.cellWidget(0, 1).toolTip(), "", "分からないときは、何も出さない")

    def test_the_tab_key_goes_through_the_table_as_it_is_seen(self):
        """升目を巡るだけだと、キーボードの人は、その下の設定に着かない。欄を飛ばすと、いちばん下まで行っても見つからない。"""
        table, add, remove = self.panel.rules_table, self.panel.rule_add_button, self.panel.rule_remove_button
        self.panel.show()
        self.process_events()
        for start in (self.panel.pdf_test_button, table):  # 上から来たときと、表の行を押したあと
            start.setFocus()
            reached = []
            for _ in range(5):
                QtTest.QTest.keyClick(self.panel.focusWidget(), QtCore.Qt.Key_Tab)
                reached.append(self.panel.focusWidget())
            self.assertEqual(reached, [*(table.cellWidget(row, 1) for row in range(3)), add, remove])

    def test_the_table_shows_all_its_rows(self):
        """設定の全体が縦に送れる。その中の表にも送る棒があると、どちらが動くのか分からず、下の行に気づけない。"""
        table = self.panel.rules_table
        self.panel.show()
        for count, hidden in ((3, False), (12, False), (20, True)):
            with self.subTest(count=count):
                self.panel.set_rules({f".x{number:02}": {} for number in range(count)})
                self.process_events()
                self.assertEqual(table.verticalScrollBar().maximum() > 0, hidden)
                self.assertGreaterEqual(table.viewport().height(), 30 * min(count, 12))
        self.assertLess(table.height(), 450, "いくら足しても、下の設定が遠くならない")

    def test_a_printer_that_is_missing_now_is_not_forgotten(self):
        """電源が切れている・外してあるだけのプリンターを、勝手に「自動」へ戻さない。"""
        self.panel.set_rules({".pdf": {"printer": "倉庫のプリンター"}})
        self.assertEqual(self.rows(), [(".pdf", "倉庫のプリンター")])

    def test_choosing_a_printer_names_the_kind_and_the_printer(self):
        """別の拡張子のプリンターが変わらない。「自動」は空で伝わる。"""
        self.panel.rules_table.cellWidget(2, 1).setCurrentText(SLIPS)
        self.panel.rules_table.cellWidget(1, 1).setCurrentText("自動")
        self.assertEqual(self.take(), [("rule_printer_changed", ".xlsx", SLIPS), ("rule_printer_changed", ".pdf", "")])

    def test_double_clicking_the_printer_opens_the_list_of_printers(self):
        """使い方に書いてある操作。拡張子のほうを押しても開かない。"""
        model = self.panel.rules_table.model()
        self.answer(PrinterSelectorDialog, self.choose_printer(COLOR))
        self.panel.rules_table.doubleClicked.emit(model.index(1, 0))
        self.assertEqual(self.asked, [])
        self.panel.rules_table.doubleClicked.emit(model.index(1, 1))
        self.assertEqual(self.take(), [("rule_printer_changed", ".pdf", COLOR)])
        self.assertEqual(self.rows(), [(".doc", "自動"), (".pdf", COLOR), (".xlsx", "自動")], "表も、選んだとおり")
        self.answer(PrinterSelectorDialog, self.choose_printer(None))
        self.panel.rules_table.doubleClicked.emit(model.index(1, 1))
        self.panel.rules_table.doubleClicked.emit(model.index(9, 1))
        self.assertEqual(self.take(), [])

    def test_the_table_may_be_built_again_while_a_printer_is_being_chosen(self):
        """プリンター選びの窓が開いているあいだに、更新の確認が終わると、設定が読み直されて、表も作り直される。"""
        choose = self.choose_printer(COLOR)

        def choose_later(dialog) -> None:
            self.panel.set_rules({".csv": {}, ".doc": {}, ".pdf": {"printer": SLIPS}, ".xlsx": {}}, DEFAULT)
            choose(dialog)

        self.answer(PrinterSelectorDialog, choose_later)
        self.panel.rules_table.doubleClicked.emit(self.panel.rules_table.model().index(1, 1))
        self.assertEqual(self.take(), [("rule_printer_changed", ".pdf", COLOR)])
        self.assertEqual(self.rows()[1:3], [(".doc", "自動"), (".pdf", COLOR)])

    def test_a_new_kind_can_be_typed_loosely(self):
        """点の有無・大文字・前後の空白を気にせずに足せる。空やキャンセルでは足さない。"""
        for typed, ok, expected in (
            ("pdf", True, [("rule_add_requested", ".pdf")]),
            (" .ODS ", True, [("rule_add_requested", ".ods")]),
            ("   ", True, []),
            ("pdf", False, []),
        ):
            with self.subTest(typed=typed, ok=ok):
                self.patch(QtWidgets.QInputDialog, "getText", return_value=(typed, ok))
                self.panel.rule_add_button.click()
                self.assertEqual(self.take(), expected)

    def test_remove_names_the_selected_kinds_only(self):
        """選んでいない種類のルールが消えない。何も選んでいなければ、何も消さない。"""
        self.panel.rule_remove_button.click()
        self.assertEqual(self.take(), [])
        self.panel.rules_table.selectRow(1)
        self.panel.rule_remove_button.click()
        self.assertEqual(self.take(), [("rule_remove_requested", [".pdf"])])
        self.panel.rules_table.selectAll()
        self.panel.rule_remove_button.click()
        [(name, extensions)] = self.take()
        self.assertEqual((name, sorted(extensions)), ("rule_remove_requested", [".doc", ".pdf", ".xlsx"]))

    def test_remove_waits_for_a_kind_to_remove(self):
        """押せるのに何も起きないボタンは、壊れて見える。行は、広いほうの、プリンターの欄を押しても選べる。"""
        button, table = self.panel.rule_remove_button, self.panel.rules_table
        self.panel.show()
        self.process_events()
        self.assertFalse(button.isEnabled())
        table.cellWidget(2, 1).setFocus()
        self.assertTrue(button.isEnabled())
        button.click()
        self.assertEqual(self.take(), [("rule_remove_requested", [".xlsx"])])
        self.panel.set_rules({".pdf": {}}, DEFAULT)
        self.assertFalse(button.isEnabled(), "作り直した表では、まだ何も選んでいない")

    def test_the_delete_key_removes_the_kind_the_keyboard_is_at(self):
        """Tab で［削除］まで進むと、途中の欄を全部通るので、選ばれているのは、いつもいちばん下の種類になる。"""
        table = self.panel.rules_table
        self.panel.show()
        self.process_events()
        for row, extension in ((0, ".doc"), (1, ".pdf")):
            table.cellWidget(row, 1).setFocus()
            # 本物のキーボードと同じく、文字（0x7f）も付けて送る。
            key = QtGui.QKeyEvent(QtCore.QEvent.KeyPress, QtCore.Qt.Key_Delete, QtCore.Qt.NoModifier, "\x7f")
            QtWidgets.QApplication.sendEvent(table.cellWidget(row, 1), key)
            self.assertEqual(self.take(), [("rule_remove_requested", [extension])])
        QtTest.QTest.keyClick(self.panel.copies_spin, QtCore.Qt.Key_Delete)
        self.assertEqual(self.take(), [], "部数の数字を消しただけで、種類が消えない")

    def test_a_kind_typed_with_a_star_or_in_full_width_still_works(self):
        """「*.pdf」や全角で足すと、どのファイルにも当たらないルールが黙って残り、伝票がいつものプリンターから出る。"""
        for typed in ("*.pdf", "ｐｄｆ", "．ＰＤＦ"):
            with self.subTest(typed=typed):
                self.patch(QtWidgets.QInputDialog, "getText", return_value=(typed, True))
                self.panel.rule_add_button.click()
                self.assertEqual(self.take(), [("rule_add_requested", ".pdf")])
        self.patch(QtWidgets.QInputDialog, "getText", return_value=("*", True))
        self.panel.rule_add_button.click()
        self.assertEqual(self.take(), [])


if __name__ == "__main__":
    unittest.main()
