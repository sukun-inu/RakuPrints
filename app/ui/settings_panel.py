from __future__ import annotations

import unicodedata
from typing import Dict

from PySide6 import QtCore, QtWidgets

from app.backend.paper_utils import is_supported_name
from app.i18n import t, LANGUAGES
from app.ui.widgets import ChoiceBox, NameLabel, RadioChoice, TickBox, tip


class SettingsPanel(QtWidgets.QWidget):
    use_default_changed = QtCore.Signal(bool)
    select_printer_clicked = QtCore.Signal()
    printer_settings_clicked = QtCore.Signal()
    copies_changed = QtCore.Signal(int)
    duplex_changed = QtCore.Signal(str)
    excel_orientation_mode_changed = QtCore.Signal(str)
    rule_printer_changed = QtCore.Signal(str, str)
    rule_add_requested = QtCore.Signal(str)
    rule_remove_requested = QtCore.Signal(list)
    theme_changed = QtCore.Signal(str)
    paper_size_changed = QtCore.Signal(str)
    language_changed = QtCore.Signal(str)
    update_check_changed = QtCore.Signal(bool)
    auto_update_changed = QtCore.Signal(bool)
    pdf_auto_rotate_changed = QtCore.Signal(bool)
    pdf_center_changed = QtCore.Signal(bool)
    pdf_scale_mode_changed = QtCore.Signal(str)
    pdf_scale_percent_changed = QtCore.Signal(int)
    pdf_scale_reset_requested = QtCore.Signal()
    pdf_warn_clip_changed = QtCore.Signal(bool)
    pdf_test_page_requested = QtCore.Signal()

    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setSizePolicy(QtWidgets.QSizePolicy.Preferred, QtWidgets.QSizePolicy.Expanding)

        content = QtWidgets.QWidget()
        layout = QtWidgets.QVBoxLayout(content)
        layout.setContentsMargins(2, 0, 8, 8)
        layout.setSpacing(8)

        self.printer_group, printer_layout = self._add_group(layout)
        self.use_default_radio = RadioChoice()
        self.select_printer_radio = RadioChoice()
        self.printer_label = NameLabel()
        self.printer_label.setObjectName("softText")
        self.select_printer_button = QtWidgets.QPushButton()
        self.select_printer_button.setEnabled(False)
        self.printer_settings_button = QtWidgets.QPushButton()
        for widget in (
            self.use_default_radio,
            self.select_printer_radio,
            self.printer_label,
            self.select_printer_button,
            self.printer_settings_button,
        ):
            printer_layout.addWidget(widget)

        self.copies_label = QtWidgets.QLabel()
        self.copies_spin = QtWidgets.QSpinBox()
        self.copies_spin.setMinimum(1)
        self.copies_spin.setMaximum(999)
        self.duplex_label = QtWidgets.QLabel()
        self.duplex_combo = ChoiceBox()
        self.paper_label = QtWidgets.QLabel()
        self.paper_combo = ChoiceBox()
        self.excel_label = QtWidgets.QLabel()
        self.excel_orientation_combo = ChoiceBox()
        self._add_rows(
            printer_layout,
            (self.copies_label, self.copies_spin),
            (self.duplex_label, self.duplex_combo),
            (self.paper_label, self.paper_combo),
            (self.excel_label, self.excel_orientation_combo),
        )

        self.pdf_group, pdf_layout = self._add_group(layout)
        self.pdf_scale_mode_label = QtWidgets.QLabel()
        self.pdf_scale_mode_combo = ChoiceBox()
        self.pdf_scale_label = QtWidgets.QLabel()
        self.pdf_scale_spin = QtWidgets.QSpinBox()
        self.pdf_scale_spin.setMinimum(10)
        self.pdf_scale_spin.setMaximum(200)
        self.pdf_scale_spin.setSuffix("%")
        self.pdf_scale_reset_button = QtWidgets.QPushButton()
        scale_row = QtWidgets.QHBoxLayout()
        scale_row.addWidget(self.pdf_scale_spin, 1)
        scale_row.addWidget(self.pdf_scale_reset_button)
        self._add_rows(
            pdf_layout,
            (self.pdf_scale_mode_label, self.pdf_scale_mode_combo),
            (self.pdf_scale_label, scale_row),
        )
        self.pdf_auto_rotate_check = TickBox()
        self.pdf_center_check = TickBox()
        self.pdf_warn_clip_check = TickBox()
        self.pdf_test_button = QtWidgets.QPushButton()
        pdf_layout.addWidget(self.pdf_auto_rotate_check)
        pdf_layout.addWidget(self.pdf_center_check)
        pdf_layout.addWidget(self.pdf_warn_clip_check)
        pdf_layout.addWidget(self.pdf_test_button)

        self.rules_group, rules_layout = self._add_group(layout)
        self.rules_table = QtWidgets.QTableWidget(0, 2)
        self.rules_table.horizontalHeader().setStretchLastSection(True)
        self.rules_table.horizontalHeader().setSectionResizeMode(0, QtWidgets.QHeaderView.ResizeToContents)
        self.rules_table.horizontalHeader().setDefaultAlignment(QtCore.Qt.AlignLeft | QtCore.Qt.AlignVCenter)
        self.rules_table.horizontalHeader().setHighlightSections(False)
        self.rules_table.verticalHeader().setVisible(False)
        self.rules_table.verticalHeader().setDefaultSectionSize(30)
        self.rules_table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.rules_table.setSelectionMode(QtWidgets.QAbstractItemView.ExtendedSelection)
        self.rules_table.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
        self.rules_table.setAlternatingRowColors(True)
        self.rules_table.setFocusPolicy(QtCore.Qt.ClickFocus)  # Tab では、表そのものではなく、行の中の欄に止まる。
        self.rules_table.setTabKeyNavigation(False)
        rules_layout.addWidget(self.rules_table)

        rules_button_row = QtWidgets.QHBoxLayout()
        self.rule_add_button = QtWidgets.QPushButton()
        self.rule_remove_button = QtWidgets.QPushButton()
        self.rule_remove_button.setEnabled(False)
        rules_button_row.addWidget(self.rule_add_button, 1)
        rules_button_row.addWidget(self.rule_remove_button, 1)
        rules_layout.addLayout(rules_button_row)

        self.theme_group, theme_layout = self._add_group(layout)
        self.theme_label = QtWidgets.QLabel()
        self.theme_combo = ChoiceBox()
        self.language_label = QtWidgets.QLabel()
        self.language_combo = ChoiceBox()
        self._add_rows(theme_layout, (self.theme_label, self.theme_combo), (self.language_label, self.language_combo))

        self.update_group, update_layout = self._add_group(layout)
        self.update_check_box = TickBox()
        self.auto_update_box = TickBox()
        update_layout.addWidget(self.update_check_box)
        update_layout.addWidget(self.auto_update_box)
        layout.addStretch(1)

        self._scroll_area = QtWidgets.QScrollArea()
        self._scroll_area.setWidgetResizable(True)
        self._scroll_area.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAlwaysOff)
        self._scroll_area.setFrameShape(QtWidgets.QFrame.NoFrame)
        self._scroll_area.setWidget(content)
        main_layout = QtWidgets.QVBoxLayout(self)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.addWidget(self._scroll_area)

        self._printers: list[str] = []

        self.use_default_radio.toggled.connect(self._on_default_toggled)
        self.select_printer_radio.toggled.connect(self._on_select_toggled)
        self.select_printer_button.clicked.connect(self.select_printer_clicked)
        self.printer_settings_button.clicked.connect(self.printer_settings_clicked)
        self.copies_spin.valueChanged.connect(self.copies_changed)
        self.duplex_combo.currentIndexChanged.connect(self._on_duplex_changed)
        self.paper_combo.currentIndexChanged.connect(self._on_paper_changed)
        self.excel_orientation_combo.currentIndexChanged.connect(self._on_excel_orientation_changed)
        self.pdf_auto_rotate_check.toggled.connect(self.pdf_auto_rotate_changed)
        self.pdf_center_check.toggled.connect(self.pdf_center_changed)
        self.pdf_scale_mode_combo.currentIndexChanged.connect(self._on_pdf_scale_mode_changed)
        self.pdf_scale_spin.valueChanged.connect(self.pdf_scale_percent_changed)
        self.pdf_scale_reset_button.clicked.connect(self.pdf_scale_reset_requested)
        self.pdf_warn_clip_check.toggled.connect(self.pdf_warn_clip_changed)
        self.pdf_test_button.clicked.connect(self.pdf_test_page_requested)
        self.theme_combo.currentIndexChanged.connect(self._on_theme_changed)
        self.language_combo.currentIndexChanged.connect(self.on_language_changed)
        self.update_check_box.toggled.connect(self.update_check_changed)
        # 確認しないあいだは、先に落とすものも見つからない。
        self.update_check_box.toggled.connect(self.auto_update_box.setEnabled)
        self.auto_update_box.toggled.connect(self.auto_update_changed)
        self.rules_table.doubleClicked.connect(self._on_rule_double_clicked)
        self.rules_table.itemSelectionChanged.connect(
            lambda: self.rule_remove_button.setEnabled(bool(self.rules_table.selectedItems()))
        )
        self.rule_add_button.clicked.connect(self._on_rule_add)
        self.rule_remove_button.clicked.connect(self._on_rule_remove)
        self.rules_table.installEventFilter(self)
        for box in (*self.findChildren(QtWidgets.QSpinBox), *self.findChildren(QtWidgets.QComboBox)):
            self._leave_wheel_to_panel(box)

        # Don't call retranslate() here - it will be called by MainWindow._apply_language()
        # after settings are loaded to avoid layout issues on first startup

    @staticmethod
    def _add_group(layout: QtWidgets.QVBoxLayout) -> tuple[QtWidgets.QGroupBox, QtWidgets.QVBoxLayout]:
        group = QtWidgets.QGroupBox()
        inside = QtWidgets.QVBoxLayout(group)
        inside.setContentsMargins(0, 0, 0, 0)  # 余白は、見た目（theme.py）が取る。
        inside.setSpacing(8)
        layout.addWidget(group)
        return group, inside

    @staticmethod
    def _add_rows(layout: QtWidgets.QVBoxLayout, *rows: tuple[QtWidgets.QLabel, object]) -> None:
        """「名前: 欄」を並べる。欄の左端をそろえる。狭いときは、欄のほうが「…」で短くなる。"""
        form = QtWidgets.QFormLayout()
        form.setFieldGrowthPolicy(QtWidgets.QFormLayout.AllNonFixedFieldsGrow)
        form.setLabelAlignment(QtCore.Qt.AlignLeft)
        form.setHorizontalSpacing(8)
        form.setVerticalSpacing(8)
        for label, field in rows:
            form.addRow(label, field)
        layout.addLayout(form)

    def _fit_width(self) -> None:
        """どの言語でも、いちばん長い項目が切れない幅を取る（横へは送れない）。"""
        content, bar = self._scroll_area.widget(), self._scroll_area.verticalScrollBar()
        content.ensurePolished()
        # 窓が出るまで、Qt は「名前: 欄」の並びの幅を、文字を入れる前のまま覚えている。
        for group in content.findChildren(QtWidgets.QGroupBox):
            group.layout().activate()
        self.setMinimumWidth(content.minimumSizeHint().width() + bar.sizeHint().width())

    def _leave_wheel_to_panel(self, box: QtWidgets.QWidget) -> None:
        """数や選択肢の上でホイールを回したら、値を変えず、フォーカスも移さずに、画面を送る。"""
        box.setFocusPolicy(QtCore.Qt.StrongFocus)
        box.installEventFilter(self)

    def eventFilter(self, watched: QtCore.QObject, event: QtCore.QEvent) -> bool:
        if event.type() == QtCore.QEvent.Wheel:
            event.ignore()  # 「受け取らなかった」と返すと、親（送る画面）に届く。
            return True
        if watched is self.rules_table and event.type() == QtCore.QEvent.KeyPress:
            # 行の中の欄で押したキーも、ここへ来る。Tab で［削除］まで進むと、いちばん下の行が選ばれてしまう。
            if event.key() == QtCore.Qt.Key_Delete:
                self._on_rule_remove()
                return True
        return super().eventFilter(watched, event)

    def retranslate(self) -> None:
        self.printer_group.setTitle(t("settings_printer_group"))
        self.rules_group.setTitle(t("settings_rules_group"))
        self.theme_group.setTitle(t("settings_display_group"))
        self.update_group.setTitle(t("settings_update_group"))
        self.pdf_group.setTitle(t("settings_pdf_group"))

        self.use_default_radio.setText(t("settings_use_default"))
        self.select_printer_radio.setText(t("settings_select_printer"))
        self.select_printer_button.setText(t("settings_select_printer_button"))
        self.printer_settings_button.setText(t("settings_printer_settings_button"))

        self.copies_label.setText(t("settings_copies"))
        self.duplex_label.setText(t("settings_duplex"))
        self.paper_label.setText(t("settings_paper_size"))
        self.excel_label.setText(t("settings_excel_orientation"))
        self.pdf_scale_mode_label.setText(t("settings_pdf_scale_mode"))
        self.pdf_scale_label.setText(t("settings_pdf_scale"))
        self.pdf_scale_reset_button.setText(t("settings_pdf_scale_reset"))
        self.pdf_auto_rotate_check.setText(t("settings_pdf_auto_rotate"))
        self.pdf_center_check.setText(t("settings_pdf_center"))
        self.pdf_warn_clip_check.setText(t("settings_pdf_warn_clip"))
        self.pdf_test_button.setText(t("settings_pdf_test_page"))
        self.theme_label.setText(t("settings_theme"))
        self.language_label.setText(t("settings_language"))
        self.update_check_box.setText(t("settings_update_check"))
        self.auto_update_box.setText(t("settings_update_auto"))

        follow_system = (t("settings_follow_system"), "system")
        self._refill(
            self.duplex_combo,
            (t("duplex_off"), "しない"),
            (t("duplex_long"), "長辺とじ"),
            (t("duplex_short"), "短辺とじ"),
        )
        self._refill(
            self.excel_orientation_combo,
            (t("settings_excel_auto"), "auto"),
            (t("settings_excel_ask"), "ask"),
            (t("settings_excel_none"), "none"),
        )
        self._refill(
            self.pdf_scale_mode_combo,
            (t("pdf_scale_auto"), "auto"),
            (t("pdf_scale_fit"), "fit"),
            (t("pdf_scale_shrink"), "shrink"),
            (t("pdf_scale_none"), "none"),
        )
        self._refill(
            self.theme_combo,
            follow_system,
            (t("settings_theme_light"), "light"),
            (t("settings_theme_dark"), "dark"),
        )
        self._refill(self.language_combo, follow_system, *((name, code) for code, name in LANGUAGES.items()))

        self.rules_table.setHorizontalHeaderLabels([t("settings_rules_type"), t("settings_rules_printer")])
        self.rule_add_button.setText(t("settings_add"))
        self.rule_remove_button.setText(t("settings_remove"))
        self._fit_width()

    @staticmethod
    def _refill(combo: QtWidgets.QComboBox, *choices: tuple[str, str]) -> None:
        """選択肢を、いまの言葉で入れ直す。選んであるものは変えず、「変わった」とも伝えない（伝わると、見た目まで当て直す）。"""
        chosen = combo.currentData()
        with QtCore.QSignalBlocker(combo):
            combo.clear()
            for text, value in choices:
                combo.addItem(text, value)
            combo.setCurrentIndex(max(0, combo.findData(chosen)))

    def set_settings(
        self,
        use_default: bool,
        copies: int,
        duplex: str,
        theme_mode: str,
        selected_printer: str,
        default_printer: str,
        excel_orientation_mode: str,
        pdf_scale_mode: str,
        pdf_auto_rotate: bool,
        pdf_center: bool,
        pdf_warn_clip: bool,
        language_mode: str,
        update_check_enabled: bool,
        auto_update_enabled: bool,
        updates_managed: bool = False,
    ) -> None:
        with (
            QtCore.QSignalBlocker(self.use_default_radio),
            QtCore.QSignalBlocker(self.select_printer_radio),
            QtCore.QSignalBlocker(self.copies_spin),
            QtCore.QSignalBlocker(self.duplex_combo),
            QtCore.QSignalBlocker(self.excel_orientation_combo),
            QtCore.QSignalBlocker(self.theme_combo),
            QtCore.QSignalBlocker(self.language_combo),
            QtCore.QSignalBlocker(self.update_check_box),
            QtCore.QSignalBlocker(self.auto_update_box),
            QtCore.QSignalBlocker(self.pdf_auto_rotate_check),
            QtCore.QSignalBlocker(self.pdf_center_check),
            QtCore.QSignalBlocker(self.pdf_warn_clip_check),
            QtCore.QSignalBlocker(self.pdf_scale_mode_combo),
        ):
            self.use_default_radio.setChecked(use_default)
            self.select_printer_radio.setChecked(not use_default)
            self.select_printer_button.setEnabled(not use_default)
            self.show_printer(use_default, selected_printer, default_printer)
            self.copies_spin.setValue(copies)

            duplex_index = self.duplex_combo.findData(duplex)
            if duplex_index >= 0:
                self.duplex_combo.setCurrentIndex(duplex_index)

            theme_index = self.theme_combo.findData(theme_mode)
            if theme_index >= 0:
                self.theme_combo.setCurrentIndex(theme_index)

            excel_index = self.excel_orientation_combo.findData(excel_orientation_mode)
            if excel_index >= 0:
                self.excel_orientation_combo.setCurrentIndex(excel_index)

            scale_mode_index = self.pdf_scale_mode_combo.findData(pdf_scale_mode)
            if scale_mode_index >= 0:
                self.pdf_scale_mode_combo.setCurrentIndex(scale_mode_index)

            self.pdf_auto_rotate_check.setChecked(pdf_auto_rotate)
            self.pdf_center_check.setChecked(pdf_center)
            self.pdf_warn_clip_check.setChecked(pdf_warn_clip)

            language_index = self.language_combo.findData(language_mode)
            if language_index >= 0:
                self.language_combo.setCurrentIndex(language_index)

            self.update_check_box.setChecked(update_check_enabled)
            self.auto_update_box.setChecked(auto_update_enabled)
            self.auto_update_box.setEnabled(update_check_enabled)
        # 会社が更新を配っているパソコンでは、ここを変えても何も起きない。
        self.update_group.setEnabled(not updates_managed)
        self.update_group.setToolTip(t("msg_update_managed") if updates_managed else "")

    def set_paper_sizes(self, sizes: list[str], current: str, enabled: bool, tooltip: str = "") -> None:
        with QtCore.QSignalBlocker(self.paper_combo):
            self.paper_combo.clear()
            self.paper_combo.addItem(t("paper_size_default"), "")
            for name in sizes:
                self.paper_combo.addItem(name, name)
            index = self.paper_combo.findData(current)
            if index < 0:  # 同じ紙でも、プリンターごとに書き方が違う（「A4」と「A4 210 x 297 mm」）
                index = next((row for row, name in enumerate(sizes, 1) if is_supported_name(current, [name])), -1)
            if index < 0:
                # 用紙を答えないプリンター（電源が切れている）や、その用紙が無いプリンターでも、効いている用紙は見せる。
                self.paper_combo.addItem(current, current)
                index = self.paper_combo.count() - 1
            self.paper_combo.setCurrentIndex(index)
        self.paper_combo.setEnabled(enabled)
        self.paper_combo.setToolTip(tooltip)

    def set_pdf_scale(self, percent: int, enabled: bool, has_override: bool, tooltip: str = "") -> None:
        with QtCore.QSignalBlocker(self.pdf_scale_spin):
            self.pdf_scale_spin.setValue(percent)
        self.pdf_scale_spin.setEnabled(enabled)
        self.pdf_scale_spin.setToolTip(tooltip)
        self.pdf_scale_reset_button.setEnabled(enabled and has_override)
        self.pdf_scale_reset_button.setToolTip(tooltip)

    def set_printers(self, printers: list[str]) -> None:
        self._printers = list(printers)

    def set_rules(self, rules: Dict[str, dict], auto_printer_label: str = "") -> None:
        # Clear existing rows safely to avoid recursion
        while self.rules_table.rowCount() > 0:
            self.rules_table.removeRow(0)

        before: QtWidgets.QWidget = self.rules_table
        for row, (ext, rule) in enumerate(sorted(rules.items())):
            self.rules_table.insertRow(row)
            ext_item = QtWidgets.QTableWidgetItem(ext)
            ext_item.setFlags(ext_item.flags() & ~QtCore.Qt.ItemIsEditable)
            self.rules_table.setItem(row, 0, ext_item)
            combo = ChoiceBox()
            self._leave_wheel_to_panel(combo)
            combo.addItem(t("label_auto"), "")
            for name in self._printers:
                combo.addItem(name, name)
            current_printer = rule.get("printer", "")
            index = combo.findData(current_printer)
            if index == -1 and current_printer:
                combo.addItem(current_printer, current_printer)
                index = combo.findData(current_printer)
            with QtCore.QSignalBlocker(combo):
                if index >= 0:
                    combo.setCurrentIndex(index)
            self._tell_rule_printer(combo, auto_printer_label)
            combo.currentTextChanged.connect(
                lambda _text, ext=ext, combo=combo: self._on_rule_printer_chosen(ext, combo, auto_printer_label)
            )
            self.rules_table.setCellWidget(row, 1, combo)
            # あとから作った欄は、Tab で着くのがいちばん最後になる。見えている順に。
            self.setTabOrder(before, combo)
            before = combo
        self._fit_rules_table()

    def _on_rule_printer_chosen(self, ext: str, combo: ChoiceBox, auto_printer_label: str) -> None:
        self._tell_rule_printer(combo, auto_printer_label)
        self.rule_printer_changed.emit(ext, str(combo.currentData() or ""))

    @staticmethod
    def _tell_rule_printer(combo: ChoiceBox, auto_printer_label: str) -> None:
        """吹き出しに出す、実際のプリンター。欄が狭くて読めない名前の全部か、「自動」が、いま指しているもの。"""
        auto = t("rules_auto_tooltip_fmt", printer=auto_printer_label) if auto_printer_label else ""
        combo.setToolTip(tip(combo.currentText() if combo.currentData() else auto))

    def _fit_rules_table(self) -> None:
        """設定の全体が縦に送れるので、その中の表までは送らせない。種類をたくさん足したときだけ、途中で止める。"""
        rows = min(self.rules_table.rowCount(), 12)
        height = self.rules_table.horizontalHeader().sizeHint().height() + 2 * self.rules_table.frameWidth()
        self.rules_table.setFixedHeight(height + rows * self.rules_table.verticalHeader().defaultSectionSize())

    def _on_default_toggled(self, checked: bool) -> None:
        if checked:
            self.select_printer_button.setEnabled(False)
            self.use_default_changed.emit(True)

    def _on_select_toggled(self, checked: bool) -> None:
        if checked:
            self.select_printer_button.setEnabled(True)
            self.use_default_changed.emit(False)

    def _on_theme_changed(self) -> None:
        mode = str(self.theme_combo.currentData() or "system")
        self.theme_changed.emit(mode)

    def on_language_changed(self) -> None:
        """Handle language change event."""
        mode = str(self.language_combo.currentData() or "system")
        # Notify owner to persist the setting and update UI
        # The owner (MainWindow) will handle language change and retranslation
        self.language_changed.emit(mode)

    def show_printer(self, use_default: bool, selected_printer: str, default_printer: str) -> None:
        printer = default_printer if use_default else selected_printer
        self.printer_label.setText(t("settings_printer_in_use_fmt", printer=printer or "-"))

    def _on_paper_changed(self) -> None:
        value = str(self.paper_combo.currentData() or "")
        self.paper_size_changed.emit(value)

    def _on_duplex_changed(self) -> None:
        # Use string literal instead of enum value to avoid recursion
        default_value = "しない"
        value = str(self.duplex_combo.currentData() or default_value)
        self.duplex_changed.emit(value)

    def _on_excel_orientation_changed(self) -> None:
        mode = str(self.excel_orientation_combo.currentData() or "auto")
        self.excel_orientation_mode_changed.emit(mode)

    def _on_pdf_scale_mode_changed(self) -> None:
        mode = str(self.pdf_scale_mode_combo.currentData() or "fit")
        self.pdf_scale_mode_changed.emit(mode)

    def _on_rule_double_clicked(self, index: QtCore.QModelIndex) -> None:
        if index.column() != 1:
            return
        ext_item = self.rules_table.item(index.row(), 0)
        if not ext_item:
            return
        from app.ui.printer_selector import PrinterSelectorDialog

        ext = ext_item.text()
        selected, ok = PrinterSelectorDialog.get_printer(self, "")
        if not ok:
            return
        # 欄のほうを変える。ルールは、そこから伝わる。ルールだけを変えると、表には、前のプリンターが出たままになる。
        # 選んでいるあいだに、表が作り直されていることもあるので、種類の名前で探し直す。
        for row in range(self.rules_table.rowCount()):
            if self.rules_table.item(row, 0).text() == ext:
                combo = self.rules_table.cellWidget(row, 1)
                if combo.findData(selected) == -1:
                    combo.addItem(selected, selected)
                combo.setCurrentIndex(combo.findData(selected))

    def _on_rule_add(self) -> None:
        text, ok = QtWidgets.QInputDialog.getText(
            self,
            t("rules_add_title"),
            t("rules_add_prompt"),
        )
        if not ok:
            return
        # 「*.pdf」や全角の「ＰＤＦ」と打つ人もいる。そのまま足すと、どのファイルにも当たらないルールが黙って残る。
        text = unicodedata.normalize("NFKC", text).replace("*", "")
        ext = text.strip().lower()
        if not ext:
            return
        if not ext.startswith("."):
            ext = f".{ext}"
        self.rule_add_requested.emit(ext)

    def _on_rule_remove(self) -> None:
        rows = [idx.row() for idx in self.rules_table.selectionModel().selectedRows()]
        if not rows:
            return
        extensions = []
        for row in rows:
            item = self.rules_table.item(row, 0)
            if item:
                extensions.append(item.text())
        if extensions:
            self.rule_remove_requested.emit(extensions)
            # 消した行の欄も、［削除］も、もう使えない。放っておくと、キーボードは隣の［追加］へ移る。
            self.rules_table.setFocus()
