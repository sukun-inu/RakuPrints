"""明るい・暗いの切り替え（app/ui/theme.py）。"""

import itertools
import re
import sys
import unittest
import winreg
from pathlib import Path

from PySide6 import QtCore, QtGui, QtTest, QtWidgets

from app.i18n import set_language
from app.model.print_job import JobStatus
from app.ui import theme
from app.ui.widgets import ChoiceBox
from tests.support import AppTestCase

PERSONALIZE = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
DWM = r"Software\Microsoft\Windows\DWM"
Palette = QtGui.QPalette
MAIN = ", ".join(theme._MAIN_BUTTONS)


class ThemeTestCase(AppTestCase):
    """レジストリは偽物（`self.registry[(場所, 名前)]`）。このパソコンの見た目の設定には左右されない。"""

    def setUp(self):
        super().setUp()
        self.registry: dict[tuple[str, str], int] = {}
        opened: list[str] = []

        class Key:
            def __init__(self, path: str) -> None:
                self.path = path

            def __enter__(self):
                opened.append(self.path)
                return self

            def __exit__(self, *_exc) -> None:
                opened.remove(self.path)

        def query(key, name):
            if key.path not in opened:
                raise AssertionError("the key was read after it was closed")
            if (key.path, name) not in self.registry:
                raise FileNotFoundError(name)
            return self.registry[(key.path, name)], winreg.REG_DWORD

        self.patch(winreg, "OpenKey", lambda _root, path: Key(path))
        self.patch(winreg, "QueryValueEx", query)


class ResolvingTest(ThemeTestCase):
    def test_follow_system_reads_the_windows_setting(self):
        """「OSに合わせる」で、Windows と逆の明るさにならない。読めないときは明るいほう。"""
        self.assertEqual(theme.resolve_theme("system"), "light")
        for value, expected in ((0, "dark"), (1, "light")):
            self.registry[(PERSONALIZE, "AppsUseLightTheme")] = value
            self.assertEqual(theme.resolve_theme("system"), expected)

    def test_an_explicit_choice_ignores_windows(self):
        """暗いほうを選んだ人の画面が、Windows に合わせて白くならない。知らない値は明るいほう。"""
        self.registry[(PERSONALIZE, "AppsUseLightTheme")] = 0
        self.assertEqual(theme.resolve_theme("light"), "light")
        self.assertEqual(theme.resolve_theme("dark"), "dark")
        self.assertEqual(theme.resolve_theme("まっくら"), "light")

    def test_other_systems_do_not_look_for_a_registry(self):
        """Windows でなければ、レジストリを読もうとしない。"""
        self.registry[(PERSONALIZE, "AppsUseLightTheme")] = 0
        self.registry[(DWM, "AccentColor")] = 0xFF112233
        self.patch(sys, "platform", "linux")
        self.assertEqual(theme.detect_system_theme(), "light")
        self.assertEqual(theme._accent_hex(), "#0078d4".upper())

    def test_the_accent_color_is_that_of_windows(self):
        """Windows は青・緑・赤の順で持っている。順を間違えると、青いはずの選択行が赤くなる。"""
        self.registry[(DWM, "AccentColor")] = 0xFFD47800
        self.assertEqual(theme._accent_hex(), "#0078d4")

    def test_a_missing_accent_color_falls_back_to_the_usual_blue(self):
        """色が決まっていないパソコンでも、選んだ行が見える。"""
        self.assertEqual(theme._accent_hex(), "#0078D4")

    def test_the_older_color_value_has_the_opposite_order(self):
        """AccentColor が無いパソコンで見る ColorizationColor は、赤・緑・青の順。同じに読むと、青が橙になる。"""
        self.registry[(DWM, "ColorizationColor")] = 0xC40078D4
        self.assertEqual(theme._accent_hex(), "#0078d4")


class ApplyingTestCase(ThemeTestCase):
    def setUp(self):
        super().setUp()
        self.undress_later()
        self.registry[(DWM, "AccentColor")] = 0xFF00A000

    def color_in(self, selector: str, name: str) -> QtGui.QColor:
        """スタイルシートの、その部品の、その色。"""
        [rule] = re.findall(rf"^ *{re.escape(selector)} \{{(.*?)\}}", self.app.styleSheet(), re.S | re.M)
        [value] = re.findall(rf"(?:^|[\s;]){name}: (#\w+);", rule)
        return QtGui.QColor(value)

    @staticmethod
    def contrast(one: QtGui.QColor, other: QtGui.QColor) -> float:
        """WCAG のコントラスト比（1 = 同じ色、21 = 白と黒）。"""

        def brightness(color: QtGui.QColor) -> float:
            red, green, blue = (
                value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4 for value in color.getRgbF()[:3]
            )
            return 0.2126 * red + 0.7152 * green + 0.0722 * blue

        high, low = sorted((brightness(one), brightness(other)), reverse=True)
        return (high + 0.05) / (low + 0.05)


class ApplyingTest(ApplyingTestCase):
    def test_text_can_be_read_in_both_themes(self):
        """白地に白、黒地に黒の文字があると、その設定は無いのと同じになる。"""
        for mode, dark in (("light", False), ("dark", True)):
            with self.subTest(mode=mode):
                theme.apply_theme(self.app, mode)
                palette = self.app.palette()
                self.assertEqual(palette.color(Palette.Window).lightness() < 128, dark)
                for text, back in (
                    (Palette.WindowText, Palette.Window),
                    (Palette.Text, Palette.Base),
                    (Palette.Text, Palette.AlternateBase),
                    (Palette.ButtonText, Palette.Button),
                ):
                    self.assertGreater(self.contrast(palette.color(text), palette.color(back)), 7)

    def test_the_title_bar_of_every_window_fits_the_theme(self):
        """明るい Windows で「ダーク」にすると、窓の上の帯だけが白く残る（帯は Windows が塗る）。"""
        told = self.patch(QtGui.QStyleHints, "setColorScheme")
        self.registry[(PERSONALIZE, "AppsUseLightTheme")] = 0
        for mode in ("dark", "light", "system"):
            theme.apply_theme(self.app, mode)
        dark, light = QtCore.Qt.ColorScheme.Dark, QtCore.Qt.ColorScheme.Light
        self.assertEqual([call.args for call in told.call_args_list], [(dark,), (light,), (dark,)])

    def test_the_style_sheet_uses_the_same_colors_as_the_palette(self):
        """パレットは暗いのに、表やボタンだけ白く残る、を防ぐ。"""
        for mode in ("light", "dark"):
            with self.subTest(mode=mode):
                theme.apply_theme(self.app, mode)
                palette = self.app.palette()
                self.assertEqual(self.color_in("QMainWindow", "background"), palette.color(Palette.Window))
                self.assertEqual(self.color_in("QDialog", "background"), palette.color(Palette.Window))
                self.assertEqual(self.color_in("QTableView", "background"), palette.color(Palette.Base))
                self.assertEqual(self.color_in("QPushButton, QToolButton", "background"), palette.color(Palette.Button))

    def test_selected_things_and_the_main_button_have_the_color_of_windows(self):
        """選んだ行は、Windows の色をうすく敷く。濃いままだと、行の中の、状態の色が読めない。"""
        for mode in ("light", "dark"):
            with self.subTest(mode=mode):
                theme.apply_theme(self.app, mode)
                self.assertEqual(self.app.palette().color(Palette.Highlight).name(), "#00a000")
                self.assertEqual(self.color_in(MAIN, "background").name(), "#00a000")
                back = self.color_in("QTableView", "selection-background-color")
                base = self.color_in("QTableView", "background")
                self.assertEqual(back, self.color_in("QListView::item:selected", "background"))
                tint = [part - plain for part, plain in zip(back.getRgb()[:3], base.getRgb()[:3])]
                self.assertGreater(tint[1] - max(tint[0], tint[2]), 30, "緑が見て分かる")
                self.assertGreater(self.contrast(back, self.color_in("QTableView", "selection-color")), 7)

    def test_the_chosen_item_of_a_list_can_be_read(self):
        """開いた一覧で、いま指している項目が読めないと、違うプリンターを選びかねない。"""
        for mode in ("light", "dark"):
            for item in ("QComboBox QAbstractItemView::item:selected", "QListView::item:selected"):
                with self.subTest(mode=mode, item=item):
                    theme.apply_theme(self.app, mode)
                    self.assertGreater(
                        self.contrast(self.color_in(item, "background"), self.color_in(item, "color")), 7
                    )

    def test_the_groups_in_a_menu_can_be_told_apart(self):
        """暗い画面では、区切りの線が、メニューの地と同じに見えていた。「削除」は、離して置いてある。"""
        for mode in ("light", "dark"):
            with self.subTest(mode=mode):
                theme.apply_theme(self.app, mode)
                line, back = self.color_in("QMenu::separator", "background"), QtGui.QColor(theme.look().button)
                self.assertGreater(self.contrast(line, back), 1.5)

    def test_things_that_cannot_be_used_look_different(self):
        """押せないボタンが押せるように見えると、壊れていると思われる。"""
        for mode in ("light", "dark"):
            theme.apply_theme(self.app, mode)
            palette = self.app.palette()
            for role in (Palette.Text, Palette.ButtonText, Palette.WindowText):
                self.assertNotEqual(palette.color(Palette.Disabled, role), palette.color(Palette.Active, role))

    def test_selected_rows_can_be_read_with_every_accent_color(self):
        """Windows の色を黄色などの明るい色にしている人は、選んだ行の名前が白くて読めず、違う行を印刷しかねない。"""
        # 黄・橙・青・赤・緑・濃い橙・青緑・黄緑（青緑赤の順）。どれも、Windows の設定に並んでいる色。
        for accent in (
            *(0xFF00B9FF, 0xFF0099FF, 0xFFC0780E, 0xFF231AE8),
            *(0xFF107C10, 0xFF0C63F7, 0xFFC3B700, 0xFF6ACC00),
        ):
            self.registry[(DWM, "AccentColor")] = accent
            for mode in ("light", "dark"):
                with self.subTest(accent=hex(accent), mode=mode):
                    theme.apply_theme(self.app, mode)
                    back = self.color_in("QTableView", "selection-background-color")
                    self.assertGreater(self.contrast(back, self.color_in("QTableView", "selection-color")), 4.5)
                    for status in JobStatus:
                        self.assertGreater(self.contrast(back, theme.status_color(status)), 3, status)
                    palette = self.app.palette()
                    strong, text = palette.color(Palette.Highlight), palette.color(Palette.HighlightedText)
                    self.assertGreater(self.contrast(strong, text), 4)
                    self.assertEqual(self.color_in(MAIN, "color"), text)

    def test_the_status_colors_can_be_read_in_the_list(self):
        """「失敗」が読めない色だと、印刷されなかった 1 件に気づかない。"""
        for mode in ("light", "dark"):
            theme.apply_theme(self.app, mode)
            palette = self.app.palette()
            for status in JobStatus:
                for back in (Palette.Base, Palette.AlternateBase):
                    with self.subTest(mode=mode, status=status, back=back):
                        self.assertGreater(self.contrast(theme.status_color(status), palette.color(back)), 4.5)
            self.assertEqual(theme.look(), theme.DARK if mode == "dark" else theme.LIGHT)
            red, green, _blue, _alpha = theme.status_color(JobStatus.FAILED).getRgb()
            self.assertGreater(red - green, 80, "失敗は赤")
            red, green, _blue, _alpha = theme.status_color(JobStatus.SUCCESS).getRgb()
            self.assertGreater(green - red, 80, "完了は緑")

    def test_every_part_has_the_font_of_the_language(self):
        """中国語の画面に日本語の形の字が混ざる、メニューと表だけ小さい字で残る、を防ぐ。"""
        fonts = {"ja": "Yu Gothic UI", "en": "Segoe UI", "ko": "Malgun Gothic", "zh": "Microsoft YaHei UI"}
        for language, family in fonts.items():
            set_language(language)
            theme.apply_theme(self.app, "light")
            for kind in (QtWidgets.QLabel, QtWidgets.QMenu, QtWidgets.QTableView, QtWidgets.QPushButton):
                with self.subTest(language=language, kind=kind.__name__):
                    widget = kind()
                    widget.ensurePolished()
                    self.assertEqual((widget.font().families()[0], widget.font().pointSize()), (family, 10))

    def test_the_fonts_qt_puts_back_are_set_again_at_the_end(self):
        """本物の Windows では、スタイルシートを掛けたときに、Qt がメニューや表の字だけを、小さい字に戻してしまう。"""
        calls: list[tuple[str, tuple]] = []

        class Recorder:
            def __getattr__(self, name):
                return lambda *args: calls.append((name, args))

        theme.apply_theme(Recorder(), "light")
        after = calls[[name for name, _args in calls].index("setStyleSheet") + 1 :]
        sizes = {args[1]: args[0].pointSize() for name, args in after if name == "setFont"}
        kinds = ("QMenu", "QMenuBar", "QMessageBox", "QTipLabel", "QStatusBar", "QAbstractItemView")
        self.assertEqual(sizes, dict.fromkeys(kinds, 10))


class DrawingTest(ApplyingTestCase):
    """色や絵の名前が合っていても、Qt が描いてくれるとは限らない。描かせて、見えるかどうかを確かめる。"""

    def visible(self, widget: QtWidgets.QWidget, where: QtCore.QRect, back: QtGui.QColor) -> int:
        """そこに、地の色と見分けのつく点がいくつあるか。"""
        image = widget.grab().toImage()
        points = [
            (x, y) for x in range(where.left(), where.right() + 1) for y in range(where.top(), where.bottom() + 1)
        ]
        return sum(self.contrast(image.pixelColor(x, y), back) > 2.5 for x, y in points)

    def test_the_button_to_press_next_has_the_strong_color(self):
        """どれを押せばよいのかが、ひと目で分かる。Qt が作る「はい・いいえ」と、文字を聞く窓でも同じ。

        （自分の窓のボタンは test_widgets.py）
        """
        theme.apply_theme(self.app, "light")
        accent = self.app.palette().color(Palette.Highlight)
        start = QtWidgets.QToolButton()
        start.setObjectName("mainButton")
        start.setText("印刷開始")
        question = QtWidgets.QMessageBox()
        question.setStandardButtons(QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No)
        question.setDefaultButton(QtWidgets.QMessageBox.Yes)
        entry = QtWidgets.QInputDialog()
        entry.setLabelText("拡張子")
        for window in (question, entry):
            self.addCleanup(window.deleteLater)
            window.show()
        QtWidgets.QApplication.processEvents()
        for buttons in ([start], *(window.findChildren(QtWidgets.QPushButton) for window in (question, entry))):
            colored = [button.grab().toImage().pixelColor(6, 6) == accent for button in buttons]
            with self.subTest(buttons=[button.text() for button in buttons]):
                self.assertEqual(colored.count(True), 1)

    def test_every_picture_named_in_the_style_sheet_can_be_drawn(self):
        """絵が 1 つ足りないだけで、矢印やチェックの印が、黙って消える。"""
        for mode in ("light", "dark"):
            for accent in (0xFF00B9FF, 0xFFC0780E):  # 明るい色の上には黒、濃い色の上には白の印
                self.registry[(DWM, "AccentColor")] = accent
                theme.apply_theme(self.app, mode)
                names = set(re.findall(r"url\((.*?)\)", self.app.styleSheet()))
                self.assertEqual(len(names), 7)
                for name in names:
                    with self.subTest(mode=mode, name=name):
                        image = QtGui.QIcon(name).pixmap(12, 12).toImage()
                        points = [image.pixelColor(x, y) for x in range(image.width()) for y in range(image.height())]
                        self.assertGreater(sum(point.alpha() > 128 for point in points), 4)

    def test_the_packaged_app_carries_the_pictures(self):
        """RakuPrint.spec が入れ忘れると、配った先でだけ、印が見えない（自己診断も見る。app/selfcheck.py）。"""
        root = Path(__file__).resolve().parents[1]
        folder = theme.ICONS_FOLDER.relative_to(root).as_posix()
        self.assertIn(f"        ('{folder}', '{folder}'),\n", (root / "RakuPrint.spec").read_text(encoding="utf-8"))

    def test_fields_show_that_there_is_something_to_choose(self):
        """選ぶ欄に矢印が無く、ただの文字に見えていた。数の欄も、上と下の矢印が要る。"""
        for mode in ("light", "dark"):
            theme.apply_theme(self.app, mode)
            back = self.app.palette().color(Palette.Base)
            combo, spin, button = ChoiceBox(), QtWidgets.QSpinBox(), QtWidgets.QPushButton("既定に戻す")
            for field in (combo, spin, button):
                field.ensurePolished()
                field.resize(140, field.sizeHint().height())
            with self.subTest(mode=mode):
                heights = {field.height() for field in (combo, spin, button)}
                self.assertEqual(len(heights), 1, "並べたときに、でこぼこに見えない")
                inside = combo.rect().adjusted(118, 3, -3, -3)
                self.assertGreater(self.visible(combo, inside, back), 5)
                spin.setRange(0, 9)
                spin.setValue(5)
                half = inside.height() // 2
                self.assertGreater(self.visible(spin, inside.adjusted(0, 0, 0, -half), back), 4, "上")
                self.assertGreater(self.visible(spin, inside.adjusted(0, half, 0, 0), back), 4, "下")

    def test_boxes_can_be_seen_before_and_after_ticking(self):
        """枠が薄くて、チェックできることに気づけなかった。付けたあとは、印が見えること（明るい色の上でも）。"""
        for mode, accent in itertools.product(("light", "dark"), (0xFF00A000, 0xFF00B9FF)):
            self.registry[(DWM, "AccentColor")] = accent
            theme.apply_theme(self.app, mode)
            for kind in (QtWidgets.QCheckBox, QtWidgets.QRadioButton):
                with self.subTest(mode=mode, accent=hex(accent), kind=kind.__name__):
                    box = kind()
                    box.resize(30, 30)
                    mark = QtCore.QRect(0, 7, 16, 16)
                    palette = self.app.palette()
                    self.assertGreater(self.visible(box, mark, palette.color(Palette.Window)), 24, "枠")
                    box.setChecked(True)
                    inside, back = mark.adjusted(4, 4, -4, -4), palette.color(Palette.Highlight)
                    self.assertGreater(self.visible(box, inside, back), 6, "印")

    def test_the_old_frames_of_qt_do_not_appear(self):
        """Tab で来ると、Qt は、ボタンの中にもう 1 つ箱を描き、チェックの字に色を敷く。崩れて見える。"""
        kinds = (QtWidgets.QPushButton, QtWidgets.QCheckBox, QtWidgets.QRadioButton)
        for mode, kind in itertools.product(("light", "dark"), kinds):
            with self.subTest(mode=mode, kind=kind.__name__):
                theme.apply_theme(self.app, mode)
                window, other, widget = QtWidgets.QWidget(), QtWidgets.QPushButton(), kind("余白テスト印刷")
                self.addCleanup(window.close)
                rows = QtWidgets.QVBoxLayout(window)
                rows.addWidget(other)
                rows.addWidget(widget)
                window.show()
                widget.setFocus(QtCore.Qt.MouseFocusReason)
                self.app.processEvents()
                by_mouse = widget.grab().toImage()
                other.setFocus()
                QtTest.QTest.keyClick(other, QtCore.Qt.Key_Tab)
                self.app.processEvents()
                self.assertTrue(widget.hasFocus())
                self.assertEqual(widget.grab().toImage(), by_mouse)

    def test_what_cannot_be_used_now_has_no_bright_marks(self):
        """印刷中は、設定も一覧も触れない。印だけが青いままだと、押せるはずなのに動かない、と見える。"""
        for mode in ("light", "dark"):
            theme.apply_theme(self.app, mode)
            accent = self.app.palette().color(Palette.Highlight)
            box, choice, rows, note = (
                QtWidgets.QCheckBox(),
                QtWidgets.QRadioButton(),
                QtWidgets.QListWidget(),
                QtWidgets.QLabel("印刷先"),
            )
            box.setChecked(True)
            choice.setChecked(True)
            QtWidgets.QListWidgetItem("a.pdf", rows).setCheckState(QtCore.Qt.Checked)
            note.setObjectName("softText")
            soft = QtGui.QColor(theme.look().soft_text)
            for widget, usual in ((box, accent), (choice, accent), (rows, accent), (note, soft)):
                counts = []
                for enabled in (True, False):
                    widget.setEnabled(enabled)
                    widget.resize(100, 40)
                    image = widget.grab().toImage()
                    points = [image.pixelColor(x, y) for x in range(image.width()) for y in range(image.height())]
                    counts.append(points.count(usual))
                with self.subTest(mode=mode, kind=type(widget).__name__):
                    self.assertGreater(counts[0], 10)
                    self.assertEqual(counts[1], 0)

    def test_the_arrow_to_the_hidden_buttons_can_be_seen(self):
        """窓がせまいと、はみ出したボタンは「»」の中に入る。Qt の絵は、暗い画面では、ボタンと同じ色で見えない。"""
        theme.apply_theme(self.app, "dark")
        bar = QtWidgets.QToolBar()
        self.addCleanup(bar.deleteLater)
        for _ in range(9):
            bar.addAction("ボタン")
        bar.resize(200, 40)
        bar.show()
        QtWidgets.QApplication.processEvents()
        more = bar.findChild(QtWidgets.QToolButton, "qt_toolbar_ext_button")
        self.assertTrue(more.isVisible())
        middle, back = more.rect().adjusted(1, 8, -1, -8), QtGui.QColor(theme.look().button)
        self.assertGreater(self.visible(more, middle, back), 5)
        own = QtGui.QIcon("rakuicons:more-dark.svg").pixmap(12, 12).toImage()
        self.assertEqual(more.icon().pixmap(12, 12).toImage(), own, "Qt の絵が、上に重なっている")


if __name__ == "__main__":
    unittest.main()
