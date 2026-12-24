"""明るい・暗いの切り替え（app/ui/theme.py）。"""

import re
import sys
import unittest
import winreg

from PySide6 import QtGui

from app.ui import theme
from tests.support import AppTestCase

PERSONALIZE = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
DWM = r"Software\Microsoft\Windows\DWM"
Palette = QtGui.QPalette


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


class ApplyingTest(ThemeTestCase):
    def setUp(self):
        super().setUp()
        self.addCleanup(self.app.setFont, self.app.font())
        self.addCleanup(self.app.setPalette, Palette(self.app.palette()))
        self.addCleanup(self.app.setStyle, self.app.style().name())
        self.addCleanup(self.app.setStyleSheet, self.app.styleSheet())
        self.registry[(DWM, "AccentColor")] = 0xFF00A000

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

    def test_the_style_sheet_uses_the_same_colors_as_the_palette(self):
        """パレットは暗いのに、表やボタンだけ白く残る、を防ぐ。選択行は Windows の色。"""
        for mode in ("light", "dark"):
            with self.subTest(mode=mode):
                theme.apply_theme(self.app, mode)
                palette, sheet = self.app.palette(), self.app.styleSheet()
                window = re.search(r"QMainWindow \{ background: (#\w+); \}", sheet).group(1)
                table = re.search(r"QTableView \{.*?\}", sheet, re.S).group(0)
                self.assertEqual(QtGui.QColor(window), palette.color(Palette.Window))
                self.assertIn(f"background: {palette.color(Palette.Base).name().upper()};", table)
                self.assertIn("selection-background-color: #00a000;", table)
                self.assertEqual(palette.color(Palette.Highlight).name(), "#00a000")

    def test_the_chosen_item_of_a_list_can_be_read(self):
        """明るい画面の選択肢は、薄い青に濃い文字。Windows の色しだいで読めなくならない。"""
        for mode in ("light", "dark"):
            with self.subTest(mode=mode):
                theme.apply_theme(self.app, mode)
                rule = re.search(r"::item:selected \{\s*background: (#\w+);\s*color: (#\w+);", self.app.styleSheet())
                back, text = (QtGui.QColor(value) for value in rule.groups())
                self.assertGreater(self.contrast(back, text), 3)

    def test_things_that_cannot_be_used_look_different(self):
        """押せないボタンが押せるように見えると、壊れていると思われる。"""
        for mode in ("light", "dark"):
            theme.apply_theme(self.app, mode)
            palette = self.app.palette()
            for role in (Palette.Text, Palette.ButtonText, Palette.WindowText):
                self.assertNotEqual(palette.color(Palette.Disabled, role), palette.color(Palette.Active, role))

    def test_selected_rows_can_be_read_with_every_accent_color(self):
        """Windows の色を黄色などの明るい色にしている人は、選んだ行の名前が白くて読めず、違う行を印刷しかねない。"""
        for accent in (0xFF00B9FF, 0xFF0099FF, 0xFFC0780E, 0xFF231AE8, 0xFF107C10):  # 黄・橙・青・赤・緑（青緑赤の順）
            self.registry[(DWM, "AccentColor")] = accent
            for mode in ("light", "dark"):
                with self.subTest(accent=hex(accent), mode=mode):
                    theme.apply_theme(self.app, mode)
                    table = re.search(r"QTableView \{.*?\}", self.app.styleSheet(), re.S).group(0)
                    back = re.search(r"selection-background-color: (#\w+);", table).group(1)
                    text = re.search(r"selection-color: (#\w+);", table).group(1)
                    self.assertGreater(self.contrast(QtGui.QColor(back), QtGui.QColor(text)), 4)
                    self.assertEqual(self.app.palette().color(Palette.HighlightedText), QtGui.QColor(text))


if __name__ == "__main__":
    unittest.main()
