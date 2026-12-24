"""画面の言葉（app/i18n.py）。訳の抜けと、コードから呼ぶ名前の書き間違いを、全部の画面を開かずに見つける。"""

import ast
import ctypes
import locale
import re
import string
import sys
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from PySide6 import QtWidgets

import app
from app import i18n
from app.i18n import (
    LANGUAGES,
    TRANSLATIONS,
    broadcast_language_change,
    current_language,
    detect_system_language,
    resolve_language,
    set_language,
    t,
)
from tests.support import AppTestCase

APP_FOLDER = Path(app.__file__).resolve().parent
KANA = re.compile("[\u3040-\u30ff]")
CJK = re.compile("[\u3040-\u30ff\u4e00-\u9fff\uac00-\ud7af]")


def placeholders(text: str) -> set[str]:
    return {name for _, name, _, _ in string.Formatter().parse(text) if name is not None}


def literal_calls() -> list[tuple[str, str, set[str]]]:
    """app の下の全部の `t("名前", 引数=…)` を、(場所, 名前, 引数の名前) で返す。"""
    found = []
    for path in sorted(APP_FOLDER.rglob("*.py")):
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Name) or node.func.id != "t":
                continue
            if node.args and isinstance(node.args[0], ast.Constant):
                place = f"{path.relative_to(APP_FOLDER.parent).as_posix()}:{node.lineno}"
                found.append((place, node.args[0].value, {keyword.arg for keyword in node.keywords}))
    return found


class TranslationTableTest(unittest.TestCase):
    def test_every_language_has_the_same_items(self):
        """抜けている言語の人には、そこだけ日本語が出る。"""
        self.assertEqual(set(TRANSLATIONS), {"ja", "en", "ko", "zh"})
        for lang, table in TRANSLATIONS.items():
            with self.subTest(lang=lang):
                self.assertEqual(set(table) ^ set(TRANSLATIONS["ja"]), set())
                self.assertEqual([key for key, text in table.items() if not text.strip()], [])

    def test_every_language_uses_the_same_placeholders(self):
        """{failed} を書き間違えた訳では、件数の代わりに「{failed}」という文字がそのまま出る。"""
        for lang, table in TRANSLATIONS.items():
            for key, text in table.items():
                with self.subTest(lang=lang, key=key):
                    self.assertEqual(placeholders(text), placeholders(TRANSLATIONS["ja"][key]))

    def test_no_japanese_is_left_in_the_other_languages(self):
        """日本語を貼ったまま訳し忘れた項目を見つける（かなは、韓国語にも中国語にも出てこない）。"""
        for lang in ("en", "ko", "zh"):
            pattern = CJK if lang == "en" else KANA
            with self.subTest(lang=lang):
                self.assertEqual([key for key, text in TRANSLATIONS[lang].items() if pattern.search(text)], [])

    def test_the_usage_calls_everything_by_the_name_on_the_screen(self):
        """「印刷設定を開いて」と書いてあるのに、画面には「プリンター設定」しか無い、では、探しても見つからない。"""
        for lang, table in TRANSLATIONS.items():
            names = {text.rstrip(":：") for key, text in table.items() if key != "usage_body"}
            headings = "\n".join(line for line in table["usage_body"].splitlines() if line.startswith("#"))
            used = re.findall(r"\*\*(.+?)\*\*", table["usage_body"])
            with self.subTest(lang=lang):
                self.assertGreater(len(used), 50)
                self.assertEqual([name for name in used if name not in names], [])
                for key in ("settings_printer_group", "settings_pdf_group", "settings_rules_group"):
                    self.assertIn(table[key], headings)
                self.assertNotIn("**", headings, "見出しの中を太字にすると、そこだけ字が小さくなる")

    def test_two_settings_that_differ_are_not_called_the_same(self):
        """上のボタンは選んだ行だけ、右の切り替えは全部に効く。同じ名前だと、使い方を読んだ人が、違うほうを押す。"""
        for lang, table in TRANSLATIONS.items():
            with self.subTest(lang=lang):
                self.assertNotEqual(table["action_set_printer"], table["settings_select_printer"])

    def test_an_item_is_never_defined_twice(self):
        """Python は後に書いたほうを黙って使う。直したはずの文が、画面で変わらない。"""
        for node in ast.walk(ast.parse(Path(i18n.__file__).read_text(encoding="utf-8"))):
            if isinstance(node, ast.Dict):
                keys = [key.value for key in node.keys if isinstance(key, ast.Constant)]
                self.assertEqual({key for key in keys if keys.count(key) > 1}, set())

    def test_every_text_the_code_asks_for_exists(self):
        """名前を書き間違えると、ボタンに「button_start_printing」のような英字がそのまま出る。"""
        calls = literal_calls()
        # 1 つも見つけられていないのに「全部ある」と言わないように。
        self.assertGreater(len(calls), 100)
        self.assertEqual([(place, key) for place, key, _ in calls if key not in TRANSLATIONS["ja"]], [])

    def test_every_call_fills_in_all_the_placeholders(self):
        """渡し忘れると、「{file}」のような文字がそのまま利用者に見える。"""
        wrong = [
            (place, key)
            for place, key, given in literal_calls()
            if key in TRANSLATIONS["ja"] and given != placeholders(TRANSLATIONS["ja"][key])
        ]
        self.assertEqual(wrong, [])

    def test_every_language_can_be_chosen(self):
        """訳をそろえても、一覧に無ければ選べない。"""
        self.assertEqual(set(LANGUAGES), set(TRANSLATIONS))

    def test_the_duplex_setting_says_that_it_is_for_pdf_files_only(self):
        """Word・Excel・PowerPoint には両面の指示が届かない。書いていないと、100 枚が片面で出てから気づく。"""
        for language, texts in TRANSLATIONS.items():
            with self.subTest(language=language):
                self.assertIn("PDF", texts["settings_duplex"])


class LanguageTestCase(AppTestCase):
    def windows_language(self, lang_id: int):
        kernel32 = SimpleNamespace(GetUserDefaultUILanguage=lambda: lang_id)
        return mock.patch.object(ctypes, "windll", SimpleNamespace(kernel32=kernel32), create=True)

    def regional_format(self, name: str | None):
        return mock.patch.object(locale, "getdefaultlocale", return_value=(name, "cp932"))


class DetectLanguageTest(LanguageTestCase):
    def setUp(self):
        super().setUp()
        self.patch(sys, "platform", "win32")

    def test_the_language_of_windows_is_followed(self):
        """英国英語（0x0809）や繁体字（0x0404）のように、地域が違っても同じ言語として扱う。"""
        for lang_id, expected in (
            (0x0411, "ja"),
            (0x0409, "en"),
            (0x0809, "en"),
            (0x0412, "ko"),
            (0x0804, "zh"),
            (0x0404, "zh"),
        ):
            # 「地域」の設定のほうは、わざと別の言語にしておく。画面の言語が優先。
            other = "ko_KR" if expected == "ja" else "ja_JP"
            with self.subTest(lang_id=hex(lang_id)), self.windows_language(lang_id), self.regional_format(other):
                self.assertEqual(detect_system_language(), expected)

    def test_a_windows_in_another_language_falls_back_to_the_region_then_english(self):
        """訳の無い言語（フランス語など）の Windows で、日本語の画面を出しても読めない。"""
        for region, expected in (
            ("fr_FR", "en"),
            ("ja_JP", "ja"),
            ("ko_KR", "ko"),
            ("zh_CN", "zh"),
            ("JA_jp", "ja"),
            (None, "ja"),
        ):
            with self.subTest(region=region), self.windows_language(0x040C), self.regional_format(region):
                self.assertEqual(detect_system_language(), expected)

    def test_the_region_is_used_when_windows_does_not_answer(self):
        """言語を聞けないだけで、起動まで止まってはいけない。"""
        broken = SimpleNamespace(kernel32=None)
        with mock.patch.object(ctypes, "windll", broken, create=True), self.regional_format("ko_KR"):
            self.assertEqual(detect_system_language(), "ko")


class CurrentLanguageTest(LanguageTestCase):
    def test_the_chosen_language_is_used_and_system_follows_windows(self):
        """「OS に合わせる」だけが Windows を見る。選んだ言語は、Windows が何語でも変わらない。"""
        with self.windows_language(0x0412):
            self.assertEqual(resolve_language("system"), "ko")
            for lang in ("ja", "en", "ko", "zh"):
                self.assertEqual(resolve_language(lang), lang)
            self.assertEqual(resolve_language("fr"), "ja")
            set_language("system")
        self.assertEqual(current_language(), "ko")
        self.assertEqual(t("menu_file"), TRANSLATIONS["ko"]["menu_file"])

    def test_the_text_is_filled_in(self):
        """件数やファイル名が入った文になること。"""
        set_language("en")
        text = t("status_jobs_fmt", total=5, completed=3, failed=2)
        self.assertEqual(text, TRANSLATIONS["en"]["status_jobs_fmt"].format(total=5, completed=3, failed=2))
        self.assertNotIn("{", text)

    def test_a_missing_translation_shows_japanese_and_never_an_empty_button(self):
        """訳が抜けた・空だったときも、押せる言葉が何か出ること。知らない名前で落ちることもない。"""
        set_language("en")
        with mock.patch.dict(TRANSLATIONS, {"en": {"menu_help": ""}}):
            self.assertEqual(t("menu_file"), TRANSLATIONS["ja"]["menu_file"])
            self.assertEqual(t("menu_help"), TRANSLATIONS["ja"]["menu_help"])
        self.assertEqual(t("no_such_text"), "no_such_text")

    def test_a_text_that_cannot_be_filled_in_is_shown_as_it_is(self):
        """失敗を知らせる文を作るところで落ちて、失敗したこと自体が伝わらない、とならないように。"""
        self.assertEqual(t("status_jobs_fmt", total=5), TRANSLATIONS["ja"]["status_jobs_fmt"])


class BroadcastTest(AppTestCase):
    def test_every_open_window_is_told_even_if_one_of_them_fails(self):
        """1 つの窓の失敗で、残りの窓が前の言語のままにならない。"""
        told = []

        class Part(QtWidgets.QWidget):
            def __init__(self, name, parent=None, fails=False):
                super().__init__(parent)
                self.name, self.fails = name, fails

            def retranslate(self):
                told.append(self.name)
                if self.fails:
                    raise RuntimeError("broken window")

        first = Part("窓1", fails=True)
        child = Part("部品1", first, fails=True)
        plain = QtWidgets.QWidget()
        label = QtWidgets.QLabel("訳すところのない部品", plain)
        inner = Part("部品2", plain)
        windows = SimpleNamespace(topLevelWidgets=lambda: [first, plain])
        with mock.patch.object(QtWidgets.QApplication, "instance", return_value=windows):
            broadcast_language_change()
        self.assertEqual(told, ["窓1", "部品1", "部品2"])
        self.assertEqual((child.parent(), label.parent(), inner.parent()), (first, plain, plain))

    def test_nothing_happens_before_the_app_has_started(self):
        """画面の無い起動（PDF を印刷する別プロセスなど）で呼ばれても落ちない。"""
        with mock.patch.object(QtWidgets.QApplication, "instance", return_value=None) as instance:
            broadcast_language_change()
        instance.assert_called_once_with()

    def test_a_failure_while_looking_for_the_windows_does_not_stop_the_app(self):
        """言語を変えただけで、印刷待ちの一覧ごとアプリが落ちてはいけない。"""
        failing = mock.Mock()
        failing.topLevelWidgets.side_effect = RuntimeError("Qt is shutting down")
        with mock.patch.object(QtWidgets.QApplication, "instance", return_value=failing):
            broadcast_language_change()
        failing.topLevelWidgets.assert_called_once_with()


if __name__ == "__main__":
    unittest.main()
