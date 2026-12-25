"""用紙の名前と大きさの突き合わせ（app/backend/paper_utils.py）。

「選んだ用紙と書類の大きさが違う」「このプリンターはその用紙に対応していない」の判断は、全部ここを通る。間違えると、
正しい書類を止めるか、違う大きさの紙に出す。
"""

import unittest

from app.backend.paper_utils import (
    is_supported_name,
    normalize_name,
    size_key_from_mm,
    size_key_from_points,
    size_text_from_points,
)


class PaperNameTest(unittest.TestCase):
    def test_the_many_spellings_of_one_size_are_recognized(self):
        """同じ A4 でも、プリンターのメーカーごとに書き方が違う。"""
        for name, expected in (
            ("A4", "A4"),
            ("a4", "A4"),
            ("A4 (210 x 297 mm)", "A4"),
            ("A4 縦", "A4"),
            ("A3", "A3"),
            ("A-5", "A5"),
            ("B4 (JIS)", "B4"),
            ("JIS B5", "B5"),
            ("JISB5", "B5"),
            ("A4R", "A4"),
            ("Letter", "LETTER"),
            ("Letter (8.5 x 11 in)", "LETTER"),
            ("US Legal", "LEGAL"),
        ):
            with self.subTest(name=name):
                self.assertEqual(normalize_name(name), expected)

    def test_a_name_it_does_not_know_is_not_guessed(self):
        """はがきや封筒を、知っている大きさに当てはめてはいけない。"""
        for name in ("", "はがき", "封筒 長形3号", "Tabloid", "ユーザー定義サイズ"):
            with self.subTest(name=name):
                self.assertEqual(normalize_name(name), "")

    def test_a_name_that_only_looks_like_a_standard_size_is_not_taken_for_it(self):
        """SRA3 や A3 ノビは A3 より大きい紙。同じとみなすと、足りない紙や、入らない封筒に出る。"""
        larger = ("SRA3", "A3+", "A3ノビ", "A4 Extra", "A45", "B50")
        for name in (*larger, "封筒 B5", "Envelope B5", "B5 (ISO)", "ISO B4", "German Legal Fanfold"):
            with self.subTest(name=name):
                self.assertEqual(normalize_name(name), "")

    def test_the_printer_supports_a_size_it_lists_under_another_spelling(self):
        """プリンターを替えると用紙の書き方も変わる。同じ紙なのに「対応していません」で止めない。"""
        self.assertTrue(is_supported_name("A4", ["A3", "A4 (210 x 297 mm)"]))
        self.assertTrue(is_supported_name("A4 (210 x 297 mm)", ["a4"]))
        self.assertFalse(is_supported_name("A3", ["A4", "B5"]))
        self.assertFalse(is_supported_name("A4", []))

    def test_a_special_paper_is_supported_only_under_its_exact_name(self):
        """知らない名前どうしを「同じ」とみなすと、はがきのつもりで封筒に出る。"""
        self.assertTrue(is_supported_name("はがき", ["A4", "はがき"]))
        self.assertFalse(is_supported_name("はがき", ["A4", "封筒 長形3号"]))

    def test_no_chosen_paper_matches_nothing(self):
        """用紙を選んでいない状態を、名前の無い用紙と取り違えない。"""
        self.assertFalse(is_supported_name("", ["A4", ""]))


class PaperSizeTest(unittest.TestCase):
    SIZES = {
        "A3": (297, 420),
        "A4": (210, 297),
        "A5": (148, 210),
        "B4": (257, 364),
        "B5": (182, 257),
        "LETTER": (215.9, 279.4),
        "LEGAL": (215.9, 355.6),
    }

    def test_each_standard_size_is_recognized_in_both_directions(self):
        """横向きの書類も同じ紙。B4・B5 は、海外の ISO ではなく日本の JIS の大きさ。"""
        for key, (width, height) in self.SIZES.items():
            with self.subTest(key=key):
                self.assertEqual(size_key_from_mm(width, height), key)
                self.assertEqual(size_key_from_mm(height, width), key)

    def test_a_small_error_is_allowed_but_a_different_size_is_not(self):
        """作ったソフトごとに 1〜2 mm ずれる。それで止めないが、3 mm を超えたら別の紙とみなす。"""
        self.assertEqual(size_key_from_mm(213, 294), "A4")
        self.assertEqual(size_key_from_mm(300, 207), "A4")
        for width, height in ((213.1, 297), (210, 300.1), (297, 213.1), (300.1, 210), (176, 250), (100, 148)):
            with self.subTest(width=width, height=height):
                self.assertEqual(size_key_from_mm(width, height), "")
        self.assertEqual(size_key_from_mm(214, 297, tolerance_mm=5), "A4")

    def test_a_page_without_a_size_matches_nothing(self):
        """壊れた PDF は、幅や高さが 0 のページを持つことがある。"""
        for width, height in ((0, 297), (210, 0), (-210, 297), (0, 0), (0, 5)):
            with self.subTest(width=width, height=height):
                self.assertEqual(size_key_from_mm(width, height, tolerance_mm=1000), "")

    def test_the_size_in_points_is_converted(self):
        """PDF と PowerPoint は大きさをポイント（1/72 インチ）で返す。換算が違うと、全部のファイルが止まる。"""
        self.assertEqual(size_key_from_points(595.276, 841.89), "A4")
        self.assertEqual(size_key_from_points(841.89, 1190.55), "A3")
        self.assertEqual(size_key_from_points(612, 792), "LETTER")
        self.assertEqual(size_key_from_points(612, 1008), "LEGAL")
        self.assertEqual(size_key_from_points(210, 297), "")
        self.assertEqual(size_key_from_points(607, 841.89), "")
        self.assertEqual(size_key_from_points(607, 841.89, tolerance_mm=5), "A4")
        # 許すずれは、ミリで比べるときと同じ 3 mm。
        self.assertEqual(size_key_from_points(212.9 / 25.4 * 72, 841.89), "A4")
        self.assertEqual(size_key_from_points(213.1 / 25.4 * 72, 841.89), "")

    def test_the_size_is_told_by_its_name_or_in_millimetres(self):
        """ポイントのまま見せても、だれにも分からない。はがきのように名前を知らない紙は、ミリで言う。"""
        for size, told in (
            ((841.89, 1190.55), "A3"),
            ((841.89, 595.276), "A4"),
            ((612, 792), "LETTER"),
            ((283.45, 419.55), "100 x 148 mm"),
        ):
            with self.subTest(size=size):
                self.assertEqual(size_text_from_points(*size), told)


if __name__ == "__main__":
    unittest.main()
