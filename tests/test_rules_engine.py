"""拡張子ごとのプリンターの選び方（app/controller/rules_engine.py）。"""

import unittest
from types import SimpleNamespace

from app.controller.rules_engine import RulesEngine


class RulesEngineTest(unittest.TestCase):
    def engine(self, rules: dict) -> RulesEngine:
        return RulesEngine(SimpleNamespace(rules=rules))

    def test_the_rule_for_the_extension_wins_over_the_default(self):
        """ルールが効かないと、伝票用のプリンターに出すはずのものが、全部いつものプリンターに出る。"""
        engine = self.engine({".pdf": {"printer": "伝票"}, ".xlsx": {"printer": "帳票"}})
        self.assertEqual(engine.resolve_printer("C:/a/b.pdf", "既定"), "伝票")
        self.assertEqual(engine.resolve_printer("C:/a/b.xlsx", "既定"), "帳票")

    def test_the_extension_is_matched_without_regard_to_case(self):
        """スキャナーや古い機械は SCAN001.PDF のような大文字の名前で書き出す。"""
        engine = self.engine({".pdf": {"printer": "伝票"}})
        self.assertEqual(engine.resolve_printer("C:/SCAN001.PDF", "既定"), "伝票")

    def test_an_empty_or_missing_or_broken_rule_falls_back_to_the_default(self):
        """rules.json は人が手で直すこともある。形が違っても印刷は止めず、既定のプリンターに出す。"""
        engine = self.engine({".pdf": {"printer": ""}, ".doc": "伝票", ".ppt": {}})
        for name in ("a.pdf", "a.doc", "a.ppt", "a.xlsx", "拡張子なし"):
            with self.subTest(name=name):
                self.assertEqual(engine.resolve_printer(name, "既定"), "既定")


if __name__ == "__main__":
    unittest.main()
