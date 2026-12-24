"""拡張子ごとのプリンターの選び方。"""

TESTS = ["tests.test_rules_engine"]
MUTS = [
    ("拡張子の大文字と小文字を区別する", "app/controller/rules_engine.py", ".suffix.lower()", ".suffix"),
    (
        "空のルールをそのまま返す",
        "app/controller/rules_engine.py",
        "            if printer:\n                return printer\n",
        "            return printer\n",
    ),
    ("ルールがあっても既定を返す", "app/controller/rules_engine.py", "return printer\n", "return default_printer\n"),
    ("形の違うルールで落ちる", "app/controller/rules_engine.py", "if isinstance(rule, dict):", "if rule is not None:"),
]
