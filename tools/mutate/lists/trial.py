"""更新を通しで試すための、使い捨ての版。"""

FILE = "e2e/trial.py"

TESTS = ["tests.test_trial"]
MUTS = [
    ("鍵を入れたとたんに、使い捨ての版を作れなくなる", FILE, r"\([^)]*\)$", r"\(.*?\)$"),
    ("持ち主の鍵が残り、試しの更新が偽物だと言われる", FILE, "({key.public},)", "(0xAB, 0xCD, {key.public})"),
    ("部品の置き場所が同じになり、前の版が新しい exe を読んでも気づかない", FILE, "8 if version == OLD else 1000", "8"),
]
