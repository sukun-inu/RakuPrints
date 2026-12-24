"""Qt が自分で出す文を、アプリの言語に合わせる。"""

FILE = "app/ui/qt_texts.py"

TESTS = ["tests.test_qt_texts", "tests.test_selfcheck.WindowCheckTest"]
MUTS = [
    ("日本語の訳を使わない", FILE, '"ja": "qtbase_ja", ', ""),
    ("韓国語の画面に日本語が出る", FILE, '"ko": "qtbase_ko"', '"ko": "qtbase_ja"'),
    ("中国語の訳のファイルの名前を間違える", FILE, "qtbase_zh_CN", "qtbase_zh"),
    ("英語に戻しても前の言語が残る", FILE, "    QtCore.QCoreApplication.removeTranslator(_translator)\n", ""),
    ("訳を読むだけで使わない", FILE, " and QtCore.QCoreApplication.installTranslator(_translator)", ""),
    ("英語を訳の失敗と言う", FILE, "        return True\n", "        return False\n"),
    ("メイン画面が切り替えない", "app/ui/main_window.py", "        qt_texts.follow_language()\n", ""),
    (
        "自己診断が訳の欠けを見逃す",
        "app/selfcheck.py",
        "            if not qt_texts.follow_language():\n",
        "            if False:\n",
    ),
]
