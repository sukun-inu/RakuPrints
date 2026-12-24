"""Qt が自分で用意する文（「はい」「いいえ」「キャンセル」、右クリックの「コピー」など）を、アプリの言語に合わせる。

頼まなければ、どの言語の画面でも英語で出る（「続けますか？」の下に Yes と No が並ぶ）。訳は PySide6 に入っている。
"""

from __future__ import annotations

from PySide6 import QtCore

from app.i18n import current_language

# 英語は、もともとの文。
_FILES = {"ja": "qtbase_ja", "ko": "qtbase_ko", "zh": "qtbase_zh_CN"}
_translator = QtCore.QTranslator()


def follow_language() -> bool:
    """いまの言語（app/i18n.py）に切り替える。訳のファイルが無ければ、英語のままにして False。"""
    QtCore.QCoreApplication.removeTranslator(_translator)
    name = _FILES.get(current_language())
    if name is None:
        return True
    folder = QtCore.QLibraryInfo.path(QtCore.QLibraryInfo.LibraryPath.TranslationsPath)
    return _translator.load(name, folder) and QtCore.QCoreApplication.installTranslator(_translator)
