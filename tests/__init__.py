"""テスト。pytest は使わず、標準の unittest で動かす（python -m unittest discover -s tests -t .）。

画面のテストは、本物の画面を出さずに動かす（下の QT_QPA_PLATFORM）。PySide6 を読み込む前に決まっている必要があるので、
どのテストより先に読み込まれるここに置く。固めた exe を本物の画面で動かす確かめは scripts/smoke-test.ps1 が受け持つ。
"""

import os

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
