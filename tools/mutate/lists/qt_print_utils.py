"""Qt のプリンターに、出す先と用紙を伝える。"""

TESTS = ["tests.test_qt_print_utils"]
P = "app/backend/qt_print_utils.py"
MUTS = [
    ("無くなったプリンターに気づかない", P, "return printer.printerName() == name", "return True"),
    ("プリンターを選ばない", P, "    printer.setPrinterName(name)\n", ""),
    ("用紙を伝えない", P, "any(printer.setPageSize(size) for size in sizes)", "bool(sizes)"),
    ("A4 に A3 を渡す", P, '"A4": QtGui.QPageSize.A4', '"A4": QtGui.QPageSize.A3'),
    ("Legal に Letter を渡す", P, "QtGui.QPageSize.Legal", "QtGui.QPageSize.Letter"),
    ("「A4 210 x 297 mm」を読めない", P, "_STANDARD_SIZES.get(normalize_name(name))", "_STANDARD_SIZES.get(name)"),
    (
        "知らない用紙を、黙って A4 にする",
        P,
        "_STANDARD_SIZES.get(normalize_name(name))",
        "_STANDARD_SIZES.get(normalize_name(name), QtGui.QPageSize.A4)",
    ),
    ("用紙を選んでいないのに断る", P, "    if not name:\n        return True\n", ""),
    ("プリンターだけが知っている用紙を断る", P, "if size.name().strip() == name.strip()]", "if False]"),
    ("用紙の名前の後ろの空白で、見つからなくなる", P, "size.name().strip()", "size.name()"),
    (
        "プリンターの「A4 縮小」ではなく、ふつうの A4 に刷る",
        P,
        "        sizes.append(QtGui.QPageSize(standard))",
        "        sizes.insert(0, QtGui.QPageSize(standard))",
    ),
    ("日本の B5 ではなく、ISO の B5 を渡す", P, '"B5": QtGui.QPageSize.JisB5', '"B5": QtGui.QPageSize.B5'),
    ("日本の B4 ではなく、ISO の B4 を渡す", P, '"B4": QtGui.QPageSize.JisB4', '"B4": QtGui.QPageSize.B4'),
]
