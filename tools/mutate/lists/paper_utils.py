"""用紙の名前と大きさの突き合わせ。"""

FILE = "app/backend/paper_utils.py"

TESTS = ["tests.test_paper_utils"]
MUTS = [
    ("小文字の a4 が分からない", FILE, ".upper()", ""),
    ("ハイフンの入った名前が分からない", FILE, '.replace("-", "")', ""),
    ("B4 を A4 と取り違える", FILE, '"B4": (257.0, 364.0)', '"B4": (210.0, 297.0)'),
    ("B5 が海外の大きさになる", FILE, '"B5": (182.0, 257.0)', '"B5": (176.0, 250.0)'),
    (
        "横向きの書類を別の紙とみなす",
        FILE,
        "if abs(width_mm - h) <= tolerance_mm and abs(height_mm - w) <= tolerance_mm:",
        "if False:",
    ),
    (
        "縦向きで高さを見ない",
        FILE,
        "abs(width_mm - w) <= tolerance_mm and abs(height_mm - h) <= tolerance_mm",
        "abs(width_mm - w) <= tolerance_mm",
    ),
    (
        "横向きで高さを見ない",
        FILE,
        "abs(width_mm - h) <= tolerance_mm and abs(height_mm - w) <= tolerance_mm",
        "abs(width_mm - h) <= tolerance_mm",
    ),
    (
        "ずれを少しも許さない",
        FILE,
        "height_mm: float, tolerance_mm: float = 3.0",
        "height_mm: float, tolerance_mm: float = 0.5",
    ),
    (
        "ずれを許しすぎる",
        FILE,
        "height_mm: float, tolerance_mm: float = 3.0",
        "height_mm: float, tolerance_mm: float = 6.0",
    ),
    ("ポイントの換算を間違える", FILE, "25.4 / 72.0", "25.4 / 96.0"),
    (
        "ポイントのときだけ、ずれを許しすぎる",
        FILE,
        "height_pt: float, tolerance_mm: float = 3.0",
        "height_pt: float, tolerance_mm: float = 4.0",
    ),
    (
        "ポイントのときに許すずれが効かない",
        FILE,
        "height_pt * _MM_PER_POINT, tolerance_mm=tolerance_mm",
        "height_pt * _MM_PER_POINT",
    ),
    ("名前の無い大きさを言わない", FILE, "    return key or f", "    return key and f"),
    (
        "大きさの無いページを紙とみなす",
        FILE,
        "if width_mm <= 0 or height_mm <= 0:",
        "if width_mm <= 0 and height_mm <= 0:",
    ),
    ("書き方の違う同じ紙を断る", FILE, "if normalize_name(name) == target_key:", "if name == target_key:"),
    ("知らない紙どうしを同じとみなす", FILE, "    if not target_key:\n        return False\n", ""),
    ("名前どおりの特殊な紙を断る", FILE, "    if target_name in names:\n        return True\n", ""),
    ("用紙を選んでいないのに対応と答える", FILE, "    if not target_name:\n        return False\n", ""),
    ("「SRA3」を A3 とみなす", FILE, r"(?<![A-Z0-9])", ""),
    ("「A3+」を A3 とみなす", FILE, r"(?![A-QS-Z0-9+])", ""),
    ("「A4R」を読めない", FILE, "(?![A-QS-Z0-9+])", "(?![A-Z0-9+])"),
    ("「JISB5」を読めない", FILE, "(?:JIS)?", ""),
    ("「A3ノビ」や「封筒 B5」を、A3・B5 とみなす", FILE, " and not _OTHER_PAPER.search(normalized)", ""),
    ("海外の B5 を、日本の B5 とみなす", FILE, "|ISO.*B[45]|B[45].*ISO", ""),
]
