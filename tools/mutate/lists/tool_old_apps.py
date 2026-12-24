"""もう配ったアプリの読み方（tools/old_apps.py）。本物とずれると、使っている人に届かないリリースを、通してしまう。"""

OLD = "tools/old_apps.py"

TESTS = ["tests.test_old_apps"]
MUTS = [
    ("展開版の RakuPrint.exe を先に選ぶ", OLD, 'if "setup" in name.lower()), programs[0]', "if True), programs[0]"),
    ("Setup を名前に含む説明書を、インストーラーと思う", OLD, ' if name.lower().endswith(".exe")]', "]"),
    ("拡張子が大文字のインストーラーを見落とす", OLD, 'name.lower().endswith(".exe")', 'name.endswith(".exe")'),
    ("Setup が 1 つも無いとき、何も選ばない", OLD, "programs[0] if programs else", '"" if programs else'),
    ("小文字の sha256 を、一覧と思わない", OLD, '"SHA256" in name.upper()', '"SHA256" in name'),
    ("checksums.txt を、一覧と思わない", OLD, ' or name.upper() == "CHECKSUMS.TXT"', ""),
    (
        "一覧のほかに SHA256 を含む名前があっても、気づかない",
        OLD,
        'return next((name for name in names if "SHA256"',
        'return next((name for name in names[::-1] if "SHA256"',
    ),
    (
        "先頭の BOM（v0.3.2 で全員の更新が止まった）を見逃す",
        OLD,
        'checksums.decode("utf-8")',
        'checksums.decode("utf-8-sig")',
    ),
    ("ほかのファイルのハッシュで、合格にする", OLD, ' and parts[1].lower().lstrip("*") == file_name.lower()', ""),
    ("ハッシュを比べない", OLD, "return parts[0].lower() == sha256", "return True"),
    ("一覧に載っていないインストーラーを、合格にする", OLD, "    return False\n", "    return True\n"),
    ("名前の無い行で落ちる", OLD, "len(parts) >= 2", "len(parts) >= 1"),
    ("大文字のハッシュを、合わないと言う", OLD, "return parts[0].lower() == sha256", "return parts[0] == sha256"),
    ("sha256sum が付ける * を、名前の一部と思う", OLD, '.lstrip("*")', ""),
]
