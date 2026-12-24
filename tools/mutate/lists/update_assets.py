"""配布物の名前と、更新の情報の中身の約束。"""

FILE = "app/update_assets.py"
CAUGHT = "except (ValueError, KeyError, TypeError, RecursionError) as error:"

TESTS = ["tests.test_update_assets"]
MUTS = [
    # ---- 名前と版 ----
    ("インストーラーの名前が変わる", FILE, 'f"RakuPrint_Setup_{version}.exe"', 'f"RakuPrints_Setup_{version}.exe"'),
    (
        "Inno Setup が書き出す名前だけ変わる",
        "installer.iss",
        "OutputBaseFilename=RakuPrint_Setup_{",
        "OutputBaseFilename=RakuPrint-Setup-{",
    ),
    (
        "版を文字として比べる",
        FILE,
        "return parse_version(version) > parse_version(current)",
        'return version.lstrip("v") > current.lstrip("v")',
    ),
    (
        "同じ版を新しいとみなす",
        FILE,
        "parse_version(version) > parse_version(current)",
        "parse_version(version) >= parse_version(current)",
    ),
    ("数字の無いタグを新しい版とみなす", FILE, "return (0,)", "return (9,)"),
    # ---- 読む側。1 つ抜けるごとに、書く側の間違いが、利用者のパソコンまで届く ----
    ("ほかの用途の情報を使う", FILE, 'if (content["schema"], content["product"]) != (_SCHEMA, _PRODUCT):', "if False:"),
    (
        "ほかの製品の情報を使う",
        FILE,
        '(content["schema"], content["product"]) != (_SCHEMA, _PRODUCT)',
        'content["schema"] != 1',
    ),
    (
        "知らない書き方の情報を、いまの書き方として読む",
        FILE,
        '(content["schema"], content["product"]) != (_SCHEMA, _PRODUCT)',
        'content["product"] != _PRODUCT',
    ),
    (
        "リリースノートが文でなくても通し、画面を開くところで落ちる",
        FILE,
        "for text in (update.version, update.published_at, update.notes)",
        "for text in (update.version, update.published_at)",
    ),
    (
        "どの国の時刻か分からないものを通し、日数を数えるところで落ちる",
        FILE,
        "fromisoformat(update.published_at).tzinfo is None",
        "fromisoformat(update.published_at) is None",
    ),
    (
        "読めない時刻を通し、日付を出すところで落ちる",
        FILE,
        "if dt.datetime.fromisoformat(update.published_at).tzinfo is None:",
        "if not update.published_at:",
    ),
    ("版の書き方を見ない", FILE, "if not _VERSION.fullmatch(update.version):", "if False:"),
    ("版のうしろに付けた「\\..」で、別の場所に書ける", FILE, "_VERSION.fullmatch(", "_VERSION.match("),
    ("版の前後に何が付いていてもよい", FILE, "_VERSION.fullmatch(", "_VERSION.search("),
    ("数字でない版を通す", FILE, r'r"[0-9]{1,5}\.[0-9]{1,5}\.[0-9]{1,5}"', r'r"[^/]+\.[^/]+\.[^/]+"'),
    ("ほかの文字の数字を通す", FILE, r'r"[0-9]{1,5}\.[0-9]{1,5}\.[0-9]{1,5}"', r'r"\d{1,5}\.\d{1,5}\.\d{1,5}"'),
    (
        "ほかの版の、本物のインストーラーを指していても通す",
        FILE,
        'if installer["name"] != update.installer:',
        "if False:",
    ),
    (
        "大きさを見ない",
        FILE,
        "if type(update.size) is not int or not 0 < update.size <= _LARGEST_INSTALLER:",
        "if False:",
    ),
    ("大きさが数でなくても通す", FILE, "type(update.size) is not int or ", ""),
    ("大きさが 0 でも通し、進み具合を計算するところで落ちる", FILE, "not 0 < update.size", "not 0 <= update.size"),
    ("終わりの無い大きさを通す", FILE, "0 < update.size <= _LARGEST_INSTALLER", "0 < update.size"),
    (
        "少し大きくなっただけの版が、届かなくなる",
        FILE,
        "_LARGEST_INSTALLER = 2 * 1024**3",
        "_LARGEST_INSTALLER = 2_000_000_000",
    ),
    (
        "SHA-256 の書き方を見ない",
        FILE,
        "if not isinstance(update.sha256, str) or not _SHA256.fullmatch(update.sha256):",
        "if False:",
    ),
    ("短い SHA-256 を通す", FILE, 'r"[0-9a-f]{64}"', 'r"[0-9a-f]+"'),
    ("大文字の SHA-256 を通し、どのファイルとも合わなくなる", FILE, 'r"[0-9a-f]{64}"', 'r"[0-9a-fA-F]{64}"'),
    ("SHA-256 のうしろに何が付いていてもよい", FILE, "_SHA256.fullmatch(", "_SHA256.match("),
    ("読めない中身で落ちる", FILE, CAUGHT, "except (KeyError, TypeError, RecursionError) as error:"),
    ("項目の足りない中身で落ちる", FILE, CAUGHT, "except (ValueError, TypeError, RecursionError) as error:"),
    ("形の違う中身で落ちる", FILE, CAUGHT, "except (ValueError, KeyError, RecursionError) as error:"),
    ("深く入れ子にした中身で落ちる", FILE, CAUGHT, "except (ValueError, KeyError, TypeError) as error:"),
    # ---- 書く側（リリースの workflow）。配ってしまった版が読むので、名前も書き方も変えられない ----
    ("リリースが、版をほかの名前で書く", FILE, '"version": update.version,', '"tag": update.version,'),
    ("リリースが、大きさを文字で書く", FILE, '"size": update.size, "sha256"', '"size": str(update.size), "sha256"'),
    ("リリースが、書き方の番号を上げる", FILE, "_SCHEMA = 1", "_SCHEMA = 2"),
    ("リリースが、製品の名前を変える", FILE, '_PRODUCT = "RakuPrint"', '_PRODUCT = "RakuPrints"'),
    ("どのコミットから作ったかが残らない", FILE, '        "commit": commit,\n', ""),
    # ---- ハッシュ ----
    (
        "ファイルの最初だけでハッシュを作り、途中で切れたものを見逃す",
        FILE,
        '        for chunk in iter(lambda: f.read(65536), b""):\n            digest.update(chunk)',
        "        digest.update(f.read(65536))",
    ),
]
