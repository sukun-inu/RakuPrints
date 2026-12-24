"""PDF の拡大・回転・中央寄せの決め方。"""

FILE = "app/backend/pdf_options.py"

TESTS = ["tests.test_pdf_options"]
MUTS = [
    (
        "ファイルごとの合わせ方が効かない",
        FILE,
        "job.pdf_scale_mode or settings.pdf_scale_mode",
        "settings.pdf_scale_mode",
    ),
    (
        "全体の合わせ方が効かない",
        FILE,
        'job.pdf_scale_mode or settings.pdf_scale_mode or "auto"',
        'job.pdf_scale_mode or "auto"',
    ),
    (
        "ファイルごとの「回転しない」が負ける",
        FILE,
        "settings.pdf_auto_rotate if job.pdf_auto_rotate is None",
        "settings.pdf_auto_rotate if not job.pdf_auto_rotate",
    ),
    (
        "ファイルごとの「中央寄せしない」が負ける",
        FILE,
        "settings.pdf_center if job.pdf_center is None",
        "settings.pdf_center if not job.pdf_center",
    ),
    ("全体の回転の設定が効かない", FILE, "settings.pdf_auto_rotate if", "True if"),
    ("全体の中央寄せの設定が効かない", FILE, "settings.pdf_center if", "True if"),
    ("ファイルごとの倍率が効かない", FILE, "if job.pdf_scale_percent is not None:", "if False:"),
    (
        "プリンターごとの倍率が効かない",
        FILE,
        "settings.pdf_printer_scale.get(printer_name, settings.pdf_scale_percent)",
        "settings.pdf_scale_percent",
    ),
    (
        "実際に出るプリンターの倍率を使わない",
        FILE,
        'effective_printer_name if effective_printer_name is not None else (job.printer_name or "")',
        'job.printer_name or ""',
    ),
    (
        "空のプリンター名を指定なしと取り違える",
        FILE,
        "if effective_printer_name is not None else",
        "if effective_printer_name else",
    ),
    ("倍率の下限が無い", FILE, "if scale_percent < 10:", "if scale_percent < 0:"),
    ("倍率の上限が無い", FILE, "if scale_percent > 200:", "if scale_percent > 20000:"),
    (
        "知らない合わせ方をそのまま渡す",
        FILE,
        '    if scale_mode not in ("auto", "fit", "shrink", "none"):\n        scale_mode = "auto"\n',
        "",
    ),
    ("縮小だけ、を知らない言葉とみなす", FILE, '("auto", "fit", "shrink", "none")', '("auto", "fit", "none")'),
]
