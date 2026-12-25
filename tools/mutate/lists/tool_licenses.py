"""配るアプリの中身を、部品の表と比べる道具。黙って通すと、配ってはいけないものが混ざっても、誰も気づかない。"""

TOOL = "tools/licenses.py"
BUILD = "scripts/build.ps1"

TESTS = ["tests.test_licenses"]
MUTS = [
    (
        "作ったものの中身を、比べないまま配る",
        BUILD,
        '    Invoke-Checked "Checking what is inside" { & $Python -m tools.licenses check "dist\\RakuPrint" }\n',
        "",
    ),
    ("表に無いものが混ざっていても、ビルドが通る", TOOL, "return 1 if found else 0", "return 0"),
    ("表に無いものを、見つけても言わない", TOOL, "if not name]", "if False]"),
    ("もう入っていない部品に、気づかない", TOOL, "if part.name not in owners.values()]", "if False]"),
    ("名前が似ているだけの DLL を、Python のものだと思う", TOOL, ' and kind in ("", "pyc", "pyd"):', ":"),
    (
        "版ごとのフォルダーの名前を外さず、全部を知らないものだと言う",
        TOOL,
        're.sub(r"^app-[\\d.]+/", "", name)',
        "name",
    ),
    ("ソースが消えていても、そのまま配る", TOOL, "return 1 if gone else 0", "return 0"),
    ("よその場所が込んでいるだけで、配れなくなる", TOOL, "gone += reason in GONE", "gone += bool(reason)"),
    ("あるかを聞くだけのために、何十 MB も落とす", TOOL, ', method="HEAD"', ""),
    ("返事の無い場所を、いつまでも待つ", TOOL, "timeout=30", "timeout=3000"),
    ("変な返事をする場所があると、途中で止まる", TOOL, "(OSError, http.client.HTTPException)", "OSError"),
    ("時間切れを、あったと思う", TOOL, "str(error) or type(error).__name__", "str(error)"),
    ("答えを捨てて、いつも通る", TOOL, "sys.exit(main(sys.argv[1:]))", "main(sys.argv[1:])"),
]
