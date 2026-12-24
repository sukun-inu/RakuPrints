"""ロックを作る道具（tools/lock.py）。ここが違うものを作ると、配るインストーラーの中身が変わる。"""

LOCK = "tools/lock.py"

TESTS = ["tests.test_lock_tool"]
MUTS = [
    ("すり替えられた部品に気づくためのハッシュが無くなる", LOCK, ', "--generate-hashes"]', "]"),
    ("Linux で作ると、Windows だけの部品がロックから消える", LOCK, '["--python-platform", "windows"]', "[]"),
    ("CI の道具を、Windows か Linux の片方でしか入れられない", LOCK, '["--universal"]', "[]"),
    ("作った人の Python の版で、選ばれる部品が変わる", LOCK, '"--python-version", PYTHON_VERSION, ', ""),
    (
        "作ったフォルダーの名前が残り、CI がいつも「古い」と言う",
        LOCK,
        ', "--custom-compile-command", "python tools/lock.py"]',
        "]",
    ),
    ("頼んでいない日に、間接の依存が上がる", LOCK, "if args.upgrade:", "if True:"),
    ("--upgrade を付けても、間接の依存が上がらない", LOCK, "if args.upgrade:", "if False:"),
    ("作り直しに失敗したのに、古いロックのまま緑になる", LOCK, "cwd=ROOT, check=True)", "cwd=ROOT)"),
    ("ほかの場所のロックを書き換える", LOCK, "cwd=ROOT, check=True)", "check=True)"),
    ("手元の Windows で作ったロックが、CI のものと合わない", LOCK, '.replace(b"\\r\\n", b"\\n")', ""),
    (
        "CI と違う版の uv で作る",
        LOCK,
        'if subprocess.run([sys.executable, "-m", "uv", "--version"], capture_output=True).returncode == 0:',
        "if False:",
    ),
    ("PATH にある uv を使わない", LOCK, "    if found:\n", "    if False:\n"),
    ("uv が無いことを、わけの分からない落ち方で知らせる", LOCK, "    if found:\n", "    if True:\n"),
    (
        "CI の道具のロックを作り直さない",
        LOCK,
        '    ("tools/requirements.txt", "tools/requirements.lock", ["--universal"]),\n',
        "",
    ),
    ("説明のとおりに `python tools/lock.py` と打っても、何も起きない", LOCK, "sys.exit(main(sys.argv[1:]))", "pass"),
]
