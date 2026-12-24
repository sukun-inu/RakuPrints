"""依存の脆弱性の検査（tools/audit.py）。甘くなると、穴のある部品の入った版を、緑のまま配る。"""

AUDIT = "tools/audit.py"

TESTS = ["tests.test_audit_tool"]
MUTS = [
    ("期限が切れても、隠し続ける", AUDIT, "if any(item.expires >= today for item in matched):", "if matched:"),
    ("最後の日に、もう効かない", AUDIT, "item.expires >= today", "item.expires > today"),
    ("期限を、今日と比べない", AUDIT, "dt.date.today()", "dt.date.min"),
    ("1 つ通すと決めると、ほかの脆弱性まで隠れる", AUDIT, " if item.id in finding.names()]", "]"),
    ("別の番号（CVE・GHSA）で書いた決定が効かない", AUDIT, "return {self.id, *self.aliases}", "return {self.id}"),
    ("期限が切れたことを知らせない", AUDIT, "if item.expires < today:", "if False:"),
    (
        "もう当たらない決定が、次に入れる版まで通す",
        AUDIT,
        "elif not any(item.id in finding.names() for finding in findings):",
        "elif False:",
    ),
    ("理由を書かずに通せる", AUDIT, ' or not entry["reason"].strip()', ""),
    ("期限を書かずに通せる", AUDIT, 'if set(entry) != {"id", "reason", "expires"} or', "if"),
    (
        "時刻つきの期限で、わけの分からない落ち方をする",
        AUDIT,
        'type(entry["expires"]) is not dt.date',
        'not isinstance(entry["expires"], dt.date)',
    ),
    (
        "調べられなかった部品を「問題なし」に数える",
        AUDIT,
        "raise SystemExit(f\"pip-audit could not check {package['name']}: {package['skip_reason']}\")",
        "continue",
    ),
    (
        "一覧を取ってこられなかった日に「見つからなかった」と言う",
        AUDIT,
        'raise SystemExit(f"pip-audit failed on {requirements}:\\n{done.stderr.strip()}")',
        "return []",
    ),
    ("CI の道具のほうのロックを調べない", AUDIT, ', "tools/requirements.lock"]', "]"),
    ("片方のロックで見つかったものを捨てる", AUDIT, "scan(ROOT / lock), LOCKS)", "scan(ROOT / LOCKS[0]), LOCKS)"),
    ("GitHub Advisory の分を調べない", AUDIT, '"--vulnerability-service", "osv"', '"--vulnerability-service", "pypi"'),
    ("調べるだけのはずが、部品を入れて動かす", AUDIT, ', "--disable-pip"]', "]"),
    ("元の名前で登録された脆弱性を見逃す", AUDIT, '{"pymupdf-lite": "pymupdf"}', "{}"),
    ("元の名前だけを調べて、いまの名前を調べない", AUDIT, r'rf"\g<0>\n{original}\1"', r'rf"{original}\1"'),
    ("元の名前のほうに、ハッシュを写し忘れる", AUDIT, r"(==(?:.*\\\n)*.*)$", r"(==\S+)"),
    ("ハッシュの無くなったロックを見逃す", AUDIT, '["--require-hashes"] if hashed else ["--no-deps"]', '["--no-deps"]'),
    (
        "ハッシュの無い古い版を調べられない",
        AUDIT,
        '["--require-hashes"] if hashed else ["--no-deps"]',
        '["--require-hashes"]',
    ),
    ("同じ部品が 2 回出る", AUDIT, "return list(dict.fromkeys(findings))", "return findings"),
    (
        "直った版があるのに、書かない",
        AUDIT,
        'fixed = tuple(vuln.get("aliases", [])), tuple(vuln.get("fix_versions", []))',
        'fixed = tuple(vuln.get("aliases", [])), ()',
    ),
    ("見つかっても緑になる", AUDIT, "return 1 if verdict.findings or verdict.problems else 0", "return 0"),
    (
        "期限切れの決定だけでは落ちない",
        AUDIT,
        "if verdict.findings or verdict.problems else",
        "if verdict.findings else",
    ),
    ("見つかったものの名前が、ログに出ない", AUDIT, 'print(f"::error::{finding.text()}")', "pass"),
    ("どの決定が古いのか、ログに出ない", AUDIT, 'print(f"::error::{problem}")', "pass"),
    (
        "通したものが、誰の目にも入らなくなる",
        AUDIT,
        'print(f"::warning::ignored until it expires: {finding.text()}")',
        "pass",
    ),
    ("終わりの値を捨てて、CI がいつも緑になる", AUDIT, "sys.exit(check())", "check()"),
]
