"""整形とロックの直しを積む道具（tools/autofix.py）と、それが動く条件（format.yml）。

ここだけが、誰の承認も待たずにリポジトリに書き込める。甘くなると、乗っ取られた道具のコードが、配るアプリに入る。
"""

AUTOFIX = "tools/autofix.py"
FORMAT = ".github/workflows/format.yml"

# 早く終わるものから並べる（1 つ落ちたところで止まる）。
TESTS = [
    "tests.test_autofix_tool.RefusalTest",
    "tests.test_autofix_tool.WorkflowTest",
    "tests.test_autofix_tool.CommandLineTest",
    "tests.test_autofix_tool.KeepTest",
    "tests.test_autofix_tool.PushTest",
]
MUTS = [
    # ---- 差分の中身
    (
        "文字コードを変える注釈で、注釈の中にプログラムを隠せる",
        AUTOFIX,
        "tree = ast.parse(source)",
        'tree = ast.parse(source.decode("utf-8"))',
    ),
    (
        "整形のついでに、プログラムを書き換えられる",
        AUTOFIX,
        'return "" if meaning(old) == meaning(new) else',
        'return "" if True else',
    ),
    (
        "モジュールやクラスの説明を black が直すと、いつも断る",
        AUTOFIX,
        "isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef",
        "isinstance(node, (ast.FunctionDef",
    ),
    ("black が docstring を直すと、いつも断る", AUTOFIX, "first.value.value = [line.strip()", "_ = [line.strip()"),
    (
        "docstring の文を書き換えられる",
        AUTOFIX,
        "for line in str(first.value.value).strip().splitlines()]",
        "for line in ()]",
    ),
    (
        "説明ではない文字列の空白を変えられる",
        AUTOFIX,
        "if isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)):\n            first = node.body[0] if node.body else None\n            if isinstance(first, ast.Expr) and",
        'if getattr(node, "value", None):\n            first = node\n            if',
    ),
    (
        "呼び出しで始まる関数のあるファイルの直しが、積まれない",
        AUTOFIX,
        "if isinstance(first, ast.Expr) and isinstance(first.value, ast.Constant):",
        "if isinstance(first, ast.Expr):",
    ),
    ("整形の道具が、workflow やスクリプトを書き換えられる", AUTOFIX, 'if not path.endswith(".py"):', "if False:"),
    (
        "名前に .py を含むだけの別のファイルを書き換えられる",
        AUTOFIX,
        'if not path.endswith(".py"):',
        'if ".py" not in path:',
    ),
    ("ロックの道具が、ほかのファイルを書き換えられる", AUTOFIX, "if path not in LOCK_FILES:", "if False:"),
    ("ロックに、別の置き場から取ってこさせる行を足せる", AUTOFIX, "if not LOCK_LINE.fullmatch(line)]", "if False]"),
    ("正しい行の後ろに、別の置き場を書き足せる", AUTOFIX, "LOCK_LINE.fullmatch(line)", "LOCK_LINE.match(line)"),
    (
        "注釈に見せかけて、pip が読む行を足せる",
        AUTOFIX,
        'new.decode("utf-8").splitlines()',
        'new.decode("utf-8").split("\\n")',
    ),
    ("ハッシュの無い部品を足せる", AUTOFIX, r")*)? \\" + '"', r')*)?(?: \\)?"'),
    ("版を固定しない行を足せる", AUTOFIX, "[a-z0-9._-]*==[0-9]", "[a-z0-9._-]*[=>]=[0-9]"),
    ("弱いハッシュに替えられる", AUTOFIX, "--hash=sha256:[0-9a-f]{64}", "--hash=[a-z0-9]+:[0-9a-f]+"),
    ("いまのロックの行を通せず、直しが二度と積まれない", AUTOFIX, " (?:and|or) ", " (?:or) "),
    # ---- ファイルの増減
    (
        "新しいファイルや、消したファイルを積む",
        AUTOFIX,
        'if status != "M" or not old_mode == new_mode == "100644":',
        'if status not in "MAD" or "120000" in (old_mode, new_mode):',
    ),
    (
        "ファイルを、よそを指すリンクに替えられる",
        AUTOFIX,
        'if status != "M" or not old_mode == new_mode == "100644":',
        'if status not in "MT":',
    ),
    (
        "実行できる印を付けられる",
        AUTOFIX,
        'if status != "M" or not old_mode == new_mode == "100644":',
        'if status != "M":',
    ),
    ("新しくできたファイルに気づかない", AUTOFIX, 'git("add", "--all")', 'git("add", "--update")'),
    # ---- 積むまで
    (
        "積む直しが無いのに、CI をいつまでも回し直す",
        AUTOFIX,
        "cwd=ROOT, check=True, stdout=subprocess.PIPE",
        "cwd=ROOT, stdout=subprocess.PIPE",
    ),
    (
        "ほかのジョブが差し替えた差分を積む",
        AUTOFIX,
        "if hashlib.sha256(patch.read_bytes()).hexdigest() != digest:",
        "if False:",
    ),
    ("だめな差分が 1 つあっても、もう片方が良ければ積む", AUTOFIX, "problems += apply(", "problems = apply("),
    ("だめだと分かっても積む", AUTOFIX, "    if problems:\n", "    if False:\n"),
    (
        "だめだった理由が、ログに出ない",
        AUTOFIX,
        '            problems.append(f"{path}: {why}")',
        '            problems.append("no")',
    ),
    (
        "検査していない commit の上に積む",
        AUTOFIX,
        'if git("rev-parse", "HEAD").decode().strip() != tested:',
        "if False:",
    ),
    (
        "直すたびに違うものを作る道具で、積み続けて終わらない",
        AUTOFIX,
        '.decode("utf-8").strip() == SUBJECT:',
        '.decode("utf-8").strip() == "":',
    ),
    (
        "先に積まれた、ほかの人の commit を消す",
        AUTOFIX,
        'f"HEAD:refs/heads/{branch}"]',
        'f"+HEAD:refs/heads/{branch}"]',
    ),
    ("別のブランチに積む", AUTOFIX, 'f"HEAD:refs/heads/{branch}"]', '"HEAD:refs/heads/main"]'),
    ("push を断られたのに、緑で終わる", AUTOFIX, "return 0 if moved_on else 1", "return 0"),
    ("先を越されただけなのに、赤くなる", AUTOFIX, "return 0 if moved_on else 1", "return 1"),
    (
        "積んだあとの検査が始まらず、Merge gate が来ない",
        AUTOFIX,
        '    subprocess.run(["gh", "workflow", "run", "ci.yml", "--ref", branch], check=True)\n',
        "",
    ),
    ("検査を始められなかったのに、緑で終わる", AUTOFIX, '"--ref", branch], check=True)', '"--ref", branch])'),
    ("main の検査を回し直して、積んだものは確かめない", AUTOFIX, '"--ref", branch], check', '"--ref", "main"], check'),
    ("持ち主の名前で commit する", AUTOFIX, 'bot = ["-c", "user.name=github-actions[bot]"]', "bot = []"),
    (
        "メールアドレスが無くて、GitHub の runner では commit できない",
        AUTOFIX,
        '    bot += ["-c", "user.email=41898282+github-actions[bot]@users.noreply.github.com"]\n',
        "",
    ),
    # ---- 差分を作る側
    ("呼び方が合わず、どのブランチでも整形の検査が通らない", AUTOFIX, 'choices=["code", "lock"]', 'choices=["lock"]'),
    ("整形が古いままでも、緑になる", AUTOFIX, "    return 1\n\n\n# --- 積む側", "    return 0\n\n\n# --- 積む側"),
    ("差分が無くても、赤くなる", AUTOFIX, "    if not patch:\n", "    if False:\n"),
    ("指紋を渡し忘れて、直しが積まれない", AUTOFIX, 'f.write(f"patch={hashlib', 'f.write(f"other={hashlib'),
    (
        "どのファイルが古いのか、ログに出ない",
        AUTOFIX,
        '    print(git("diff", "--cached", "--stat", "HEAD").decode())\n',
        "",
    ),
    (
        "公開するときの部品の検査をすり抜ける、外の部品に頼る",
        AUTOFIX,
        "import argparse\n",
        "import argparse\nimport black  # noqa: F401\n",
    ),
    # ---- 動いてよいとき
    (
        "fork のプルリクエストにも、書き込もうとする",
        FORMAT,
        "\n      && (github.event_name != 'pull_request' || github.event.pull_request.head.repo.full_name == github.repository)",
        "",
    ),
    (
        "このリポジトリのプルリクエストの直しが、積まれない",
        FORMAT,
        "(github.event_name != 'pull_request' || ",
        "(github.event_name != 'pull_request' && ",
    ),
    ("main に直に積む", FORMAT, "\n      && github.ref != 'refs/heads/main'", ""),
    ("公開した版のタグの run で積む", FORMAT, "\n      && !startsWith(github.ref, 'refs/tags/')", ""),
    (
        "Dependabot の、書き込めないトークンで積もうとして赤くなる",
        FORMAT,
        "\n      && github.actor != 'dependabot[bot]'",
        "",
    ),
    (
        "片方だけ直すところがあると、積まれない",
        FORMAT,
        "(needs.code.outputs.patch || needs.lock.outputs.patch)",
        "(needs.code.outputs.patch && needs.lock.outputs.patch)",
    ),
    ("検査が落ちたときに動かない（直すものがあるのは、落ちたときだけ）", FORMAT, "      always()\n      && ", "      "),
    ("Dependabot が、積んだあとの自分のブランチを直さなくなる", AUTOFIX, "[dependabot skip]", ""),
    ("人のブランチの commit に、Dependabot への印を付ける", AUTOFIX, 'branch.startswith("dependabot/")', "True"),
    (
        "検査したものと違うブランチに積む",
        FORMAT,
        "          BRANCH: ${{ github.event.pull_request.head.ref || github.ref_name }}",
        "          BRANCH: ${{ github.ref_name }}",
    ),
    (
        "検査した commit ではなく、いまの先頭と比べる",
        FORMAT,
        "TESTED: ${{ github.event.pull_request.head.sha || github.sha }}",
        "TESTED: ${{ github.sha }}",
    ),
]
