"""変異テストの道具（tools/mutate/run.py）。ここが甘いと、ほかの一覧の「捕まえた」が全部うそになる。"""

RUN = "tools/mutate/run.py"

TESTS = ["tests.test_ci_tools.MutationToolTest", "tests.test_ci_tools.SmallRepositoryTest"]
MUTS = [
    ("捕まらなかった変異を、捕まえたことにする", RUN, "        if passed:\n", "        if False:\n"),
    ("捕まらなかった変異があっても緑になる", RUN, "return 1 if bad else 0", "return 0"),
    (
        "当てられなかった変異を、問題に数えない",
        RUN,
        'if not result.startswith((KILLED, "baseline passed"))]',
        "if result == SURVIVED]",
    ),
    ("2 か所に当たる変異を、両方に当ててしまう", RUN, "if count != 1:", "if count == 0:"),
    ("何も変えない変異を、捕まらないと騒ぐ", RUN, "if mutant.before == mutant.after:", "if False:"),
    ("行末が CRLF のファイルに、複数行の変異が当たらない", RUN, '.replace("\\r\\n", "\\n")', ""),
    ("壊したコードを元に戻さず、次の変異に重ねる", RUN, "target.write_bytes(original)", "pass"),
    ("はじめから落ちるテストで、全部を捕まえたことにする", RUN, "if baselines[mutant.list_name][0]]", "]"),
    (
        "はじめから落ちるテストがあっても、合格にする",
        RUN,
        '"baseline passed" if passed else "baseline FAILED"',
        '"baseline passed"',
    ),
    ("はじめから落ちるわけが、ログに出ない", RUN, "                if not passed:\n", "                if False:\n"),
    ("1 つも回らなくても緑になる", RUN, "return 2", "return 0"),
    ("割った残りが、どの runner でも回らない", RUN, "position % count == index]", "position % count == index != 0]"),
    ("存在しない分担を受け付ける", RUN, " or not int(index) < int(count)", ""),
    ("古い .pyc が動いて、変異が効かない", RUN, '"PYTHONDONTWRITEBYTECODE": "1", ', ""),
    ("英語の Windows で、日本語を出すテストが全部落ちる", RUN, '"PYTHONUTF8": "1", ', ""),
    ("使っている人の画面に、テストの窓が次々に開く", RUN, ', "QT_QPA_PLATFORM": "offscreen"}', "}"),
    ("終わらないテストを、いつまでも待つ", RUN, "timeout=TIMEOUT_SECONDS", "timeout=None"),
    ("時間切れで止まったことが分からない", RUN, '        return False, "timeout"', '        return False, ""'),
    (".venv まで写して、ディスクがいっぱいになる", RUN, '{".git", ".venv", ', '{".git", '),
    ("開発者の手元のログを写す", RUN, ', "logging"}', "}"),
    ("変異の名前（日本語）を出すところで落ちる", RUN, 'sys.stdout.reconfigure(encoding="utf-8")', "pass"),
    ("選んだ一覧だけを回せない", RUN, "(args.lists or list_names())", "list_names()"),
    ("名前を挙げないと、何も回らない", RUN, "(args.lists or list_names())", "args.lists"),
    ("新しく足した一覧が、CI で回らない", RUN, "return sorted(info.name for", "return sorted(info.name[:4] for"),
    ("一覧に書いたテストを使わない", RUN, "Mutant(name, tuple(module.TESTS), *mut)", 'Mutant(name, ("tests",), *mut)'),
    ("結果の表が、CI の Summary に出ない", RUN, "    summary(rows)\n", ""),
    ("手元（CI の外）で動かすと落ちる", RUN, "    if not out:\n        return\n", ""),
]
