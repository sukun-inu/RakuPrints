"""起動の入り口。"""

FILE = "app/main.py"

TESTS = ["tests.test_main"]
MUTS = [
    (
        "PDF の印刷係の結果を捨てる",
        FILE,
        "        return pdf_worker.main()\n",
        "        pdf_worker.main()\n        return 0\n",
    ),
    ("PDF の印刷係の代わりに画面を開く", FILE, 'if "--pdf-worker" in sys.argv:', 'if "--pdf_worker" in sys.argv:'),
    (
        "更新の点検に自分の名前まで渡す",
        FILE,
        "return update_check.main(sys.argv[idx + 1 :])",
        "return update_check.main(sys.argv[idx:])",
    ),
    (
        "自己診断に自分の名前まで渡す",
        FILE,
        "return selfcheck.main(sys.argv[idx + 1 :])",
        "return selfcheck.main(sys.argv[idx:])",
    ),
    ("自己診断の代わりに画面を開く", FILE, 'if "--self-check" in sys.argv:', 'if "--selfcheck" in sys.argv:'),
    ("保存した言語で始まらない", FILE, "    set_language(resolve_language(context.settings.language_mode))\n", ""),
    (
        "言語を決める前に窓を作る",
        FILE,
        "    window = MainWindow(context, job_manager)\n",
        '    window = (set_language("ja"), MainWindow(context, job_manager))[1]\n',
    ),
    ("保存したテーマで始まらない", FILE, "apply_theme(app, context.settings.theme_mode)", 'apply_theme(app, "system")'),
    ("アイコンを付けない", FILE, "    _apply_window_icon(app)\n", ""),
    ("ログを残さない", FILE, "    configure_logging(str(context.log_path))\n", ""),
    ("ログに要点が残らない", FILE, "logger.setLevel(logging.INFO)", "logger.setLevel(logging.WARNING)"),
    ("ログに細かい記録まで残す", FILE, "logger.setLevel(logging.INFO)", "logger.setLevel(logging.DEBUG)"),
    (
        "ログの文字が UTF-8 でなくなる",
        FILE,
        'logging.FileHandler(log_path, encoding="utf-8")',
        'logging.FileHandler(log_path, encoding="cp932")',
    ),
    (
        "前回のログを消す",
        FILE,
        'logging.FileHandler(log_path, encoding="utf-8")',
        'logging.FileHandler(log_path, "w", encoding="utf-8")',
    ),
    ("ログに日時と種類が付かない", FILE, "    file_handler.setFormatter(formatter)\n", ""),
    ("窓を見せない", FILE, "    window.show()\n", ""),
    ("終わり方を捨てる", FILE, "    code = _finish(app.exec())\n", "    _finish(app.exec())\n    code = 0\n"),
    ("裏の仕事が残っていると異常終了する", FILE, "    code = _finish(app.exec())\n", "    code = app.exec()\n"),
    (
        "動いている目印を立てない",
        FILE,
        "    running = update_setup.hold(update_setup.APP_MUTEX)\n",
        "    running = open(os.devnull)\n    running.Close = running.close\n",
    ),
    (
        "入れ替えの途中で開く",
        FILE,
        "    if updating and update_setup.AFTER_UPDATE not in sys.argv:\n",
        "    if False:\n",
    ),
    (
        "入れ替えのあとに開かない",
        FILE,
        "    if updating and update_setup.AFTER_UPDATE not in sys.argv:\n",
        "    if updating:\n",
    ),
    (
        "手で開いたインストーラーがあると開かない",
        FILE,
        "updating = context.settings.installing_update and update_setup.is_running(update_setup.SETUP_MUTEX)",
        "updating = update_setup.is_running(update_setup.SETUP_MUTEX)",
    ),
    (
        "途中で止まった更新のあと、二度と開かない",
        FILE,
        "updating = context.settings.installing_update and update_setup.is_running(update_setup.SETUP_MUTEX)",
        "updating = context.settings.installing_update",
    ),
    (
        "開かないわけを言わない",
        FILE,
        '        QtWidgets.QMessageBox.information(None, t("title_update"), t("msg_update_installing"))\n',
        "",
    ),
    ("裏の仕事を待たない", FILE, "thread.wait(deadline)", "not thread.isRunning()"),
    ("裏の仕事をいつまでも待つ", FILE, "thread.wait(deadline)", "thread.wait()"),
    ("png のアイコンを使わない", FILE, "png if png.exists() else None", "None"),
    (
        "ico より png を先に使う",
        FILE,
        "ico if ico.exists() else png if png.exists() else None",
        "png if png.exists() else ico if ico.exists() else None",
    ),
    (
        "ファイルが無いとアイコンが出ない",
        FILE,
        "            app.setWindowIcon(QtGui.QIcon(QtGui.QPixmap.fromImage(image)))\n",
        "            pass\n",
    ),
    ("読めないアイコンで空のアイコンを付ける", FILE, "        if not image.isNull():", "        if True:"),
    (
        "読めないアイコンで落ちる",
        FILE,
        "    except Exception:\n        return\n",
        "    except KeyError:\n        return\n",
    ),
]
