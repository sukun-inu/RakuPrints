"""exe が自分で動作を確かめる機能。"""

FILE = "app/selfcheck.py"

TESTS = ["tests.test_selfcheck"]
MUTS = [
    ("利用者の設定を書き換える", FILE, "        _use_temporary_data_dir(folder)\n", ""),
    ("設定の置き場を移さない", FILE, '    app_context._get_app_data_dir = lambda: Path(folder) / "RakuPrint"\n', ""),
    (
        "用紙の控えの置き場を移さない",
        FILE,
        '    printer_utils._get_cache_path = lambda: Path(folder) / "printer_paper_cache.json"\n',
        "",
    ),
    ("環境変数の置き場を移さない", FILE, '    os.environ["LOCALAPPDATA"] = folder\n', ""),
    ("失敗しても 0 で終わる", FILE, 'return 0 if report["ok"] else 1', "return 0"),
    ("1 つでも通れば全部よしとする", FILE, '"ok": all(', '"ok": any('),
    ("失敗したものを通ったと書く", FILE, 'results[name] = {"ok": False,', 'results[name] = {"ok": True,'),
    ("SystemExit で結果を書かずに終わる", FILE, "except BaseException as exc:", "except Exception as exc:"),
    ("失敗した場所を残さない", FILE, '"trace": traceback.format_exc()', '"trace": ""'),
    ("書く先が無くても 0 で終わる", FILE, "        return 2\n", "        return 0\n"),
    ("exe の結果かどうかを書かない", FILE, 'bool(getattr(sys, "frozen", False))', "False"),
    ("モジュールが数えられなくても通す", FILE, "if len(names) < 20:", "if len(names) < 0:"),
    ("モジュールを読み込まない", FILE, "        importlib.import_module(name)\n", "        pass\n"),
    ("真っ黒な絵を見逃す", FILE, " or pix.pixel(5, 5) != (255, 255, 255)", ""),
    ("真っ白な絵を見逃す", FILE, "pix.pixel(100, 100) != (0, 0, 0) or ", ""),
    ("COM の空の返事を見逃す", FILE, '            raise RuntimeError("COM returned nothing")\n', "            pass\n"),
    ("COM を片づけない", FILE, "        pythoncom.CoUninitialize()\n", "        pass\n"),
    (
        "更新の通信の部品を試さない",
        FILE,
        "    winhttp.Session(AGENT, winhttp.WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY).close()\n",
        "",
    ),
    (
        "偽の更新を通しても気づかない",
        FILE,
        '        raise RuntimeError("a forged update was accepted")\n',
        "        pass\n",
    ),
    ("偽物と確かめる前に止まっても気づかない", FILE, 'if problem.kind != "untrusted":', "if False:"),
    ("この版のリリースノートが無くても気づかない", FILE, "    if __version__ not in versions:", "    if False:"),
    ("アイコンが無いことを見逃す", FILE, "    if application.windowIcon().isNull():", "    if False:"),
    ("更新の確認を始めてしまう", FILE, "    context.settings.update_check_enabled = False\n", ""),
    (
        "矢印やチェックの絵が無いことを見逃す",
        FILE,
        "                if not _picture_is_drawn(name):",
        "                if False:",
    ),
    ("暗いテーマを見ない", FILE, 'for theme in ("light", "dark"):', 'for theme in ("light",):'),
    ("いまの言語でしか窓を作らない", FILE, "            set_language(language)\n", ""),
    ("描けなかった窓を見逃す", FILE, "            if window.grab().isNull():", "            if False:"),
    ("窓を見せずに確かめる", FILE, "            window.show()\n", ""),
    ("窓を開けたままにする", FILE, "            window.close()\n", ""),
    ("画面の確かめを一覧から外す", FILE, '    "window": check_window,\n', ""),
]
