"""画面の言葉。"""

FILE = "app/i18n.py"

TESTS = ["tests.test_i18n"]
MUTS = [
    ("中国語が選べない", FILE, ', "zh": "简体中文"}', "}"),
    ("中国語に 1 つ足りない", FILE, '        "label_all_sheets": "全部工作表",\n', ""),
    ("英語の差し込みの名前を間違える", FILE, "Failed: {failed}", "Failed: {fail}"),
    (
        "同じ項目を 2 回書く",
        FILE,
        '        "label_all_sheets": "All sheets",\n',
        '        "label_all_sheets": "All sheets",\n        "label_all_sheets": "All",\n',
    ),
    (
        "選んだ行だけのボタンと、全部に効く切り替えが、同じ名前になる",
        FILE,
        '"settings_select_printer": "使用指定的打印机"',
        '"settings_select_printer": "指定打印机"',
    ),
    ("英語に日本語が残る", FILE, '"label_all_sheets": "All sheets"', '"label_all_sheets": "全シート"'),
    (
        "画面から呼ぶ名前を書き間違える",
        "app/ui/main_window.py",
        'setText(t("button_start_printing"))',
        'setText(t("button_start_print"))',
    ),
    (
        "画面から差し込みを渡し忘れる",
        "app/ui/main_window.py",
        't("status_jobs_fmt", total=total, completed=completed, failed=failed)',
        't("status_jobs_fmt", total=total, completed=completed)',
    ),
    ("英国英語や繁体字を見分けられない", FILE, "lang_id & 0x3FF", "lang_id"),
    ("韓国語の Windows を英語にする", FILE, "            if primary == 0x12:", "            if primary == 0x99:"),
    (
        "訳の無い言語を日本語にする",
        FILE,
        '        return "zh"\n    return "en"\n',
        '        return "zh"\n    return "ja"\n',
    ),
    ("地域の名前の大文字を見分けてしまう", FILE, "    lang = lang.lower()\n", ""),
    ("地域が分からないと落ちる", FILE, '    if not lang:\n        return "ja"\n', ""),
    (
        "Windows に聞けないと落ちる",
        FILE,
        '                return "zh"\n        except Exception:',
        '                return "zh"\n        except KeyError:',
    ),
    ("OS に合わせる、が日本語になる", FILE, '    if mode == "system":\n        return detect_system_language()\n', ""),
    (
        "選んだ言語が覚えられない",
        FILE,
        "    _current_language = resolve_language(lang)",
        "    _current_language = _current_language",
    ),
    ("抜けた訳が名前のまま出る", FILE, ' or TRANSLATIONS["ja"].get(key) or key', " or key"),
    ("件数が入らない", FILE, "            return text.format(**kwargs)\n", "            return text\n"),
    (
        "差し込めない文で落ちる",
        FILE,
        "        except Exception:\n            return text\n",
        "        except IndexError:\n            return text\n",
    ),
    (
        "1 つの窓の失敗で残りに伝わらない",
        FILE,
        "                    w.retranslate()\n                except Exception:",
        "                    w.retranslate()\n                except KeyError:",
    ),
    ("窓の中の部品に伝えない", FILE, "                        child.retranslate()\n", "                        pass\n"),
]
