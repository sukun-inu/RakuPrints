"""Word の印刷。"""

TESTS = ["tests.test_word_backend"]
P = "app/backend/word_backend.py"
MUTS = [
    (
        "選んだプリンターを Word に伝えない",
        P,
        "                app.ActivePrinter = job.printer_name\n",
        "",
    ),
    (
        "Word がプリンターを断っても、そのまま印刷する",
        P,
        "                app.ActivePrinter = job.printer_name\n",
        "                try:\n                    app.ActivePrinter = job.printer_name\n                except Exception:\n                    pass\n",
    ),
    ("部数が 1 になる", P, "doc.PrintOut(Copies=job.copies, Background=False)", "doc.PrintOut(Background=False)"),
    ("裏で印刷させる", P, "doc.PrintOut(Copies=job.copies, Background=False)", "doc.PrintOut(Copies=job.copies)"),
    ("送り終わるのを待たない", P, "            _wait_for_print_queue(app)\n", ""),
    ("1 回聞いただけで先へ進む", P, "            time.sleep(0.1)", "            time.sleep(0.1)\n            break"),
    ("休まずに聞き続ける", P, "time.sleep(0.1)", "time.sleep(0)"),
    ("待つのが 10 倍長い", P, "for _ in range(300):", "for _ in range(3000):"),
    ("用紙が違っても印刷する", P, "                if doc_const != paper_const:", "                if False:"),
    ("A4 と A5 を取り違える", P, '"A4": 7', '"A4": 9'),
    ("B5 を知らない", P, '"B5": 11, ', ""),
    ("「B5 (JIS)」のような書き方を読めない", P, "numbers.get(normalize_name(name))", "numbers.get(name)"),
    ("プリンターに無い用紙でも送る", P, "    if sizes and not is_supported_name(paper_size, sizes):", "    if False:"),
    (
        "用紙を答えないプリンターに出さない",
        P,
        "    if sizes and not is_supported_name(paper_size, sizes):",
        "    if not is_supported_name(paper_size, sizes):",
    ),
    (
        "いつものプリンターの用紙は確かめない",
        P,
        '    try:\n        return get_default_printer_name()\n    except Exception:\n        return ""',
        '    return ""',
    ),
    (
        "既定のプリンターを読めないと印刷できない",
        P,
        '    try:\n        return get_default_printer_name()\n    except Exception:\n        return ""',
        "    return get_default_printer_name()",
    ),
    ("余白をそろえない", P, "            _apply_word_centering(doc)\n", ""),
    ("余白をそろえると、文章の幅が変わる", P, "    avg = (left + right) / 2", "    avg = min(left, right)"),
    ("左の余白だけを変える", P, "        page_setup.RightMargin = avg\n", ""),
    (
        "余白を変えさせない文書を、印刷できない",
        P,
        "        page_setup.RightMargin = avg\n    except Exception:\n        pass",
        "        page_setup.RightMargin = avg\n    except ZeroDivisionError:\n        pass",
    ),
    ("見開きの余白のまま印刷する", P, "        page_setup.MirrorMargins = False", "        pass"),
    (
        "書き込みできる形で開く",
        P,
        "app.Documents.Open(job.file_path, ReadOnly=True)",
        "app.Documents.Open(job.file_path)",
    ),
    ("変えた余白を、利用者の文書に保存する", P, "doc.Close(False)", "doc.Close(True)"),
    ("保存するかを聞く窓が出る", P, "doc.Close(False)", "doc.Close()"),
    ("Word を終わらせない", P, "and not quit_office(app):", "and False:"),
    ("利用者が開いた文書ごと、Word を終わらせる", P, "and not quit_office(app):", "and not app.Quit():"),
    (
        "Word で印刷すると、Windows の既定のプリンターが変わったままになる",
        P,
        "                default_printer.enter_context(default_printer_lent_to(job.printer_name))\n",
        "",
    ),
    (
        "プリンターを選んだあとで、既定のプリンターを覚える",
        P,
        "                default_printer.enter_context(default_printer_lent_to(job.printer_name))\n"
        "                app.ActivePrinter = job.printer_name\n",
        "                app.ActivePrinter = job.printer_name\n"
        "                default_printer.enter_context(default_printer_lent_to(job.printer_name))\n",
    ),
    ("既定のプリンターを、借りたままにする", P, "            default_printer.close()\n", ""),
    (
        "利用者に渡した Word に、この印刷のプリンターが残る",
        P,
        "                    app.ActivePrinter = get_default_printer_name()\n",
        "                    pass\n",
    ),
    ("渡す相手がいなくても、プリンターを選び直す", P, "and not quit_office(app):", "and [quit_office(app)]:"),
    ("COM を片付けない", P, "            pythoncom.CoUninitialize()", "            pass"),
    ("Word の窓が見える", P, "            app.Visible = False\n", ""),
    ("確認の窓を止めない", P, "                app.DisplayAlerts = False\n", "                pass\n"),
    ("利用者が開いている Word に相乗りする", P, "win32com.client.DispatchEx(", "win32com.client.Dispatch("),
    (
        "閉じるときのエラーで、出た印刷を失敗にする",
        P,
        "                    doc.Close(False)\n                except Exception:",
        "                    doc.Close(False)\n                except ZeroDivisionError:",
    ),
]
