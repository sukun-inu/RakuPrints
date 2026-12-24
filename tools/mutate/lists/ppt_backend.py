"""PowerPoint の印刷。"""

TESTS = ["tests.test_ppt_backend"]
P = "app/backend/ppt_backend.py"
MUTS = [
    ("部数が 1 になる", P, "presentation.PrintOut(Copies=job.copies)", "presentation.PrintOut()"),
    (
        "用紙が違っても印刷する",
        P,
        "                    if slide_key and slide_key != target_key:",
        "                    if False:",
    ),
    ("16:9 のスライドを断る", P, "if slide_key and slide_key != target_key:", "if slide_key != target_key:"),
    ("大きさを知らない用紙では、何も印刷できない", P, "                if target_key:\n", "                if True:\n"),
    ("高さを読まない", P, "height_pt = float(presentation.PageSetup.SlideHeight)", "height_pt = width_pt"),
    ("プリンターに無い用紙でも送る", P, "    if sizes and not is_supported_name(paper_size, sizes):", "    if False:"),
    (
        "用紙を答えないプリンターに出さない",
        P,
        "    if sizes and not is_supported_name(paper_size, sizes):",
        "    if not is_supported_name(paper_size, sizes):",
    ),
    (
        "選んだプリンターではなく、いつものプリンターの用紙を確かめる",
        P,
        "    if job.printer_name:\n        return job.printer_name\n",
        "",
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
    ("資料の窓が開く", P, ", WithWindow=False)", ")"),
    ("印刷している間、ほかの人が資料を保存できない", P, "ReadOnly=True, ", ""),
    ("資料を閉じない", P, "                presentation.Close()", "                pass"),
    ("PowerPoint を終わらせない", P, "                quit_powerpoint(app, alerts)", "                pass"),
    ("COM を片付けない", P, "            pythoncom.CoUninitialize()", "            pass"),
    ("確認の窓を止めない", P, "app.DisplayAlerts = 1 ", "app.DisplayAlerts = 2 "),
    ("利用者が開いている PowerPoint に相乗りする", P, "client.DispatchEx(", "client.Dispatch("),
    ("選んだプリンターに出ない", P, "PrintOptions.ActivePrinter = job.printer_name", 'PrintOptions.ActivePrinter = ""'),
    ("裏で印刷させて、送り終わる前に終わらせる", P, "PrintInBackground = False", "PrintInBackground = True"),
    (
        "隠そうとして、断られて止まる",
        P,
        "    alerts = app.DisplayAlerts\n",
        "    app.Visible = False\n    alerts = app.DisplayAlerts\n",
    ),
    (
        "プレビューを作っている PowerPoint を終わらせる",
        P,
        "if app.Presentations.Count == 0 and not app.Visible:",
        "if not app.Visible:",
    ),
    ("資料を開いていない利用者の PowerPoint を終わらせる", P, " and not app.Visible:", ":"),
    ("利用者の PowerPoint の確認の窓を、止めたままにする", P, "        app.DisplayAlerts = alerts\n", "        pass\n"),
    ("終わらせた PowerPoint を、借りものと答える", P, "            return True\n", "            return False\n"),
    ("借りた PowerPoint を、終わらせたと答える", P, "    return False\n", "    return True\n"),
    (
        "閉じるときのエラーで、出た印刷を失敗にする",
        P,
        "                    presentation.Close()\n                except Exception:",
        "                    presentation.Close()\n                except ZeroDivisionError:",
    ),
]
