"""印刷の前に聞く、横向きにするシート。"""

TESTS = ["tests.test_excel_orientation_analyzer"]
P = "app/controller/excel_orientation_analyzer.py"
MUTS = [
    (
        "そのままでよいシートのことまで聞く",
        P,
        "if turn_sideways_if_better(workbook.Worksheets(name)):",
        "if workbook.Worksheets(name):",
    ),
    ("選んでいないシートまで見る", P, "job.excel_sheets or [s.Name for s in", "[s.Name for s in"),
    ("紙に出ない、隠したシートのことまで聞く", P, " if s.Visible == -1]", "]"),
    (
        "壊れたブックを、黙って一覧から落とす",
        P,
        "                except Exception:\n                    results.append(",
        "                except Exception:\n                    [].append(",
    ),
    (
        "壊れたブックがあると、残りを見ない",
        P,
        "                except Exception:\n                    results.append(",
        "                except ZeroDivisionError:\n                    results.append(",
    ),
    ("書き込みできる形で開く", P, "Open(job.file_path, ReadOnly=True)", "Open(job.file_path)"),
    ("ブックを閉じない", P, "                        workbook.Close(False)", "                        pass"),
    ("Excel を終わらせない", P, "                quit_office(app)\n", "                pass\n"),
    (
        "利用者が開いたブックごと、Excel を終わらせる",
        P,
        "                quit_office(app)\n",
        "                app.Quit()\n",
    ),
    ("COM を用意しない", P, "        pythoncom.CoInitialize()\n", ""),
    ("COM を片付けない", P, "            pythoncom.CoUninitialize()", "            pass"),
    ("Excel が無いことを知らせない", P, '            self.failed.emit(t("excel_orientation_failed"))\n', ""),
    (
        "失敗と完了の両方を知らせる",
        P,
        't("excel_orientation_failed"))\n            return\n',
        't("excel_orientation_failed"))\n',
    ),
    (
        "pywin32 が無いことを知らせない",
        P,
        '            self.failed.emit(t("error_needs_part", app="Excel", part="pywin32"))\n',
        "",
    ),
    ("答えを届けない", P, "        self.completed.emit(results)", "        pass"),
    ("Excel の窓が見える", P, "            app.Visible = False\n", ""),
    (
        "アプリを閉じても調べ続ける（Excel が残る）",
        P,
        "                if self.isInterruptionRequested():\n                    return\n",
        "",
    ),
    (
        "シートの多いブックの途中でアプリを閉じると、Excel が残る",
        P,
        "if self.isInterruptionRequested():  # シート",
        "if False:  # シート",
    ),
    (
        "1 冊を閉じるときのエラーで、残りを見ない",
        P,
        "                            workbook.Close(False)\n                        except Exception:",
        "                            workbook.Close(False)\n                        except ZeroDivisionError:",
    ),
]
