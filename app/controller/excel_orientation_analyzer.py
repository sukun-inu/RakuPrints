from __future__ import annotations

import gc
from dataclasses import dataclass

from PySide6 import QtCore

from app.backend.excel_backend import turn_sideways_if_better
from app.backend.office_utils import quit_office
from app.i18n import t
from app.model.print_job import PrintJob


@dataclass
class ExcelOrientationResult:
    job_id: str
    file_name: str
    sheets: list[str]  # 横向きにするシート。調べられなかったら、空


class ExcelOrientationAnalyzer(QtCore.QThread):
    completed = QtCore.Signal(list)
    failed = QtCore.Signal(str)

    def __init__(self, jobs: list[PrintJob]) -> None:
        super().__init__()
        self._jobs = list(jobs)

    def run(self) -> None:
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception:
            self.failed.emit(t("error_needs_part", app="Excel", part="pywin32"))
            return

        results: list[ExcelOrientationResult] = []
        pythoncom.CoInitialize()
        app = None
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False

            for job in self._jobs:
                # アプリが閉じられた。続けると、待ち切れずに Excel を置いたまま終わる。
                if self.isInterruptionRequested():
                    return
                workbook = None
                try:
                    workbook = app.Workbooks.Open(job.file_path, ReadOnly=True)
                    # 隠したシートは紙に出ない（-1 は xlSheetVisible）。
                    sheets = job.excel_sheets or [s.Name for s in workbook.Worksheets if s.Visible == -1]
                    turned = []
                    for name in sheets:
                        if self.isInterruptionRequested():  # シートの多いブックは、1 冊に 10 秒かかる
                            return
                        if turn_sideways_if_better(workbook.Worksheets(name)):
                            turned.append(name)
                    results.append(ExcelOrientationResult(job.id, job.file_name, turned))
                except Exception:
                    results.append(ExcelOrientationResult(job.id, job.file_name, []))
                finally:
                    if workbook is not None:
                        try:
                            workbook.Close(False)
                        except Exception:
                            pass
        except Exception:
            self.failed.emit(t("excel_orientation_failed"))
            return
        finally:
            if app is not None:
                quit_office(app)
                del app
            gc.collect()
            pythoncom.CoUninitialize()

        self.completed.emit(results)
