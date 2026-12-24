from __future__ import annotations

import gc
from dataclasses import dataclass

from PySide6 import QtCore

from app.backend.excel_backend import printed_range
from app.i18n import t
from app.model.print_job import PrintJob


@dataclass
class ExcelOrientationResult:
    job_id: str
    file_name: str
    recommendation: str  # "landscape" か "portrait"。調べられなかったら ""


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
                    sheets = job.excel_sheets or [sheet.Name for sheet in workbook.Worksheets]
                    landscape = 0
                    portrait = 0
                    for name in sheets:
                        sheet = workbook.Worksheets(name)
                        used = printed_range(sheet)
                        width = float(used.Width)
                        height = float(used.Height)
                        if width > height * 1.05:
                            landscape += 1
                        else:
                            portrait += 1
                    recommendation = "landscape" if landscape > portrait else "portrait"
                    results.append(ExcelOrientationResult(job.id, job.file_name, recommendation))
                except Exception:
                    results.append(ExcelOrientationResult(job.id, job.file_name, ""))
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
                try:
                    app.Quit()
                except Exception:
                    pass
                del app
            gc.collect()
            pythoncom.CoUninitialize()

        self.completed.emit(results)
