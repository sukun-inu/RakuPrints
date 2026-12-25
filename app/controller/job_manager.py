from __future__ import annotations

import ctypes
import functools
import os
from pathlib import Path
from typing import List

from PySide6 import QtCore

from app.app_context import AppContext
from app.controller.rules_engine import RulesEngine
from app.controller.page_count_worker import PageCountWorker, PageCountRequest
from app.model.print_job import PrintJob, FileType, JobStatus
from app.backend.printer_utils import get_default_printer_name
from app.backend.excel_backend import ExcelBackend
from app.i18n import t

# 名前の順は、エクスプローラーと同じ（請求書2 → 請求書10）。違うと、出てくる紙の順が、フォルダーで見た順と合わない。
_name_order = functools.cmp_to_key(ctypes.windll.shlwapi.StrCmpLogicalW)

_OFFICE_LOCK = "~$"  # 開いている Office のファイルの隣にできる、目印のファイル。書類ではない。


class JobManager(QtCore.QObject):
    jobs_changed = QtCore.Signal()
    job_updated = QtCore.Signal(str)

    def __init__(self, context: AppContext) -> None:
        super().__init__()
        self._context = context
        self._rules = RulesEngine(context)
        self._jobs: List[PrintJob] = []
        self._page_count_worker: PageCountWorker | None = None
        self._pending_page_count: list[PageCountRequest] = []

    def jobs(self) -> List[PrintJob]:
        return list(self._jobs)

    def job_count(self) -> int:
        return len(self._jobs)

    def get_job(self, index: int) -> PrintJob:
        return self._jobs[index]

    def find_job_by_id(self, job_id: str) -> PrintJob | None:
        for job in self._jobs:
            if job.id == job_id:
                return job
        return None

    def clear(self) -> None:
        self._jobs.clear()
        self._pending_page_count = []
        self.jobs_changed.emit()

    def add_files(self, file_paths: List[str]) -> None:
        added = False
        added_jobs: List[PrintJob] = []
        known = {os.path.normcase(job.file_path) for job in self._jobs}
        for path in file_paths:
            normalized = str(Path(path))
            if os.path.normcase(normalized) in known:
                continue
            known.add(os.path.normcase(normalized))
            file_type = self._detect_file_type(normalized)
            if file_type == FileType.UNKNOWN:
                continue
            printer = self._resolve_printer_for_path(normalized)
            job = PrintJob(
                file_path=normalized,
                file_type=file_type,
                printer_name=printer,
                copies=self._context.settings.copies,
                duplex=self._context.settings.duplex,
                paper_size=self._context.settings.paper_size,
            )
            self._jobs.append(job)
            added_jobs.append(job)
            added = True
        if added:
            self.jobs_changed.emit()
            self._queue_page_counts(added_jobs)

    def add_paths(self, paths: List[str]) -> List[str]:
        """ファイルやフォルダー（中のもの全部）を足す。印刷できるものが 1 つも無かったものの、名前を返す。"""
        files: List[str] = []
        refused: List[str] = []
        for path in map(Path, paths):
            inside = self._files_below(path) if path.is_dir() else [str(path)]
            printable = [item for item in inside if self._detect_file_type(item) != FileType.UNKNOWN]
            files += printable
            # 目印のことは言わない。「~$見積.xlsx」と出ると、見積.xlsx のほうが印刷できないと思う。
            if not printable and not path.name.startswith(_OFFICE_LOCK):
                refused.append(path.name or str(path))
        self.add_files(files)
        return refused

    @staticmethod
    def _files_below(folder: Path) -> List[str]:
        """フォルダーの中のファイル。名前の順で、下のフォルダーのものは後ろ。Windows が返す順は、置き場によって違う。"""
        found: List[str] = []
        for place, folders, names in os.walk(folder):
            folders.sort(key=_name_order)
            found += [os.path.join(place, name) for name in sorted(names, key=_name_order)]
        return found

    def move_job(self, from_index: int, to_index: int) -> None:
        if from_index < 0 or from_index >= len(self._jobs):
            return
        if to_index < 0:
            to_index = 0
        if to_index >= len(self._jobs):
            to_index = len(self._jobs) - 1
        if from_index == to_index:
            return
        job = self._jobs.pop(from_index)
        self._jobs.insert(to_index, job)
        self.jobs_changed.emit()

    def move_jobs_up(self, job_ids: list[str]) -> None:
        if not job_ids:
            return
        ids = set(job_ids)
        moved = False
        for index in range(1, len(self._jobs)):
            if self._jobs[index].id in ids and self._jobs[index - 1].id not in ids:
                self._jobs[index - 1], self._jobs[index] = self._jobs[index], self._jobs[index - 1]
                moved = True
        if moved:
            self.jobs_changed.emit()

    def move_jobs_down(self, job_ids: list[str]) -> None:
        if not job_ids:
            return
        ids = set(job_ids)
        moved = False
        for index in range(len(self._jobs) - 2, -1, -1):
            if self._jobs[index].id in ids and self._jobs[index + 1].id not in ids:
                self._jobs[index + 1], self._jobs[index] = self._jobs[index], self._jobs[index + 1]
                moved = True
        if moved:
            self.jobs_changed.emit()

    def set_job_enabled(self, job_id: str, enabled: bool) -> None:
        job = self.find_job_by_id(job_id)
        if not job:
            return
        job.enabled = enabled
        self.job_updated.emit(job_id)

    def set_jobs_enabled(self, job_ids: list[str], enabled: bool) -> None:
        updated = False
        ids = set(job_ids)
        for job in self._jobs:
            if job.id in ids:
                job.enabled = enabled
                updated = True
        if updated:
            self.jobs_changed.emit()

    def set_jobs_printer(self, job_ids: list[str], printer_name: str) -> None:
        updated = False
        ids = set(job_ids)
        for job in self._jobs:
            if job.id in ids:
                job.printer_name = printer_name
                job.manual_printer = True
                updated = True
        if updated:
            self.jobs_changed.emit()

    def remove_jobs(self, job_ids: list[str]) -> None:
        if not job_ids:
            return
        ids = set(job_ids)
        before = len(self._jobs)
        self._jobs = [job for job in self._jobs if job.id not in ids]
        if len(self._jobs) != before:
            self.jobs_changed.emit()
            if self._stop_counting():  # 消したファイルを、裏で開き続けない
                self._queue_page_counts(self._uncounted_jobs())

    def count_excel_again(self) -> None:
        """Excel の向きの決め方が変わった。横向きにするシートがあると、枚数が変わる。"""
        self._stop_counting()
        for job in self._jobs:
            if job.file_type == FileType.EXCEL:
                job.page_count, job.page_count_failed = None, False
        self._queue_page_counts(self._uncounted_jobs())
        self.jobs_changed.emit()

    def set_job_printer(self, job_id: str, printer_name: str) -> None:
        job = self.find_job_by_id(job_id)
        if not job:
            return
        job.printer_name = printer_name
        job.manual_printer = True
        self.job_updated.emit(job_id)

    def set_job_sheets(self, job_id: str, sheet_names: list[str]) -> None:
        job = self.find_job_by_id(job_id)
        if not job:
            return
        job.excel_sheets = list(sheet_names)
        self._queue_page_counts([job])
        self.job_updated.emit(job_id)

    def list_excel_sheets(self, file_path: str) -> list[str]:
        backend = ExcelBackend(self._context)
        return backend.list_sheets(file_path)

    def set_job_status(self, job_id: str, status: JobStatus, message: str = "") -> None:
        job = self.find_job_by_id(job_id)
        if not job:
            return
        job.status = status
        job.message = message
        if status == JobStatus.FAILED:
            job.summary = self._summarize_message(message)
        else:
            job.summary = ""
        self.job_updated.emit(job_id)

    def get_failed_jobs(self) -> List[PrintJob]:
        return [job for job in self._jobs if job.enabled and job.status == JobStatus.FAILED]

    def get_enabled_jobs(self) -> List[PrintJob]:
        return [job for job in self._jobs if job.enabled]

    @staticmethod
    def _summarize_message(message: str) -> str:
        text = message.lower()
        missing = ("ファイルが見つかりません", "file not found", t("fail_file_missing").lower())
        if any(word in text for word in missing):  # ファイルの場所も書いてある。その名前に、下の言葉があってもよい。
            return t("fail_file_missing")
        needed = any(word in text for word in ("必要", "required", "필요", "需要"))
        if "pymupdf" in text and needed:
            return t("fail_pdf_part")
        if "pywin32" in text or "win32com" in text:
            return t("fail_office_part")
        if any(word in text for word in ("用紙サイズ", "paper size", "용지 크기", "纸张尺寸")):
            if any(word in text for word in ("一致", "match", "일치")):
                return t("fail_paper_mismatch")
            if any(word in text for word in ("対応", "support", "지원", "支持")):
                return t("fail_paper_unsupported")
            return t("fail_paper")
        if "denied" in text or "アクセスが拒否" in message or "権限" in message:
            return t("fail_permission")
        if any(word in text for word in ("プリンター", "printer", "프린터", "打印机")):
            return t("fail_printer")
        return t("msg_print_failed")

    def apply_rules(self, force: bool = False) -> None:
        for job in self._jobs:
            if force or not job.manual_printer:
                job.printer_name = self._resolve_printer_for_path(job.file_path)
                if force:
                    job.manual_printer = False
        self.jobs_changed.emit()

    def apply_settings_to_jobs(self) -> None:
        for job in self._jobs:
            job.copies = self._context.settings.copies
            job.duplex = self._context.settings.duplex
            job.paper_size = self._context.settings.paper_size
        self.jobs_changed.emit()

    def reset_statuses(self) -> None:
        for job in self._jobs:
            job.status = JobStatus.WAITING
            job.message = ""
            job.summary = ""
        self.jobs_changed.emit()

    def reset_statuses_for(self, job_ids: list[str]) -> None:
        ids = set(job_ids)
        updated = False
        for job in self._jobs:
            if job.id in ids:
                job.status = JobStatus.WAITING
                job.message = ""
                job.summary = ""
                updated = True
        if updated:
            self.jobs_changed.emit()

    def sort_jobs(self, column: int, descending: bool = False) -> None:
        def key(job: PrintJob):
            if column == 0:
                return 1 if job.enabled else 0
            if column == 1:
                return _name_order(job.file_name)
            if column == 2:
                # 名前まで続けて比べると、同じフォルダーのファイルの間に、下のフォルダーのものが割り込む。
                return _name_order(os.path.dirname(job.file_path)), _name_order(job.file_name)
            if column == 3:
                return job.file_type.value.lower()
            if column == 4:
                return self._label_for_job(job).lower()
            if column == 5:
                return self._sheets_for_job(job).lower()
            if column == 6:
                return job.page_count if job.page_count is not None else -1
            if column == 7:
                return (job.printer_name or t("label_auto")).lower()
            if column == 8:
                return self._status_text(job.status).lower()
            return ""

        self._jobs.sort(key=key, reverse=descending)
        self.jobs_changed.emit()

    def _label_for_job(self, job: PrintJob) -> str:
        ext = job.extension
        if ext == ".pdf":
            return t("label_pdf")
        if ext in (".doc", ".docx"):
            return t("label_word")
        if ext in (".xls", ".xlsx", ".xlsm"):
            return t("label_excel")
        if ext in (".ppt", ".pptx"):
            return t("label_ppt")
        return t("label_unknown")

    def _sheets_for_job(self, job: PrintJob) -> str:
        if job.file_type != FileType.EXCEL:
            return ""
        if not job.excel_sheets:
            return t("label_all_sheets")
        joined = ", ".join(job.excel_sheets)
        return joined if len(joined) <= 20 else f"{joined[:17]}..."

    def _status_text(self, status: JobStatus) -> str:
        mapping = {
            JobStatus.WAITING: t("status_waiting"),
            JobStatus.PRINTING: t("status_printing"),
            JobStatus.SUCCESS: t("status_success"),
            JobStatus.FAILED: t("status_failed"),
            JobStatus.CANCELLED: t("status_cancelled"),
            JobStatus.SKIPPED: t("status_skipped"),
        }
        return mapping.get(status, status.value)

    def _resolve_printer_for_path(self, file_path: str) -> str:
        if self._context.settings.use_default_printer:
            try:
                default_printer = get_default_printer_name()
            except Exception:
                default_printer = ""
        else:
            default_printer = self._context.settings.selected_printer
        return self._rules.resolve_printer(file_path, default_printer)

    def _stop_counting(self) -> bool:
        """動いている数え上げを、途中でやめさせる。動いていなければ、False。"""
        worker = self._page_count_worker
        if not worker or not worker.isRunning():
            return False
        worker.requestInterruption()
        self._pending_page_count = []
        return True

    def _uncounted_jobs(self) -> list[PrintJob]:
        return [job for job in self._jobs if job.page_count is None and not job.page_count_failed]

    def _queue_page_counts(self, jobs: list[PrintJob]) -> None:
        if not jobs:
            return
        for job in jobs:
            job.page_count_revision += 1
            job.page_count = None
            job.page_count_failed = False
            request = PageCountRequest(
                job_id=job.id,
                file_path=job.file_path,
                file_type=job.file_type,
                excel_sheets=list(job.excel_sheets),
                revision=job.page_count_revision,
                turn_sheets=self._context.settings.excel_orientation_mode == "auto",
            )
            self._pending_page_count.append(request)
        self._start_page_count_worker()

    def _start_page_count_worker(self) -> None:
        if self._page_count_worker and self._page_count_worker.isRunning():
            return
        if not self._pending_page_count:
            return
        batch = self._pending_page_count
        self._pending_page_count = []
        worker = PageCountWorker(batch)
        worker.page_count_ready.connect(self._on_page_count_ready)
        worker.page_count_failed.connect(self._on_page_count_failed)
        worker.finished.connect(self._on_page_count_finished)
        self._page_count_worker = worker
        worker.start()

    def _on_page_count_ready(self, job_id: str, count: int, revision: int) -> None:
        job = self.find_job_by_id(job_id)
        if not job or job.page_count_revision != revision:
            return
        job.page_count = count
        job.page_count_failed = False
        self.job_updated.emit(job_id)

    def _on_page_count_failed(self, job_id: str, revision: int) -> None:
        job = self.find_job_by_id(job_id)
        if not job or job.page_count_revision != revision:
            return
        job.page_count = None
        job.page_count_failed = True
        self.job_updated.emit(job_id)

    def _on_page_count_finished(self) -> None:
        # この知らせは遅れて届く。その間に次の数え上げが始まっていたら、手放してはいけない
        # （動いているスレッドを捨てると、Qt がアプリごと落とす）。
        worker = self._page_count_worker
        if worker and worker.isRunning():
            return
        self._page_count_worker = None
        if self._pending_page_count:
            self._start_page_count_worker()

    @staticmethod
    def _detect_file_type(file_path: str) -> FileType:
        if Path(file_path).name.startswith(_OFFICE_LOCK):
            return FileType.UNKNOWN
        ext = Path(file_path).suffix.lower()
        if ext == ".pdf":
            return FileType.PDF
        if ext in (".doc", ".docx"):
            return FileType.WORD
        if ext in (".xls", ".xlsx", ".xlsm"):
            return FileType.EXCEL
        if ext in (".ppt", ".pptx"):
            return FileType.PPT
        return FileType.UNKNOWN
