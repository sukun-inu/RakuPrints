from __future__ import annotations

import logging

from PySide6 import QtCore

from app.app_context import AppContext
from app.controller.job_manager import JobManager
from app.i18n import t
from app.model.print_job import DuplexMode, PrintJob, FileType, JobStatus
from app.backend.pdf_backend import PdfBackend, PrintCancelled
from app.backend.word_backend import WordBackend
from app.backend.excel_backend import ExcelBackend
from app.backend.ppt_backend import PptBackend


def _unused_setting(job: PrintJob) -> str:
    """頼まれたのに、紙に効かなかった設定。Office には両面を、PowerPoint には用紙も、頼む口が無い。"""
    notes = []
    if job.duplex != DuplexMode.OFF and job.file_type != FileType.PDF:
        duplex = t("duplex_long" if job.duplex == DuplexMode.LONG_EDGE else "duplex_short")
        notes.append(t("note_duplex_office", duplex=duplex))
    if job.paper_size and job.file_type == FileType.PPT:
        notes.append(t("note_paper_powerpoint", paper=job.paper_size))
    return "\n".join(notes)


def _error_text(exc: Exception) -> str:
    """利用者に見せる理由。COM のエラーは、そのままだと番号とかっこの列になるので、中にある文を取り出す。"""
    if not hasattr(exc, "hresult"):
        return str(exc) or "予期しないエラーが発生しました。"
    if exc.hresult in (-2147221005, -2147221164):  # CO_E_CLASSSTRING, REGDB_E_CLASSNOTREG
        return "このファイルを印刷する Office のアプリが、この PC に入っていません。"
    details = exc.excepinfo
    return ((details and details[2]) or exc.strerror or str(exc)).strip()


class JobExecutor(QtCore.QThread):
    job_status = QtCore.Signal(str, object, str)
    progress = QtCore.Signal(int, int, str)
    job_failed = QtCore.Signal(str)
    finished_all = QtCore.Signal(bool)

    def __init__(
        self,
        context: AppContext,
        job_manager: JobManager,
        jobs_override: list[PrintJob] | None = None,
    ) -> None:
        super().__init__()
        self._context = context
        self._job_manager = job_manager
        self._jobs_override = list(jobs_override) if jobs_override is not None else None
        self._cancel_requested = False
        self._logger = logging.getLogger(__name__)

    def request_cancel(self) -> None:
        self._cancel_requested = True

    def run(self) -> None:
        jobs = (
            self._jobs_override
            if self._jobs_override is not None
            else [job for job in self._job_manager.jobs() if job.enabled]
        )
        total = len(jobs)
        completed = 0
        cancelled = False

        for job in jobs:
            if self._cancel_requested:
                cancelled = True
                self._mark_remaining_as_cancelled(job, jobs)
                break
            self.job_status.emit(job.id, JobStatus.PRINTING, "")
            self.progress.emit(completed, total, job.file_name)

            try:
                self._logger.info(
                    "Printing %s | printer=%s copies=%s duplex=%s",
                    job.file_path,
                    job.printer_name or "default",
                    job.copies,
                    job.duplex.value,
                )
                if job.paper_size:
                    self._logger.info("Paper size: %s", job.paper_size)
                backend = self._resolve_backend(job)
                backend.print(job)
                self.job_status.emit(job.id, JobStatus.SUCCESS, _unused_setting(job))
            except PrintCancelled as exc:
                cancelled = True
                self.job_status.emit(job.id, JobStatus.CANCELLED, str(exc))
            except Exception as exc:
                self._logger.exception("Print failed for %s", job.file_path)
                message = _error_text(exc)
                self.job_status.emit(job.id, JobStatus.FAILED, message)
                self.job_failed.emit(job.id)
            finally:
                completed += 1
                self.progress.emit(completed, total, job.file_name)

        self.finished_all.emit(cancelled)

    def _resolve_backend(self, job: PrintJob):
        if job.file_type == FileType.PDF:
            backend = PdfBackend(self._context)
            backend.should_stop = lambda: self._cancel_requested
            return backend
        if job.file_type == FileType.WORD:
            return WordBackend(self._context)
        if job.file_type == FileType.EXCEL:
            return ExcelBackend(self._context)
        if job.file_type == FileType.PPT:
            return PptBackend(self._context)
        raise RuntimeError("Unsupported file type")

    def _mark_remaining_as_cancelled(self, current_job: PrintJob, jobs: list[PrintJob]) -> None:
        mark = False
        for job in jobs:
            if job.id == current_job.id:
                mark = True
            if mark:
                self.job_status.emit(job.id, JobStatus.CANCELLED, "キャンセルしました")
