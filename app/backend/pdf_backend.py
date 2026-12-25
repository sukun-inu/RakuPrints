from __future__ import annotations

from pathlib import Path

import json
import math
import re
import subprocess
import sys

from app.app_context import AppContext
from app.i18n import t
from app.model.print_job import PrintJob
from app.backend.pdf_draw import first_lost_page, one_at_a_time
from app.backend.pdf_options import resolve_pdf_options
from app.backend.paper_utils import is_supported_name, normalize_name, size_key_from_points
from app.backend.printer_utils import get_default_printer_name, list_paper_sizes, sorts_copies

# ワーカーが断った理由（pdf_worker.py の Refusal）。「[pdf_refused_page 12] 英語の説明」の形で届く。
_REFUSAL = re.compile(r"^\[(pdf_refused_\w+) (\d+)\]", re.MULTILINE)


def _resolve_printer_name(job: PrintJob) -> str:
    if job.printer_name:
        return job.printer_name
    try:
        return get_default_printer_name()
    except Exception:
        return ""


def _assert_printer_paper_supported(printer_name: str, paper_size: str) -> None:
    if not printer_name or not paper_size:
        return
    try:
        sizes = list_paper_sizes(printer_name)
    except Exception:
        return
    if sizes and not is_supported_name(paper_size, sizes):
        raise RuntimeError(t("error_paper_unsupported"))


def _assert_pdf_paper_matches(doc, paper_size: str) -> None:
    if not paper_size:
        return
    target_key = normalize_name(paper_size)
    if not target_key:
        return
    for page_index in range(doc.page_count):
        page = doc.load_page(page_index)
        rect = page.rect
        page_key = size_key_from_points(rect.width, rect.height)
        if page_key and page_key != target_key:
            place = t("error_at_page", page=page_index + 1, found=page_key, chosen=target_key)
            raise RuntimeError(f"{t('error_paper_mismatch', app='PDF')} {place}")


def _is_pdf_printer_name(printer_name: str) -> bool:
    if not printer_name:
        return False
    return "pdf" in printer_name.lower()


class PrintCancelled(Exception):
    """利用者がキャンセルしたので、長い PDF を途中でやめた。"""


class PdfBackend:
    def __init__(self, context: AppContext) -> None:
        self._context = context
        self.should_stop = lambda: False  # 長い PDF の区切りごとに聞く。JobExecutor が差し替える

    @one_at_a_time
    def _check(self, job: PrintJob) -> tuple[str, int]:
        """出してよい PDF かを確かめて、出す先のプリンターとページ数を返す。"""
        if not Path(job.file_path).exists():
            raise RuntimeError(f"{t('fail_file_missing')}\n{job.file_path}")

        try:
            import pymupdf  # type: ignore
        except Exception as exc:
            raise RuntimeError(t("error_needs_part", app="PDF", part="PyMuPDF")) from exc

        try:
            doc = pymupdf.open(job.file_path)
            page_count = int(getattr(doc, "page_count", 0) or 0)
        except Exception as exc:
            raise RuntimeError(t("error_pdf_unreadable")) from exc
        try:
            if doc.needs_pass:
                raise RuntimeError(t("pdf_refused_password"))
            if page_count <= 0:
                raise RuntimeError(t("error_pdf_empty"))
            lost = first_lost_page(doc)
            if lost:
                raise RuntimeError(t("pdf_refused_damaged", page=lost))
            printer_name = _resolve_printer_name(job)
            _assert_printer_paper_supported(printer_name, job.paper_size)
            _assert_pdf_paper_matches(doc, job.paper_size)
        finally:
            try:
                doc.close()
            except Exception:
                pass
        return printer_name, page_count

    def print(self, job: PrintJob) -> None:
        printer_name, page_count = self._check(job)
        payload = {
            "file_path": job.file_path,
            "printer_name": printer_name,
            "copies": job.copies,
            "duplex": job.duplex.value,
            "paper_size": job.paper_size,
        }
        options = resolve_pdf_options(job, self._context.settings, effective_printer_name=printer_name)
        payload.update(
            {
                "pdf_scale_mode": options.scale_mode,
                "pdf_scale_percent": options.scale_percent,
                "pdf_auto_rotate": options.auto_rotate,
                "pdf_center": options.center,
                "pdf_use_paper_rect": _is_pdf_printer_name(printer_name),
            }
        )
        max_pages = 10
        pieces = math.ceil(page_count / max_pages)
        # 何部かのときは、そろえてくれるプリンターなら、部数ごと 1 件で頼む。1 部ずつ送ると、12 ページの 30 部で、100 MB
        # の絵を 360 枚描くことになる。そのあいだ PC がふさがり、ディスクの空きも足りなくなる。
        if pieces == 1 or (job.copies > 1 and pieces <= 5 and sorts_copies(printer_name, job.copies)):
            self._run_worker(payload, pieces)
            return

        # 1 部ずつ、最後のページまで送る。区切りごとに部数ぶん出すと、1〜10 ページが 2 部、11〜20 ページが 2 部…と
        # 出てきて、利用者が手で組み直すことになる。
        for _ in range(job.copies):
            for start in range(0, page_count, max_pages):
                if self.should_stop():
                    raise PrintCancelled(t("error_cancelled_midway"))
                end = min(page_count - 1, start + max_pages - 1)
                chunk_payload = dict(payload, copies=1, page_start=start, page_end=end)
                self._run_worker(chunk_payload)

    @staticmethod
    def _run_worker(payload: dict, pieces: int = 1) -> None:
        try:
            if getattr(sys, "frozen", False):
                cmd = [sys.executable, "--pdf-worker"]
            else:
                cmd = [sys.executable, "-m", "app.backend.pdf_worker"]
            result = subprocess.run(
                cmd,
                input=json.dumps(payload),
                text=True,
                capture_output=True,
                timeout=300 * pieces,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(t("error_pdf_timeout")) from exc

        if result.returncode != 0:
            # プリンターのドライバーごと落ちると、何も言えずに消える。原因を追えるように、番号だけは残す。
            silent = t("error_pdf_silent", code=f"{result.returncode & 0xFFFFFFFF:08X}")
            error = RuntimeError(result.stderr.strip() or result.stdout.strip() or silent)
            refusal = _REFUSAL.search(result.stderr)
            if not refusal:
                raise error
            names = {"printer": payload["printer_name"], "paper": payload["paper_size"], "page": refusal[2]}
            raise RuntimeError(t(refusal[1], **names)) from error
