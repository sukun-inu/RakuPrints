"""一括印刷の進め方（app/controller/job_executor.py）。順番・取り消し・失敗したときの続け方。"""

import json
import subprocess
import threading
import unittest
from pathlib import Path
from types import SimpleNamespace

import pymupdf
import pywintypes
from PySide6 import QtCore

from app.backend import pdf_backend
from app.controller import job_executor
from app.controller.job_executor import JobExecutor
from app.controller.job_manager import JobManager
from app.i18n import set_language
from app.model.print_job import DuplexMode, FileType, JobStatus, PrintJob
from tests.fake_office import (
    SLIPS,
    USUAL,
    ComError,
    Document,
    OfficeTestCase,
    Presentation,
    Sheet,
    Workbook,
)
from tests.support import AppTestCase, wait_until

PRINTING, SUCCESS, FAILED, CANCELLED = (
    JobStatus.PRINTING,
    JobStatus.SUCCESS,
    JobStatus.FAILED,
    JobStatus.CANCELLED,
)
TYPES = {"pdf": FileType.PDF, "docx": FileType.WORD, "xlsx": FileType.EXCEL, "pptx": FileType.PPT}
BACKENDS = {"PdfBackend": "pdf", "WordBackend": "docx", "ExcelBackend": "xlsx", "PptBackend": "pptx"}


def make_job(name: str, **values) -> PrintJob:
    file_type = TYPES.get(name.rpartition(".")[2], FileType.UNKNOWN)
    settings = {"printer_name": "", "copies": 1, "duplex": DuplexMode.OFF, "id": name, **values}
    return PrintJob(file_path=f"C:/帳票/{name}", file_type=file_type, **settings)


class Listener:
    """画面の代わりに、届いた知らせを順に覚える。"""

    def __init__(self, executor: JobExecutor) -> None:
        self.events: list[tuple] = []
        # DirectConnection: どのスレッドから出ても、出た順のまま受け取る。
        direct = QtCore.Qt.ConnectionType.DirectConnection
        executor.job_status.connect(lambda *args: self.events.append(("status", *args)), direct)
        executor.progress.connect(lambda *args: self.events.append(("progress", *args)), direct)
        executor.job_failed.connect(lambda *args: self.events.append(("failed", *args)), direct)
        executor.finished_all.connect(lambda *args: self.events.append(("finished", *args)), direct)

    def of(self, kind: str) -> list[tuple]:
        return [event[1:] for event in self.events if event[0] == kind]

    def statuses(self) -> list[tuple[str, JobStatus]]:
        return [(job_id, status) for job_id, status, _ in self.of("status")]

    def last_status(self) -> dict[str, JobStatus]:
        return dict(self.statuses())


class JobExecutorTest(AppTestCase):
    """4 つの印刷のしかたを偽物に替えて、どれに何が渡ったかを見る。"""

    def setUp(self):
        super().setUp()
        self.printed: list[tuple[str, str]] = []
        self.on_print = lambda job: None
        for name, kind in BACKENDS.items():
            self.patch(job_executor, name, self.fake_backend(kind))

    def fake_backend(self, kind: str):
        def print_(job: PrintJob) -> None:
            self.on_print(job)
            self.printed.append((kind, job.file_name))

        def create(context):
            self.assertIs(context, self.context)
            return SimpleNamespace(print=print_)

        return create

    def executor(self, jobs: list[PrintJob], override: list[PrintJob] | None = None) -> tuple[JobExecutor, Listener]:
        executor = JobExecutor(self.context, SimpleNamespace(jobs=lambda: list(jobs)), override)
        return executor, Listener(executor)

    def names(self) -> list[str]:
        return [name for _, name in self.printed]


class OrderTest(JobExecutorTest):
    def test_the_files_come_out_in_the_order_of_the_list(self):
        """表紙・本文・別紙の順に並べて印刷する。順が変わると、全部並べ直しになる。"""
        names = ["3.pdf", "1.docx", "2.xlsx", "0.pptx"]
        executor, listener = self.executor([make_job(name) for name in names])
        executor.run()
        self.assertEqual(self.printed, [("pdf", "3.pdf"), ("docx", "1.docx"), ("xlsx", "2.xlsx"), ("pptx", "0.pptx")])
        self.assertEqual(listener.statuses(), [(name, status) for name in names for status in (PRINTING, SUCCESS)])
        self.assertEqual(listener.of("finished"), [(False,)])
        self.assertEqual(listener.events[-1], ("finished", False), "終わりの知らせは最後に 1 回だけ")

    def test_unticked_files_are_not_printed(self):
        """チェックを外した書類まで出ると、見せてはいけないものが混ざる。"""
        executor, listener = self.executor([make_job("a.pdf"), make_job("b.pdf", enabled=False), make_job("c.pdf")])
        executor.run()
        self.assertEqual(self.names(), ["a.pdf", "c.pdf"])
        self.assertNotIn("b.pdf", listener.last_status())

    def test_only_the_given_jobs_are_printed_when_some_are_given(self):
        """「選んだものだけ印刷」「失敗したものだけやり直す」で、済んだものまで二重に出さない。"""
        jobs = [make_job("a.pdf"), make_job("b.pdf"), make_job("c.pdf")]
        executor, _ = self.executor(jobs, override=[jobs[2], jobs[0]])
        executor.run()
        self.assertEqual(self.names(), ["c.pdf", "a.pdf"])

    def test_an_empty_selection_prints_nothing_rather_than_everything(self):
        """やり直すものが 0 件のときに、一覧の全部を印刷し直してしまわない。"""
        executor, listener = self.executor([make_job("a.pdf")], override=[])
        executor.run()
        self.assertEqual(self.names(), [])
        self.assertEqual(listener.of("finished"), [(False,)], "終わりを知らせないと、画面が押せないまま残る")

    def test_changing_the_list_after_the_start_does_not_change_what_is_printed(self):
        """画面の側が渡したあとの一覧を片付けても、頼んだものは全部出る。"""
        override = [make_job("a.pdf"), make_job("b.pdf")]
        executor, _ = self.executor([], override=override)
        override.clear()
        executor.run()
        self.assertEqual(self.names(), ["a.pdf", "b.pdf"])

    def test_the_progress_counts_every_file_up_to_the_total(self):
        """進み具合の棒が途中で止まって見えると、固まったと思って強制終了される。"""
        executor, listener = self.executor([make_job("a.pdf"), make_job("b.pdf")])
        executor.run()
        expected = [(0, 2, "a.pdf"), (1, 2, "a.pdf"), (1, 2, "b.pdf"), (2, 2, "b.pdf")]
        self.assertEqual(listener.of("progress"), expected)

    def test_the_user_is_told_when_the_duplex_setting_had_no_effect(self):
        """Office のファイルには両面の指定が効かない。黙って「完了」にすると、100 枚が片面で出てから気づく。"""
        names = ["a.pdf", "b.docx", "c.xlsx", "d.pptx"]
        jobs = [make_job(name, duplex=DuplexMode.LONG_EDGE) for name in names]
        executor, listener = self.executor([*jobs, make_job("e.docx")])
        executor.run()
        told = {job_id: message for job_id, status, message in listener.of("status") if status == SUCCESS and message}
        self.assertEqual(list(told), ["b.docx", "c.xlsx", "d.pptx"])
        self.assertIn("両面印刷（長辺とじ）", told["b.docx"])

    def test_the_user_is_told_when_the_paper_had_no_effect(self):
        """A3 を選んでも、PowerPoint だけはプリンターの用紙（ふつうは A4）で出る。黙って「完了」にしない。"""
        names = ["a.pdf", "b.docx", "c.xlsx", "d.pptx"]
        jobs = [make_job(name, paper_size="A3") for name in names]
        executor, listener = self.executor(
            [*jobs, make_job("e.pptx"), make_job("f.pptx", paper_size="A3", duplex=DuplexMode.LONG_EDGE)]
        )
        executor.run()
        told = {job_id: message for job_id, status, message in listener.of("status") if status == SUCCESS and message}
        self.assertEqual(list(told), ["d.pptx", "f.pptx"])
        self.assertIn("用紙サイズ（A3）", told["d.pptx"])
        self.assertEqual([line[:4] for line in told["f.pptx"].splitlines()], ["両面印刷", "用紙サイ"])

    def test_the_note_about_duplex_is_in_the_language_of_the_screen(self):
        set_language("en")
        executor, listener = self.executor([make_job("a.docx", duplex=DuplexMode.SHORT_EDGE)])
        executor.run()
        self.assertIn("Duplex (Short edge)", listener.of("status")[-1][2])


class FailureTest(JobExecutorTest):
    def fail_on(self, *names: str, error: Exception) -> None:
        def on_print(job: PrintJob) -> None:
            if job.file_name in names:
                raise error

        self.on_print = on_print

    def run_logged(self, executor: JobExecutor) -> str:
        with self.assertLogs(job_executor.__name__) as logs:
            executor.run()
        return "\n".join(logs.output)

    def test_one_failure_does_not_stop_the_rest(self):
        """50 件の一括印刷で 2 件目が壊れていても、残りの 48 件は出ていること。"""
        self.fail_on("b.xlsx", error=RuntimeError("シートが見つかりません: 旧シート"))
        executor, listener = self.executor([make_job("a.pdf"), make_job("b.xlsx"), make_job("c.docx")])
        self.run_logged(executor)
        self.assertEqual(self.names(), ["a.pdf", "c.docx"])
        self.assertEqual(listener.last_status(), {"a.pdf": SUCCESS, "b.xlsx": FAILED, "c.docx": SUCCESS})
        self.assertEqual(listener.of("progress")[-1], (3, 3, "c.docx"))
        self.assertEqual(listener.of("finished"), [(False,)])

    def test_the_user_is_told_which_file_failed_and_why(self):
        """理由が消えると、やり直しても同じところで失敗し続ける。"""
        self.fail_on("a.xlsx", error=RuntimeError("シートが見つかりません: 旧シート"))
        executor, listener = self.executor([make_job("a.xlsx")])
        self.run_logged(executor)
        self.assertEqual(listener.of("status")[-1], ("a.xlsx", FAILED, "シートが見つかりません: 旧シート"))
        self.assertEqual(listener.of("failed"), [("a.xlsx",)])
        # 失敗の窓は、一覧に書かれた理由を読んで出す。先に一覧へ届いていないと、理由の無い窓になる。
        kinds = [event[0] for event in listener.events]
        self.assertLess(kinds.index("status", 2), kinds.index("failed"))

    def test_an_error_without_words_still_says_something(self):
        """言葉の無い例外（KeyError() など）で、空の失敗の窓を出さない。"""
        self.fail_on("a.pdf", error=ValueError())
        executor, listener = self.executor([make_job("a.pdf")])
        self.run_logged(executor)
        self.assertEqual(listener.of("status")[-1], ("a.pdf", FAILED, "予期しないエラーが発生しました。"))

    def test_a_file_of_an_unknown_kind_fails_alone(self):
        """印刷のしかたが無いものを「完了」にしない。ほかの書類は出す。"""
        executor, listener = self.executor([make_job("a.txt"), make_job("b.pdf")])
        self.run_logged(executor)
        self.assertEqual(self.names(), ["b.pdf"])
        self.assertEqual(listener.last_status(), {"a.txt": FAILED, "b.pdf": SUCCESS})

    def test_the_log_tells_what_was_asked_of_which_printer(self):
        """「昨日の印刷が違う紙で出た」と言われたとき、手がかりはログしかない。"""
        self.fail_on("a.pdf", error=RuntimeError("用紙がありません"))
        settings = {"printer_name": SLIPS, "copies": 3, "duplex": DuplexMode.LONG_EDGE, "paper_size": "A5"}
        executor, _ = self.executor([make_job("a.pdf", **settings), make_job("b.pdf")])
        log = self.run_logged(executor)
        self.assertRegex(log, f"a.pdf .*printer={SLIPS} copies=3 duplex=長辺とじ")
        self.assertIn("Paper size: A5", log)
        self.assertIn("用紙がありません", log)
        self.assertRegex(log, "b.pdf .*printer=default copies=1")

    def test_an_error_is_told_in_words(self):
        """そのままだと「(-2147352567, '例外が発生しました。', (0, …」と出て、何をすればよいか分からない。"""
        office, reason = pywintypes.com_error, "申し訳ございません。C:/a.xlsx が見つかりません。"
        busy = "RPC サーバーを利用できません。"
        missing = "このファイルを印刷する Office のアプリが、この PC に入っていません。"
        cases = {
            office(
                -2147352567, "例外が発生しました。", (0, "Microsoft Excel", reason, None, 0, -2146827284), None
            ): reason,
            office(-2147023174, busy, None, None): busy,
            office(-2147221005, "クラス文字列が無効です", None, None): missing,
            pywintypes.error(1722, "OpenPrinter", busy): busy,
            PermissionError(13, "アクセスできません", "a.xlsx"): "[Errno 13] アクセスできません: 'a.xlsx'",
        }
        for error, message in cases.items():
            with self.subTest(message=message):
                self.fail_on("a.xlsx", error=error)
                executor, listener = self.executor([make_job("a.xlsx")])
                self.run_logged(executor)
                self.assertEqual(listener.of("status")[-1], ("a.xlsx", FAILED, message))


class CancelTest(JobExecutorTest):
    def test_cancelling_during_a_file_finishes_it_and_leaves_the_rest_unprinted(self):
        """間違いに気づいて「中止」を押したのに、残りの 48 件が出続けることがないように。"""
        executor, listener = self.executor([make_job("a.pdf"), make_job("b.pdf"), make_job("c.pdf")])
        self.on_print = lambda job: executor.request_cancel()
        executor.run()
        self.assertEqual(self.names(), ["a.pdf"])
        self.assertEqual(listener.last_status(), {"a.pdf": SUCCESS, "b.pdf": CANCELLED, "c.pdf": CANCELLED})
        self.assertEqual(listener.of("status")[-1], ("c.pdf", CANCELLED, "キャンセルしました"))
        self.assertEqual(listener.of("finished"), [(True,)])
        self.assertEqual(listener.of("progress")[-1], (1, 3, "a.pdf"), "出していないものを、出したことにしない")

    def test_cancelling_before_the_first_file_prints_nothing(self):
        """始まる前に押された中止を、取りこぼさない。"""
        executor, listener = self.executor([make_job("a.pdf"), make_job("b.pdf")])
        executor.request_cancel()
        executor.run()
        self.assertEqual(self.names(), [])
        self.assertEqual(listener.last_status(), {"a.pdf": CANCELLED, "b.pdf": CANCELLED})
        self.assertEqual(listener.of("finished"), [(True,)])

    def test_cancelling_during_the_last_file_is_not_reported_as_cancelled(self):
        """全部出たのに「中止しました」と出ると、もう一度印刷してしまう。"""
        executor, listener = self.executor([make_job("a.pdf")])
        self.on_print = lambda job: executor.request_cancel()
        executor.run()
        self.assertEqual(listener.last_status(), {"a.pdf": SUCCESS})
        self.assertEqual(listener.of("finished"), [(False,)])

    def test_cancelling_from_the_window_reaches_the_printing_thread(self):
        """本番と同じく、印刷は別のスレッド、中止のボタンは画面のスレッド。印刷している間も画面が動くこと。"""
        reached, go_on = threading.Event(), threading.Event()

        def on_print(job: PrintJob) -> None:
            reached.set()
            go_on.wait(10)

        self.on_print = on_print
        executor, listener = self.executor([make_job("a.pdf"), make_job("b.pdf")])
        executor.start()
        try:
            self.assertTrue(reached.wait(10))
            self.assertEqual(listener.last_status(), {"a.pdf": PRINTING})
            executor.request_cancel()
        finally:
            go_on.set()
            executor.wait(10000)
        wait_until(executor.isFinished)
        self.assertEqual(self.names(), ["a.pdf"])
        self.assertEqual(listener.last_status(), {"a.pdf": SUCCESS, "b.pdf": CANCELLED})


class WholeRunTest(OfficeTestCase):
    """印刷のしかたは本物のまま、Office と win32print とワーカーだけを偽物にした、通しの一括印刷。"""

    def setUp(self):
        super().setUp()
        self.pdf = self.folder / "契約書.pdf"
        with pymupdf.open() as document:
            document.new_page()
            document.save(self.pdf)
        self.sent: list[dict] = []  # PDF のワーカーに渡った指示

        def worker(command, **options):
            self.sent.append(json.loads(options["input"]))
            return subprocess.CompletedProcess(command, 0, "", "")

        self.patch(pdf_backend.subprocess, "run", worker)

    def test_a_mixed_batch_reaches_the_right_printers_and_survives_a_broken_file(self):
        """実際の使い方そのもの。種類の違う書類を並べ、1 つが壊れていても、残りが正しい部数で正しい所に出る。"""
        self.office.files = {
            "C:/売上.xlsx": Workbook(Sheet("売上")),
            "C:/壊れた.docx": ComError("ファイルが壊れています"),
            "C:/案内状.docx": Document(),
            "C:/提案書.pptx": Presentation(),
        }
        jobs = [
            self.job("C:/売上.xlsx", FileType.EXCEL, printer_name=SLIPS, copies=2),
            self.job("C:/壊れた.docx", FileType.WORD),
            self.job(str(self.pdf), FileType.PDF, copies=4),
            self.job("C:/案内状.docx", FileType.WORD, copies=3),
            self.job("C:/提案書.pptx", FileType.PPT, copies=5),
        ]
        executor = JobExecutor(self.context, SimpleNamespace(jobs=lambda: jobs))
        listener = Listener(executor)
        with self.assertLogs(job_executor.__name__):
            executor.run()
        self.assertEqual(self.printed(), [("売上", 2, SLIPS), ("案内状.docx", 3, USUAL), ("提案書.pptx", 5, USUAL)])
        self.assertEqual([(sent["printer_name"], sent["copies"]) for sent in self.sent], [(USUAL, 4)])
        states = [listener.last_status()[job.id] for job in jobs]
        self.assertEqual(states, [SUCCESS, FAILED, SUCCESS, SUCCESS, SUCCESS])

    def test_files_dropped_into_the_app_print_without_touching_any_setting(self):
        """入れたばかりの人の使い方。はじめの設定では、どの仕事にも「いつものプリンター」の名前が入って渡ってくる。"""
        self.patch(JobManager, "_start_page_count_worker")  # 枚数の数え上げは、別のスレッドで Office を起こす
        book, letter, slides = (str(Path(f"C:/{name}")) for name in ("売上.xlsx", "案内状.docx", "提案書.pptx"))
        self.office.files = {book: Workbook(Sheet("売上")), letter: Document(), slides: Presentation()}
        self.context.update_rule(".docx", SLIPS)
        manager = JobManager(self.context)
        manager.add_files([str(self.pdf), book, letter, slides])
        executor = JobExecutor(self.context, manager)
        executor.job_status.connect(manager.set_job_status, QtCore.Qt.ConnectionType.DirectConnection)
        executor.run()
        self.assertEqual([sent["printer_name"] for sent in self.sent], [USUAL])
        self.assertEqual(self.printed(), [("売上", 1, USUAL), ("案内状.docx", 1, SLIPS), ("提案書.pptx", 1, USUAL)])
        self.assertEqual([job.status for job in manager.jobs()], [SUCCESS] * 4)

    def test_cancelling_a_long_pdf_stops_the_pages_that_are_still_to_come(self):
        """500 ページを間違えて流し、すぐ「キャンセル」を押しても、最後のページまで出続けて「完了」になっていた。"""
        pdf = self.folder / "分厚い.pdf"
        with pymupdf.open() as document:
            for _ in range(35):
                document.new_page()
            document.save(pdf)
        long, after = self.job(str(pdf), FileType.PDF), self.job("C:/案内状.docx", FileType.WORD)
        executor = JobExecutor(self.context, SimpleNamespace(jobs=lambda: [long, after]))
        listener = Listener(executor)
        pieces = []

        def worker(command, **options):
            pieces.append(options["input"])
            executor.request_cancel()  # はじめの 10 ページが出ている間に押した
            return subprocess.CompletedProcess(command, 0, "", "")

        self.patch(pdf_backend.subprocess, "run", worker)
        executor.run()
        self.assertEqual(len(pieces), 1)
        self.assertEqual(listener.last_status(), {long.id: CANCELLED, after.id: CANCELLED})
        self.assertEqual(listener.of("finished"), [(True,)])


if __name__ == "__main__":
    unittest.main()
