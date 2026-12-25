"""PDF の印刷の頼み方（app/backend/pdf_backend.py）。

紙に描くのは別のプロセス（app/backend/pdf_worker.py）。ここでは、そこへ渡す指示・10 ページずつの区切り・失敗の
伝え方を確かめる。subprocess.run を差し替えるので、プリンターには何も届かない。
"""

import json
import re
import subprocess
import sys
import threading
import unittest
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

import pymupdf

from app.backend import pdf_backend
from app.backend.pdf_backend import PdfBackend
from app.controller.page_count_worker import _count_pdf
from app.i18n import set_language
from app.model.print_job import DuplexMode, FileType, PrintJob
from app.ui.document_preview_panel import _render_pdf_preview
from tests.pdf_samples import cut_off, make_pdf
from tests.support import AppTestCase

USUAL, SLIPS = "いつもの複合機", "伝票プリンター"
A4, A3, SQUARE = (595.28, 841.89), (841.89, 1190.55), (500, 500)
REAL_RUN = subprocess.run


class PdfBackendTest(AppTestCase):
    def setUp(self):
        super().setUp()
        self.backend = PdfBackend(self.context)
        self.runs: list[SimpleNamespace] = []
        self.answers: list = []  # ワーカーの返事を先頭から使う。尽きたら成功
        self.patch(pdf_backend.subprocess, "run", self.fake_run)
        self.patch(pdf_backend, "get_default_printer_name", lambda: USUAL)
        self.papers: dict[str, list[str]] = {USUAL: [], SLIPS: []}
        self.patch(pdf_backend, "list_paper_sizes", lambda name: self.papers[name])
        self.sorts = {USUAL: 0, SLIPS: 0}  # 何部まで、プリンターのほうで 1 部ずつそろえられるか
        self.patch(pdf_backend, "sorts_copies", lambda name, copies: copies <= self.sorts[name])

    def fake_run(self, command, **options):
        self.runs.append(SimpleNamespace(command=command, payload=json.loads(options["input"]), options=options))
        answer = self.answers.pop(0) if self.answers else (0, "", "")
        if isinstance(answer, Exception):
            raise answer
        code, stdout, stderr = answer
        return subprocess.CompletedProcess(command, code, stdout, stderr)

    def pdf(self, *pages: tuple[float, float], name: str = "見積書.pdf", **options) -> Path:
        path = self.folder / name
        with pymupdf.open() as document:
            for width, height in pages:
                document.new_page(width=width, height=height)
            document.save(path, **options)
        return path

    def pdf_job(self, path: Path, **values) -> PrintJob:
        settings = {"printer_name": "", "copies": 1, "duplex": DuplexMode.OFF, **values}
        return PrintJob(file_path=str(path), file_type=FileType.PDF, **settings)

    def print(self, path: Path, **values) -> None:
        self.backend.print(self.pdf_job(path, **values))

    def payload(self) -> dict:
        self.assertEqual(len(self.runs), 1)
        return self.runs[0].payload


class OneAtATimeTest(PdfBackendTest):
    def test_two_threads_never_read_a_pdf_at_the_same_time(self):
        """ページ数・プレビュー・印刷のスレッドが、同時に PyMuPDF を使うと、壊れた PDF 1 つでアプリごと落ちる。"""
        path = self.pdf(A4)
        both_inside, opened, met = threading.Barrier(2), [], []

        def open_(*args, **options):
            opened.append(args)
            try:
                met.append(both_inside.wait(0.5))
            except threading.BrokenBarrierError:
                pass
            raise RuntimeError("読めない PDF")

        self.patch(pymupdf, "open", open_)
        with ThreadPoolExecutor() as threads:
            threads.submit(_count_pdf, str(path))
            threads.submit(_render_pdf_preview, str(path), 640, pymupdf)
            threads.submit(self.print, path)
        self.assertEqual(len(opened), 3)
        self.assertEqual(met, [])


class InstructionsTest(PdfBackendTest):
    def test_the_worker_is_told_the_file_printer_copies_duplex_and_paper(self):
        """別のプロセスへ渡し忘れたものは、黙って既定（1 部・片面・いつものプリンター）で出る。"""
        path = self.pdf(A4, A4)
        self.print(path, printer_name=SLIPS, copies=4, duplex=DuplexMode.LONG_EDGE, paper_size="A4")
        payload = self.payload()
        self.assertEqual(payload["file_path"], str(path))
        self.assertEqual(payload["printer_name"], SLIPS)
        self.assertEqual(payload["copies"], 4)
        self.assertEqual(payload["duplex"], "長辺とじ")
        self.assertEqual(payload["paper_size"], "A4")

    def test_without_a_chosen_printer_the_usual_one_is_named(self):
        """名前を渡さないと、縮尺（プリンターごと）と実際に出るプリンターが食い違う。"""
        self.print(self.pdf(A4))
        self.assertEqual(self.payload()["printer_name"], USUAL)

    def test_a_pc_whose_usual_printer_cannot_be_read_still_prints(self):
        """既定のプリンターの問い合わせに失敗しても、Qt の既定に任せて出す。"""
        self.patch(pdf_backend, "get_default_printer_name", side_effect=RuntimeError("スプーラーが止まっています"))
        self.print(self.pdf(A4), paper_size="A4")
        self.assertEqual(self.payload()["printer_name"], "")

    def test_the_layout_settings_reach_the_worker(self):
        """設定の画面で変えたのに紙に効かない、を防ぐ。"""
        self.context.settings.pdf_scale_mode = "none"
        self.context.settings.pdf_scale_percent = 85
        self.context.settings.pdf_auto_rotate = False
        self.context.settings.pdf_center = False
        self.print(self.pdf(A4))
        payload = self.payload()
        self.assertEqual((payload["pdf_scale_mode"], payload["pdf_scale_percent"]), ("none", 85))
        self.assertIs(payload["pdf_auto_rotate"], False)
        self.assertIs(payload["pdf_center"], False)

    def test_the_layout_chosen_for_one_file_wins_over_the_settings(self):
        """このファイルだけ 50% にしたのに 100% で出る、を防ぐ。"""
        options = {"pdf_scale_mode": "fit", "pdf_scale_percent": 50, "pdf_auto_rotate": False, "pdf_center": False}
        self.print(self.pdf(A4), **options)
        payload = self.payload()
        self.assertEqual({key: payload[key] for key in options}, options)

    def test_the_scale_saved_for_the_usual_printer_is_used_when_none_is_chosen(self):
        """縮尺の補正はプリンターごとに覚える。名指ししなくても、実際に出るプリンターの補正を使う。"""
        self.context.settings.pdf_printer_scale = {USUAL: 97, SLIPS: 103}
        self.print(self.pdf(A4))
        self.assertEqual(self.payload()["pdf_scale_percent"], 97)

    def test_only_a_pdf_making_printer_uses_the_whole_sheet(self):
        """PDF を作るプリンターには余白が無い。紙のプリンターで紙いっぱいに広げると、端が切れる。"""
        self.papers.update({"Microsoft Print to PDF": [], "CubePDF": []})
        for printer, whole in (("Microsoft Print to PDF", True), ("CubePDF", True), (SLIPS, False), ("", False)):
            with self.subTest(printer=printer):
                self.runs.clear()
                self.print(self.pdf(A4), printer_name=printer)
                self.assertIs(self.payload()["pdf_use_paper_rect"], whole)

    def test_a_file_name_in_japanese_survives_the_way_to_the_worker(self):
        """渡す文字の符号化は PC の言語で変わる。日本語や絵文字の名前でも、英語の Windows でも、同じに届くこと。"""
        self.print(self.pdf(A4, name="㈱山田_見積（令和）.pdf"))
        self.assertTrue(self.runs[0].options["input"].isascii())
        self.assertTrue(self.payload()["file_path"].endswith("㈱山田_見積（令和）.pdf"))


class ChunkTest(PdfBackendTest):
    def ranges(self) -> list[tuple[int, int]]:
        return [(run.payload["page_start"], run.payload["page_end"]) for run in self.runs]

    def test_a_long_pdf_is_split_without_losing_or_repeating_a_page(self):
        """区切りが 1 つずれると、11 ページ目が抜けた契約書や、10 ページ目が 2 枚ある契約書が出る。"""
        for count in (11, 19, 20, 21, 25):
            with self.subTest(count=count):
                self.runs.clear()
                self.print(self.pdf(*[A4] * count))
                pages = [page for start, end in self.ranges() for page in range(start, end + 1)]
                self.assertEqual(pages, list(range(count)))
                self.assertLessEqual(max(end - start + 1 for start, end in self.ranges()), 10)

    def test_up_to_ten_pages_go_out_in_one_piece(self):
        """分けるとプリンターの仕事が分かれ、間にほかの人の印刷が挟まる。短いものは分けない。"""
        for count in (1, 10):
            with self.subTest(count=count):
                self.runs.clear()
                self.print(self.pdf(*[A4] * count))
                self.assertNotIn("page_start", self.payload())
                self.assertNotIn("page_end", self.payload())

    def test_every_page_of_a_long_pdf_gets_the_copies_and_the_settings(self):
        """2 つ目からの区切りに指示を渡し忘れると、途中から別のプリンターに片面で出る。"""
        self.print(self.pdf(*[A4] * 23), printer_name=SLIPS, copies=3, duplex=DuplexMode.SHORT_EDGE)
        copies = Counter()
        for run in self.runs:
            self.assertEqual((run.payload["printer_name"], run.payload["duplex"]), (SLIPS, "短辺とじ"))
            for page in range(run.payload["page_start"], run.payload["page_end"] + 1):
                copies[page] += run.payload["copies"]
        self.assertEqual(copies, {page: 3 for page in range(23)})

    def test_a_failure_in_the_middle_stops_the_rest(self):
        """紙切れのまま残りを送り続けると、失敗と表示しているのに、あとから続きだけが出てくる。"""
        self.answers = [(0, "", ""), (10, "", "用紙がありません")]
        with self.assertRaisesRegex(RuntimeError, "用紙がありません"):
            self.print(self.pdf(*[A4] * 35))
        self.assertEqual(len(self.runs), 2)

    def test_several_copies_of_a_long_pdf_come_out_as_complete_sets(self):
        """100 ページを 3 部頼むと、1〜10 ページが 3 回、11〜20 ページが 3 回…と出て、手で組み直すことになる。"""
        self.sorts = {USUAL: 0, SLIPS: 30}
        cases = (
            (SLIPS, 12, 30, 1),
            (SLIPS, 50, 2, 1),
            (SLIPS, 51, 2, 12),  # 1 件が大きくなりすぎる
            (SLIPS, 12, 31, 62),  # プリンターが受け取れる部数より多い
            (SLIPS, 12, 1, 2),
            (USUAL, 25, 3, 9),  # そろえられないプリンター
        )
        for printer, pages, copies, jobs in cases:
            with self.subTest(printer=printer, pages=pages, copies=copies):
                self.runs.clear()
                self.print(self.pdf(*[A4] * pages), printer_name=printer, copies=copies)
                paper = []
                for run in self.runs:
                    piece = range(run.payload.get("page_start", 0), run.payload.get("page_end", pages - 1) + 1)
                    paper += list(piece) * run.payload["copies"]
                self.assertEqual(paper, list(range(pages)) * copies)
                self.assertEqual(len(self.runs), jobs)

    def test_a_long_job_gets_as_much_time_as_its_pieces_would(self):
        """10 ページで 5 分まで待つ。30 ページを 1 件で送るときも同じだけ待たないと、途中で「タイムアウト」になる。"""
        self.sorts = {USUAL: 2}
        times = []
        for pages, copies in ((10, 2), (30, 1), (30, 2)):
            self.runs.clear()
            self.print(self.pdf(*[A4] * pages), copies=copies)
            times.append([run.options["timeout"] for run in self.runs])
        self.assertEqual(times, [[300], [300] * 3, [900]])


class WorkerFailureTest(PdfBackendTest):
    def test_the_reason_given_by_the_worker_reaches_the_user(self):
        """理由が消えると、紙切れなのか、プリンターの名前違いなのか、利用者には分からない。"""
        cases = (
            ((5, "", "Failed to initialize printer\n"), "Failed to initialize printer"),
            ((10, "描画に失敗\n", "  \n"), "描画に失敗"),
            ((10, "途中の記録", "本当の原因"), "本当の原因"),
        )
        path = self.pdf(A4)
        for answer, message in cases:
            with self.subTest(message=message):
                self.answers = [answer]
                with self.assertRaises(RuntimeError) as caught:
                    self.print(path)
                self.assertEqual(str(caught.exception), message)

    def test_a_refusal_is_told_in_the_language_of_the_screen_and_kept_in_the_log(self):
        """英語の「The printer refused page 12」では、何をすればよいか分からない。ログには、調べるために残す。"""
        path = self.pdf(A4)
        refusal = "QPainter::end: ひとりごと\n[pdf_refused_page 12] The printer refused page 12\n"
        for language, expected in (("ja", "12 ページ目を受け付けませんでした"), ("en", "did not accept page 12")):
            with self.subTest(language=language):
                set_language(language)
                self.answers = [(10, "", refusal)]
                with self.assertRaisesRegex(RuntimeError, expected) as caught:
                    self.print(path)
                self.assertNotIn("pdf_refused", str(caught.exception))
                self.assertEqual(str(caught.exception.__cause__), refusal.strip())

    def test_a_refusal_names_the_printer_and_the_paper(self):
        """100 件まとめて刷ると、プリンターも用紙もまちまち。どれのことか分からないと、直せない。"""
        self.papers = {SLIPS: []}
        path = self.pdf(A4)
        for reason in ("pdf_refused_printer", "pdf_refused_paper"):
            with self.subTest(reason=reason):
                self.answers = [(10, "", f"[{reason} 0] ?")]
                with self.assertRaises(RuntimeError) as caught:
                    self.print(path, printer_name=SLIPS, paper_size="はがき")
                self.assertIn(f"プリンター「{SLIPS}」", str(caught.exception))
        self.assertIn("用紙サイズ「はがき」", str(caught.exception))

    def test_a_worker_that_dies_without_a_word_is_still_a_failure(self):
        """プリンターのドライバーごと落ちると、何も言えずに消える。「完了」にも、空の窓にもしない。"""
        self.answers = [(1, "", "")]
        with self.assertRaisesRegex(RuntimeError, "PDF の印刷に失敗しました"):
            self.print(self.pdf(A4))

    def test_a_worker_that_hangs_is_given_up_and_reported(self):
        """応答しないプリンターを待ち続けると、後ろの仕事が 1 件も出ないまま朝になる。"""
        self.answers = [subprocess.TimeoutExpired("worker", 300)]
        with self.assertRaisesRegex(RuntimeError, "タイムアウト"):
            self.print(self.pdf(A4))
        self.assertGreater(self.runs[0].options["timeout"], 0)
        self.assertLessEqual(self.runs[0].options["timeout"], 600)

    def test_the_file_is_not_held_open_while_the_worker_runs(self):
        """つかんだままだと、印刷している間、ほかの人がそのファイルを上書きも移動もできない。"""
        path = self.pdf(A4)
        moved = path.with_name("移動済み.pdf")
        self.patch(pdf_backend.subprocess, "run", lambda *a, **k: path.rename(moved) and mock.Mock(returncode=0))
        self.print(path)
        self.assertTrue(moved.exists())

    def test_a_worker_that_crashes_leaves_its_exit_code_behind(self):
        """メーカーのドライバーの中で落ちた（0xC0000005）のか、別の理由なのか。番号が無いと、サポートが追えない。"""
        self.answers = [(0xC0000005, "", "")]
        with self.assertRaisesRegex(RuntimeError, "0xC0000005"):
            self.print(self.pdf(A4))


class WorkerCommandTest(PdfBackendTest):
    def test_the_installed_app_starts_itself_as_the_worker(self):
        """配布している exe には python が無い。`-m` で起こすと、アプリの窓がもう 1 つ開くだけで何も出ない。"""
        self.patch(sys, "frozen", True, create=True)
        self.patch(sys, "executable", "C:/RakuPrint/RakuPrint.exe")
        self.print(self.pdf(A4))
        self.assertEqual(self.runs[0].command, ["C:/RakuPrint/RakuPrint.exe", "--pdf-worker"])

    def test_the_real_worker_is_reached_and_its_answer_comes_back(self):
        """起こし方・指示の渡し方・返事の受け取り方が、本物のワーカーと合っていること（無いファイルなので紙は出ない）。"""
        self.patch(pdf_backend.subprocess, "run", REAL_RUN)
        with self.assertRaisesRegex(RuntimeError, "File not found"):
            PdfBackend._run_worker({"file_path": str(self.folder / "無い.pdf"), "printer_name": "無いプリンター"})


class BrokenFileTest(PdfBackendTest):
    def assert_refused(self, message: str, path: Path, **values) -> None:
        with self.assertRaisesRegex(RuntimeError, message):
            self.print(path, **values)
        self.assertEqual(self.runs, [])

    def test_a_file_that_was_moved_after_it_was_added_is_reported(self):
        """一覧に足したあとで、だれかが共有フォルダーから動かした場合。どこを見たのかが分からないと、探せない。"""
        path = self.folder / "移動した.pdf"
        self.assert_refused("^" + re.escape(f"ファイルが見つかりません。\n{path}"), path)

    def test_a_broken_or_empty_file_is_reported(self):
        """ダウンロードの途中で切れたものや、拡張子だけ .pdf のもの。"""
        for number, content in enumerate((b"", b"\x00\x01\x02", b"%PDF-1.7\n")):
            with self.subTest(content=content):
                path = self.folder / f"壊れた{number}.pdf"
                path.write_bytes(content)
                self.assert_refused("PDF の(読み込みに失敗しました|ページが見つかりません)", path)

    def test_a_pdf_without_pages_is_reported(self):
        """1 枚も出ないのに「完了」にしない。"""
        document = mock.Mock(page_count=0, needs_pass=False, is_repaired=False)
        self.patch(pymupdf, "open", return_value=document)
        path = self.folder / "空.pdf"
        path.write_bytes(b"%PDF")
        self.assert_refused("PDF のページが見つかりません", path)
        document.close.assert_called_once_with()

    def test_a_file_that_fails_to_close_is_still_printed(self):
        """確かめ終えたあとの片付けの失敗で、印刷まで止めない。"""
        document = mock.Mock(page_count=1, needs_pass=False, is_repaired=False)
        document.close.side_effect = ValueError("document closed")
        self.patch(pymupdf, "open", return_value=document)
        path = self.folder / "見積書.pdf"
        path.write_bytes(b"%PDF")
        self.print(path)
        self.assertEqual(len(self.runs), 1)

    def test_a_missing_pymupdf_is_reported_in_words(self):
        """部品の欠けた配布物を出してしまったときに、原因が画面に出る。"""
        path = self.pdf(A4)
        with mock.patch.dict(sys.modules, {"pymupdf": None}):
            self.assert_refused("PDF 印刷には PyMuPDF が必要です", path)

    def test_a_pdf_with_a_password_is_refused_before_any_paper_is_used(self):
        """そのまま送ると、白紙が 1 枚出たうえに、英語の「document closed or encrypted」で失敗する。"""
        path = self.pdf(A4, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="secret", owner_pw="owner")
        self.assert_refused("パスワードのかかった PDF", path)
        self.assert_refused("パスワードのかかった PDF", path, paper_size="A4")

    def test_a_pdf_that_was_cut_off_is_refused_with_the_page_that_is_missing(self):
        """無くなったページは白紙で出る。用紙を選んであると、先に「用紙サイズが一致しません」と、違うことを言われる。"""
        path = Path(make_pdf(self.folder / "途中まで.pdf", *[(A4, "red")] * 3))
        cut_off(path, 1)
        for paper in ("", "A4"):
            with self.subTest(paper=paper):
                self.assert_refused("途中で切れています（2 ページ目の中身がありません）", path, paper_size=paper)


class PaperSizeTest(PdfBackendTest):
    def test_pages_made_for_the_chosen_paper_are_printed_in_either_orientation(self):
        """横向きの A4 も A4。縦横が逆なだけで断らない。"""
        self.print(self.pdf(A4, (A4[1], A4[0])), paper_size="A4 210 x 297 mm")
        self.assertEqual(len(self.runs), 1)

    def test_a_page_made_for_another_paper_is_refused_and_named(self):
        """100 ページの中の 1 枚だけ A3 の図面、がよくある。何ページ目かが分からないと探せない。"""
        with self.assertRaisesRegex(RuntimeError, r"用紙サイズが選択したサイズと一致しません.*ページ 3: A3, 選択: A4"):
            self.print(self.pdf(A4, A4, A3, A4), paper_size="A4")
        self.assertEqual(self.runs, [])

    def test_pages_of_no_standard_size_are_printed(self):
        """領収書や、スキャナーが切り取った半端な大きさ。どの用紙とも言えないので、断らずに縮尺に任せる。"""
        self.print(self.pdf(SQUARE), paper_size="A4")
        self.assertEqual(len(self.runs), 1)

    def test_the_pages_are_not_checked_without_a_paper_to_compare_with(self):
        """用紙を選んでいないとき（書いてあるとおりに出す）と、大きさを知らない用紙のとき。"""
        for paper in ("", "長形3号"):
            with self.subTest(paper=paper):
                self.runs.clear()
                self.print(self.pdf(A3), paper_size=paper)
                self.assertEqual(self.payload()["paper_size"], paper)

    def test_a_paper_the_printer_does_not_have_stops_the_job(self):
        """そのまま出すと、プリンターが手差しの紙を待って止まり、後ろの仕事も全部待たされる。"""
        self.papers = {USUAL: ["A3", "A4"], SLIPS: ["A5"]}
        path = self.pdf(A4)
        with self.assertRaisesRegex(RuntimeError, "プリンターが選択した用紙サイズに対応していません"):
            self.print(path, printer_name=SLIPS, paper_size="A4")
        self.assertEqual(self.runs, [])
        self.print(path, paper_size="A4")
        self.assertEqual(self.payload()["printer_name"], USUAL)

    def test_a_printer_that_does_not_tell_its_papers_is_trusted(self):
        """用紙の一覧を返さないドライバーもある。分からないことを理由に、印刷を止めない。"""
        self.papers = {}
        self.print(self.pdf(A4), printer_name=SLIPS, paper_size="A4")
        self.assertEqual(len(self.runs), 1)


if __name__ == "__main__":
    unittest.main()
