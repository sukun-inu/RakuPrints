"""プリンターの一覧・用紙の一覧・いつものプリンター（app/backend/printer_utils.py）。win32print は偽物。"""

import json
import os
import subprocess
import threading
import time
import unittest
from unittest import mock

import pywintypes
import win32event

from app.backend import printer_utils
from app.backend.printer_utils import default_printer_lent_to, set_default_printer
from tests.fake_office import SLIPS, USUAL, ComError, OfficeTestCase

# 土台（AppTestCase）が一時フォルダーに差し替える前の、本物の置き場の決め方。
REAL_CACHE_PATH = printer_utils._get_cache_path
SHARED = "\\\\server\\2階のプリンター"


class PrinterUtilsTest(OfficeTestCase):
    def setUp(self):
        super().setUp()
        self.windows = self.office.win32print
        self.cache = self.folder / "printer_paper_cache.json"


class PrinterListTest(PrinterUtilsTest):
    def test_local_and_shared_printers_are_listed_by_name(self):
        """社内の共有プリンターが一覧に出ないと、選べない。順がばらばらだと、20 台の中から探せない。"""
        self.windows.ports = {"C プリンター": "USB001", SHARED: "Ne01:", "A プリンター": "LPT1:"}
        self.assertEqual(printer_utils.list_printers(), ["A プリンター", "C プリンター", SHARED])

    def test_a_pc_without_printers_gives_an_empty_list(self):
        """新しい PC にはプリンターが 1 台も無いことがある。落ちずに、選べない画面を出せること。"""
        self.windows.ports = {}
        self.assertEqual(printer_utils.list_printers(), [])

    def test_the_usual_printer_is_the_one_windows_says(self):
        """ここを間違えると、プリンターを選んでいない人の印刷が全部、違う所に出る。"""
        self.assertEqual(printer_utils.get_default_printer_name(), USUAL)

    def test_a_pc_without_a_usual_printer_gives_an_empty_name(self):
        """既定のプリンターを決めていない PC で、起動しただけで落ちないように。"""
        self.windows.default = ""
        self.assertEqual(printer_utils.get_default_printer_name(), "")

    def test_a_missing_pywin32_is_reported_in_words(self):
        """部品の欠けた配布物を出してしまったときに、原因が画面に出る。"""
        self.replace_module("win32print", None)
        with self.assertRaisesRegex(RuntimeError, "pywin32 が必要です"):
            printer_utils.list_printers()


class PrinterPropertiesTest(PrinterUtilsTest):
    def test_the_windows_dialog_of_the_chosen_printer_is_opened(self):
        """別のプリンターの設定が開くと、気づかずにそちらの給紙や両面を変えてしまう。"""
        started = self.patch(subprocess, "Popen")
        printer_utils.open_printer_properties(SLIPS)
        command = started.call_args.args[0]
        self.assertEqual(command[:2], ["rundll32.exe", "printui.dll,PrintUIEntry"])
        self.assertIn("/p", command, "プロパティを開く。/y や /dl なら、既定を変えたり消したりしてしまう")
        self.assertEqual(command[command.index("/n") + 1], SLIPS)

    def test_nothing_is_opened_when_no_printer_is_chosen(self):
        """名前なしで呼ぶと、Windows の分かりにくいエラーの窓だけが出る。"""
        started = self.patch(subprocess, "Popen")
        with self.assertRaisesRegex(RuntimeError, "プリンターが見つかりません"):
            printer_utils.open_printer_properties("")
        started.assert_not_called()


class PaperListTest(PrinterUtilsTest):
    def setUp(self):
        super().setUp()
        self.windows.papers = {USUAL: ["B5 (JIS)", " A4 ", "", "A3", "A4", "  "]}

    def write_cache(self, age_seconds: float, sizes: list[str], printer: str = USUAL) -> None:
        entry = {printer: {"timestamp": time.time() - age_seconds, "sizes": sizes}}
        self.cache.write_text(json.dumps(entry), encoding="utf-8")

    def test_the_papers_are_listed_once_each_without_blanks(self):
        """ドライバーは同じ名前を何度も、空の名前まで返す。そのまま出すと、選べない行が並ぶ。"""
        self.assertEqual(printer_utils.list_paper_sizes(USUAL), ["A3", "A4", "B5 (JIS)"])

    def test_the_driver_is_asked_only_once_an_hour(self):
        """ネットワークのプリンターに聞くと数秒かかる。毎回聞くと、画面を開くたびに固まる。"""
        first = printer_utils.list_paper_sizes(USUAL)
        self.assertEqual(printer_utils.list_paper_sizes(USUAL), first)
        self.assertEqual(self.windows.capability_calls, [USUAL])

    def test_an_answer_older_than_an_hour_is_asked_again(self):
        """トレイを足したりドライバーを替えたりしたら、次の日には新しい用紙が選べること。"""
        for age, expected in ((59 * 60, ["古い用紙"]), (61 * 60, ["A3", "A4", "B5 (JIS)"])):
            with self.subTest(minutes=age // 60):
                self.write_cache(age, ["古い用紙"])
                self.assertEqual(printer_utils.list_paper_sizes(USUAL), expected)

    def test_the_answers_of_the_other_printers_are_kept(self):
        """1 台ぶん調べるたびにほかの控えを消すと、プリンターを切り替えるたびに待たされる。"""
        self.write_cache(0, ["A5"], printer=SLIPS)
        printer_utils.list_paper_sizes(USUAL)
        self.assertEqual(printer_utils.list_paper_sizes(SLIPS), ["A5"])
        self.assertEqual(self.windows.capability_calls, [USUAL])

    def test_the_old_answer_is_used_when_the_printer_does_not_answer(self):
        """電源の切れたプリンターの用紙が、急に全部選べなくなるより、前の答えのほうがよい。"""
        for papers in ({}, {USUAL: []}):
            with self.subTest(papers=papers):
                self.windows.papers = papers
                self.write_cache(2 * 60 * 60, ["A4"])
                self.assertEqual(printer_utils.list_paper_sizes(USUAL), ["A4"])

    def test_a_printer_that_never_answered_gives_an_empty_list(self):
        """用紙が分からないだけで、画面を落とさない。"""
        for papers in ({}, {USUAL: []}):
            with self.subTest(papers=papers):
                self.windows.papers = papers
                self.assertEqual(printer_utils.list_paper_sizes(USUAL), [])

    def test_no_printer_means_no_papers_and_no_question(self):
        """プリンターが 1 台も無い PC の画面。"""
        self.assertEqual(printer_utils.list_paper_sizes(""), [])
        self.assertEqual(self.windows.capability_calls, [])

    def test_a_broken_note_of_the_answers_is_ignored(self):
        """書いている途中で電源が落ちると、控えは壊れる。消してもらわなくても、聞き直して直る。"""
        for content in ("{", "[]", json.dumps({USUAL: "A4"}), json.dumps({USUAL: {"timestamp": "今日", "sizes": 1}})):
            with self.subTest(content=content):
                self.cache.write_text(content, encoding="utf-8")
                self.assertEqual(printer_utils.list_paper_sizes(USUAL), ["A3", "A4", "B5 (JIS)"])

    def test_a_folder_that_cannot_be_written_still_gives_the_papers(self):
        """控えを書けない PC（権限やディスクの空き）でも、用紙は選べる。"""
        self.patch(printer_utils, "_get_cache_path", lambda: self.folder)
        self.assertEqual(printer_utils.list_paper_sizes(USUAL), ["A3", "A4", "B5 (JIS)"])

    def test_the_papers_are_read_the_way_windows_accepts(self):
        """ここが空を返すと、用紙の欄がどの PC でも「取得できません」のまま選べず、用紙の食い違いも止められない。"""
        self.assertFalse(hasattr(self.windows, "DC_PAPERNAMES"), "本物の win32print には無い（あるのは win32con）")
        self.assertTrue(self.windows.port_is_required, "本物の win32print は、ポートに None を受け取らない")
        self.assertEqual(printer_utils.list_paper_sizes(USUAL), ["A3", "A4", "B5 (JIS)"])


class CachePlaceTest(PrinterUtilsTest):
    def test_the_installed_app_writes_under_the_users_own_folder(self):
        """Program Files には書けない。書ける場所に置かないと、控えが効かず毎回待たされる。"""
        self.patch(printer_utils.sys, "frozen", True, create=True)
        with mock.patch.dict(os.environ, {"LOCALAPPDATA": str(self.folder / "Local")}):
            path = REAL_CACHE_PATH()
        self.assertEqual(path, self.folder / "Local" / "RakuPrint" / "config" / "printer_paper_cache.json")
        self.assertTrue(path.parent.is_dir())

    def test_during_development_it_stays_inside_the_app_folder(self):
        """開発中に動かしても、インストールした版の控えを書き換えない。"""
        self.patch(printer_utils, "__file__", str(self.folder / "app" / "backend" / "printer_utils.py"))
        path = REAL_CACHE_PATH()
        self.assertEqual(path, self.folder.resolve() / "app" / "config" / "printer_paper_cache.json")


class ExcelPrinterNameTest(PrinterUtilsTest):
    def test_the_port_is_added_the_way_excel_writes_it(self):
        """Excel は「名前 on ポート」でないと受け取らないことがある。ポートが 2 つなら、はじめの 1 つ。"""
        self.assertEqual(printer_utils.resolve_excel_printer_name(USUAL), f"{USUAL} on USB001")
        self.assertEqual(printer_utils.resolve_excel_printer_name(SLIPS), f"{SLIPS} on LPT1:")

    def test_a_name_that_already_has_a_port_is_left_alone(self):
        """二重に付けると、どのプリンターの名前でもなくなる。"""
        name = "HP LaserJet on Ne01:"
        self.assertEqual(printer_utils.resolve_excel_printer_name(name), name)

    def test_the_plain_name_is_returned_when_the_port_is_unknown(self):
        """共有プリンターのサーバーが落ちているとき。名前だけでも Excel が受け取ることはある。"""
        self.windows.ports["ポートなし"] = ""
        for name in ("ポートなし", "もう無いプリンター"):
            with self.subTest(name=name):
                self.assertEqual(printer_utils.resolve_excel_printer_name(name), name)
        self.assertEqual(printer_utils.resolve_excel_printer_name(""), "")


class SetDefaultPrinterTest(PrinterUtilsTest):
    def test_the_usual_printer_is_changed_and_the_result_is_told(self):
        """Excel の印刷が、この答えを信じて続けるか止めるかを決める。"""
        self.assertIs(printer_utils.set_default_printer(SLIPS), True)
        self.assertEqual(self.windows.default, SLIPS)

    def test_a_name_with_a_port_is_tried_again_without_it(self):
        """Excel の書き方（「名前 on ポート」）のままでは、Windows は受け取らない。"""
        self.assertIs(printer_utils.set_default_printer(f"{SLIPS} on LPT1:"), True)
        self.assertEqual(self.windows.default, SLIPS)

    def test_a_printer_that_cannot_be_set_is_reported_and_nothing_changes(self):
        """失敗を成功と答えると、Excel の印刷が、いつものプリンターに出たまま「完了」になる。"""
        for name in ("もう無いプリンター", "もう無いプリンター on LPT1:", " on LPT1:", ""):
            with self.subTest(name=name):
                self.assertIs(printer_utils.set_default_printer(name), False)
        self.assertEqual(self.windows.default, USUAL)


class LentDefaultPrinterTest(PrinterUtilsTest):
    def test_the_usual_printer_comes_back(self):
        """戻し忘れると、その日から、ほかのソフトの印刷が全部、伝票プリンターに出る。失敗したときこそ、気づけない。"""
        for name in (SLIPS, f"{SLIPS} on LPT1:"):
            with self.subTest(name=name), self.assertRaisesRegex(ComError, "オフライン"):
                with default_printer_lent_to(name):
                    set_default_printer(name)
                    self.assertEqual(self.windows.default, SLIPS)
                    raise ComError("プリンターがオフラインです")
            self.assertEqual(self.windows.default, USUAL)

    def test_a_printer_that_somebody_chose_meanwhile_is_left_alone(self):
        """印刷している間に、利用者が Windows で選び直した。前のものに戻すと、選んだことが、何も言わずに消える。"""
        self.windows.ports["カラー機"] = "USB002"
        with default_printer_lent_to(SLIPS):
            set_default_printer("カラー機")
        self.assertEqual(self.windows.default, "カラー機")

    def test_nothing_is_set_when_nothing_has_changed(self):
        """決め直すと、Windows が開いている窓の全部に知らせるので、件数の分だけ、ほかのアプリがちらつく。"""
        with default_printer_lent_to(USUAL):
            pass
        self.assertEqual(self.office.log, [])

    def test_a_pc_without_a_usual_printer_has_nothing_to_put_back(self):
        """既定のプリンターを決めていない PC。空の名前に戻そうとして、出た印刷を「失敗」にしない。"""
        self.windows.default = ""
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
        self.assertEqual(self.windows.default, SLIPS)

    def lent_elsewhere(self) -> tuple[threading.Thread, threading.Event, threading.Event]:
        """もう 1 つ開いた、らーく印刷。(動いているもの, 借りたか, 返してよいか)"""
        lent, give_back = threading.Event(), threading.Event()
        self.addCleanup(give_back.set)

        def borrow() -> None:
            with default_printer_lent_to(USUAL):
                set_default_printer(USUAL)
                lent.set()
                give_back.wait(10)

        thread = threading.Thread(target=borrow, daemon=True)
        thread.start()
        return thread, lent, give_back

    def test_two_windows_take_turns(self):
        """借りている間に、もう 1 つの窓が「元のもの」を覚えると、返したあとで、伝票プリンターに「戻す」。"""
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
            thread, lent, give_back = self.lent_elsewhere()
            self.assertFalse(lent.wait(0.3))
        self.assertTrue(lent.wait(10), "返したのに、次の窓が借りられない")
        give_back.set()
        thread.join(10)
        self.assertEqual(self.windows.default, USUAL)

    def test_a_window_that_never_gives_it_back_does_not_stop_the_other(self):
        """見えない Word が何かを聞いて止まっている。待ち続けると、もう 1 つの窓の印刷まで、いつまでも始まらない。"""
        self.patch(printer_utils, "_LENT_WAIT_MS", 50)
        thread, lent, _ = self.lent_elsewhere()
        self.assertTrue(lent.wait(10))
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
        self.assertEqual(self.windows.default, USUAL)
        self.assertTrue(thread.is_alive(), "返るまで待ってしまった")

    def test_it_is_put_back_even_if_the_other_window_cannot_be_asked(self):
        """もう 1 つの窓を、管理者として開いてある。待ち合わせができないだけで、印刷は止めない。"""
        self.patch(
            win32event, "CreateMutex", side_effect=pywintypes.error(5, "CreateMutex", "アクセスが拒否されました。")
        )
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
        self.assertEqual(self.windows.default, USUAL)


if __name__ == "__main__":
    unittest.main()
