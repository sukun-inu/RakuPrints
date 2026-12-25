"""プリンターの一覧・用紙の一覧・いつものプリンター（app/backend/printer_utils.py）。win32print は偽物。"""

import contextlib
import importlib.util
import json
import mmap
import os
import random
import subprocess
import threading
import time
import unittest
from types import SimpleNamespace
from unittest import mock

import pywintypes
import win32event

from app.backend import printer_utils
from app.backend.printer_utils import (
    default_printer_lent_to,
    get_default_printer_name,
    put_default_printer_back,
    remember_usual_printer,
    set_default_printer,
)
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


class SortedCopiesTest(PrinterUtilsTest):
    def test_only_a_printer_that_can_sort_that_many_copies_is_trusted(self):
        """そろえないプリンターに 30 部を 1 件で頼むと、1 ページ目が 30 枚、2 ページ目が 30 枚…と出てくる。"""
        self.windows.papers = {USUAL: ["A4"]}
        for sorts, most, trusted in ((1, 999, True), (1, 30, True), (1, 29, False), (0, 999, False), (-1, -1, False)):
            with self.subTest(sorts=sorts, most=most):
                self.windows.sorts, self.windows.most_copies = sorts, most
                self.assertIs(printer_utils.sorts_copies(USUAL, 30), trusted)

    def test_a_printer_that_does_not_answer_is_not_trusted(self):
        """電源の切れた共有プリンターなど。分からなければ、こちらで 1 部ずつ送る。"""
        self.windows.papers = {}
        self.assertIs(printer_utils.sorts_copies(USUAL, 2), False)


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
    def names(self, printer_name: str) -> list[str]:
        return list(printer_utils.excel_printer_names(printer_name))

    def test_the_number_windows_gave_the_printer_is_tried_first(self):
        """Excel は、たいてい「名前 on Ne01:」しか受け取らない。断られたら、ほかの書き方も試す。

        プリンターのポートが 2 つなら、はじめの 1 つを書く。
        """
        self.assertEqual(self.names(SLIPS), [f"{SLIPS} on Ne01:", f"{SLIPS} on LPT1:", SLIPS])

    def test_the_plain_name_is_left_when_nothing_else_is_known(self):
        """「名前 on 」とだけ書くと、どのプリンターの名前でもなくなる。"""
        self.windows.ports["ポートなし"] = ""
        self.windows.without_number = {"ポートなし"}
        for name in ("ポートなし", "もう無いプリンター"):
            with self.subTest(name=name):
                self.assertEqual(self.names(name), [name])

    def test_the_printer_is_not_asked_as_long_as_the_number_will_do(self):
        """番号は、この PC が知っている。ポートは聞きに行くので、共有プリンターだと、1 件ごとに何秒もかかる。"""
        asked = self.patch(self.windows, "OpenPrinter")
        next(printer_utils.excel_printer_names(SLIPS))
        asked.assert_not_called()


class SetDefaultPrinterTest(PrinterUtilsTest):
    def test_the_usual_printer_is_changed_and_the_result_is_told(self):
        """Excel の印刷が、この答えを信じて続けるか止めるかを決める。"""
        self.assertIs(printer_utils.set_default_printer(SLIPS), True)
        self.assertEqual(self.windows.default, SLIPS)

    def test_a_printer_that_cannot_be_set_is_reported_and_nothing_changes(self):
        """失敗を成功と答えると、Excel の印刷が、いつものプリンターに出たまま「完了」になる。"""
        for name in ("もう無いプリンター", ""):
            with self.subTest(name=name):
                self.assertIs(printer_utils.set_default_printer(name), False)
        self.assertEqual(self.windows.default, USUAL)

    def test_a_change_that_windows_drops_without_a_word_is_noticed(self):
        """Microsoft の説明では、使えないプリンターを渡しても、エラーになるとは限らない。"""
        self.patch(self.windows, "SetDefaultPrinter")
        self.assertIs(printer_utils.set_default_printer(SLIPS), False)


class LentDefaultPrinterTest(PrinterUtilsTest):
    def setUp(self):
        super().setUp()
        self.windows.ports["カラー機"] = "USB002"
        # もう 1 つ開いた、らーく印刷。別のプロセスなので、覚えていることも、別。
        spec = importlib.util.spec_from_file_location("another_window", printer_utils.__file__)
        self.other_window = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(self.other_window)
        for name in ("_LENT_MUTEX", "_LENT_NOTE"):
            setattr(self.other_window, name, getattr(printer_utils, name))

    def lent_elsewhere(self, printer_name: str) -> tuple[threading.Event, threading.Event, threading.Thread]:
        """もう 1 つの窓が、ずっと借りている。(借りたか, 返してよいか, 動いているもの)。10 秒たつと、ひとりでに返す。"""
        lent, give_back = threading.Event(), threading.Event()

        def borrow() -> None:
            with self.other_window.default_printer_lent_to(printer_name):
                self.other_window.remember_usual_printer()
                set_default_printer(printer_name)
                lent.set()
                give_back.wait(10)
                give_back.set()

        thread = threading.Thread(target=borrow, daemon=True)
        thread.start()
        self.addCleanup(thread.join, 10)
        self.addCleanup(give_back.set)
        return lent, give_back, thread

    def test_the_usual_printer_comes_back(self):
        """戻し忘れると、その日から、ほかのソフトの印刷が全部、伝票プリンターに出る。失敗したときこそ、気づけない。"""
        with self.assertRaisesRegex(ComError, "オフライン"), default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
            self.assertEqual(self.windows.default, SLIPS)
            raise ComError("プリンターがオフラインです")
        self.assertEqual(self.windows.default, USUAL)

    def test_a_name_in_other_letters_is_the_same_printer(self):
        """サーバーを替えると、「server」が「SERVER」になっていることがある。Windows は、同じプリンターと見る。"""
        self.windows.ports[SHARED.upper()] = SHARED
        with default_printer_lent_to(SHARED):
            set_default_printer(SHARED.upper())
        self.assertEqual(self.windows.default, USUAL)

    def test_a_printer_that_somebody_chose_meanwhile_is_left_alone(self):
        """印刷している間に、利用者が Windows で選び直した。前のものに戻すと、選んだことが、何も言わずに消える。"""
        with default_printer_lent_to(SLIPS):
            set_default_printer("カラー機")
            self.assertEqual(get_default_printer_name(), "カラー機")
        self.assertEqual(self.windows.default, "カラー機")

    def test_a_printer_that_somebody_chose_before_it_was_lent_is_the_one_that_comes_back(self):
        """Word が起きるのを待つ数秒のあいだに、利用者が選び直した。そのあと Word が変えても、戻すのは、新しいほう。"""
        with default_printer_lent_to(SLIPS):
            set_default_printer("カラー機")
            remember_usual_printer()
            set_default_printer(SLIPS)
            self.assertEqual(get_default_printer_name(), "カラー機")
        self.assertEqual(self.windows.default, "カラー機")

    def test_the_newest_choice_wins_even_if_only_the_other_window_saw_it(self):
        """2 つの窓が、同じプリンターを借りている。あいだに選び直されたことを、あとから借りた窓だけが知っている。"""
        with default_printer_lent_to(SLIPS):
            set_default_printer("カラー機")
            with self.other_window.default_printer_lent_to(SLIPS):  # 同じスレッドからなので、順番を待たない
                set_default_printer(SLIPS)
                put_default_printer_back()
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

    def test_files_that_are_added_meanwhile_still_get_the_usual_printer(self):
        """足したファイルのプリンターは、そのときの既定になる。もう 1 つの窓でも、借りているものを答えない。"""
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
            self.assertEqual(self.windows.default, SLIPS)
            for window in (printer_utils, self.other_window):
                self.assertEqual(window.get_default_printer_name(), USUAL)
        set_default_printer(SLIPS)  # こんどは、利用者が選んだ
        self.assertEqual(get_default_printer_name(), SLIPS)
        put_default_printer_back()  # 借り終わっていれば、何もしない
        self.assertEqual(self.windows.default, SLIPS)

    def test_it_can_be_put_back_before_the_file_is_done(self):
        """パソコンが切れるのに、見えない Word が、まだ印刷している。終わるのを待たずに戻す。"""
        put_default_printer_back()  # 借りていなければ、何もしない
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
            put_default_printer_back()
            self.assertEqual(self.windows.default, USUAL)
        self.assertEqual(self.office.log, [f"SetDefaultPrinter {SLIPS}", f"SetDefaultPrinter {USUAL}"])

    def test_two_windows_take_turns(self):
        """同時に借りると、伝票も売上表も、あとから選んだプリンターに出る。"""
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
            lent, give_back, thread = self.lent_elsewhere("カラー機")
            self.assertFalse(lent.wait(0.3))
        self.assertTrue(lent.wait(10), "返したのに、次の窓が借りられない")
        self.assertEqual(self.windows.default, "カラー機")
        give_back.set()
        thread.join(10)
        self.assertEqual(self.windows.default, USUAL)

    def test_a_window_that_never_gives_it_back_does_not_stop_the_other(self):
        """見えない Word が何かを聞いて止まっている。待ち続けると、もう 1 つの窓の印刷まで、いつまでも始まらない。

        待たずに借りたときも、戻すのは、止まっている窓が借りたものではなく、利用者のいつものプリンター。
        """
        self.patch(printer_utils, "_LENT_WAIT_MS", 50)
        lent, give_back, _ = self.lent_elsewhere(SLIPS)
        self.assertTrue(lent.wait(10))
        with default_printer_lent_to("カラー機"):
            set_default_printer("カラー機")
        self.assertEqual(self.windows.default, USUAL)
        self.assertFalse(give_back.is_set(), "返るまで待ってしまった")

    def waits_of_this_window(self) -> list[int]:
        """この窓が、順番を待つたびに、何ミリ秒まで待つつもりだったか。"""
        waits, real = [], win32event.WaitForSingleObject
        watched = SimpleNamespace(**vars(win32event))
        watched.WaitForSingleObject = lambda turn, ms: waits.append(ms) or real(turn, ms)
        self.patch(printer_utils, "win32event", watched)
        self.patch(printer_utils, "_LENT_WAIT_MS", 50)
        return waits

    def test_a_file_that_hangs_is_waited_for_only_once(self):
        """1 件ごとに 1 分ずつ待つと、残りの 100 件に、2 時間近くかかる。

        ただ遅いだけの窓は、そのうち次の 1 件へ進む。それは、また待つ。待たないと、そのあとずっと、同時に印刷する。
        """
        waits = self.waits_of_this_window()
        for _ in range(2):
            lent, give_back, thread = self.lent_elsewhere(SLIPS)
            self.assertTrue(lent.wait(10))
            for _ in range(3):
                with default_printer_lent_to(USUAL):
                    pass
            give_back.set()
            thread.join(10)
        self.assertEqual(waits, [50, 0, 0] * 2)

    def test_a_window_that_has_only_just_begun_is_waited_for(self):
        """2 つの窓が代わる代わる印刷していると、相手が控えを書く前に、聞きに来ることがある。止まっているのとは違う。"""
        waits = self.waits_of_this_window()
        with default_printer_lent_to(USUAL):
            pass
        self.patch(self.other_window, "_write_note")
        self.assertTrue(self.lent_elsewhere(SLIPS)[0].wait(10))
        with default_printer_lent_to(USUAL):
            pass
        self.assertEqual(waits, [50, 50])

    def test_the_usual_printer_is_not_forgotten_beside_a_slow_window(self):
        """もう 1 つの窓の長い書類を待ち切れず、2 件を続けて印刷した。その 2 件目の途中で、もう 1 つの窓が返す。

        借りたものを「いつもの」と覚え直していると、返ったあとで、そちらへ戻す。気づかないまま、ずっと、そちらへ出る。
        """
        self.patch(printer_utils, "_LENT_WAIT_MS", 50)
        lent, give_back, thread = self.lent_elsewhere(SLIPS)
        self.assertTrue(lent.wait(10))
        with default_printer_lent_to(USUAL):
            pass
        for window in (printer_utils, self.other_window):
            self.assertEqual(window.get_default_printer_name(), USUAL)
        with default_printer_lent_to(USUAL):
            give_back.set()
            thread.join(10)
        self.assertEqual(self.windows.default, USUAL)

    def test_the_usual_printer_survives_any_order(self):
        """2 つの窓が、順番を待ち切れないまま、印刷を重ねていく。利用者も、ときどき既定を選び直す。

        どの窓に聞いても、いつものプリンターを答え、全部が終わると、そこへ戻っていること。
        """
        loans = {}
        for window in (printer_utils, self.other_window):  # 順番は、先に来た窓のもの。もう 1 つは、待ち切れずに進む
            self.patch(window, "_my_turn", lambda: contextlib.nullcontext(not loans))
        for seed in range(150):
            with self.subTest(seed=seed):
                self.any_order(random.Random(seed), loans)

    def any_order(self, rng: random.Random, loans: dict) -> None:
        usual = self.windows.default = USUAL
        windows, story = (printer_utils, self.other_window), []
        try:
            for _ in range(30):
                window = rng.choice(windows)
                step = rng.choice(["借りる", "変える", "変える", "早めに戻す", "返す", "利用者が選ぶ"])
                printer = rng.choice([USUAL, SLIPS, "カラー機"])
                if step == "借りる" and window not in loans:
                    loan = contextlib.ExitStack()
                    loan.enter_context(window.default_printer_lent_to(printer))
                    loans[window] = loan, printer
                elif step == "変える" and window in loans:
                    window.remember_usual_printer()
                    window.set_default_printer(loans[window][1])
                elif step == "早めに戻す" and window in loans:
                    window.put_default_printer_back()
                elif step == "返す" and window in loans:
                    loans.pop(window)[0].close()
                elif step == "利用者が選ぶ" and printer not in [lent for _, lent in loans.values()]:
                    usual = self.windows.default = printer  # 借りているものを選ばれると、見分けられない
                story.append((windows.index(window), step, printer, self.windows.default))
                self.assertEqual([window.get_default_printer_name() for window in windows], [usual] * 2, story)
        finally:
            for window in list(loans):
                loans.pop(window)[0].close()
        self.assertEqual(self.windows.default, usual, story)

    def test_a_note_that_does_not_fit_does_not_stop_the_file(self):
        """控えは、もう 1 つの窓のためのもの。書けなくても、この窓の印刷と、元に戻すことはできる。"""
        long_name = "とても長い名前のプリンター" * 100
        self.windows.ports[long_name] = "USB003"
        with default_printer_lent_to(long_name):
            set_default_printer(long_name)
        self.assertEqual(self.windows.default, USUAL)

    def test_it_is_put_back_even_if_the_other_window_cannot_be_asked(self):
        """もう 1 つの窓を、管理者として開いてある。待ち合わせも、控えを読むこともできないが、印刷は止めない。

        2 つが重なると、いつものプリンターが分からなくなることがある。それは、あきらめる（同時に使う人は、まずいない）。
        """
        denied = "アクセスが拒否されました。"
        self.patch(win32event, "CreateMutex", side_effect=pywintypes.error(5, "CreateMutex", denied))
        self.patch(mmap, "mmap", side_effect=PermissionError(13, denied))
        with default_printer_lent_to(SLIPS):
            set_default_printer(SLIPS)
        self.assertEqual(self.windows.default, USUAL)


if __name__ == "__main__":
    unittest.main()
