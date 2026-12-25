"""Excel の印刷（app/backend/excel_backend.py）。Excel もプリンターも偽物（tests/fake_office.py）。"""

import itertools
import unittest
from unittest import mock

from app.backend import excel_backend, printer_utils
from app.backend.excel_backend import ExcelBackend
from app.model.print_job import FileType, PrintJob
from tests.fake_office import (
    EXCEL_CONSTANTS,
    SLIPS,
    USUAL,
    WHOLE_COLUMN,
    WHOLE_ROW,
    ComError,
    ExcelApp,
    OfficeTestCase,
    Sheet,
    Workbook,
)

BOOK = "C:/帳票/売上.xlsx"
PORTRAIT, LANDSCAPE = 1, 2
WIDE, TALL = (400, 200), (200, 400)


class ExcelBackendTest(OfficeTestCase):
    def setUp(self):
        super().setUp()
        self.context.settings.excel_orientation_mode = "off"
        self.backend = ExcelBackend(self.context)
        self.put(Sheet("売上"), Sheet("経費"), Sheet("メモ"))

    def put(self, *sheets: Sheet, **options) -> Workbook:
        self.office.files[BOOK] = Workbook(*sheets, **options)
        return self.office.files[BOOK]

    def excel_job(self, **values) -> PrintJob:
        return self.job(BOOK, FileType.EXCEL, **values)

    def print(self, **values) -> None:
        self.backend.print(self.excel_job(**values))

    def orientations(self) -> dict[str, int]:
        return {out.part: out.setup["Orientation"] for out in self.office.printouts}


class PrinterAndCopiesTest(ExcelBackendTest):
    def test_the_whole_workbook_goes_to_the_chosen_printer_with_the_chosen_copies(self):
        """部数や出る先が違うと、紙の無駄だけでは済まない（伝票用の紙に売上表が出る）。"""
        self.print(printer_name=SLIPS, copies=3)
        self.assertEqual(self.printed(), [("売上", 3, SLIPS), ("経費", 3, SLIPS), ("メモ", 3, SLIPS)])

    def test_the_whole_workbook_includes_sheets_that_hold_only_a_chart(self):
        """グラフだけのシートは Worksheets に出てこない。1 枚ずつ回して印刷すると、グラフが黙って抜ける。"""
        self.put(Sheet("売上"), charts=["推移グラフ"])
        self.print()
        self.assertEqual([part for part, _, _ in self.printed()], ["売上", "推移グラフ"])

    def test_only_the_selected_sheets_are_printed_and_each_gets_the_copies(self):
        """選んでいないシート（社外秘のメモなど）まで出ると、そのまま客先に渡ってしまう。"""
        self.print(excel_sheets=["メモ", "売上"], copies=2, printer_name=SLIPS)
        total = {}
        for part, copies, printer in self.printed():
            self.assertEqual(printer, SLIPS)
            total[part] = total.get(part, 0) + copies
        self.assertEqual(total, {"メモ": 2, "売上": 2})
        self.assertEqual(self.printed()[0][0], "メモ", "選んだ順に出る")

    def test_without_a_chosen_printer_it_goes_to_the_usual_one(self):
        """プリンターを選んでいない人は、Windows の「いつものプリンター」に出るつもりでいる。"""
        self.print()
        self.assertEqual({printer for _, _, printer in self.printed()}, {USUAL})
        self.assertNotIn("ActivePrinter", " ".join(self.office.log))

    def test_a_printer_that_excel_has_already_chosen_is_not_named_again(self):
        """選ぶたびに、Excel は、そのプリンターへ聞きに行く。共有プリンターだと、1 件ごとに何秒もかかる。"""
        self.print(printer_name=USUAL)
        self.assertEqual({printer for _, _, printer in self.printed()}, {USUAL})
        self.assertNotIn("ActivePrinter", " ".join(self.office.log))

    def test_the_usual_printer_is_named_when_excel_has_chosen_another_one(self):
        """アドインが、起きたときに選び直していることがある。確かめずに任せると、そちらへ出る。"""
        self.office.printer_excel_starts_with = SLIPS
        self.print(printer_name=USUAL)
        self.assertEqual({printer for _, _, printer in self.printed()}, {USUAL})

    def test_a_printer_other_than_the_usual_one_is_used_even_when_the_usual_one_is_preferred(self):
        """「いつものプリンターを使う」設定でも、拡張子のルールで別のプリンターになった仕事は、そちらに出す。"""
        self.context.settings.use_default_printer = True
        self.print(printer_name=SLIPS)
        self.assertEqual({printer for _, _, printer in self.printed()}, {SLIPS})

    def test_excel_is_told_the_printer_the_way_excel_writes_it(self):
        """これで通れば、Windows の既定のプリンターを変えずに済む。"""
        with self.assertNoLogs(excel_backend.__name__):
            self.print(printer_name=SLIPS)
        told = [line for line in self.office.log if "Printer" in line]
        self.assertEqual(told, [f"ActivePrinter {SLIPS} on Ne01:"], "選ぶのは、1 度だけ")

    def test_other_ways_to_write_it_are_tried_when_excel_refuses(self):
        """書き方は PC によって違う。どれか 1 つで通るなら、既定のプリンターを変えずに済ませる。"""
        ways = [f"{SLIPS} on Ne01:", f"{SLIPS} on LPT1:", SLIPS]
        for refused in (1, 2):
            with self.subTest(refused=refused):
                self.office.log.clear()
                self.office.refused_printers = set(ways[:refused])
                self.print(printer_name=SLIPS)
                told = [line for line in self.office.log if "Printer" in line]
                self.assertEqual(told, [f"ActivePrinter {ways[refused]}"])
        self.assertEqual({printer for _, _, printer in self.printed()}, {SLIPS})

    def test_an_excel_that_does_not_tell_its_own_printer_still_prints(self):
        """いま選んであるプリンターを聞いても、エラーを返す Excel がある。答えが無くても、名指しはできる。"""
        silent = property(
            mock.Mock(side_effect=ComError("ActivePrinter プロパティを取得できません。")), ExcelApp.choose
        )
        self.patch(ExcelApp, "ActivePrinter", silent)
        self.put(Sheet("売上"))
        self.print(printer_name=SLIPS)
        self.print()
        self.assertEqual(self.printed(), [("売上", 1, SLIPS), ("売上", 1, USUAL)])

    def test_another_window_waits_until_this_file_is_done(self):
        """起きたばかりの Excel は、そのときの既定のプリンターを選んでいる。もう 1 つの窓が借りたものでは、困る。"""
        self.log_the_turns()
        self.print(printer_name=USUAL)
        self.assert_order("WaitForSingleObject", "DispatchEx", "Quit", "ReleaseMutex")


class BorrowedDefaultPrinterTest(ExcelBackendTest):
    """Excel がどう書いても断ったら、Windows の「いつものプリンター」を一瞬だけ差し替えて印刷する。"""

    def setUp(self):
        super().setUp()
        for name in (USUAL, SLIPS):
            self.office.refused_printers |= {name, *printer_utils.excel_printer_names(name)}
        self.logged = self.enterContext(self.assertLogs(excel_backend.__name__, "WARNING"))

    def test_the_usual_printer_is_swapped_only_while_printing(self):
        """戻し忘れると、その日からほかのソフトの印刷が全部、伝票プリンターに出る。閉じるのを待つあいだも、同じ。"""
        self.print(printer_name=SLIPS, copies=2)
        self.assertEqual(self.printed(), [("売上", 2, SLIPS), ("経費", 2, SLIPS), ("メモ", 2, SLIPS)])
        self.assert_order(f"SetDefaultPrinter {SLIPS}", "PrintOut メモ", f"SetDefaultPrinter {USUAL}", "Close")
        self.assertEqual(self.office.win32print.default, USUAL)

    def test_the_log_tells_that_excel_refused_and_how_excel_writes_a_printer(self):
        """「印刷のあいだ、既定のプリンターが変わる」と言われたときに、ここを通ったのかと、直し方の手がかりが分かる。"""
        self.print(printer_name=SLIPS)
        self.assertEqual(len(self.logged.output), 1)
        self.assertIn(f"refused the printer {SLIPS} (its own is '{USUAL} on Ne00:')", self.logged.output[0])

    def test_a_usual_printer_that_somebody_chose_while_excel_started_is_kept(self):
        """起きてブックを開くまで、数秒かかる。そのあいだに選び直すと、1 件が終わったところで、元に戻っていた。"""
        windows = self.office.win32print
        windows.ports["カラー機"] = "USB002"
        self.office.while_opening[BOOK] = lambda: setattr(windows, "default", "カラー機")
        self.print(printer_name=SLIPS)
        self.assertEqual({printer for _, _, printer in self.printed()}, {SLIPS})
        self.assertEqual(windows.default, "カラー機")

    def test_the_usual_printer_is_put_back_even_when_printing_fails(self):
        """紙切れや断線で失敗したときこそ、戻し忘れに気づけない。"""
        self.put(Sheet("売上"), print_error=ComError("プリンターがオフラインです"))
        with self.assertRaisesRegex(ComError, "オフライン"):
            self.print(printer_name=SLIPS)
        self.assertIn(f"SetDefaultPrinter {SLIPS}", self.office.log)
        self.assertEqual(self.office.win32print.default, USUAL)

    def test_the_usual_printer_is_not_touched_when_it_is_the_one_wanted(self):
        """名指しできなくても、いつものプリンターへ出すだけなら、何も変えなくてよい。"""
        self.office.win32print.without_number = {USUAL}  # Excel の答えとは、書き方が違う
        self.print(printer_name=USUAL)
        self.assertEqual({printer for _, _, printer in self.printed()}, {USUAL})
        self.assertNotIn("SetDefaultPrinter", " ".join(self.office.log))

    def test_nothing_is_printed_when_the_printer_cannot_be_selected_at_all(self):
        """選べなかったのに印刷すると、違うプリンターに出る。出さずに、どうすればよいかを伝える。

        Windows の「いつものプリンター」にもできないのだから、「そうしてください」と言っても、同じところで止まる。
        """
        self.office.win32print.refused_as_default = {SLIPS}
        with self.assertRaisesRegex(RuntimeError, f"「{SLIPS}」が見つかりません.*別のプリンターを選んでください"):
            self.print(printer_name=SLIPS)
        self.assertEqual(self.printed(), [])
        self.assertEqual(self.office.win32print.default, USUAL)


class SheetSelectionTest(ExcelBackendTest):
    def test_a_selected_sheet_that_is_gone_is_named_in_the_error(self):
        """選んだあとにシートの名前を変えると起きる。どのシートのことかが分からないと直せない。"""
        with self.assertRaisesRegex(RuntimeError, "シートが見つかりません: 旧シート"):
            self.print(excel_sheets=["旧シート"])
        self.assertEqual(self.printed(), [])

    def test_a_missing_sheet_stops_the_job_before_any_paper_comes_out_when_a_paper_size_is_chosen(self):
        """用紙を選んでいるときは、先に全部のシートを見る。1 枚だけ出て失敗すると、やり直しで二重に出る。"""
        self.office.generate_constants()
        with self.assertRaisesRegex(RuntimeError, "シートが見つかりません: 旧シート"):
            self.print(excel_sheets=["売上", "旧シート"], paper_size="A4")
        self.assertEqual(self.printed(), [])

    def test_the_sheets_are_listed_in_the_order_of_the_workbook(self):
        """シートを選ぶ画面に出る一覧。Excel の見出しと同じ順でないと、選び間違える。"""
        self.assertEqual(self.backend.list_sheets(BOOK), ["売上", "経費", "メモ"])
        self.assert_order("CoInitialize", "DispatchEx Excel", "Open", "Close", "Quit", "CoUninitialize")

    def test_listing_the_sheets_does_not_lock_the_file_for_others(self):
        """読み取り専用で開かないと、共有フォルダーのブックを、ほかの人が保存できなくなる。"""
        self.backend.list_sheets(BOOK)
        self.assertIs(self.office.files[BOOK].read_only, True)

    def test_a_broken_workbook_gives_an_error_and_leaves_no_excel_behind(self):
        """壊れたブックを選ぶたびに見えない Excel が残ると、PC が重くなり、ファイルも「使用中」になる。"""
        self.office.files[BOOK] = ComError("ファイルが壊れています")
        with self.assertRaisesRegex(ComError, "壊れて"):
            self.backend.list_sheets(BOOK)
        self.assert_order("Open", "Quit", "CoUninitialize")

    def test_a_missing_sheet_stops_the_job_before_any_paper_comes_out(self):
        """選んだあとでシートの名前を変えたとき。前のシートだけ出てから失敗すると、やり直したときに二重に出る。"""
        with self.assertRaisesRegex(RuntimeError, "シートが見つかりません: 旧シート"):
            self.print(excel_sheets=["売上", "旧シート"])
        self.assertEqual(self.printed(), [])

    def test_a_hidden_sheet_is_not_offered(self):
        """隠してある原価のシートが、はじめからチェックの付いた形で並ぶと、気づかずに印刷に加えてしまう。"""
        self.put(Sheet("請求書"), Sheet("原価", hidden=True))
        self.assertEqual(self.backend.list_sheets(BOOK), ["請求書"])


class PaperSizeTest(ExcelBackendTest):
    """用紙を選んで印刷するとき（xlPaperA4 などの名前が引ける PC）。"""

    NAMES = {
        "A3": "xlPaperA3",
        "A4": "xlPaperA4",
        "A4 210 x 297 mm": "xlPaperA4",
        "A5": "xlPaperA5",
        "B4 (JIS)": "xlPaperB4",
        "B5 (JIS)": "xlPaperB5",
        "Letter": "xlPaperLetter",
        "Legal": "xlPaperLegal",
    }

    def setUp(self):
        super().setUp()
        self.office.generate_constants()

    def test_a_sheet_made_for_the_chosen_paper_is_printed(self):
        """プリンターごとに用紙の呼び名は違う（「B5 (JIS)」「A4 210 x 297 mm」）。同じ用紙だと分かること。"""
        for name, constant in self.NAMES.items():
            with self.subTest(name=name):
                self.office.printouts.clear()
                self.put(Sheet("売上", paper=EXCEL_CONSTANTS[constant]))
                self.print(paper_size=name)
                self.assertEqual([out.setup["PaperSize"] for out in self.office.printouts], [EXCEL_CONSTANTS[constant]])

    def test_a_sheet_made_for_another_paper_is_refused_and_named(self):
        """A3 で作った表を A4 に出すと、右側が切れたまま客先に渡る。出さずに、どのシートが、何の紙なのかを伝える。"""
        for name, constant in self.NAMES.items():
            with self.subTest(name=name):
                other = "A4" if constant == "xlPaperA3" else "A3"
                drawing = Sheet("図面", paper=EXCEL_CONSTANTS[f"xlPaper{other}"])
                self.put(Sheet("売上", paper=EXCEL_CONSTANTS[constant]), drawing)
                told = rf"\(シート: 図面\) \({other}, 選択: {constant.removeprefix('xlPaper').upper()}\)$"
                with self.assertRaisesRegex(RuntimeError, "用紙サイズが選択したサイズと一致しません。 " + told):
                    self.print(paper_size=name)
                self.assertEqual(self.printed(), [])

    def test_a_number_made_up_by_a_printer_does_not_stop_the_job(self):
        """A4 の様式を、256（ユーザー設定）で保存する複合機がある。国の様式にもあり、A4 を選ぶと「一致しません」と
        断られた。どの紙のことか決まっている番号（118 まで）なら、名前を知らなくても、違う紙だと分かる。"""
        for number in (256, 119, 0):
            with self.subTest(number=number):
                self.office.printouts.clear()
                self.put(Sheet("申請書", paper=number), Sheet("別紙"))
                self.print(paper_size="A4")
                self.assertEqual([out.setup["PaperSize"] for out in self.office.printouts], [9, 9], "選んだ用紙で出る")
        for number, told in ((1, r" \(LETTER, 選択: A4\)"), (43, ""), (118, "")):  # レター、はがき、中国の封筒
            with self.subTest(number=number):
                self.office.printouts.clear()
                self.put(Sheet("申請書", paper=number))
                with self.assertRaisesRegex(RuntimeError, rf"一致しません。 \(シート: 申請書\){told}$"):
                    self.print(paper_size="A4")
                self.assertEqual(self.printed(), [])

    def test_a_printer_that_has_the_paper_under_its_own_number_still_prints(self):
        """A4 があるのに、Excel が 9 番を断るプリンターがある。A4 を選ぶたびに、A4 の表が全部「失敗」になる。"""
        for selected in ([], ["売上"]):
            with self.subTest(selected=selected):
                self.office.printouts.clear()
                self.put(Sheet("売上", refuse=["PaperSize"]))
                with self.assertLogs("app.backend.excel_backend", "WARNING") as told:
                    self.print(paper_size="A4", excel_sheets=selected)
                self.assertIn("refused the paper 9", told.output[0])
                self.assertEqual(len(self.office.printouts), 1)

    def test_only_the_selected_sheets_have_to_match_the_paper(self):
        """印刷しないシートの用紙が違っても、止める理由は無い。"""
        self.put(Sheet("売上"), Sheet("図面", paper=EXCEL_CONSTANTS["xlPaperA3"]))
        self.print(paper_size="A4", excel_sheets=["売上"])
        self.assertEqual([part for part, _, _ in self.printed()], ["売上"])

    def test_a_hidden_sheet_does_not_have_to_match_the_paper(self):
        """紙に出ない隠しシートの名前で断られても、利用者には見えず、直しようがない。"""
        self.put(Sheet("売上"), Sheet("旧様式", paper=EXCEL_CONSTANTS["xlPaperA3"], hidden=True))
        self.print(paper_size="A4")
        self.assertEqual(len(self.office.printouts), 1)

    def test_an_empty_sheet_does_not_have_to_match_the_paper(self):
        """昔の Excel で作ったブックには、使っていない Sheet2・Sheet3 が、A4 のまま付いている。A3 の表のブックで A3 を
        選ぶと、その空のシートの用紙が違うと言って、断っていた（国の様式 9 冊を、本物の Excel に開かせて確かめた）。"""
        table = Sheet("工程表", paper=EXCEL_CONSTANTS["xlPaperA3"])
        for chosen in ([], ["工程表", "Sheet2"]):
            with self.subTest(chosen=chosen):
                self.office.printouts.clear()
                self.put(table, Sheet("Sheet2", pages=0), Sheet("Sheet3", pages=0))
                self.print(paper_size="A3", excel_sheets=chosen)
                self.assertEqual(self.office.printouts[0].part, "工程表")
                self.assertEqual(self.office.printouts[0].front, "工程表", "確かめるために前に出した、空のシートのまま")

    def test_a_sheet_that_may_give_paper_has_to_match(self):
        """「ページ レイアウト」の表示で保存したブックは、前に出ていないシートを、書いてあっても 0 枚と答える。枚数を
        答えない古い Excel もある。空だと決めつけて出すと、A3 の図面が、A4 の紙で切れる。"""
        for pages, in_front in ((0, 2), (None, None)):
            with self.subTest(pages=pages):
                drawing = Sheet("図面", paper=EXCEL_CONSTANTS["xlPaperA3"], pages=pages, in_front=in_front)
                self.put(Sheet("売上"), drawing)
                with self.assertRaisesRegex(RuntimeError, "一致しません.*図面"):
                    self.print(paper_size="A4")
                self.assertEqual(self.printed(), [])

    def test_a_sheet_whose_paper_cannot_be_read_is_not_printed(self):
        """分からないまま出すより、確かめられなかったと伝える。"""
        self.put(Sheet("売上", unreadable=["PaperSize"]))
        with self.assertRaisesRegex(RuntimeError, "用紙サイズを確認できません"):
            self.print(paper_size="A4")
        self.assertEqual(self.printed(), [])

    def test_the_paper_is_not_checked_when_none_is_chosen(self):
        """用紙を選んでいなければ、ブックに書いてあるとおりに出す（A3 の図面は A3 で出る）。"""
        self.put(Sheet("売上"), Sheet("図面", paper=EXCEL_CONSTANTS["xlPaperA3"]))
        self.print()
        self.assertEqual([out.setup["PaperSize"] for out in self.office.printouts], [9, 8])


class PrinterPaperTest(ExcelBackendTest):
    """選んだ用紙が、そのプリンターで使えるか。"""

    def setUp(self):
        super().setUp()
        self.papers = {USUAL: ["A3", "A4"], SLIPS: ["A5", "ハガキ"]}
        self.patch(excel_backend, "list_paper_sizes", lambda name: self.papers[name])

    def test_a_paper_the_chosen_printer_does_not_have_stops_the_job(self):
        """そのまま出すと、プリンターが手差しの紙を待って止まり、後ろの仕事も全部待たされる。"""
        with self.assertRaisesRegex(RuntimeError, "プリンターが選択した用紙サイズに対応していません"):
            self.print(printer_name=SLIPS, paper_size="A4")
        self.assertEqual(self.printed(), [])

    def test_the_usual_printer_is_checked_when_none_is_chosen(self):
        """プリンターを選んでいない人にも、同じことが起きる。"""
        with self.assertRaisesRegex(RuntimeError, "対応していません"):
            self.print(paper_size="B5")
        self.print(paper_size="A4")
        self.assertEqual({printer for _, _, printer in self.printed()}, {USUAL})

    def test_a_printer_that_does_not_tell_its_papers_is_trusted(self):
        """用紙の一覧を返さないドライバーもある。分からないことを理由に、印刷を止めない。"""
        self.papers = {SLIPS: []}
        self.print(printer_name=SLIPS, paper_size="A4")
        self.papers = {}
        self.print(printer_name=SLIPS, paper_size="A4")
        self.assertEqual(len(self.printed()), 6)

    def test_a_pc_whose_usual_printer_cannot_be_read_still_prints(self):
        """既定のプリンターの問い合わせに失敗しても、Excel 自身が出せるなら出す。"""
        self.patch(excel_backend, "get_default_printer_name", side_effect=RuntimeError("スプーラーが止まっています"))
        self.print(paper_size="A4")
        self.assertEqual(len(self.printed()), 3)

    def test_a_sheet_made_for_another_paper_is_refused_on_every_pc(self):
        """配った先の PC では、xlPaperA4 のような名前が引けない。A4 を選んでも、A3 の図面が黙って A3 の紙に出ていた。"""
        self.assertFalse(hasattr(self.office.constants, "xlPaperA4"), "makepy を動かしていない PC")
        self.put(Sheet("売上"), Sheet("図面", paper=EXCEL_CONSTANTS["xlPaperA3"]))
        with self.assertRaisesRegex(RuntimeError, "用紙サイズが選択したサイズと一致しません.*図面"):
            self.print(paper_size="A4")
        self.assertEqual(self.printed(), [])


class OrientationTest(ExcelBackendTest):
    """`pages=(2, 1)` は、縦向きだと 2 枚、横向きにすると 1 枚になるシート（tests/fake_office.py）。"""

    def setUp(self):
        super().setUp()
        self.context.settings.excel_orientation_mode = "auto"

    def sideways(self, **sheets: dict) -> set[str]:
        """横向きで出たシート。シートを選んで印刷しても、ブックまるごとでも、同じになること。"""
        found = []
        for chosen in ([], list(sheets)):
            self.office.printouts.clear()
            self.put(*(Sheet(name, **values) for name, values in sheets.items()))
            self.print(excel_sheets=chosen)
            printed = self.orientations()
            self.assertEqual(list(printed), list(sheets))
            found.append({name for name, orientation in printed.items() if orientation == LANDSCAPE})
        self.assertEqual(*found)
        return found[0]

    def test_a_table_that_portrait_paper_splits_is_turned(self):
        """横長の表を縦の紙に出すと、右の列だけが別の紙になり、並べないと読めない。"""
        split = {"集計": {"size": WIDE, "pages": (2, 1)}, "明細": {"size": WIDE, "pages": (6, 4)}}
        self.assertEqual(self.sideways(**split), {"集計", "明細"})

    def test_everything_else_keeps_the_orientation_of_the_file(self):
        """国の様式は、縦の紙に入るように作ってある。横長というだけで横にすると、紙の上のほうに小さく出る。

        横向きで保存してある表は、縦に長くても、そのほうが枚数が減るとしても、作った人が決めたとおりに。
        """
        forms = {
            "様式": {"size": WIDE},
            "名簿": {"size": TALL, "pages": (2, 1)},
            "横の様式": {"size": TALL, "pages": (1, 2), "landscape": True},
            "横の表": {"size": WIDE, "pages": (3, 4), "landscape": True},
        }
        self.assertEqual(self.sideways(**forms), {"横の様式", "横の表"})

    def test_a_table_is_not_turned_when_that_saves_no_paper(self):
        """紙が増えるか、横にしても列が分かれたままなら、作った人が決めた向きのほうがよい。試したあとは、元に戻す。"""
        tables = {
            "増える": {"size": WIDE, "pages": (2, 3), "breaks": ((0, 2), (1, 0))},
            "同じ": {"size": WIDE, "pages": 3, "breaks": (0, 2)},
        }
        self.assertEqual(self.sideways(**tables), set())

    def test_columns_that_come_together_are_worth_the_same_number_of_sheets(self):
        """縦だと左右の 2 枚、横だと上下の 2 枚。枚数は同じでも、1 件が 1 行のまま読めるのは、横のほう。"""
        self.assertEqual(self.sideways(一覧={"size": WIDE, "pages": 2, "breaks": ((0, 1), (1, 0))}), {"一覧"})

    def test_a_sheet_behind_the_others_is_asked_in_front(self):
        """「ページ レイアウト」で保存したブックは、前に出ていないシートを、0 枚と答える。信じると、表が分かれる。"""
        behind = {
            "明細": {"size": WIDE, "pages": 0, "in_front": (2, 1)},
            "一覧": {"size": WIDE, "pages": 0, "in_front": 2, "breaks": ((0, 1), (1, 0))},
            "様式": {"size": WIDE, "pages": 0, "in_front": 1},
        }
        self.assertEqual(self.sideways(**behind), {"明細", "一覧"})

    def test_the_sheet_the_user_left_in_front_is_in_front_again_when_it_is_printed(self):
        """印刷の前に動くマクロが、前に出ているシートへ日付を書く。数えたあとの空のシートが前にあると、そこへ書く。"""
        blank = {"size": (54, 13.5), "pages": 0}  # 何も書いていないシートの、本物の Excel の答え
        for chosen in ([], ["明細", "Sheet3"]):
            with self.subTest(chosen=chosen):
                self.office.printouts.clear()
                self.put(Sheet("請求書"), Sheet("明細", size=WIDE, pages=0, in_front=(2, 1)), Sheet("Sheet3", **blank))
                self.print(excel_sheets=chosen)
                self.assertEqual(self.orientations()["明細"], LANDSCAPE, "前に出して、数えてある")
                self.assertEqual({out.front for out in self.office.printouts}, {"請求書"})

    def test_a_workbook_that_was_not_moved_stays_behind(self):
        """刷っているあいだに、別のブックを開いて打っている人がいる。同じ Excel に入るので、その前に出さない。"""
        for chosen in ([], ["売上", "経費"]):
            self.print(excel_sheets=chosen)
        self.assertNotIn("Activate", " ".join(self.office.log))

    def test_a_sheet_that_cannot_be_put_back_in_front_does_not_stop_the_printing(self):
        """戻せないだけで、印刷ごと止めない。"""

        class Silent(Sheet):
            def Activate(self) -> None:
                raise ComError("Activate メソッドが失敗しました")

        self.put(Silent("売上"), Sheet("明細", size=WIDE, pages=0, in_front=(2, 1)))
        self.print()
        self.assertEqual(len(self.printed()), 2)

    def test_a_workbook_that_does_not_tell_its_front_sheet_is_still_printed(self):
        """どこへ戻すのか分からないだけで、印刷ごと止めない。"""
        front = self.put(Sheet("売上"), Sheet("経費")).ActiveSheet
        answers = itertools.chain([ComError("ActiveSheet プロパティを取得できません")], itertools.repeat(front))
        with mock.patch.object(Workbook, "ActiveSheet", mock.PropertyMock(side_effect=answers), create=True):
            self.print()
        self.assertEqual(len(self.printed()), 2)

    def test_a_sheet_that_is_only_just_wider_keeps_its_orientation(self):
        """ほぼ正方形の表が、数ミリの差で横になったり縦になったりしないように、5% までは横長と見ない。"""
        nearly = {
            "ほぼ正方形": {"size": (105, 100), "pages": (2, 1)},
            "少し横長": {"size": (106, 100), "pages": (2, 1)},
        }
        self.assertEqual(self.sideways(**nearly), {"少し横長"})

    def test_only_the_print_area_decides_the_orientation(self):
        """A4 縦の請求書の右に、計算用の列を並べたブックは多い。紙に出ない所まで見ると、縦の様式が横向きで出る。"""
        sheets = {
            "請求書": {"size": WIDE, "print_area": TALL, "pages": (2, 1)},
            "工程表": {"size": TALL, "print_area": WIDE, "pages": (2, 1)},
        }
        self.assertEqual(self.sideways(**sheets), {"工程表"})

    def test_a_print_area_of_whole_columns_or_rows_ends_where_the_writing_ends(self):
        """行が増えても直さずに済むように、印刷範囲を A:N と列ごと選ぶ人がいる。百万行の縦長と見ると、表が分かれる。

        1:300 と行ごと選んだ縦長の名簿は、逆に、1 万列の横長と見ると、縦向きに作ってあるのに横向きで出る。
        """
        sheets = {
            "集計": {"size": WIDE, "print_area": (400, WHOLE_COLUMN), "pages": (2, 1)},
            "名簿": {"size": TALL, "print_area": (200, WHOLE_COLUMN), "pages": (2, 1)},
            "行ごとの集計": {"size": WIDE, "print_area": (WHOLE_ROW, 200), "pages": (2, 1)},
            "行ごとの名簿": {"size": TALL, "print_area": (WHOLE_ROW, 400), "pages": (2, 1)},
        }
        self.assertEqual(self.sideways(**sheets), {"集計", "行ごとの集計"})

    def test_a_number_excel_cannot_give_turns_nothing(self):
        """何枚になるか分からないまま横にすると、1 枚に入っていた様式が崩れる。Excel は、でたらめな数も答える。"""
        odd = {
            "縦が 0": {"size": WIDE, "pages": (0, 1)},
            "横が 0": {"size": WIDE, "pages": (2, 0)},
            "どちらも 0": {"size": WIDE, "pages": 0, "breaks": ((0, 1), (1, 0))},
            "答えない": {"size": WIDE, "pages": None, "breaks": ((0, 1), (1, 0))},
            "列が答えない": {"size": WIDE, "pages": 2},
            "枚数より多い列": {"size": WIDE, "pages": 2, "breaks": (0, (7, 1))},
            "横だと枚数より多い列": {"size": WIDE, "pages": 4, "breaks": (0, (3, 9))},
        }
        self.assertEqual(self.sideways(**odd), set())

    def test_a_sheet_that_lets_nobody_turn_it_is_still_printed(self):
        """向きを変えられないだけで、印刷ごと止めない。ファイルの向きで出す。"""
        for stubborn in ({"refuse": ["Orientation"]}, {"unreadable": ["Orientation"]}):
            for chosen in ([], ["保護"]):
                with self.subTest(stubborn, chosen=chosen):
                    self.office.printouts.clear()
                    self.put(Sheet("保護", size=WIDE, pages=(2, 1), **stubborn))
                    self.print(excel_sheets=chosen)
                    self.assertEqual([part for part, _, _ in self.printed()], ["保護"])

    def test_sheets_that_fit_are_not_made_to_wait(self):
        """向きを変えて数え直すと、1 シートに 1 秒近くかかる。30 シートの様式集では、刷り始めるまで 30 秒待たされる。"""
        sheets = [Sheet("様式", size=WIDE), Sheet("名簿", size=TALL, pages=9), Sheet("横", size=WIDE, landscape=True)]
        self.put(*sheets)
        self.print()
        self.assertEqual([sheet.Name for sheet in sheets if "Orientation" in sheet.PageSetup._written], [])

    def test_when_asked_only_the_workbooks_the_user_agreed_to_are_turned(self):
        """「確認してから」では、チェックを付けたブックだけ向きを変える。外したブックを勝手に変えない。"""
        self.context.settings.excel_orientation_mode = "ask"
        for agreed, expected in ((True, LANDSCAPE), (False, PORTRAIT)):
            with self.subTest(agreed=agreed):
                self.put(Sheet("横長", size=WIDE, pages=(2, 1)))
                self.print(excel_auto_orientation=agreed)
                self.assertEqual(self.orientations()["横長"], expected)

    def test_turned_off_it_never_touches_the_orientation(self):
        """自分で向きを決めて保存している人の設定は、前にきいたときの答えが残っていても変えない。"""
        self.context.settings.excel_orientation_mode = "none"
        self.put(Sheet("横長", size=WIDE, pages=(2, 1)))
        self.print(excel_auto_orientation=True)
        self.assertEqual(self.orientations(), {"横長": PORTRAIT})


class CenteringTest(ExcelBackendTest):
    def test_every_sheet_is_centred_on_the_paper(self):
        """片側に寄って出ると、とじ穴をあけたときに文字が欠ける。"""
        for sheets in ([], ["売上"]):
            with self.subTest(sheets=sheets):
                self.office.printouts.clear()
                self.put(Sheet("売上"))
                self.print(excel_sheets=sheets)
                setup = self.office.printouts[0].setup
                self.assertEqual((setup["CenterHorizontally"], setup["CenterVertically"]), (True, True))

    def test_a_sheet_that_refuses_centring_is_still_printed(self):
        """保護されたシートは設定を変えさせない。中央に寄せられないだけで、印刷は止めない。"""
        self.put(Sheet("保護", refuse=["CenterHorizontally"]), Sheet("保護2", refuse=["CenterVertically"]))
        self.print()
        self.assertEqual([part for part, _, _ in self.printed()], ["保護", "保護2"])
        first, second = (out.setup for out in self.office.printouts)
        self.assertTrue(first["CenterVertically"])
        self.assertTrue(second["CenterHorizontally"])


class CleanUpTest(ExcelBackendTest):
    """どう終わっても、見えない Excel を残さない（残っていないことは tearDown が毎回確かめる）。"""

    def test_the_users_file_is_opened_read_only_and_never_saved(self):
        """向きや余白を変えたまま保存すると、利用者のブックが書き換わる。"""
        book = self.office.files[BOOK]
        self.print()
        self.assertIs(book.read_only, True)
        self.assertIs(book.closed_with, False)
        self.assert_order("CoInitialize", "DispatchEx Excel", "Open", "PrintOut", "Close", "Quit", "CoUninitialize")

    def test_excel_is_closed_even_when_printing_fails(self):
        """失敗のたびに Excel が 1 つずつ残ると、数十件の一括印刷のあとで PC が動かなくなる。"""
        self.put(Sheet("売上"), print_error=ComError("プリンターがオフラインです"))
        with self.assertRaisesRegex(ComError, "オフライン"):
            self.print()
        self.assert_order("PrintOut", "Close", "Quit", "CoUninitialize")

    def test_a_workbook_that_cannot_be_opened_fails_with_the_reason(self):
        """壊れたファイルや、消えたファイル。黙って「完了」にしない。"""
        self.office.files[BOOK] = ComError("ファイル形式が正しくありません")
        with self.assertRaisesRegex(ComError, "ファイル形式"):
            self.print()
        self.assert_order("Open", "Quit", "CoUninitialize")

    def test_a_pc_without_excel_fails_instead_of_pretending_to_print(self):
        """Excel の無い PC でも、何も出ないまま「完了」にはしない。"""
        self.office.not_installed = {"Excel.Application"}
        for action in (self.print, lambda: self.backend.list_sheets(BOOK)):
            with self.assertRaisesRegex(ComError, "クラスが登録されていません"):
                action()
        self.assertEqual(self.office.log.count("CoUninitialize"), 2)

    def test_a_missing_pywin32_is_reported_in_words(self):
        """部品の欠けた配布物を出してしまったときに、原因が画面に出る（英語の ImportError だけにしない）。"""
        self.replace_module("pythoncom", None)
        for action in (self.print, lambda: self.backend.list_sheets(BOOK)):
            with self.assertRaisesRegex(RuntimeError, "Excel 印刷には pywin32 が必要です"):
                action()

    def test_a_workbook_the_user_opens_meanwhile_stays_open(self):
        """エクスプローラーから開いたブックは、印刷に使う見えない Excel に入る。終わらせると、打ちかけで消える。"""
        self.office.opened_by_the_user[BOOK] = "書類"
        self.print()
        self.backend.list_sheets(BOOK)
        self.assertEqual([app.running for app in self.office.apps], [True, True])

    def test_an_excel_that_is_handed_over_prints_to_the_usual_printer(self):
        """伝票プリンターを選んだまま渡すと、利用者が自分の表を印刷したときに、そちらへ出る。

        もう打ち始めていて、断られても、答えるまで聞き直す。
        """
        self.office.opened_by_the_user[BOOK] = "書類"
        self.office.files[BOOK].typing_after = [False] * 3
        self.print(printer_name=SLIPS)
        self.assertEqual({printer for _, _, printer in self.printed()}, {SLIPS})
        self.assertEqual(self.office.apps[0].ActivePrinter, f"{USUAL} on Ne00:")

    def test_the_window_does_not_freeze_for_an_excel_that_is_being_typed_into(self):
        """シートの名前は、画面を止めて読む。セルに打っている途中の Excel を何十秒も待つと、「応答なし」になる。"""
        self.office.files[BOOK].typing_after = itertools.repeat(False)
        self.office.opened_by_the_user[BOOK] = "書類"
        self.assertEqual(self.backend.list_sheets(BOOK), ["売上", "経費", "メモ"])
        self.assertTrue(1 < self.office.waited < 3, self.office.waited)
        self.office.apps.clear()  # 答えないままなので、確認の窓は戻せていない

    def test_trouble_while_closing_neither_fails_a_printed_job_nor_leaves_excel_behind(self):
        """共有フォルダーが切れると、閉じるところでエラーになる。紙は出ているのに「失敗」と言うと、もう一度印刷される。"""
        self.office.files[BOOK].close_error = ComError("サーバーに接続できません")
        self.office.quit_error = ComError("RPC サーバーを利用できません")
        self.print()
        self.assertEqual(len(self.printed()), 3)
        self.assertEqual(self.backend.list_sheets(BOOK), ["売上", "経費", "メモ"])
        self.assertEqual(self.office.log.count("Quit"), 2)

    def test_the_reason_of_a_failure_is_not_replaced_by_the_trouble_while_closing(self):
        """Excel が落ちると、閉じるのも失敗する。見せるのは、はじめの理由のほう。"""
        self.put(Sheet("売上"), print_error=ComError("プリンターがオフラインです"))
        self.office.files[BOOK].close_error = ComError("RPC サーバーを利用できません")
        with self.assertRaisesRegex(ComError, "オフライン"):
            self.print()


if __name__ == "__main__":
    unittest.main()
