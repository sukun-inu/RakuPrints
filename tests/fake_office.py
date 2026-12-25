"""Office（COM）と win32print の偽物。印刷のテストは、本物の Excel もプリンターも触らずに、これで動かす。

`OfficeTestCase` を使うと、`import pythoncom`・`import win32com.client`・`import win32print` が全部ここの偽物になる。

- `self.office.files["C:/a.xlsx"] = Workbook(Sheet("売上"))` … 開けるファイルを置く（例外を置くと、開いたときに投げる）
- `self.office.printouts` … 紙に出たもの。**印刷した瞬間**のプリンター・部数・用紙・向きを写してある
- `self.office.log` … 起きた順（CoInitialize → DispatchEx → Open → PrintOut → Close → Quit → CoUninitialize）
- `self.office.win32print` … Windows のプリンターの一覧と「いつものプリンター」

テストが終わるときに、開きっぱなしの文書・残った Office・元に戻っていない COM が無いかを必ず確かめる。残ると、見えない
Excel が利用者の PC に居座り、ファイルが「使用中」のままになる。

本物と同じにしてあること（どれも、型ライブラリーと pywin32 で確かめたもの）:

- PowerPoint の `Application.ActivePrinter` は読み取り専用で、書けるのは `PrintOptions.ActivePrinter`
- 裏で印刷している数（`BackgroundPrintingStatus`）を答えるのは Word だけ。PowerPoint は、裏で印刷させるか
  （`PrintOptions.PrintInBackground`）を選べるだけで、終わったかどうかは聞けない
- PowerPoint の `DisplayAlerts` は True / False ではなく、2（出す）と 1（出さない）
- PowerPoint は、窓を隠す指示を断る（そのときの言葉が PPINTL.DLL に入っている。断らないこともあるかもしれないが、
  本物を起こさないと分からない）。自動操作で起こしたものは、はじめから窓を出さない（Microsoft の説明）
- PowerPoint は 1 つしか起動せず、DispatchEx は、もう動いているものを返す（これも Microsoft の説明）。次の 3 つで、
  ほかでも使っている PC になる。それを終わらせたり、設定を変えたままにしたりしていないかは、テストが終わるときに
  必ず確かめる
  - `office.users_presentations = 1`: 利用者が資料を開いている
  - `office.users_powerpoint = True`: 利用者の窓は出ているが、資料は無い（起動したばかりや、保護ビュー）
  - `office.other_presentations = 1`: このアプリの別の仕事（ページ数・プレビュー）が、窓を出さずに資料を開いている
- エクスプローラーから開いた書類は、もう動いている Excel や Word の中で開く。`office.opened_by_the_user[path] = "書類"`
  （か "保護ビュー"）で、このアプリが path を開いている間に、利用者の書類がその Office に入ってきて、窓が出る。それごと
  終わらせたり、確認の窓を止めたまま渡したりしていないかは、テストが終わるときに必ず確かめる
- 利用者がセルに打っているあいだ、Excel は、何を頼んでも断る（これも Microsoft の説明）。Word も、窓を出して返事を
  待っているあいだは、同じ。`app.answers = iter([False] * 3)` で、次の 3 回を断る。文書の `typing_after` に書くと、その
  文書を閉じた直後からになる。聞き直すあいだの時計は偽物で、待った秒数が `office.waited` に残る
- Excel は、プリンターを自分の書き方（「名前 on Ne01:」）で答える。番号は、Windows が利用者ごとに付けたもので、
  プリンターのポート（USB001 など）とは違う。ほかの書き方を受け取るかは、PC によって違う（`refused_printers`）
- Excel は、「ページ レイアウト」の表示で保存したブックの、前に出ていないシートを、書いてあっても 0 枚と答える
  （国の様式で確かめた）。`Sheet(pages=0, in_front=4)` と書く。前に出すと、そのシートのマクロが動く。印刷の前に動く
  マクロは「前に出ているシート」に書くことがあるので、刷った瞬間に前にあったものを `Printout.front` に残す
- 印刷範囲を A:N のように列ごと選ぶと、Excel は、いちばん下の行までの高さを答える。1:300 のように行ごと選ぶと、
  いちばん右の列までの幅を答える（どちらも国の様式で確かめた）。`Sheet(print_area=(幅, WHOLE_COLUMN))`、
  `Sheet(print_area=(WHOLE_ROW, 高さ))` と書く
- Word でプリンターを選ぶと、Windows の既定のプリンターまで、それに変わる（これも Microsoft の説明）
- Word の余白は 0〜1584 ポイントで、外れると断る。章ごとに違う値は 9999999 と答える（これも Microsoft の説明）
- Word の用紙の番号（`PageSetup.PaperSize`）は、当てにならない。日本の B4 の書類を、B4（10）ではなく「ユーザー設定」
  （41）と答え、縦のページと横のページが交ざった A4 の書類は、9999999 と答える（どちらも国の様式で確かめた）。前は、
  それで断っていた。だから、ここには置いていない。大きさ（`PageWidth`・`PageHeight`）を、章（`Sections`）ごとに聞く
- Excel の用紙の番号は、A3・A4・A5・B4 なら、そのとおり答える。ただし、A4 なのに 256（ユーザー設定）と答える様式がある
  （どちらも国の様式で確かめた）。複合機が、自分の番号で保存したもの。大きさを聞く口は、Excel には無い
- `win32com.client.constants` は、makepy を動かしていない PC では空。`generate_constants()` で動かした PC になる
- `win32print` に `DC_PAPERNAMES` は無く（あるのは win32con）、`DeviceCapabilities` はポートに None を受け取らない
"""

from __future__ import annotations

import os
import sys
import threading
from dataclasses import dataclass, field
from pathlib import PureWindowsPath
from types import ModuleType, SimpleNamespace
from typing import Any, Callable, Iterable, Iterator

import win32event

from app.backend import office_utils, printer_utils
from app.model.print_job import DuplexMode, FileType, PrintJob
from tests.support import AppTestCase

USUAL = "いつもの複合機"
SLIPS = "伝票プリンター"

EXCEL_CONSTANTS = {
    "xlPaperLetter": 1,
    "xlPaperLegal": 5,
    "xlPaperA3": 8,
    "xlPaperA4": 9,
    "xlPaperA5": 11,
    "xlPaperB4": 12,
    "xlPaperB5": 13,
    "xlPortrait": 1,
    "xlLandscape": 2,
}
WORD_CONSTANTS = {"wdStatisticPages": 2}
WORD_UNDEFINED = 9999999  # 章ごとに違うとき


ROWS, COLUMNS = 1_048_576, 16_384  # 1 枚のシートの、いちばん下の行と、いちばん右の列
WHOLE_COLUMN, WHOLE_ROW = ROWS * 17.25, COLUMNS * 54.0  # そこまでの高さと幅（ポイント）


class ComError(Exception):
    """pywintypes.com_error の代わり（COM が断ったときに飛んでくるもの）。"""

    hresult = -2147352567  # DISP_E_EXCEPTION（頼みは届いたが、中でエラーになった）


class Refused(ComError):
    """中身も見ずに断られた。はじめの番号は RPC_E_CALL_REJECTED。"""

    def __init__(self, hresult: int = -2147418111) -> None:
        super().__init__("呼び出し先が呼び出しを拒否しました。")
        self.hresult = hresult


@dataclass(frozen=True)
class Printout:
    """紙に出たもの 1 つ。`setup` は印刷した瞬間のページ設定の写し。"""

    path: str
    part: str  # シートの名前。文書まるごとなら ""
    copies: int
    printer: str
    setup: dict[str, Any] = field(default_factory=dict)
    background: bool = False
    front: str = ""  # 前に出ていたシート（Excel だけ）


class FakeWin32Print:
    PRINTER_ENUM_LOCAL = 2
    PRINTER_ENUM_CONNECTIONS = 4

    def __init__(self, log: list[str]) -> None:
        self._log = log
        self.ports = {USUAL: "USB001", SLIPS: "LPT1:, LPT2:"}
        self.without_number: set[str] = set()
        self.default = USUAL
        self.papers: dict[str, list[str]] = {}
        self.refused_as_default: set[str] = set()
        self.most_copies, self.sorts = 999, 1  # 1 件で頼める部数と、1 部ずつそろえられるか（1 か 0）
        self.capability_calls: list[str] = []
        self.open_handles: list[str] = []
        self.port_is_required = True

    def EnumPrinters(self, flags: int) -> list[tuple]:
        shared, local = self.PRINTER_ENUM_CONNECTIONS, self.PRINTER_ENUM_LOCAL
        return [
            (0x800000, f"{name},ドライバー,", name, "")
            for name in self.ports
            if flags & (shared if name.startswith("\\\\") else local)
        ]

    def number(self, name: str) -> str:
        """Windows が付けた番号。Excel は、これで呼ぶ。"""
        return f"Ne{list(self.ports).index(name):02}:" if name in {*self.ports} - self.without_number else ""

    def GetProfileVal(self, section: str, name: str, default: str) -> str:
        """これだけは win32api のもの。"""
        if section != "Devices":
            raise ComError("聞いている所が違います")
        return f"winspool,{self.number(name)}" if self.number(name) else default

    def GetDefaultPrinter(self) -> str:
        if not self.default:
            raise ComError("既定のプリンターがありません")
        return self.default

    def SetDefaultPrinter(self, name: str) -> None:
        if name not in self.ports or name in self.refused_as_default:
            raise ComError("プリンター名が無効です")
        self.default = name
        self._log.append(f"SetDefaultPrinter {name}")

    def OpenPrinter(self, name: str) -> str:
        if name not in self.ports:
            raise ComError("プリンター名が無効です")
        self.open_handles.append(name)
        return name

    def GetPrinter(self, handle: str, level: int) -> dict:
        if handle not in self.open_handles or level != 2:
            raise ComError("ハンドルが無効です")
        return {"pPrinterName": handle, "pPortName": self.ports[handle]}

    def ClosePrinter(self, handle: str) -> None:
        self.open_handles.remove(handle)

    def DeviceCapabilities(self, name: str, port: str, capability: int) -> Any:
        if port is None and self.port_is_required:
            raise TypeError("None is not a valid string in this context")
        self.capability_calls.append(name)
        if name not in self.papers:
            raise ComError("プリンター名が無効です")
        answers = {16: list(self.papers[name]), 18: self.most_copies, 22: self.sorts}
        if capability not in answers:
            raise ComError("聞いているものが違います")
        return answers[capability]


class PageSetup:
    """書かれた値を持っておく。`refuse` の名前は書くと断り、`unreadable` の名前は読むと断る。"""

    def __init__(self, refuse: Iterable[str] = (), unreadable: Iterable[str] = (), **values: Any) -> None:
        self.__dict__.update({name: value for name, value in values.items() if name not in set(unreadable)})
        self.__dict__["_refuse"] = set(refuse)
        self.__dict__["_unreadable"] = set(unreadable)
        self.__dict__["_written"] = []  # 書かれた名前。本物では、向きを 1 度変えるのに 0.5 秒かかる

    def __setattr__(self, name: str, value: Any) -> None:
        self._written.append(name)
        if name in self._refuse:
            raise ComError(f"{name} を設定できません")
        if name.endswith("Margin") and not 0 <= value <= 1584:
            raise ComError("値が有効範囲にありません。")
        self.__dict__[name] = value

    def __getattr__(self, name: str) -> Any:
        if name in self.__dict__.get("_unreadable", ()):
            raise ComError(f"{name} を取得できません")
        raise AttributeError(name)

    def snapshot(self) -> dict[str, Any]:
        return {name: value for name, value in self.__dict__.items() if not name.startswith("_") and name != "Pages"}


class OfficeFile:
    """開ける文書に共通のもの。開いたとき・閉じたときのことを覚えておく。"""

    print_error: Exception | None = None
    close_error: Exception | None = None  # 閉じはするが、エラーも返す（通信の切れた共有フォルダーなど）
    app: FakeApp | None = None
    path = ""
    is_open = False
    read_only = False
    closed_with: Any = None  # Close に渡された「保存するか」
    typing_after: Iterable[bool] = ()  # 閉じた直後に、利用者が打ち始める。頼みごとに、答えるか

    def _close(self, save_changes: Any) -> None:
        self.closed_with = save_changes
        self.is_open = False
        self.app.office.log.append("Close")
        self.app.answers = iter(self.typing_after)
        if self.close_error is not None:
            raise self.close_error

    def _print(self, part: str, copies: int, setup: dict[str, Any], background: bool = False, front: str = "") -> None:
        office = self.app.office
        office.log.append(f"PrintOut {part}".rstrip())
        if self.print_error is not None:
            raise self.print_error
        printer = self.app.effective_printer()
        office.printouts.append(Printout(self.path, part, copies, printer, setup, background, front))


class Count:
    """ページや改ページの数。（縦向きのとき, 横向きのとき）の組なら、聞かれたときの向きで答える。"""

    def __init__(self, setup: PageSetup, answer: int | tuple[int, int]) -> None:
        self._setup, self._answer = setup, answer

    @property
    def Count(self) -> int:
        return self._answer if isinstance(self._answer, int) else self._answer[self._setup.Orientation - 1]


class Sheet:
    """`size` は使っている範囲の幅と高さ。`print_area` は、印刷範囲を決めてあるときの、その幅と高さ。

    `pages` が None なら Pages に答えず、`breaks`（横・縦の改ページ）だけ。どの数も、`Count` に書いた組にできる。
    `in_front` は、前に出したあとで答えるページの数。`landscape` は、横向きで保存してあるシート。
    """

    VISIBLE, HIDDEN = -1, 0  # xlSheetVisible, xlSheetHidden

    def __init__(
        self,
        name: str,
        size: tuple[float, float] = (100, 200),
        pages: int | tuple[int, int] | None = 1,
        breaks: tuple[int | tuple[int, int], int | tuple[int, int]] | None = None,
        paper: int = EXCEL_CONSTANTS["xlPaperA4"],
        refuse: Iterable[str] = (),
        unreadable: Iterable[str] = (),
        print_area: tuple[float, float] | None = None,
        hidden: bool = False,
        landscape: bool = False,
        in_front: int | tuple[int, int] | None = None,
    ) -> None:
        self.Name = name
        self.Visible = self.HIDDEN if hidden else self.VISIBLE
        self.UsedRange = SimpleNamespace(Width=size[0], Height=size[1])
        self._print_area = print_area
        self.PageSetup = PageSetup(
            refuse,
            unreadable,
            PaperSize=paper,
            Orientation=2 if landscape else 1,
            CenterHorizontally=False,
            CenterVertically=False,
            PrintArea="$A$1:$H$50" if print_area else "",
        )
        if pages is not None:
            self.PageSetup.Pages = Count(self.PageSetup, pages)
        if breaks is not None:
            self.HPageBreaks, self.VPageBreaks = (Count(self.PageSetup, answer) for answer in breaks)
        self._in_front = in_front
        self.Rows, self.Columns = SimpleNamespace(Count=ROWS), SimpleNamespace(Count=COLUMNS)
        self.book: Workbook | None = None

    @property
    def Application(self) -> FakeApp:
        return self.book.app

    def Activate(self) -> None:
        if self.Application.EnableEvents:
            self.Application.office.problems.append("シートのマクロを動かした（窓を出されると、返事を待って固まる）")
        self.Application.office.log.append(f"Activate {self.Name}")
        if self._in_front is not None:
            self.PageSetup.Pages = Count(self.PageSetup, self._in_front)
        self.book.ActiveSheet = self

    def Range(self, address: str) -> SimpleNamespace:
        if not address or address != self.PageSetup.PrintArea:
            raise ComError(f"{address} という範囲はありません")
        width, height = self._print_area
        rows, columns = SimpleNamespace(Count=round(height / 17.25)), SimpleNamespace(Count=round(width / 54))
        return SimpleNamespace(Width=width, Height=height, Rows=rows, Columns=columns)

    def PrintOut(self, Copies: int = 1) -> None:
        self.book._print(self.Name, Copies, self.PageSetup.snapshot(), front=self.book.ActiveSheet.Name)


class Worksheets:
    def __init__(self, sheets: tuple[Sheet, ...]) -> None:
        self._sheets = sheets

    def __iter__(self) -> Iterator[Sheet]:
        return iter(self._sheets)

    def __call__(self, name: str) -> Sheet:
        for sheet in self._sheets:
            if sheet.Name == name:
                return sheet
        raise ComError("インデックスが有効範囲にありません。")


class Workbook(OfficeFile):
    """`charts` はグラフだけのシート。Worksheets には出てこないが、ブックまるごとの印刷では紙に出る。

    隠したシートは逆で、Worksheets には出てくるが、ブックまるごとの印刷では紙に出ない。
    """

    def __init__(self, *sheets: Sheet, charts: Iterable[str] = (), print_error: Exception | None = None) -> None:
        self.Worksheets = Worksheets(sheets)
        self._charts = tuple(charts)
        self.Charts = SimpleNamespace(Count=len(self._charts))
        self.print_error = print_error
        self.ActiveSheet = next(iter(sheets), None)
        for sheet in sheets:
            sheet.book = self

    def PrintOut(self, Copies: int = 1) -> None:
        for sheet in self.Worksheets:
            if sheet.Visible == Sheet.VISIBLE:
                self._print(sheet.Name, Copies, sheet.PageSetup.snapshot(), front=self.ActiveSheet.Name)
        for name in self._charts:
            self._print(name, Copies, {})

    def Close(self, SaveChanges: Any = None) -> None:
        self._close(SaveChanges)


class Document(OfficeFile):
    """`papers` は、章ごとの用紙の大きさ（ポイント）。はじめの値は、Word が A4 の縦の書類に答えるもの。"""

    def __init__(
        self,
        pages: int = 1,
        papers: Iterable[tuple[float, float]] = ((595.3, 841.9),),
        print_error: Exception | None = None,
        **setup: Any,
    ) -> None:
        sizes = [PageSetup(PageWidth=width, PageHeight=height) for width, height in papers]
        self.Sections = [SimpleNamespace(PageSetup=size) for size in sizes]
        values: dict[str, Any] = {"LeftMargin": 85.0, "RightMargin": 85.0, "MirrorMargins": False}
        for name in ("PageWidth", "PageHeight"):
            answers = {getattr(size, name) for size in sizes}
            values[name] = answers.pop() if len(answers) == 1 else WORD_UNDEFINED
        self.PageSetup = PageSetup(**{**values, **setup})
        self._pages = pages
        self.print_error = print_error

    def ComputeStatistics(self, statistic: int) -> int:
        # ほかの番号は、語数や文字数。取り違えると「3 ページ」が「3500 ページ」になる。
        return self._pages if statistic == WORD_CONSTANTS["wdStatisticPages"] else 3500

    def PrintOut(self, Background: bool = True, Copies: int = 1) -> None:
        self._print("", Copies, self.PageSetup.snapshot(), Background)

    def Close(self, SaveChanges: Any = None) -> None:
        self._close(SaveChanges)


class PrintOptions(PageSetup):
    """資料といっしょに保存してある刷り方。本物に無い名前へ書くと断る（あるものは、PowerPoint の部品の目録で見た）。"""

    def __setattr__(self, name: str, value: Any) -> None:
        if name not in self.__dict__:
            raise AttributeError(name)
        super().__setattr__(name, value)


class Slides:
    """`comments` は、前のスライドから順に、付いているコメントの数。None なら、聞いても答えない。"""

    def __init__(self, count: int, comments: Iterable[int] | None) -> None:
        self.Count = count
        self._comments = comments

    def __iter__(self) -> Iterator[Any]:
        if self._comments is None:
            raise ComError("コメントを読めません")
        return iter([SimpleNamespace(Comments=SimpleNamespace(Count=number)) for number in self._comments])


class Presentation(OfficeFile):
    """大きさはポイント。はじめの値は、PowerPoint の「A4 210x297 mm」（横）。`saved` は、保存してある刷り方。

    書いていないものは、刷り方を 1 つでも保存した資料に、本物が答えた値にする（用紙に合わせない、非表示スライドは
    出さない）。何も保存していない資料なら、本物は、どちらも「する」と答える。コメントは、どちらの資料でも「刷る」。
    """

    def __init__(
        self,
        slides: int = 1,
        size: tuple[float, float] = (841.89, 595.28),
        print_error: Exception | None = None,
        refuse: Iterable[str] = (),
        comments: Iterable[int] | None = (),
        **saved: Any,
    ) -> None:
        self.PageSetup = SimpleNamespace(SlideWidth=size[0], SlideHeight=size[1])
        usual = {"OutputType": 1, "RangeType": 1, "PrintHiddenSlides": False, "FitToPage": False, "PrintComments": True}
        self.PrintOptions = PrintOptions(refuse, ActivePrinter="", PrintInBackground=True, **{**usual, **saved})
        self.Slides = Slides(slides, comments)
        self.with_window: Any = True
        self.print_error = print_error

    @property
    def Windows(self) -> SimpleNamespace:
        return SimpleNamespace(Count=1 if self.with_window else 0)

    def PrintOut(self, Copies: int = 1) -> None:
        if self.PrintOptions.ActivePrinter:
            self.app.printer = self.PrintOptions.ActivePrinter
        self._print("", Copies, self.PrintOptions.snapshot(), bool(self.PrintOptions.PrintInBackground))

    # PowerPoint の Close は「保存するか」を受け取らない（渡すと落ちる）。
    def Close(self) -> None:
        self._close(False)


class UsersPresentation:
    """利用者が窓で開いている資料。触ってよいのは、窓があるかを見るところまで。"""

    def __init__(self, office: FakeOffice) -> None:
        self._office = office
        self.Windows = SimpleNamespace(Count=1)

    def __getattr__(self, name: str) -> Any:
        self._office.problems.append(f"利用者が開いている資料に触った: {name}")
        raise ComError(name)


class FakeApp:
    """Office のアプリ 1 つ。COM と同じく、無い性質を読むと AttributeError になる。"""

    in_use_elsewhere = False
    ALERTS_ON: Any = True
    ALERTS_OFF: tuple = (False,)

    def __init__(self, office: FakeOffice) -> None:
        self.office = office
        self.Visible: Any = None
        self.DisplayAlerts: Any = self.ALERTS_ON
        self.printer = ""
        self.running = True
        self.guests: list[str] = []  # 利用者が開いて、ここに入ってきたもの

    def effective_printer(self) -> str:
        """この瞬間に印刷したら出てくるプリンター。何も選んでいなければ、Windows の「いつものプリンター」。"""
        return self.printer or self.office.win32print.default

    def choose(self, name: str) -> None:
        if name in self.office.refused_printers:
            raise ComError("ActivePrinter プロパティを設定できません。")
        self.printer = name
        self.office.log.append(f"ActivePrinter {name}")

    def _open(self, path: str, read_only: Any) -> Any:
        office = self.office
        office.log.append(f"Open {path}")
        if self.Visible is not False and not self.in_use_elsewhere:
            office.problems.append("Office の画面が利用者に見えたまま、ファイルを開いた")
        if self.DisplayAlerts not in self.ALERTS_OFF:
            office.problems.append("Office の確認の窓を止めずに、ファイルを開いた（見えない窓の返事を待って固まる）")
        found = office.files.get(path) or office.copies.get(PureWindowsPath(path).name)
        found = found or ComError(f"{path} が見つかりません。")
        if isinstance(found, Exception):
            raise found
        found.app, found.path, found.is_open, found.read_only = self, path, True, read_only
        office.opened.append(found)
        office.while_opening.get(path, lambda: None)()
        if path in office.opened_by_the_user:
            self.guests.append(office.opened_by_the_user[path])
            self.Visible = True
        return found

    def Quit(self) -> None:
        if any(file.is_open and file.app is self for file in self.office.opened):
            self.office.problems.append("文書を開いたまま Office を終わらせた")
        if self.guests:
            self.office.problems.append("利用者があとから開いた書類ごと、Office を終わらせた")
        self.running = False
        self.office.log.append("Quit")
        if self.office.quit_error is not None:
            raise self.office.quit_error

    def crash(self) -> None:
        """壊れた文書などで、Office ごと落ちる。プロセスはもう無いので、開いていた文書も残らない。"""
        for file in self.office.opened:
            if file.app is self:
                file.is_open, file.closed_with = False, False
        self.running = False
        self.office.log.append("Crash")
        self.__class__ = CrashedApp


class CrashedApp(FakeApp):
    """落ちたあとの Office。何を頼んでも、何を聞いても断られる。"""

    def __getattribute__(self, name: str) -> Any:
        if name in ("office", "running", "__class__", "__dict__"):
            return super().__getattribute__(name)
        raise ComError("RPC サーバーを利用できません。")


class SeparateApp(FakeApp):
    """Excel と Word。DispatchEx のたびに、新しく起動する。利用者の書類は、あとから入ってくることがある。"""

    answers: Iterator[bool] = iter(())  # 呼ばれるたびに、答えるか。尽きたら、いつも答える
    refusal: Exception = Refused()

    def _ask(self, name: str) -> None:
        is_com = name[0].isupper() and not name.isupper()  # Visible や Quit。偽物だけのもの（ALERTS_ON など）は違う
        if is_com and not next(self.answers, True):
            self.office.log.append(f"Refused {name}")
            raise self.refusal

    def __getattribute__(self, name: str) -> Any:
        if name != "_ask":
            self._ask(name)
        return super().__getattribute__(name)

    def __setattr__(self, name: str, value: Any) -> None:
        self._ask(name)
        super().__setattr__(name, value)

    @property
    def in_use_elsewhere(self) -> bool:
        return bool(self.guests)

    def count(self) -> int:
        return sum(file.is_open and file.app is self for file in self.office.opened) + self.guests.count("書類")

    @property
    def ProtectedViewWindows(self) -> SimpleNamespace:
        return SimpleNamespace(Count=self.guests.count("保護ビュー"))


class ExcelApp(SeparateApp):
    def __init__(self, office: FakeOffice) -> None:
        super().__init__(office)
        self.printer = office.printer_excel_starts_with

    def active_printer(self) -> str:
        name = self.effective_printer()
        return f"{name} on {self.office.win32print.number(name)}"

    def choose(self, name: str) -> None:
        windows = self.office.win32print
        for printer, ports in windows.ports.items():
            if name in (printer, *(f"{printer} on {end}" for end in (windows.number(printer), ports.split(",")[0]))):
                super().choose(name)
                self.printer = printer
                return
        raise ComError("ActivePrinter プロパティを設定できません。")

    ActivePrinter = property(active_printer, choose)

    @staticmethod
    def Intersect(first: SimpleNamespace, second: SimpleNamespace) -> SimpleNamespace:
        """重なるところ。どちらも、左上から始まっていることにする。"""
        return SimpleNamespace(Width=min(first.Width, second.Width), Height=min(first.Height, second.Height))

    UserControl = False  # このままだと、手を放したときに終わる
    EnableEvents = True  # False だと、ブックやシートのマクロが、ひとりでに動かない

    @property
    def Workbooks(self) -> SimpleNamespace:
        return SimpleNamespace(
            Open=lambda Filename, ReadOnly=False: self._open(Filename, ReadOnly),
            Count=self.count(),
        )


class WordApp(SeparateApp):
    UserControl = property(lambda self: bool(self.Visible))  # 書き換えられない

    def choose(self, name: str) -> None:
        super().choose(name)
        self.office.win32print.default = name

    ActivePrinter = property(FakeApp.effective_printer, choose)

    @property
    def Documents(self) -> SimpleNamespace:
        return SimpleNamespace(
            Open=lambda FileName, ReadOnly=False: self._open(FileName, ReadOnly),
            Count=self.count(),
        )

    @property
    def BackgroundPrintingStatus(self) -> int:
        self.office.log.append("BackgroundPrintingStatus")
        return next(self.office.background, 0)


class PowerPointApp(FakeApp):
    ActivePrinter = property(FakeApp.effective_printer)
    ALERTS_ON = 2  # ppAlertsAll
    ALERTS_OFF = (False, 1)  # 1 は ppAlertsNone

    @property
    def in_use_elsewhere(self) -> bool:
        return self.Visible or self.office.other_presentations > 0

    @property
    def Visible(self) -> bool:
        return self.office.users_powerpoint or self.office.users_presentations > 0

    @Visible.setter
    def Visible(self, value: Any) -> None:
        if value is not None:
            raise ComError("アプリケーション ウィンドウを非表示に設定することはできません。")

    def Quit(self) -> None:
        if self.in_use_elsewhere:
            self.office.problems.append("ほかでも使っている PowerPoint を、作業ごと終わらせた")
        super().Quit()

    @property
    def Presentations(self) -> SimpleNamespace:
        def open_(FileName: str, ReadOnly: Any = False, Untitled: Any = False, WithWindow: Any = True) -> Any:
            if FileName in self.office.users_slides:  # Microsoft 365（2508 から）は、2 つ目を開かない
                self.office.log.append(f"Open {FileName}")
                return UsersPresentation(self.office)
            presentation = self._open(FileName, ReadOnly)
            presentation.with_window = WithWindow
            return presentation

        ours = sum(file.is_open and file.app is self for file in self.office.opened)
        others = self.office.users_presentations + self.office.other_presentations
        return SimpleNamespace(Open=open_, Count=others + ours)


class FakeOffice:
    APPS = {
        "Excel.Application": ExcelApp,
        "Word.Application": WordApp,
        "PowerPoint.Application": PowerPointApp,
    }

    def __init__(self) -> None:
        self.log: list[str] = []
        self.problems: list[str] = []
        self.files: dict[str, OfficeFile | Exception] = {}
        self.copies: dict[str, OfficeFile] = {}  # アプリが作って開く写しの中身。場所は決まらないので、名前で引く
        self.opened: list[Any] = []
        self.printouts: list[Printout] = []
        self.apps: list[Any] = []
        self.not_installed: set[str] = set()
        self.refused_printers: set[str] = set()
        self.printer_excel_starts_with = ""  # 起きたときから選んであるもの。空なら、Windows の既定
        self.users_presentations = 0  # 利用者が自分で開いている資料の数
        self.users_slides: set[str] = set()  # そのうち、開くと、利用者の開いているものがそのまま返ってくるファイル
        self.users_powerpoint = False  # 資料は無くても、利用者の PowerPoint の窓が出ている
        self.other_presentations = 0  # このアプリの別の仕事が、窓を出さずに開いている資料の数
        self.opened_by_the_user: dict[str, str] = {}  # このファイルを開いている間に、利用者が開いたもの
        self.while_opening: dict[str, Callable[[], None]] = {}  # このファイルを開いている間に、ほかで起きること
        self.quit_error: Exception | None = None  # 終わりはするが、エラーも返す
        self.background: Iterator[int] = iter(())  # Word の「裏で印刷中の数」。尽きたら 0
        self.waited = 0.0  # 断られて、聞き直すまでに待った秒数
        self.constants = SimpleNamespace()
        self.win32print = FakeWin32Print(self.log)
        self._com_users: dict[int, int] = {}

    def wait(self, seconds: float) -> None:
        if seconds <= 0:
            self.problems.append("休まずに聞き続けた（CPU を使い切る）")
        self.waited += seconds or 1
        if self.waited > 1000:
            self.problems.append("いつまでも待っている")
            raise ComError("テストを終わらせる")

    def generate_constants(self) -> None:
        """makepy を動かしたことのある PC にする（xlPaperA4 などの名前が引ける）。"""
        self.constants.__dict__.update({**EXCEL_CONSTANTS, **WORD_CONSTANTS})

    def CoInitialize(self) -> None:
        thread = threading.get_ident()
        self._com_users[thread] = self._com_users.get(thread, 0) + 1
        self.log.append("CoInitialize")

    def CoUninitialize(self) -> None:
        self._com_users[threading.get_ident()] = self._com_users.get(threading.get_ident(), 0) - 1
        if any(app.running and not app.in_use_elsewhere for app in self.apps):
            self.problems.append("Office を残したまま COM を片付けた")
        self.log.append("CoUninitialize")

    def DispatchEx(self, progid: str) -> FakeApp:
        self.log.append(f"DispatchEx {progid}")
        if self._com_users.get(threading.get_ident(), 0) <= 0:
            raise ComError("CoInitialize は呼び出されていません。")
        if progid in self.not_installed:
            raise ComError("クラスが登録されていません")
        app = self.APPS[progid](self)
        self.apps.append(app)
        return app

    def Dispatch(self, progid: str) -> None:
        self.problems.append("利用者が開いている Office に相乗りした（終わらせると、利用者の作業ごと閉じる）")
        raise ComError(f"{progid} は DispatchEx で新しく起こすこと")

    def leftovers(self) -> list[str]:
        """片付け忘れと、してはいけないこと。何も無ければ空。"""
        found = list(self.problems)
        found += [f"開きっぱなし: {file.path}" for file in self.opened if file.is_open]
        found += [f"保存の確認が出る閉じ方: {file.path}" for file in self.opened if file.closed_with is not False]
        for app in self.apps:
            if app.running and not app.in_use_elsewhere:
                found.append(f"終わっていない: {type(app).__name__}")
            elif app.running and app.DisplayAlerts != app.ALERTS_ON:
                found.append(f"確認の窓を止めたまま、返した: {type(app).__name__}")
            elif app.running and app.guests and not app.UserControl:
                found.append(f"手を放すと、利用者の書類ごと終わる: {type(app).__name__}")
            elif app.running and not getattr(app, "EnableEvents", True):
                found.append(f"マクロを止めたまま、返した: {type(app).__name__}")
            elif app.running and app.guests and app.effective_printer() != self.win32print.default:
                found.append(f"この印刷のプリンターを選んだまま、渡した: {type(app).__name__}")
        found += ["CoInitialize と CoUninitialize の数が合わない"] if any(self._com_users.values()) else []
        found += [f"閉じていないプリンター: {name}" for name in self.win32print.open_handles]
        return found


class OfficeTestCase(AppTestCase):
    """COM と win32print が偽物になっているテストの土台。`self.office` で中身を決め、結果を見る。"""

    def setUp(self) -> None:
        super().setUp()
        self.office = FakeOffice()
        client = ModuleType("win32com.client")
        client.DispatchEx, client.Dispatch = self.office.DispatchEx, self.office.Dispatch
        client.constants = self.office.constants
        package = ModuleType("win32com")
        package.client = client
        self.replace_module("pythoncom", self.office)
        self.replace_module("win32com", package)
        self.replace_module("win32com.client", client)
        self.replace_module("win32print", self.office.win32print)
        self.patch(office_utils, "time", SimpleNamespace(monotonic=lambda: self.office.waited, sleep=self.office.wait))
        self.patch(printer_utils, "win32api", SimpleNamespace(GetProfileVal=self.office.win32print.GetProfileVal))
        # 同じ PC で並んで動くほかのテストや、本物のらーく印刷と、順番を待ち合わない。
        self.patch(printer_utils, "_LENT_MUTEX", f"RakuPrintTest-{os.getpid()}")
        self.patch(printer_utils, "_LENT_NOTE", f"RakuPrintTestNote-{os.getpid()}")
        self.patch(printer_utils, "_given_up", None)

    def tearDown(self) -> None:
        self.assertEqual(self.office.leftovers(), [])
        super().tearDown()

    def log_the_turns(self) -> None:
        """既定のプリンターを借りる順番を、取ったときと、渡したときも、`office.log` に書く。"""
        for name in ("WaitForSingleObject", "ReleaseMutex"):
            real = getattr(win32event, name)
            self.patch(
                win32event, name, lambda *args, name=name, real=real: self.office.log.append(name) or real(*args)
            )

    def replace_module(self, name: str, module: Any) -> None:
        """`import name` で得られるものを差し替える。None を渡すと「入っていない」になる。

        mock.patch.dict(sys.modules) は使わない。テストの間に初めて読み込まれた無関係のモジュールまで、戻すと消える。
        """
        before = sys.modules.get(name)
        sys.modules[name] = module

        def restore() -> None:
            if before is None:
                sys.modules.pop(name, None)
            else:
                sys.modules[name] = before

        self.addCleanup(restore)

    def printed(self) -> list[tuple[str, int, str]]:
        """紙に出たもの（シートか、ファイルの名前・部数・プリンター）を、出た順に。"""
        return [(out.part or PureWindowsPath(out.path).name, out.copies, out.printer) for out in self.office.printouts]

    def assert_order(self, *steps: str) -> None:
        """`steps` で始まる出来事が、この順に起きたこと（間にほかのことがあってもよい）。"""
        rest = list(self.office.log)
        for step in steps:
            position = next((index for index, line in enumerate(rest) if line.startswith(step)), None)
            self.assertIsNotNone(position, f"{step!r} がこの順に出てこない: {self.office.log}")
            rest = rest[position + 1 :]

    @staticmethod
    def job(path: str, file_type: FileType, **values: Any) -> PrintJob:
        """印刷の 1 件。とくに言わなければ、プリンターは選ばず 1 部、片面。"""
        settings = {"printer_name": "", "copies": 1, "duplex": DuplexMode.OFF, **values}
        return PrintJob(file_path=path, file_type=file_type, **settings)
