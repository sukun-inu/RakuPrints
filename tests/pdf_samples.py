"""PDF を扱うテストの共通の材料: 四隅に色の印がある PDF を作り、刷り上がりのどこに何色が出たかを読む。

四隅の印は左上から順に CORNERS。印刷やプレビューの結果で同じ順に並んでいれば、欠けても、裏返っても、回っても
いないとわかる。ページの真ん中は、どのページかを見分けるための色で塗る。
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pymupdf

A3 = (842, 1191)
A4 = (595, 842)
A5 = (420, 595)
LETTER = (612, 792)
CARD = (200, 100)

COLOURS = {
    "red": (255, 0, 0),
    "green": (0, 160, 0),
    "blue": (0, 0, 255),
    "black": (0, 0, 0),
    "white": (255, 255, 255),
    "yellow": (255, 255, 0),
    "magenta": (255, 0, 255),
    "cyan": (0, 255, 255),
}
# 左上・右上・左下・右下
CORNERS = ("red", "green", "blue", "black")
MARK = 0.2

# ページが 1 枚もない PDF。PyMuPDF は 0 ページの文書を保存できないので、手で書く。
ZERO_PAGE_PDF = (
    b"%PDF-1.4\n1 0 obj\n<</Type/Catalog/Pages 2 0 R>>\nendobj\n2 0 obj\n<</Type/Pages/Kids[]/Count 0>>\nendobj\n"
    b"xref\n0 3\n0000000000 65535 f \n0000000009 00000 n \n0000000056 00000 n \n"
    b"trailer\n<</Size 3/Root 1 0 R>>\nstartxref\n107\n%%EOF\n"
)
CORRUPT_PDF = b"this is not a PDF at all" * 20


def turned(size: tuple[int, int]) -> tuple[int, int]:
    return size[1], size[0]


def colour_name(rgb: tuple[int, ...]) -> str:
    """いちばん近い色の名前（画像は圧縮や縮小で少し濁る）。"""
    return min(COLOURS, key=lambda name: sum((a - b) ** 2 for a, b in zip(COLOURS[name], rgb)))


def make_pdf(path: Path, *pages: tuple[tuple[int, int], str], rotation: int = 0, **save_options) -> str:
    """(大きさ, 真ん中の色) を並べた PDF を書き、そのパスを返す。"""
    doc = pymupdf.open()
    for (width, height), centre in pages:
        page = doc.new_page(width=width, height=height)
        w, h = width * MARK, height * MARK
        boxes = [
            pymupdf.Rect(0, 0, w, h),
            pymupdf.Rect(width - w, 0, width, h),
            pymupdf.Rect(0, height - h, w, height),
            pymupdf.Rect(width - w, height - h, width, height),
        ]
        for box, name in [*zip(boxes, CORNERS), (pymupdf.Rect(2 * w, 2 * h, 3 * w, 3 * h), centre)]:
            page.draw_rect(box, color=None, fill=tuple(value / 255 for value in COLOURS[name]))
        page.set_rotation(rotation)
    doc.save(str(path), **save_options)
    doc.close()
    return str(path)


def make_form(path: Path, size: tuple[int, int], *blocks: tuple[tuple[float, ...], str | int | tuple]) -> str:
    """白いページに、(左・上・右・下, 色) の四角だけがある PDF。色は、名前か、（赤, 緑, 青）か、灰色の明るさ。"""
    with pymupdf.open() as doc:
        page = doc.new_page(width=size[0], height=size[1])
        for box, colour in blocks:
            fill = COLOURS.get(colour, colour) if isinstance(colour, (str, tuple)) else (colour,) * 3
            page.draw_rect(pymupdf.Rect(box), color=None, fill=tuple(value / 255 for value in fill))
        doc.save(str(path))
    return str(path)


def make_cropped_pdf(path: Path, size: tuple[int, int], centre: str) -> str:
    """見えるのは `size` の 1 ページだけで、その外側（隠れているところ）を magenta で塗った PDF。"""
    width, height = size
    visible = pymupdf.Rect(60, 90, 60 + width, 90 + height)
    with pymupdf.open(make_pdf(path, (size, centre))) as finished, pymupdf.open() as doc:
        page = doc.new_page(width=width + 200, height=height + 200)
        page.draw_rect(page.rect, color=None, fill=(1, 0, 1))
        page.show_pdf_page(visible, finished)
        page.set_cropbox(visible)
        content = doc.tobytes()
    path.write_bytes(content)
    return str(path)


def cut_off(path: str | Path, page: int, whole_page: bool = False) -> None:
    """ダウンロードが途中で切れたように、`page`（0 から）の中身から後ろを無くす。whole_page なら、ページごと無くす。"""
    file = Path(path)
    with pymupdf.open(file) as doc:
        first_lost = b"\n%d 0 obj" % (doc[page].xref if whole_page else doc[page].get_contents()[0])
    whole = file.read_bytes()
    file.write_bytes(whole[: whole.index(first_lost) + 1])


@dataclass(frozen=True)
class Sheet:
    """刷り上がりの 1 枚。長さはどれもポイント（1/72 インチ）。"""

    size: tuple[int, int]
    box: tuple[float, float, float, float] | None
    pixmap: pymupdf.Pixmap

    @property
    def content_size(self) -> tuple[float, float]:
        x0, y0, x1, y1 = self.box
        return x1 - x0, y1 - y0

    @property
    def middle(self) -> tuple[float, float]:
        x0, y0, x1, y1 = self.box
        return (x0 + x1) / 2, (y0 + y1) / 2

    @property
    def ink(self) -> tuple[float, float, float, float]:
        """黒いところが、紙のどこからどこまでにあるか。まわりの白は、画像の圧縮で少し濁るので、薄いものは数えない。"""
        width, samples, white = self.pixmap.width * 3, self.pixmap.samples, bytes(range(128, 256))
        rows = [samples[start : start + width] for start in range(0, len(samples), self.pixmap.stride)]
        used = [y for y, row in enumerate(rows) if row.strip(white)]
        left = min(width - len(rows[y].lstrip(white)) for y in used) // 3
        right = max(len(rows[y].rstrip(white)) for y in used) // 3
        return left, used[0], right, used[-1] + 1

    def colour(self, x: float, y: float) -> str:
        return colour_name(self.pixmap.pixel(int(x), int(y)))

    @property
    def corners(self) -> tuple[str, ...]:
        """中身の四隅のすぐ内側の色（左上・右上・左下・右下）。"""
        x0, y0, x1, y1 = self.box
        dx, dy = (x1 - x0) * 0.03 + 1, (y1 - y0) * 0.03 + 1
        points = ((x0 + dx, y0 + dy), (x1 - dx, y0 + dy), (x0 + dx, y1 - dy), (x1 - dx, y1 - dy))
        return tuple(self.colour(x, y) for x, y in points)

    @property
    def centre(self) -> str:
        return self.colour(*self.middle)


def read_sheets(path: Path) -> list[Sheet]:
    """印刷先にした PDF を、1 枚ずつ読む。"""
    sheets = []
    with pymupdf.open(str(path)) as doc:
        for page in doc:
            images = page.get_image_info()
            box = tuple(images[0]["bbox"]) if images else None
            size = (round(page.rect.width), round(page.rect.height))
            sheets.append(Sheet(size, box, page.get_pixmap(alpha=False)))
    return sheets
