"""PDF の読み方のうち、印刷・印刷前の確認・プレビューで同じでないと困るもの。"""

from __future__ import annotations

import functools
import threading

_in_use = threading.RLock()
_INK = bytes(shade < 250 for shade in range(256))  # これより白いものは、紙に出ても見えない


def one_at_a_time(read):
    """PDF を読む関数に付ける。別のスレッドが読んでいる間は、待つ。

    PyMuPDF は、1 つのプロセスの 2 つのスレッドからは使えない。壊れた PDF を知らせるために Python へ戻ったすきに、別の
    スレッドが入ると、アプリごと落ちる。印刷の途中なら、どこまで出たかも分からなくなる。
    """

    @functools.wraps(read)
    def alone(*args, **kwargs):
        with _in_use:
            return read(*args, **kwargs)

    return alone


def draw_for_print(pymupdf, page, matrix, grey: bool = False):
    """ページを、画面用ではなく印刷用の見え方で描く。grey なら、色を付けない（1 点が 1 バイト）。

    Page.get_pixmap は画面用で描くので、「印刷しない」ボタンが紙に出て、「印刷のときだけ」の透かしや印が出ない。
    """
    if not page.parent.is_pdf:
        colours = pymupdf.csGRAY if grey else pymupdf.csRGB
        return page.get_pixmap(matrix=matrix, colorspace=colours, alpha=False)
    mupdf = pymupdf.mupdf
    colours = mupdf.FzColorspace(mupdf.FzColorspace.Fixed_GRAY if grey else mupdf.FzColorspace.Fixed_RGB)
    area = mupdf.FzIrect(*(page.rect * matrix).irect)
    try:
        pixmap = mupdf.fz_new_pixmap_with_bbox(colours, area, mupdf.FzSeparations(), 0)
    except mupdf.FzErrorBase as exc:  # 「Overly large image」か、メモリーが取れない
        raise MemoryError(str(exc)) from exc
    mupdf.fz_clear_pixmap_with_value(pixmap, 255)
    device = mupdf.fz_new_draw_device(mupdf.FzMatrix(*matrix), pixmap)
    pdf_page = mupdf.pdf_page_from_fz_page(page.this)
    mupdf.pdf_run_page_with_usage(pdf_page, device, mupdf.FzMatrix(), "Print", mupdf.FzCookie())
    mupdf.fz_close_device(device)
    return pymupdf.Pixmap("raw", pixmap)


def ink_box(pymupdf, page):
    """紙に出る線・字・絵が、ページのどこからどこまでにあるか。何も無いページなら None。

    200 dpi（0.13 mm 刻み）で描いて調べる。大きな図面は、もっと粗くてよい。縮めて刷るので、紙の上では同じ細かさになる。
    """
    zoom = min(200 / 72, 2400 / max(page.rect.width, page.rect.height))
    picture = draw_for_print(pymupdf, page, pymupdf.Matrix(zoom, zoom), grey=True)
    dots = picture.samples.translate(_INK)
    rows = [dots[start : start + picture.width] for start in range(0, len(dots), picture.stride)]
    used = [number for number, row in enumerate(rows) if 1 in row]
    if not used:
        return None
    left, right = min(rows[number].index(1) for number in used), max(rows[number].rindex(1) for number in used)
    return pymupdf.Rect(left, used[0], right + 1, used[-1] + 1) / zoom


def first_lost_page(doc) -> int:
    """途中で切れた PDF の、中身が無くなった最初のページの番号（1 から。無ければ 0）。

    切れた PDF は、開くときに繕われ、無くなったページは白紙になる。刷る前に調べないと、抜けたまま「完了」になる。
    """
    if not doc.is_repaired:
        return 0
    known = range(1, doc.xref_length())
    for page in doc:
        if page.xref not in known or any(x not in known or not doc.xref_is_stream(x) for x in page.get_contents()):
            return page.number + 1
    return 0
