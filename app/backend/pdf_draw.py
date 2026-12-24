"""PDF の読み方のうち、印刷・印刷前の確認・プレビューで同じでないと困るもの。"""

from __future__ import annotations

import functools
import threading

_in_use = threading.RLock()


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


def draw_for_print(fitz_module, page, matrix):
    """ページを、画面用ではなく印刷用の見え方で描く。

    Page.get_pixmap は画面用で描くので、「印刷しない」ボタンが紙に出て、「印刷のときだけ」の透かしや印が出ない。
    """
    if not page.parent.is_pdf:
        return page.get_pixmap(matrix=matrix, alpha=False)
    mupdf = fitz_module.mupdf
    rgb = mupdf.FzColorspace(mupdf.FzColorspace.Fixed_RGB)
    area = mupdf.FzIrect(*(page.rect * matrix).irect)
    try:
        pixmap = mupdf.fz_new_pixmap_with_bbox(rgb, area, mupdf.FzSeparations(), 0)
    except mupdf.FzErrorBase as exc:  # 「Overly large image」か、メモリーが取れない
        raise MemoryError(str(exc)) from exc
    mupdf.fz_clear_pixmap_with_value(pixmap, 255)
    device = mupdf.fz_new_draw_device(mupdf.FzMatrix(*matrix), pixmap)
    pdf_page = mupdf.pdf_page_from_fz_page(page.this)
    mupdf.pdf_run_page_with_usage(pdf_page, device, mupdf.FzMatrix(), "Print", mupdf.FzCookie())
    mupdf.fz_close_device(device)
    return fitz_module.Pixmap("raw", pixmap)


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
