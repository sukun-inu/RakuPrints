from __future__ import annotations

from dataclasses import dataclass
import gc
import os
from pathlib import Path
import signal
import tempfile
import threading
import time

from PySide6 import QtCore, QtGui, QtWidgets

from app.backend.office_utils import quit_office
from app.backend.pdf_draw import draw_for_print, one_at_a_time
from app.backend.ppt_backend import open_slides, quit_powerpoint, start_powerpoint
from app.i18n import t
from app.model.print_job import FileType, PrintJob
from app.ui.widgets import ChoiceBox, NameLabel

# カードに出す絵の、長いほうの辺。100% のカードなら、画面の拡大率が 200% でも足りる。
_CARD_EDGE = 640
# 100% のカードの幅と、高さの割合。
_CARD_WIDTH = 220
_CARD_SHAPE = 1.34
_IMAGE_CACHE_LIMIT = 120
# 全画面の絵は、4K の画面だと 1 枚で 35 MB ある。
_FULLSCREEN_CACHE_LIMIT = 8
# 一度に並ぶのは 8 件で、1 件につき、読み込み中の絵とページの絵の 2 枚。400% に拡大すると、1 枚で 17 MB になる。
_SCALED_ICON_CACHE_LIMIT = 16
_BLOB_CACHE_LIMIT_ITEMS = 192
_BLOB_CACHE_LIMIT_BYTES = 160 * 1024 * 1024
_BLOB_IMAGE_FORMAT = "PNG"
# 閉じるときに、描きかけを待つ長さの上限。Office の書き出しは途中で止められず、Word の起動だけで何秒もかかる。
_CLOSING_WAIT_MS = 30_000


class _FirstPageBlobCache:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._cache: dict[tuple[str, int, int, int], bytes] = {}
        self._order: list[tuple[str, int, int, int]] = []
        self._total_bytes = 0

    @staticmethod
    def _edge_bucket(target_long_edge: int) -> int:
        try:
            edge = int(target_long_edge)
        except Exception:
            edge = 640
        edge = max(320, min(4096, edge))
        return int(round(edge / 64.0) * 64)

    @classmethod
    def _cache_key(
        cls,
        signature: tuple[str, int, int],
        target_long_edge: int,
    ) -> tuple[str, int, int, int]:
        return (
            str(signature[0]),
            int(signature[1]),
            int(signature[2]),
            cls._edge_bucket(target_long_edge),
        )

    def _touch_unlocked(self, key: tuple[str, int, int, int]) -> None:
        try:
            self._order.remove(key)
        except ValueError:
            pass
        self._order.append(key)

    def load_image(
        self,
        signature: tuple[str, int, int] | None,
        target_long_edge: int,
    ) -> QtGui.QImage | None:
        if signature is None:
            return None
        key = self._cache_key(signature, target_long_edge)
        with self._lock:
            blob = self._cache.get(key)
            if blob is None:
                return None
            self._touch_unlocked(key)
            payload = bytes(blob)
        image = QtGui.QImage.fromData(payload, _BLOB_IMAGE_FORMAT)
        if image.isNull():
            self.remove(signature, target_long_edge)
            return None
        return image

    def remove(
        self,
        signature: tuple[str, int, int],
        target_long_edge: int,
    ) -> None:
        key = self._cache_key(signature, target_long_edge)
        with self._lock:
            blob = self._cache.pop(key, None)
            if blob is not None:
                self._total_bytes = max(0, self._total_bytes - len(blob))
            try:
                self._order.remove(key)
            except ValueError:
                pass

    def store_image(
        self,
        signature: tuple[str, int, int] | None,
        target_long_edge: int,
        image: QtGui.QImage | None,
    ) -> None:
        if signature is None or image is None or image.isNull():
            return
        encoded = QtCore.QByteArray()
        buffer = QtCore.QBuffer(encoded)
        if not buffer.open(QtCore.QIODevice.WriteOnly):
            return
        try:
            if not image.save(buffer, _BLOB_IMAGE_FORMAT):
                return
        finally:
            buffer.close()
        payload = bytes(encoded)
        if not payload:
            return
        key = self._cache_key(signature, target_long_edge)
        with self._lock:
            previous = self._cache.pop(key, None)
            if previous is not None:
                self._total_bytes = max(0, self._total_bytes - len(previous))
            self._cache[key] = payload
            self._total_bytes += len(payload)
            self._touch_unlocked(key)
            while self._order and (
                len(self._order) > _BLOB_CACHE_LIMIT_ITEMS or self._total_bytes > _BLOB_CACHE_LIMIT_BYTES
            ):
                oldest = self._order.pop(0)
                oldest_blob = self._cache.pop(oldest, None)
                if oldest_blob is not None:
                    self._total_bytes = max(0, self._total_bytes - len(oldest_blob))

    def clear(self) -> None:
        with self._lock:
            self._cache.clear()
            self._order.clear()
            self._total_bytes = 0


_FIRST_PAGE_BLOB_CACHE = _FirstPageBlobCache()


def clear_preview_blob_cache() -> None:
    _FIRST_PAGE_BLOB_CACHE.clear()


@dataclass(frozen=True)
class PreviewRequest:
    job_id: str
    file_path: str
    file_type: FileType
    signature: tuple[str, int, int] | None
    sheet: str = ""


class PdfPreviewWorker(QtCore.QThread):
    thumbnail_ready = QtCore.Signal(str, object, object, int)

    def __init__(
        self,
        requests: list[PreviewRequest],
        token: int,
        target_long_edge: int,
        parent: QtCore.QObject | None = None,
    ) -> None:
        super().__init__(parent)
        self._requests = list(requests)
        self._token = token
        self._target_long_edge = target_long_edge

    def run(self) -> None:
        try:
            import pymupdf  # type: ignore
        except Exception:
            return

        for req in self._requests:
            if self.isInterruptionRequested():
                break
            image = _render_request_preview(req, self._target_long_edge, pymupdf)
            self.thumbnail_ready.emit(req.job_id, req.signature, image, self._token)


class SinglePdfPreviewWorker(QtCore.QThread):
    image_ready = QtCore.Signal(str, object, object)

    def __init__(
        self,
        job_id: str,
        file_path: str,
        file_type: FileType,
        signature: tuple[str, int, int] | None,
        target_long_edge: int,
        parent: QtCore.QObject | None = None,
        sheet: str = "",
    ) -> None:
        super().__init__(parent)
        self._sheet = sheet
        self._job_id = job_id
        self._file_path = file_path
        self._file_type = file_type
        self._signature = signature
        self._target_long_edge = target_long_edge

    def run(self) -> None:
        try:
            import pymupdf  # type: ignore
        except Exception:
            self.image_ready.emit(self._job_id, self._signature, None)
            return
        if self.isInterruptionRequested():
            return
        req = PreviewRequest(
            job_id=self._job_id,
            file_path=self._file_path,
            file_type=self._file_type,
            signature=self._signature,
            sheet=self._sheet,
        )
        image = _render_request_preview(req, self._target_long_edge, pymupdf)
        self.image_ready.emit(self._job_id, self._signature, image)


@one_at_a_time
def _render_pdf_preview(file_path: str, target_long_edge: int, pymupdf) -> QtGui.QImage | None:
    doc = None
    try:
        doc = pymupdf.open(file_path)
        if int(getattr(doc, "page_count", 0) or 0) <= 0:
            return None
        page = doc.load_page(0)
        rect = page.rect
        if rect.width <= 0 or rect.height <= 0:
            return None
        base = max(float(rect.width), float(rect.height))
        zoom = max(0.2, min(5.0, float(target_long_edge) / base))
        pix = draw_for_print(pymupdf, page, pymupdf.Matrix(zoom, zoom))

        if pix.n == 1:
            image_format = QtGui.QImage.Format_Grayscale8
        elif pix.n >= 4:
            image_format = QtGui.QImage.Format_RGBA8888
        else:
            image_format = QtGui.QImage.Format_RGB888

        image = QtGui.QImage(pix.samples, pix.width, pix.height, pix.stride, image_format)
        if image.isNull():
            return None
        return image.copy()
    except Exception:
        return None
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass


def _render_request_preview(req: PreviewRequest, target_long_edge: int, pymupdf) -> QtGui.QImage | None:
    cached = _FIRST_PAGE_BLOB_CACHE.load_image(req.signature, target_long_edge)
    if cached is not None and not cached.isNull():
        return cached

    rendered_image: QtGui.QImage | None = None
    if req.file_type == FileType.PDF:
        rendered_image = _render_pdf_preview(req.file_path, target_long_edge, pymupdf)
    elif req.file_type in {FileType.WORD, FileType.EXCEL, FileType.PPT}:
        exported_pdf = _export_office_to_pdf(req.file_path, req.file_type, req.sheet)
        if not exported_pdf:
            return None
        try:
            rendered_image = _render_pdf_preview(exported_pdf, target_long_edge, pymupdf)
        finally:
            try:
                os.remove(exported_pdf)
            except Exception:
                pass
    else:
        return None

    if rendered_image is not None and not rendered_image.isNull():
        _FIRST_PAGE_BLOB_CACHE.store_image(req.signature, target_long_edge, rendered_image)
    return rendered_image


def _office_process_pid(app, win32process_module) -> int | None:
    if app is None or win32process_module is None:
        return None
    hwnd = None
    for attr in ("Hwnd", "HWND"):
        try:
            value = getattr(app, attr)
        except Exception:
            value = None
        if value:
            try:
                hwnd = int(value)
            except Exception:
                hwnd = None
            if hwnd and hwnd > 0:
                break
    if not hwnd:
        return None
    try:
        _, pid = win32process_module.GetWindowThreadProcessId(hwnd)
    except Exception:
        return None
    try:
        pid_int = int(pid)
    except Exception:
        return None
    return pid_int if pid_int > 0 else None


def _is_process_alive(pid: int | None) -> bool:
    if not pid or pid <= 0:
        return False
    # Windows の os.kill(pid, 0) は、生死を聞くのではなく Ctrl+C を送る。プロセスのハンドルで確かめる。
    try:
        import win32api  # type: ignore
        import win32con  # type: ignore
        import win32event  # type: ignore

        handle = win32api.OpenProcess(win32con.SYNCHRONIZE, False, pid)
    except Exception:
        return False
    return win32event.WaitForSingleObject(handle, 0) == win32event.WAIT_TIMEOUT


def _wait_office_exit_or_terminate(pid: int | None, timeout_seconds: float = 1.5) -> None:
    if not pid or pid <= 0:
        return
    deadline = time.monotonic() + max(0.2, float(timeout_seconds))
    while time.monotonic() < deadline:
        if not _is_process_alive(pid):
            return
        time.sleep(0.05)
    if not _is_process_alive(pid):
        return
    sigterm = getattr(signal, "SIGTERM", None)
    if sigterm is None:
        return
    try:
        os.kill(pid, sigterm)
    except Exception:
        pass


def _export_office_to_pdf(file_path: str, file_type: FileType, sheet: str = "") -> str | None:
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except Exception:
        return None
    try:
        import win32process  # type: ignore
    except Exception:
        win32process = None

    try:
        tmp = tempfile.NamedTemporaryFile(prefix="raku_preview_", suffix=".pdf", delete=False)
    except OSError:
        return None
    pdf_path = tmp.name
    tmp.close()

    app = None
    doc = None
    workbook = None
    presentation = None
    exported = False
    app_pid: int | None = None

    pythoncom.CoInitialize()
    try:
        if file_type == FileType.WORD:
            app = win32com.client.DispatchEx("Word.Application")
            app_pid = _office_process_pid(app, win32process)
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            doc = app.Documents.Open(file_path, ReadOnly=True)
            # 17 = wdExportFormatPDF
            doc.ExportAsFixedFormat(pdf_path, 17)
            exported = True

        elif file_type == FileType.EXCEL:
            app = win32com.client.DispatchEx("Excel.Application")
            app_pid = _office_process_pid(app, win32process)
            app.Visible = False
            if hasattr(app, "DisplayAlerts"):
                app.DisplayAlerts = False
            workbook = app.Workbooks.Open(file_path, ReadOnly=True)
            # 0 = xlTypePDF。印刷するシートを選んであれば、その最初の 1 枚を見せる。
            (workbook.Worksheets(sheet) if sheet else workbook).ExportAsFixedFormat(0, pdf_path)
            exported = True

        elif file_type == FileType.PPT:
            app, alerts = start_powerpoint(win32com.client)
            app_pid = _office_process_pid(app, win32process)
            with open_slides(app, file_path) as presentation:
                try:
                    # 2 = ppFixedFormatTypePDF
                    presentation.ExportAsFixedFormat(pdf_path, 2)
                except Exception:
                    # 32 = ppSaveAsPDF
                    presentation.SaveAs(pdf_path, 32)
            exported = True
        else:
            return None
    except Exception:
        exported = False
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        try:
            if workbook is not None:
                workbook.Close(False)
        except Exception:
            pass
        try:
            if app is not None:
                ours = quit_powerpoint(app, alerts) if file_type == FileType.PPT else quit_office(app)
                if not ours:
                    app_pid = None  # 利用者が使っている Office は、下で止めてもいけない
        except Exception:
            pass
        try:
            if doc is not None:
                del doc
        except Exception:
            pass
        try:
            if workbook is not None:
                del workbook
        except Exception:
            pass
        try:
            if presentation is not None:
                del presentation
        except Exception:
            pass
        try:
            if app is not None:
                del app
        except Exception:
            pass
        gc.collect()
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
        _wait_office_exit_or_terminate(app_pid)

    try:
        if exported and Path(pdf_path).exists() and Path(pdf_path).stat().st_size > 0:
            return pdf_path
    except Exception:
        pass

    try:
        os.remove(pdf_path)
    except Exception:
        pass
    return None


class FullscreenPreviewDialog(QtWidgets.QDialog):
    def __init__(self, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowFlags(QtCore.Qt.Window | QtCore.Qt.FramelessWindowHint)
        self.setAttribute(QtCore.Qt.WA_DeleteOnClose, True)
        self._source_pixmap: QtGui.QPixmap | None = None

        layout = QtWidgets.QVBoxLayout(self)
        layout.setContentsMargins(28, 20, 28, 20)
        layout.setSpacing(8)

        self.title_label = NameLabel()
        self.title_label.setObjectName("fullscreenTitle")
        title_font = self.title_label.font()
        title_font.setPointSize(max(12, title_font.pointSize() + 2))
        title_font.setBold(True)
        self.title_label.setFont(title_font)
        self.title_label.setAlignment(QtCore.Qt.AlignCenter)

        self.subtitle_label = NameLabel()
        self.subtitle_label.setObjectName("fullscreenSubtitle")
        self.subtitle_label.setAlignment(QtCore.Qt.AlignCenter)

        self.preview_label = QtWidgets.QLabel("")
        self.preview_label.setObjectName("fullscreenPreview")
        self.preview_label.setAlignment(QtCore.Qt.AlignCenter)
        self.preview_label.setSizePolicy(QtWidgets.QSizePolicy.Expanding, QtWidgets.QSizePolicy.Expanding)

        self.status_label = QtWidgets.QLabel("")
        self.status_label.setObjectName("fullscreenStatus")
        self.status_label.setAlignment(QtCore.Qt.AlignCenter)

        self.hint_label = QtWidgets.QLabel("")
        self.hint_label.setObjectName("fullscreenHint")
        self.hint_label.setAlignment(QtCore.Qt.AlignCenter)

        layout.addWidget(self.title_label)
        layout.addWidget(self.subtitle_label)
        layout.addWidget(self.preview_label, 1)
        layout.addWidget(self.status_label)
        layout.addWidget(self.hint_label)

        for widget in (
            self.title_label,
            self.subtitle_label,
            self.preview_label,
            self.status_label,
            self.hint_label,
        ):
            widget.setAttribute(QtCore.Qt.WA_TransparentForMouseEvents, True)

        self._apply_theme_style()

    def set_title(self, title: str, subtitle: str) -> None:
        self.title_label.setText(title)
        self.subtitle_label.setText(subtitle)

    def set_hint(self, hint: str) -> None:
        self.hint_label.setText(hint)

    def set_status(self, status: str) -> None:
        self.status_label.setText(status)

    def set_image(self, image: QtGui.QImage) -> None:
        if image.isNull():
            return
        self._source_pixmap = QtGui.QPixmap.fromImage(image)
        self._update_scaled_preview()

    def set_icon(self, icon: QtGui.QIcon) -> None:
        pixmap = icon.pixmap(QtCore.QSize(480, 480))
        if pixmap.isNull():
            pixmap = self.style().standardIcon(QtWidgets.QStyle.SP_FileIcon).pixmap(480, 480)
        self._source_pixmap = pixmap
        self._update_scaled_preview()

    def resizeEvent(self, event: QtGui.QResizeEvent) -> None:
        super().resizeEvent(event)
        self._update_scaled_preview()

    def mousePressEvent(self, event: QtGui.QMouseEvent) -> None:
        self.accept()
        event.accept()

    def keyPressEvent(self, event: QtGui.QKeyEvent) -> None:
        if event.key() in (
            QtCore.Qt.Key_Escape,
            QtCore.Qt.Key_Return,
            QtCore.Qt.Key_Enter,
            QtCore.Qt.Key_Space,
        ):
            self.accept()
            event.accept()
            return
        super().keyPressEvent(event)

    def _update_scaled_preview(self) -> None:
        if self._source_pixmap is None or self._source_pixmap.isNull():
            self.preview_label.clear()
            return
        area = self.preview_label.size()
        if area.width() <= 10 or area.height() <= 10:
            return
        ratio = self.devicePixelRatioF()  # 画面の拡大率。掛けておかないと、Qt が引き伸ばして表示し、ぼやける。
        scaled = self._source_pixmap.scaled(
            area * ratio,
            QtCore.Qt.KeepAspectRatio,
            QtCore.Qt.SmoothTransformation,
        )
        scaled.setDevicePixelRatio(ratio)
        self.preview_label.setPixmap(scaled)

    @staticmethod
    def _rgba(color: QtGui.QColor, alpha: int) -> str:
        tone = QtGui.QColor(color)
        tone.setAlpha(max(0, min(255, int(alpha))))
        return tone.name(QtGui.QColor.HexArgb)

    def _apply_theme_style(self) -> None:
        background_color = QtGui.QColor(0, 0, 0)
        text_color = QtGui.QColor("#FFFFFF")
        self.setStyleSheet(f"""
            FullscreenPreviewDialog {{
                background: {self._rgba(background_color, 236)};
                color: {text_color.name()};
            }}
            QLabel#fullscreenTitle {{
                color: {text_color.name()};
            }}
            QLabel#fullscreenSubtitle {{
                color: {text_color.name()};
            }}
            QLabel#fullscreenHint {{
                color: {text_color.name()};
            }}
            QLabel#fullscreenStatus {{
                color: {text_color.name()};
                font-weight: 600;
            }}
            """)


class _CardDelegate(QtWidgets.QStyledItemDelegate):
    """カードの文字: 名前（2 行まで）と、その下に種類。長い名前が、種類の行を下へ押し出して消さないように。"""

    def initStyleOption(self, option: QtWidgets.QStyleOptionViewItem, index: QtCore.QModelIndex) -> None:
        super().initStyleOption(option, index)
        name, kind = index.data().split("\n")
        # Qt の描く側は、改行をこの文字で受け取る。
        option.text = "\u2028".join([*self._two_lines(name, option), kind])

    @staticmethod
    def _two_lines(name: str, option: QtWidgets.QStyleOptionViewItem) -> list[str]:
        width = option.rect.width() - 28
        wrap = QtGui.QTextOption()
        wrap.setWrapMode(QtGui.QTextOption.WrapAtWordBoundaryOrAnywhere)
        layout = QtGui.QTextLayout(name, option.font)
        layout.setTextOption(wrap)
        layout.beginLayout()
        line = layout.createLine()
        line.setLineWidth(width)
        first, rest = name[: line.textLength()], name[line.textLength() :]
        layout.endLayout()
        return [first, option.fontMetrics.elidedText(rest, QtCore.Qt.ElideMiddle, width)] if rest else [first]


class DocumentPreviewPanel(QtWidgets.QWidget):
    zoom_mode_changed = QtCore.Signal(str)
    zoom_percent_changed = QtCore.Signal(int)

    def __init__(
        self,
        preview_zoom_mode: str = "fit",
        preview_zoom_percent: int = 100,
        parent: QtWidgets.QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._max_items = 8
        self._selected_total = 0
        self._request_token = 0
        self._worker: PdfPreviewWorker | None = None
        self._workers: set[PdfPreviewWorker] = set()
        self._fullscreen_worker: SinglePdfPreviewWorker | None = None
        self._fullscreen_dialog: FullscreenPreviewDialog | None = None
        self._fullscreen_job_id = ""
        self._fullscreen_waiting = False

        # いま並べているもの（ジョブ・描く中身）。
        self._cards: list[tuple[str, PreviewRequest | None]] = []
        self._jobs_by_id: dict[str, PrintJob] = {}
        self._items_by_job: dict[str, QtWidgets.QListWidgetItem] = {}
        self._images_by_job: dict[str, QtGui.QImage] = {}
        self._requests: dict[str, PreviewRequest] = {}
        # どの大きさで描くことを、もう頼んだか。描けなかったファイルを、何度も描こうとしない。
        self._asked_edges: dict[str, int] = {}
        self._failed: set[str] = set()  # 「表示できません」と書いてあるもの
        self._image_cache: dict[tuple[str, int, int], QtGui.QImage] = {}
        self._image_cache_order: list[tuple[str, int, int]] = []
        self._fullscreen_cache: dict[tuple[str, int, int], QtGui.QImage] = {}
        self._fullscreen_cache_order: list[tuple[str, int, int]] = []
        self._scaled_icon_cache: dict[tuple[str, int, int, int], QtGui.QIcon] = {}
        self._scaled_icon_order: list[tuple[str, int, int, int]] = []
        self._icon_provider = QtWidgets.QFileIconProvider()

        self._layout_timer = QtCore.QTimer(self)
        self._layout_timer.setSingleShot(True)
        self._layout_timer.setInterval(32)
        self._layout_timer.timeout.connect(self._update_icon_layout)

        layout = QtWidgets.QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        header_row = QtWidgets.QHBoxLayout()
        self.title_label = QtWidgets.QLabel()
        self.title_label.setObjectName("heading")
        header_row.addWidget(self.title_label)
        header_row.addStretch(1)
        self.summary_label = QtWidgets.QLabel("")
        self.summary_label.setObjectName("softText")
        self.summary_label.setAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
        header_row.addWidget(self.summary_label)
        layout.addLayout(header_row)

        control_row = QtWidgets.QHBoxLayout()
        self.scale_label = QtWidgets.QLabel()
        control_row.addWidget(self.scale_label)
        self.mode_combo = ChoiceBox()
        self.mode_combo.setSizeAdjustPolicy(QtWidgets.QComboBox.AdjustToContents)
        control_row.addWidget(self.mode_combo)
        self.zoom_spin = QtWidgets.QSpinBox()
        self.zoom_spin.setRange(25, 400)
        self.zoom_spin.setSingleStep(5)
        self.zoom_spin.setSuffix("%")
        control_row.addWidget(self.zoom_spin)
        # 案内は、いつも右端に置く。読み込みの知らせのほうを右に置くと、出たり消えたりするたびに、案内が動く。
        self.loading_label = QtWidgets.QLabel("")
        self.loading_label.setObjectName("softText")
        control_row.addWidget(self.loading_label)
        control_row.addStretch(1)
        self.interaction_hint_label = QtWidgets.QLabel("")
        self.interaction_hint_label.setObjectName("softText")
        control_row.addWidget(self.interaction_hint_label)
        layout.addLayout(control_row)

        # 先に置き場所を決める。あとにすると、入れた 1 つ目が、それだけの小さな窓になって、起動のたびに一瞬出る。
        self.stack = QtWidgets.QStackedLayout()
        layout.addLayout(self.stack, 1)
        self.empty_label = QtWidgets.QLabel()
        self.empty_label.setAlignment(QtCore.Qt.AlignCenter)
        self.empty_label.setWordWrap(True)
        self.stack.addWidget(self.empty_label)

        self.preview_list = QtWidgets.QListWidget()
        self.preview_list.setViewMode(QtWidgets.QListView.IconMode)
        self.preview_list.setResizeMode(QtWidgets.QListView.Adjust)
        self.preview_list.setMovement(QtWidgets.QListView.Static)
        self.preview_list.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.preview_list.setItemDelegate(_CardDelegate(self.preview_list))
        self.preview_list.setSpacing(12)
        self.preview_list.setUniformItemSizes(True)
        self.preview_list.setVerticalScrollMode(QtWidgets.QAbstractItemView.ScrollPerPixel)
        self.preview_list.setFrameShape(QtWidgets.QFrame.NoFrame)
        self.stack.addWidget(self.preview_list)

        self._apply_styles()

        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        self.zoom_spin.valueChanged.connect(self._on_zoom_changed)
        self.preview_list.itemDoubleClicked.connect(self._on_item_double_clicked)

        self.retranslate()
        self.set_zoom(preview_zoom_mode, preview_zoom_percent)
        self._show_empty()

    def retranslate(self) -> None:
        self.title_label.setText(t("preview_title"))
        self.scale_label.setText(t("preview_scale_mode"))
        self.interaction_hint_label.setText(t("preview_dblclick_hint"))
        current_mode = self.zoom_mode()
        with QtCore.QSignalBlocker(self.mode_combo):
            self.mode_combo.clear()
            self.mode_combo.addItem(t("preview_scale_fit"), "fit")
            self.mode_combo.addItem(t("preview_scale_custom"), "custom")
            index = self.mode_combo.findData(current_mode)
            self.mode_combo.setCurrentIndex(index if index >= 0 else 0)
        self.empty_label.setText(t("preview_empty"))
        for job_id in self._items_by_job:
            self.refresh_text(job_id)
        self._update_summary()

    @staticmethod
    def _can_render_preview(file_type: FileType) -> bool:
        return file_type in {FileType.PDF, FileType.WORD, FileType.EXCEL, FileType.PPT}

    def set_zoom(self, mode: str, percent: int) -> None:
        valid_mode = mode if mode in {"fit", "custom"} else "fit"
        try:
            valid_percent = int(percent)
        except (TypeError, ValueError):
            valid_percent = 100
        valid_percent = max(25, min(400, valid_percent))

        with QtCore.QSignalBlocker(self.mode_combo), QtCore.QSignalBlocker(self.zoom_spin):
            index = self.mode_combo.findData(valid_mode)
            self.mode_combo.setCurrentIndex(index if index >= 0 else 0)
            self.zoom_spin.setValue(valid_percent)
        self.zoom_spin.setEnabled(valid_mode == "custom")
        self._schedule_layout_refresh(immediate=True)

    def zoom_mode(self) -> str:
        value = str(self.mode_combo.currentData() or "fit")
        return value if value in {"fit", "custom"} else "fit"

    def zoom_percent(self) -> int:
        return int(self.zoom_spin.value())

    def release_cached_previews(self, clear_shared_blob_cache: bool = False) -> None:
        self._request_token += 1
        self.loading_label.setText("")
        self._cancel_list_worker()

        for worker in list(self._workers):
            if worker.isRunning():
                worker.requestInterruption()
        for worker in list(self._workers):
            if worker.isRunning():
                worker.wait(_CLOSING_WAIT_MS)
        # 動いている QThread を手放すと、Qt がアプリごと落とす（0xC0000409）。終わったものだけを手放す。
        self._workers = {worker for worker in self._workers if worker.isRunning()}
        self._worker = None

        if self._fullscreen_worker is not None and self._fullscreen_worker.isRunning():
            self._fullscreen_worker.requestInterruption()
            self._fullscreen_worker.wait(_CLOSING_WAIT_MS)
        self._cancel_fullscreen_worker()
        if self._fullscreen_dialog is not None:
            self._fullscreen_dialog.close()
            self._fullscreen_dialog = None
        self._fullscreen_job_id = ""

        self._cards.clear()
        self._jobs_by_id.clear()
        self._items_by_job.clear()
        self._images_by_job.clear()
        self._requests.clear()
        self._asked_edges.clear()
        self._image_cache.clear()
        self._image_cache_order.clear()
        self._fullscreen_cache.clear()
        self._fullscreen_cache_order.clear()
        self._scaled_icon_cache.clear()
        self._scaled_icon_order.clear()

        if clear_shared_blob_cache:
            clear_preview_blob_cache()

    def set_jobs(self, jobs: list[PrintJob]) -> None:
        shown = jobs[: self._max_items]
        cards = [(job.id, self._request(job)) for job in shown]
        self._selected_total = len(jobs)
        if cards and cards == self._cards:
            # 倍率・部数・印を変えただけでも、本体はここを呼ぶ。並べ直すと、そのたびに、大きく見ている絵がぼやけ、
            # 開けなかった Word のファイルを、また開こうとする。
            for job in shown:
                self.refresh_text(job.id)
            self._update_summary()
            return

        self._cards = cards
        self._cancel_list_worker()
        self._request_token += 1

        self.preview_list.clear()
        self._jobs_by_id.clear()
        self._items_by_job.clear()
        self._images_by_job.clear()
        self._requests.clear()
        self._asked_edges.clear()
        self._failed.clear()
        self.loading_label.setText("")
        self._update_summary()

        if not jobs:
            self._show_empty()
            return

        self.stack.setCurrentWidget(self.preview_list)
        for job, (_id, request) in zip(shown, cards):
            self._jobs_by_id[job.id] = job
            item = QtWidgets.QListWidgetItem(self._item_text(job))
            item.setData(QtCore.Qt.UserRole, job.id)
            item.setTextAlignment(QtCore.Qt.AlignHCenter)
            item.setToolTip(job.file_path)
            self.preview_list.addItem(item)
            self._items_by_job[job.id] = item

            if request is None:
                continue

            self._requests[job.id] = request
            cached_image = self._image_cache.get(request.signature) if request.signature else None
            if cached_image is not None:
                self._images_by_job[job.id] = cached_image
                self._asked_edges[job.id] = _CARD_EDGE

        self._update_summary()
        self._schedule_layout_refresh(immediate=True)

    def refresh_text(self, job_id: str) -> None:
        """カードの下の文だけを、書き直す。ページ数は、並べたあとで分かることがある。"""
        job, item = self._jobs_by_id.get(job_id), self._items_by_job.get(job_id)
        if job is not None and item is not None:
            item.setText(self._item_text(job))

    def _request(self, job: PrintJob) -> PreviewRequest | None:
        if not self._can_render_preview(job.file_type):
            return None
        return PreviewRequest(
            job_id=job.id,
            file_path=job.file_path,
            file_type=job.file_type,
            signature=self._file_signature(job),
            sheet=next(iter(job.excel_sheets), ""),
        )

    def _card_edge(self) -> int:
        """カードの絵を、どの大きさで描くか。小さい絵を引き伸ばすと、拡大しても字が読めない。

        大きく見せるときは、いちばん大きい倍率の分で描く。倍率を変えるたびに、Office を起こして描き直さないように。
        """
        ratio = self.devicePixelRatioF()
        if self.zoom_mode() == "fit" or self._resolve_icon_size().height() * ratio <= _CARD_EDGE:
            return _CARD_EDGE
        return int(_CARD_WIDTH * _CARD_SHAPE * self.zoom_spin.maximum() / 100 * ratio)

    def _draw_cards(self) -> None:
        """並んでいるもののうち、まだ描いていないものと、今の大きさには粗いものを描く。"""
        edge = self._card_edge()
        requests = [request for job_id, request in self._requests.items() if self._asked_edges.get(job_id, 0) < edge]
        if not requests:
            return
        self.loading_label.setText(t("preview_loading"))
        if self._worker is not None:
            return  # 終わったときに、_on_list_worker_finished が、もう一度ここを呼ぶ。
        self._asked_edges.update({request.job_id: edge for request in requests})
        worker = PdfPreviewWorker(requests, self._request_token, edge)
        self._workers.add(worker)
        worker.thumbnail_ready.connect(self._on_thumbnail_ready)
        worker.finished.connect(lambda w=worker: self._on_list_worker_finished(w))
        self._worker = worker
        worker.start()

    def resizeEvent(self, event: QtGui.QResizeEvent) -> None:
        super().resizeEvent(event)
        self._schedule_layout_refresh(immediate=False)

    def changeEvent(self, event: QtCore.QEvent) -> None:
        super().changeEvent(event)
        if event.type() == QtCore.QEvent.PaletteChange:
            self._schedule_layout_refresh(immediate=False)

    def closeEvent(self, event: QtGui.QCloseEvent) -> None:
        self.release_cached_previews(clear_shared_blob_cache=False)
        super().closeEvent(event)

    def _on_mode_changed(self) -> None:
        mode = self.zoom_mode()
        self.zoom_spin.setEnabled(mode == "custom")
        self.zoom_mode_changed.emit(mode)
        self._schedule_layout_refresh(immediate=False)

    def _on_zoom_changed(self, value: int) -> None:
        self.zoom_percent_changed.emit(value)
        if self.zoom_mode() == "custom":
            self._schedule_layout_refresh(immediate=False)

    def _show_empty(self) -> None:
        self.stack.setCurrentWidget(self.empty_label)
        self.loading_label.setText("")
        self.preview_list.clear()

    def _update_summary(self) -> None:
        shown = self.preview_list.count()
        if self._selected_total <= 0:
            self.summary_label.setText("")
            return
        self.summary_label.setText(t("preview_selection_fmt", selected=self._selected_total, shown=shown))

    def _schedule_layout_refresh(self, immediate: bool) -> None:
        if immediate:
            self._layout_timer.stop()
            self._update_icon_layout()
            return
        self._layout_timer.start()

    def _update_icon_layout(self) -> None:
        count = self.preview_list.count()
        if count <= 0:
            return

        icon_size = self._resolve_icon_size()
        self.preview_list.setIconSize(icon_size)
        # 名前が 2 行と、種類が 1 行。
        text_height = 3 * self.preview_list.fontMetrics().lineSpacing()
        item_size = QtCore.QSize(icon_size.width() + 24, icon_size.height() + text_height + 32)

        for idx in range(count):
            item = self.preview_list.item(idx)
            item.setSizeHint(item_size)

        for job_id in list(self._items_by_job):
            self._apply_job_icon(job_id)
        self._draw_cards()

    def _resolve_icon_size(self) -> QtCore.QSize:
        view = self.preview_list
        if self.zoom_mode() == "fit":
            # 縦のスクロールバーは、並べたあとで出てくる。出ていなくても、そのぶんを空けておく。
            width = max(260, view.maximumViewportSize().width() - view.verticalScrollBar().sizeHint().width())
            columns = max(1, min(6, width // 250))
            # 1 枚ごとに、間隔と、絵の外側の余白（24）が要る。1 px でも足りないと、Qt は次の段に送る。
            icon_width = max(150, min(360, (width - view.spacing() - 1) // columns - view.spacing() - 24))
        else:
            icon_width = int(_CARD_WIDTH * self.zoom_percent() / 100)
        return QtCore.QSize(icon_width, int(icon_width * _CARD_SHAPE))

    def _apply_job_icon(self, job_id: str) -> None:
        item = self._items_by_job.get(job_id)
        job = self._jobs_by_id.get(job_id)
        if item is None or job is None:
            return

        size = self.preview_list.iconSize()
        image = self._images_by_job.get(job_id)
        if image is not None and not image.isNull():
            source_key = int(image.cacheKey())
        else:
            source_key = hash((job.file_type.value, job.extension))
        # 拡大率の違う画面へ動かしたとき、明るい・暗いを変えたときは、作り直す。
        source_key = hash((source_key, self.devicePixelRatioF(), self.palette().cacheKey()))
        cache_key = (job_id, size.width(), size.height(), source_key)

        icon = self._scaled_icon_cache.get(cache_key)
        if icon is None:
            icon = self._build_card_icon(job, image, size)
            self._remember_scaled_icon(cache_key, icon)
        item.setIcon(icon)

    def _build_card_icon(
        self,
        job: PrintJob,
        image: QtGui.QImage | None,
        size: QtCore.QSize,
    ) -> QtGui.QIcon:
        ratio = self.devicePixelRatioF()
        pixmap = QtGui.QPixmap(size * ratio)
        pixmap.setDevicePixelRatio(ratio)
        pixmap.fill(QtCore.Qt.transparent)

        painter = QtGui.QPainter(pixmap)
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        painter.setRenderHint(QtGui.QPainter.SmoothPixmapTransform)

        viewport_rect = QtCore.QRect(QtCore.QPoint(0, 0), size).adjusted(4, 4, -4, -4)
        if image is not None and not image.isNull():
            source = QtGui.QPixmap.fromImage(image)
            scaled = source.scaled(
                viewport_rect.size() * ratio,
                QtCore.Qt.KeepAspectRatio,
                QtCore.Qt.SmoothTransformation,
            )
            scaled.setDevicePixelRatio(ratio)
            shown = scaled.deviceIndependentSize().toSize()
            target = QtCore.QRect(
                viewport_rect.x() + (viewport_rect.width() - shown.width()) // 2,
                viewport_rect.y() + (viewport_rect.height() - shown.height()) // 2,
                shown.width(),
                shown.height(),
            )
            painter.drawPixmap(target, scaled)
            # 白い紙は、線が無いと、どこまでが紙か分からない。
            painter.setPen(QtGui.QPen(self.palette().color(QtGui.QPalette.Dark), 1))
            painter.setBrush(QtCore.Qt.NoBrush)
            painter.drawRect(QtCore.QRectF(target).adjusted(-0.5, -0.5, 0.5, 0.5))
        else:
            icon = self._fallback_icon(job.file_path)
            side = max(64, min(120, int(min(viewport_rect.width(), viewport_rect.height()) * 0.48)))
            icon_pix = icon.pixmap(QtCore.QSize(side, side))
            target = QtCore.QRect(
                viewport_rect.x() + (viewport_rect.width() - side) // 2,
                viewport_rect.y() + (viewport_rect.height() - side) // 2,
                side,
                side,
            )
            painter.drawPixmap(target, icon_pix)

        painter.end()
        return QtGui.QIcon(pixmap)

    def _remember_scaled_icon(self, key: tuple[str, int, int, int], icon: QtGui.QIcon) -> None:
        if key in self._scaled_icon_cache:
            return
        self._scaled_icon_cache[key] = icon
        self._scaled_icon_order.append(key)
        if len(self._scaled_icon_order) <= _SCALED_ICON_CACHE_LIMIT:
            return
        oldest = self._scaled_icon_order.pop(0)
        self._scaled_icon_cache.pop(oldest, None)

    def _fallback_icon(self, file_path: str) -> QtGui.QIcon:
        icon = self._icon_provider.icon(QtCore.QFileInfo(file_path))
        if icon and not icon.isNull():
            return icon
        return self.style().standardIcon(QtWidgets.QStyle.SP_FileIcon)

    def _item_text(self, job: PrintJob) -> str:
        detail = self._type_label(job.file_type)
        if job.id in self._failed:
            detail = t("preview_failed")
        elif job.page_count is not None:
            detail = t("preview_pages_fmt", kind=detail, count=job.page_count)
        return f"{job.file_name}\n{detail}"

    @staticmethod
    def _type_label(file_type: FileType) -> str:
        if file_type == FileType.PDF:
            return t("label_pdf")
        if file_type == FileType.WORD:
            return t("label_word")
        if file_type == FileType.EXCEL:
            return t("label_excel")
        if file_type == FileType.PPT:
            return t("label_ppt")
        return t("label_unknown")

    @staticmethod
    def _file_signature(job: PrintJob) -> tuple[str, int, int] | None:
        try:
            path = Path(job.file_path)
            stat = path.stat()
            shown = "\n".join([str(path), *job.excel_sheets[:1]])
            return (shown, int(stat.st_mtime_ns), int(stat.st_size))
        except Exception:
            return None

    def _remember_image_cache(self, signature: tuple[str, int, int], image: QtGui.QImage) -> None:
        if signature in self._image_cache:
            return
        if max(image.width(), image.height()) > _CARD_EDGE:
            # 大きい絵は、今並んでいる分だけを持つ。120 枚もためると、1 GB を超える。
            size = QtCore.QSize(_CARD_EDGE, _CARD_EDGE)
            image = image.scaled(size, QtCore.Qt.KeepAspectRatio, QtCore.Qt.SmoothTransformation)
        self._image_cache[signature] = image
        self._image_cache_order.append(signature)
        if len(self._image_cache_order) <= _IMAGE_CACHE_LIMIT:
            return
        oldest = self._image_cache_order.pop(0)
        self._image_cache.pop(oldest, None)

    def _remember_fullscreen_cache(self, signature: tuple[str, int, int], image: QtGui.QImage) -> None:
        if signature in self._fullscreen_cache:
            return
        self._fullscreen_cache[signature] = image
        self._fullscreen_cache_order.append(signature)
        if len(self._fullscreen_cache_order) <= _FULLSCREEN_CACHE_LIMIT:
            return
        oldest = self._fullscreen_cache_order.pop(0)
        self._fullscreen_cache.pop(oldest, None)

    def _on_thumbnail_ready(self, job_id: str, signature, image, token: int) -> None:
        if token != self._request_token:
            return
        if not isinstance(image, QtGui.QImage) or image.isNull():
            if job_id not in self._images_by_job:
                self._failed.add(job_id)
                self.refresh_text(job_id)
            return
        self._images_by_job[job_id] = image
        self._failed.discard(job_id)  # 大きくして描き直したら、今度は開けた
        self.refresh_text(job_id)
        if isinstance(signature, tuple):
            self._remember_image_cache(signature, image)
        self._apply_job_icon(job_id)

    def _cancel_list_worker(self) -> None:
        if self._worker is None:
            return
        if self._worker.isRunning():
            self._worker.requestInterruption()
        else:
            self._worker = None

    def _on_list_worker_finished(self, worker: PdfPreviewWorker) -> None:
        self._workers.discard(worker)
        worker.deleteLater()
        if self._worker is not worker:
            return
        self._worker = None
        self.loading_label.setText("")
        self._draw_cards()

    def _on_item_double_clicked(self, item: QtWidgets.QListWidgetItem) -> None:
        data = item.data(QtCore.Qt.UserRole)
        job_id = str(data) if data else ""
        if not job_id:
            return
        self._open_fullscreen_preview(job_id)

    def _open_fullscreen_preview(self, job_id: str) -> None:
        job = self._jobs_by_id.get(job_id)
        if job is None:
            return

        if self._fullscreen_dialog is not None:
            self._fullscreen_dialog.close()

        dialog = FullscreenPreviewDialog(self.window())
        dialog.set_title(job.file_name, job.file_path)
        dialog.set_hint(t("preview_fullscreen_click_close"))
        dialog.finished.connect(self._on_fullscreen_closed)
        self._fullscreen_dialog = dialog
        self._fullscreen_job_id = job_id

        image = self._images_by_job.get(job_id)
        if image is not None and not image.isNull():
            dialog.set_image(image)
        else:
            dialog.set_icon(self._fallback_icon(job.file_path))

        if self._can_render_preview(job.file_type):
            dialog.set_status(t("preview_fullscreen_loading"))
            self._start_fullscreen_render(job)
        else:
            dialog.set_status("")

        dialog.showFullScreen()
        dialog.raise_()
        dialog.activateWindow()

    def _start_fullscreen_render(self, job: PrintJob) -> None:
        signature = self._file_signature(job)
        if signature is not None:
            cached = self._fullscreen_cache.get(signature)
            if cached is not None and not cached.isNull():
                if self._fullscreen_dialog and self._fullscreen_job_id == job.id:
                    self._fullscreen_dialog.set_image(cached)
                    self._fullscreen_dialog.set_status("")
                return

        # 前の描画が終わっていなければ、終わったときに _on_fullscreen_worker_finished が始める。
        self._fullscreen_waiting = not self._cancel_fullscreen_worker()
        if self._fullscreen_waiting:
            return
        edge = self._fullscreen_target_edge()
        worker = SinglePdfPreviewWorker(
            job_id=job.id,
            file_path=job.file_path,
            file_type=job.file_type,
            signature=signature,
            target_long_edge=edge,
            parent=self,
            sheet=next(iter(job.excel_sheets), ""),
        )
        worker.image_ready.connect(self._on_fullscreen_image_ready)
        worker.finished.connect(lambda w=worker: self._on_fullscreen_worker_finished(w))
        self._fullscreen_worker = worker
        worker.start()

    def _fullscreen_target_edge(self) -> int:
        if self._fullscreen_dialog:
            screen = self._fullscreen_dialog.screen()
        else:
            screen = QtGui.QGuiApplication.primaryScreen()
        if screen is None:
            return 1600
        size = screen.size() * screen.devicePixelRatio()
        return max(1400, int(max(size.width(), size.height()) * 1.15))

    def _on_fullscreen_image_ready(self, job_id: str, signature, image) -> None:
        if not isinstance(image, QtGui.QImage) or image.isNull():
            if self._fullscreen_dialog and self._fullscreen_job_id == job_id:
                self._fullscreen_dialog.set_status("" if job_id in self._images_by_job else t("preview_failed"))
            return

        if isinstance(signature, tuple):
            self._remember_fullscreen_cache(signature, image)

        if self._fullscreen_dialog and self._fullscreen_job_id == job_id:
            self._fullscreen_dialog.set_image(image)
            self._fullscreen_dialog.set_status("")

    def _cancel_fullscreen_worker(self) -> bool:
        if self._fullscreen_worker is None:
            return True
        worker = self._fullscreen_worker
        self._fullscreen_worker = None
        if worker.isRunning():
            # ここで待つと、Office の書き出しが終わるまで画面が固まる。動いている QThread は、終わるまで手放さない。
            worker.requestInterruption()
            self._fullscreen_worker = worker
            return False
        try:
            worker.finished.disconnect()
        except Exception:
            pass
        try:
            worker.image_ready.disconnect(self._on_fullscreen_image_ready)
        except Exception:
            pass
        worker.deleteLater()
        return True

    def _on_fullscreen_worker_finished(self, worker: SinglePdfPreviewWorker) -> None:
        if self._fullscreen_worker is worker:
            self._fullscreen_worker = None
        worker.deleteLater()
        job = self._jobs_by_id.get(self._fullscreen_job_id)
        if self._fullscreen_waiting and self._fullscreen_dialog is not None and job is not None:
            self._start_fullscreen_render(job)

    def _on_fullscreen_closed(self, _result: int) -> None:
        self._fullscreen_dialog = None
        self._fullscreen_job_id = ""
        self._cancel_fullscreen_worker()

    def _apply_styles(self) -> None:
        self.empty_label.setObjectName("previewEmpty")
        self.preview_list.setObjectName("previewList")
        self.setStyleSheet("""
            QLabel#previewEmpty {
                padding: 20px;
            }
            QListWidget#previewList {
                border: none;
                background: transparent;
            }
            QListWidget#previewList::item {
                border: 1px solid palette(mid);
                border-radius: 8px;
                padding: 8px;
                margin: 2px;
                background: palette(base);
            }
            QListWidget#previewList::item:hover {
                border-color: palette(highlight);
                background: palette(alternate-base);
            }
            """)
