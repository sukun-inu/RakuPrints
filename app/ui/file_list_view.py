from __future__ import annotations

import os
from typing import List

from PySide6 import QtCore, QtGui, QtWidgets

from app.controller.job_manager import JobManager
from app.model.print_job import JobStatus, FileType
from app.i18n import t
from app.ui import theme
from app.ui.widgets import Cell, KeyboardMark, center_check, tip

CHECK, NAME, PLACE, KIND, LABEL, SHEETS, PAGES, PRINTER, STATUS = range(9)

# 状態の印（14 x 14 の升目での線）。色だけだと、見分けにくい人がいる。
_MARKS = {
    JobStatus.WAITING: (),
    JobStatus.PRINTING: ((7, 4), (7, 7), (9.5, 8.5)),
    JobStatus.SUCCESS: ((4, 7.2), (6.2, 9.4), (10, 5)),
    JobStatus.FAILED: ((4.8, 4.8), (9.2, 9.2), None, (9.2, 4.8), (4.8, 9.2)),
    JobStatus.CANCELLED: ((4.2, 7), (9.8, 7)),
    JobStatus.SKIPPED: ((4.2, 7), (9.8, 7)),
}


def _status_icon(status: JobStatus, color: QtGui.QColor) -> QtGui.QIcon:
    """丸の中に印を 1 つ。細かく描いておき、使う大きさへは Qt が縮める（拡大して使う画面でもにじまない）。"""
    fine = 4
    pixmap = QtGui.QPixmap(14 * fine, 14 * fine)
    pixmap.setDevicePixelRatio(fine)
    pixmap.fill(QtCore.Qt.transparent)
    filled = status in (JobStatus.SUCCESS, JobStatus.FAILED)
    painter = QtGui.QPainter(pixmap)
    painter.setRenderHint(QtGui.QPainter.Antialiasing)
    painter.setPen(QtGui.QPen(color, 1.4))
    painter.setBrush(color if filled else QtCore.Qt.NoBrush)
    painter.drawEllipse(QtCore.QRectF(1, 1, 12, 12))
    ink = QtGui.QColor(theme.look().base) if filled else color
    painter.setPen(QtGui.QPen(ink, 1.6, QtCore.Qt.SolidLine, QtCore.Qt.RoundCap))
    marks = _MARKS[status]
    for start, end in zip(marks, marks[1:]):
        if start and end:
            painter.drawLine(QtCore.QPointF(*start), QtCore.QPointF(*end))
    painter.end()
    return QtGui.QIcon(pixmap)


class JobTableModel(QtCore.QAbstractTableModel):
    def __init__(self, job_manager: JobManager) -> None:
        super().__init__()
        self._job_manager = job_manager
        self._job_manager.jobs_changed.connect(self._on_jobs_changed)
        self._job_manager.job_updated.connect(self._on_job_updated)
        self.sorting = False
        self._status_icons: dict[tuple[JobStatus, str], QtGui.QIcon] = {}
        self._file_icon_provider = QtWidgets.QFileIconProvider()
        self._file_icon_cache: dict[str, QtGui.QIcon] = {}

    def rowCount(self, parent: QtCore.QModelIndex = QtCore.QModelIndex()) -> int:
        return self._job_manager.job_count()

    def columnCount(self, parent: QtCore.QModelIndex = QtCore.QModelIndex()) -> int:
        return len(self._headers())

    def headerData(self, section: int, orientation: QtCore.Qt.Orientation, role: int = QtCore.Qt.DisplayRole):
        if orientation != QtCore.Qt.Horizontal:
            return None
        if role == QtCore.Qt.DisplayRole:
            return self._headers()[section]
        if role == QtCore.Qt.TextAlignmentRole:
            return self._alignment(section)
        return None

    @staticmethod
    def _alignment(column: int) -> QtCore.Qt.AlignmentFlag:
        side = {CHECK: QtCore.Qt.AlignHCenter, PAGES: QtCore.Qt.AlignRight}.get(column, QtCore.Qt.AlignLeft)
        return side | QtCore.Qt.AlignVCenter

    def data(self, index: QtCore.QModelIndex, role: int = QtCore.Qt.DisplayRole):
        if not index.isValid():
            return None
        job = self._job_manager.get_job(index.row())
        column = index.column()

        if role == QtCore.Qt.CheckStateRole and column == CHECK:
            return QtCore.Qt.Checked if job.enabled else QtCore.Qt.Unchecked

        if role == QtCore.Qt.DisplayRole and column != CHECK:
            return self.text(job, column)

        if role == QtCore.Qt.TextAlignmentRole:
            return self._alignment(column)

        if role == QtCore.Qt.DecorationRole and column == STATUS:
            return self._status_icon(job.status)

        if role == QtCore.Qt.DecorationRole and column == NAME:
            return self._file_icon(job.file_path, job.extension)

        if role == QtCore.Qt.ForegroundRole and column == STATUS:
            return theme.status_color(job.status)

        if role == QtCore.Qt.ToolTipRole:
            return self._tool_tip(job, column) or None

        return None

    def text(self, job, column: int) -> str:
        """升目に出す文字。"""
        if column == NAME:
            return job.file_name
        if column == PLACE:
            return os.path.dirname(job.file_path)
        if column == KIND:
            return self._format_file_type(job.file_type)
        if column == LABEL:
            return self._format_label(job)
        if column == SHEETS:
            return self._format_sheets(job)
        if column == PAGES:
            return self._format_pages(job)
        if column == PRINTER:
            return self._format_printer(job)
        if column == STATUS:
            return self._format_status(job)
        return ""

    def _tool_tip(self, job, column: int) -> str:
        """列が狭くて読めないものを、全部読めるように。"""
        if column == SHEETS and job.excel_sheets:
            return tip("\n".join(job.excel_sheets))
        if column in (NAME, PLACE):
            return tip(job.file_path)
        if column == PRINTER:
            return tip(job.printer_name)
        return tip(job.message)

    def _status_icon(self, status: JobStatus) -> QtGui.QIcon:
        color = theme.status_color(status)
        key = (status, color.name())  # 明るさを変えると、色も変わる。
        if key not in self._status_icons:
            self._status_icons[key] = _status_icon(status, color)
        return self._status_icons[key]

    def flags(self, index: QtCore.QModelIndex):
        if not index.isValid():
            return QtCore.Qt.ItemIsDropEnabled
        # 行そのものには落とせないと答える。落とせると言うと、Qt は「どの行の前か」を教えてくれない。
        flags = QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsEnabled | QtCore.Qt.ItemIsDragEnabled
        if index.column() == CHECK:
            flags |= QtCore.Qt.ItemIsUserCheckable
        return flags

    def setData(self, index: QtCore.QModelIndex, value, role: int = QtCore.Qt.EditRole) -> bool:
        if not index.isValid():
            return False
        if index.column() == CHECK and role == QtCore.Qt.CheckStateRole:
            job = self._job_manager.get_job(index.row())
            # キーボードからは、列挙型ではなく数（2）で来る。
            enabled = value in (QtCore.Qt.Checked, QtCore.Qt.Checked.value)
            self._job_manager.set_job_enabled(job.id, enabled)
            return True
        return False

    def supportedDropActions(self) -> QtCore.Qt.DropActions:
        return QtCore.Qt.MoveAction

    def mimeTypes(self) -> list[str]:
        return ["application/x-oss-print-row"]

    def mimeData(self, indexes: list[QtCore.QModelIndex]) -> QtCore.QMimeData:
        mime_data = QtCore.QMimeData()
        rows = sorted({index.row() for index in indexes})
        if rows:
            mime_data.setData(self.mimeTypes()[0], ",".join(map(str, rows)).encode("utf-8"))
        return mime_data

    def dropMimeData(
        self,
        data: QtCore.QMimeData,
        action: QtCore.Qt.DropAction,
        row: int,
        column: int,
        parent: QtCore.QModelIndex,
    ) -> bool:
        if action == QtCore.Qt.IgnoreAction:
            return True
        if not data.hasFormat(self.mimeTypes()[0]):
            return False
        rows = bytes(data.data(self.mimeTypes()[0])).decode("utf-8").split(",")
        job_ids = [self._job_manager.get_job(int(source_row)).id for source_row in rows]
        destination_row = row
        if destination_row == -1:
            destination_row = self.rowCount()
        before = self._order()
        # 知らせるのは、全部動かしてから 1 回。1 行ごとに表を作り直すと、100 行を動かすだけで、画面が何分も固まる。
        with QtCore.QSignalBlocker(self._job_manager):
            # 上の行から順に、前に入れた行のすぐ後ろへ入れる（選んだ行どうしの並びは変わらない）。
            for job_id in job_ids:
                source_row = self._order().index(job_id)
                if destination_row > source_row:
                    destination_row -= 1
                self._job_manager.move_job(source_row, destination_row)
                destination_row += 1
        # 何行かをまとめて元の場所へ戻すと、途中では動いても、並びは変わらない。
        moved = self._order() != before
        if moved:
            self._job_manager.jobs_changed.emit()
        return moved

    def _order(self) -> list[str]:
        return [job.id for job in self._job_manager.jobs()]

    def sort(self, column: int, order: QtCore.Qt.SortOrder = QtCore.Qt.AscendingOrder) -> None:
        if column < 0:  # 「並べ替えていない」に戻したとき。いまの順のまま。
            return
        self.sorting = True
        try:
            self._job_manager.sort_jobs(column, order == QtCore.Qt.DescendingOrder)
        finally:
            self.sorting = False

    def retranslate(self) -> None:
        # Only emit layoutChanged to avoid recursion from headerDataChanged
        # The header will be updated when the view requests headerData()
        self.layoutChanged.emit()

    def _headers(self) -> list[str]:
        return [
            t("table_print"),
            t("table_file"),
            t("table_path"),
            t("table_type"),
            t("table_label"),
            t("table_sheet"),
            t("table_pages"),
            t("table_printer"),
            t("table_status"),
        ]

    def _format_file_type(self, file_type: FileType) -> str:
        if file_type == FileType.PDF:
            return "PDF"
        if file_type == FileType.WORD:
            return "Word"
        if file_type == FileType.EXCEL:
            return "Excel"
        if file_type == FileType.PPT:
            return "PowerPoint"
        return t("label_unknown")

    def _format_label(self, job) -> str:
        ext = job.extension
        if ext == ".pdf":
            return t("label_pdf")
        if ext in (".doc", ".docx"):
            return t("label_word")
        if ext in (".xls", ".xlsx", ".xlsm"):
            return t("label_excel")
        if ext in (".ppt", ".pptx"):
            return t("label_ppt")
        return t("label_unknown")

    def _format_sheets(self, job) -> str:
        if job.file_type != FileType.EXCEL:
            return ""
        if not job.excel_sheets:
            return t("label_all_sheets")
        joined = ", ".join(job.excel_sheets)
        return joined if len(joined) <= 20 else f"{joined[:17]}..."

    def _format_pages(self, job) -> str:
        if job.page_count is not None:
            return str(job.page_count)
        if job.page_count_failed:
            return "-"
        return "..."

    def _format_printer(self, job) -> str:
        return job.printer_name or t("label_auto")

    def _format_status(self, job) -> str:
        if job.status == JobStatus.FAILED and job.message:
            summary = job.summary or job.message
            return f"{self._status_text(job.status)}: {summary}"
        return self._status_text(job.status)

    def _file_icon(self, file_path: str, extension: str) -> QtGui.QIcon | None:
        key = extension.lower() if extension else ""
        if not key:
            key = str(file_path)
        cached = self._file_icon_cache.get(key)
        if cached is not None:
            return cached
        info = QtCore.QFileInfo(file_path)
        icon = self._file_icon_provider.icon(info)
        if icon is None or icon.isNull():
            return None
        self._file_icon_cache[key] = icon
        return icon

    def _status_text(self, status: JobStatus) -> str:
        mapping = {
            JobStatus.WAITING: t("status_waiting"),
            JobStatus.PRINTING: t("status_printing"),
            JobStatus.SUCCESS: t("status_success"),
            JobStatus.FAILED: t("status_failed"),
            JobStatus.CANCELLED: t("status_cancelled"),
            JobStatus.SKIPPED: t("status_skipped"),
        }
        return mapping.get(status, status.value)

    def _on_jobs_changed(self) -> None:
        self.beginResetModel()
        self.endResetModel()

    def _on_job_updated(self, job_id: str) -> None:
        for row in range(self._job_manager.job_count()):
            if self._job_manager.get_job(row).id == job_id:
                top_left = self.index(row, 0)
                bottom_right = self.index(row, self.columnCount() - 1)
                self.dataChanged.emit(top_left, bottom_right, [])
                break


class _RowDelegate(Cell):
    """1 つの升目の描き方。"""

    # 入り切らないときに略すところ。名前は後ろ（日付や版）も、場所はいちばん下のフォルダーが、見分けに効く。
    _ELIDE = {NAME: QtCore.Qt.ElideMiddle, PRINTER: QtCore.Qt.ElideMiddle, PLACE: QtCore.Qt.ElideLeft}

    def initStyleOption(self, option: QtWidgets.QStyleOptionViewItem, index: QtCore.QModelIndex) -> None:
        super().initStyleOption(option, index)
        option.textElideMode = self._ELIDE.get(index.column(), QtCore.Qt.ElideRight)
        if index.column() == CHECK:
            center_check(option)
        # 選んだ行でも、印刷中（触れない）でも、状態の色と絵の色を変えない。Qt は、字を選択の色に替え、絵には青や
        # 灰色を混ぜる。
        option.palette.setBrush(QtGui.QPalette.HighlightedText, option.palette.brush(QtGui.QPalette.Text))
        if not option.icon.isNull():
            pixmap = option.icon.pixmap(option.decorationSize, option.widget.devicePixelRatioF())
            option.icon = QtGui.QIcon(pixmap)
            option.icon.addPixmap(pixmap, QtGui.QIcon.Selected)
            option.icon.addPixmap(pixmap, QtGui.QIcon.Disabled)


class FileListView(KeyboardMark, QtWidgets.QTableView):
    files_dropped = QtCore.Signal(list)
    printer_requested = QtCore.Signal(str)
    excel_sheets_requested = QtCore.Signal(str)
    print_selected_requested = QtCore.Signal(list)
    printer_selected_requested = QtCore.Signal(list)
    pdf_options_requested = QtCore.Signal(list)
    column_widths_changed = QtCore.Signal(list)

    # 自動で決める幅。長い名前が 1 つあるだけで、印刷の結果（状態）が窓の外へ押し出されないように、限りを決めておく。
    _WIDEST = {SHEETS: 160, PRINTER: 240, STATUS: 300}
    # 窓に収まらないときに縮める順と、縮めてよい幅。何を印刷するのかが分かる「ファイル名」は、いちばん後。
    _SHRINK = ((PLACE, 80), (SHEETS, 80), (PRINTER, 130), (STATUS, 130), (NAME, 160))

    def __init__(self, job_manager: JobManager, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self._job_manager = job_manager
        self._auto_resize_columns = True
        self._suppress_width_signal = False
        self._needed: dict[int, int] = {}  # 列ごとの、中身が全部入る幅
        self._measure_timer = QtCore.QTimer(self)  # 続けて変わっても、測るのは 1 回
        self._measure_timer.setSingleShot(True)
        self._measure_timer.timeout.connect(self._measure_columns)
        self._column_width_timer = QtCore.QTimer(self)
        self._column_width_timer.setSingleShot(True)
        self._column_width_timer.setInterval(400)
        self._column_width_timer.timeout.connect(self._emit_column_widths)
        self.setAcceptDrops(True)
        self.setDragEnabled(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QtWidgets.QAbstractItemView.DragDrop)
        # 表の既定は「上書き」。並べ替えたあとに、Qt が元の行の中身（チェック）を消しに来る。
        self.setDragDropOverwriteMode(False)
        self.setDefaultDropAction(QtCore.Qt.MoveAction)
        self.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.setSelectionMode(QtWidgets.QAbstractItemView.MultiSelection)
        self.setAlternatingRowColors(True)
        self.setContextMenuPolicy(QtCore.Qt.CustomContextMenu)
        self.setEditTriggers(QtWidgets.QAbstractItemView.SelectedClicked | QtWidgets.QAbstractItemView.DoubleClicked)
        self.setWordWrap(False)  # 折り返すと、1 行しか見えない升目では、名前の後ろが読めなくなる。
        self.setTabKeyNavigation(False)  # 表の既定では、Tab が升目を巡るだけで、右の設定へ出られない。

        self._model = JobTableModel(job_manager)
        self.setModel(self._model)
        self.setItemDelegate(_RowDelegate(self))
        header = self.horizontalHeader()
        header.setSortIndicator(-1, QtCore.Qt.AscendingOrder)  # まだ、どの列でも並べ替えていない。
        self.setSortingEnabled(True)
        header.setHighlightSections(False)
        header.setStretchLastSection(False)
        header.setSectionsClickable(True)
        # Allow interactive resizing of columns and show horizontal scrollbar
        header.setSectionResizeMode(QtWidgets.QHeaderView.Interactive)
        header.setContextMenuPolicy(QtCore.Qt.CustomContextMenu)
        header.customContextMenuRequested.connect(self._on_header_menu)
        # 「ラベル」（Word文書）は「種類」（Word）と同じことを言う。場所を取るので隠す。列そのものは残す（前の版が
        # 保存した幅は、9 列ぶんある）。
        self.setColumnHidden(LABEL, True)
        self.setHorizontalScrollMode(QtWidgets.QAbstractItemView.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAsNeeded)
        self.verticalHeader().setDefaultSectionSize(28)
        self.verticalHeader().setVisible(False)
        self.setShowGrid(True)
        self.doubleClicked.connect(self._on_double_click)
        self.customContextMenuRequested.connect(self._on_context_menu)
        header.sectionResized.connect(self._on_section_resized)
        self._job_manager.jobs_changed.connect(self._on_jobs_changed)
        self._sorted: dict[str, object] = {}  # 並べ替えたときの順と、並べた列の中身
        self._box_pressed = False
        # 一覧が変わると、表は作り直され、選択が消える。選んであった行（の仕事）を、選び直しておく。
        self._remembered_ids: list[str] = []
        self._handled: set[str] = set()  # mark_handled
        self.selectionModel().selectionChanged.connect(self._remember_selection)
        self._model.modelReset.connect(lambda: self._restore_selection(self._remembered_ids))
        self._model.dataChanged.connect(lambda first, _last, _roles: self._on_row_changed(first.row()))

    def _remember_selection(self, *_args) -> None:
        self._remembered_ids = self._selected_job_ids()

    def mark_handled(self, job_ids: list[str]) -> None:
        """この行たちには、頼まれたことをし終えた。選んだままにしておくが（続けて、別のこともできる）、次に別の行を
        クリックしたら、選び直しにする。

        クリックは、選ぶ行を足す。足していくだけだと、1 行ずつ片付けるときに、前の行まで、もう一度変わる（外したはずの
        印がまた付き、要らないものが印刷される）。"""
        self._handled = set(job_ids)

    def retranslate(self) -> None:
        self._model.retranslate()
        self._measure_timer.start(0)

    def apply_column_widths(self, widths: list[int] | None) -> None:
        self._suppress_width_signal = True
        try:
            if widths and len(widths) == self._model.columnCount():
                self._auto_resize_columns = False
                for index, width in enumerate(widths):
                    if width > 0:
                        self.setColumnWidth(index, width)
            else:
                self._auto_resize_columns = True
                self._measure_columns()
        finally:
            self._suppress_width_signal = False

    @staticmethod
    def _accept_files(event: QtGui.QDropEvent) -> None:
        # 受け取るのは写しだけ。Shift を押したままだと、Windows は「移動」を勧めてくる。そう答えると、エクスプローラーは
        # 渡し終えたものとして、元のファイルを消す。「移動」しかできないもの（ごみ箱の中のファイル）は断る。
        event.setDropAction(QtCore.Qt.CopyAction)
        event.setAccepted(event.dropAction() != QtCore.Qt.MoveAction)

    def dragEnterEvent(self, event: QtGui.QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            self._accept_files(event)
        else:
            super().dragEnterEvent(event)

    def dragMoveEvent(self, event: QtGui.QDragMoveEvent) -> None:
        if event.mimeData().hasUrls():
            self._accept_files(event)
        else:
            super().dragMoveEvent(event)

    def dropEvent(self, event: QtGui.QDropEvent) -> None:
        if event.mimeData().hasUrls():
            paths: List[str] = []
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    paths.append(url.toLocalFile())
            if paths:
                self.files_dropped.emit(paths)
            self._accept_files(event)
        else:
            # QTableView の並べ替えは moveRows のあるモデル向けで、選んだ行のうち、もう場所の合っている行があると、
            # 残りを動かさずに終わる。その手前の、dropMimeData に渡すほうを使う。
            QtWidgets.QAbstractItemView.dropEvent(self, event)
            if event.isAccepted():  # 元の場所に戻しただけ（クリックした手が滑ったときなど）なら、何もしていない。
                self.mark_handled(self._selected_job_ids())

    def _on_double_click(self, index: QtCore.QModelIndex) -> None:
        if not index.isValid():
            return
        if index.column() == PRINTER:
            job = self._job_manager.get_job(index.row())
            self.printer_requested.emit(job.id)

    def _on_section_resized(self, _index: int, _old: int, _new: int) -> None:
        if self._suppress_width_signal:
            return
        self._auto_resize_columns = False
        self._column_width_timer.start()

    def flush_column_widths(self) -> None:
        """動かしたばかりで、まだ知らせていない幅があれば、今すぐ知らせる（アプリを閉じるとき）。"""
        if self._column_width_timer.isActive():
            self._column_width_timer.stop()
            self._emit_column_widths()

    def _emit_column_widths(self) -> None:
        # 隠した列の幅は 0 と返ってくる。0 は読み込むときに捨てられ、残りの幅まで使えなくなる。
        hidden = self.horizontalHeader().defaultSectionSize()
        widths = [self.columnWidth(i) or hidden for i in range(self._model.columnCount())]
        self.column_widths_changed.emit(widths)

    def _cell_width(self, row: int, column: int) -> int:
        return self.sizeHintForIndex(self._model.index(row, column)).width() + 1  # 1 は、升目の線

    def _measure_columns(self) -> None:
        """列ごとに、いちばん長い中身が入る幅を調べて、配り直す。

        Qt に全部の升目を測らせると、何百ものファイルがあるとき、画面がつかえる。文字の長さを自分で比べて、Qt には、
        いちばん長い 1 つだけを聞く。
        """
        if not self._auto_resize_columns:
            return
        self.ensurePolished()
        jobs = self._job_manager.jobs()
        for column in range(self._model.columnCount()):
            if self.isColumnHidden(column):
                continue
            self._needed[column] = self.horizontalHeader().sectionSizeHint(column)
            rows = {self._model.text(job, column): row for row, job in enumerate(jobs)}
            if rows:
                longest = rows[max(rows, key=self.fontMetrics().horizontalAdvance)]
                self._needed[column] = max(self._needed[column], self._cell_width(longest, column))
        # 「印刷中」や「キャンセル」に変わるたびに列が動かないように、はじめから取っておく。
        self._needed[STATUS] = max(self._needed[STATUS], 130)
        self._fit_columns()

    def _widen_for_row(self, row: int) -> None:
        """1 行だけ変わったら、その行が入るまで広げる。印刷の途中で列が行ったり来たりしないように、縮めはしない。"""
        if not self._auto_resize_columns:
            return
        needed = {column: max(width, self._cell_width(row, column)) for column, width in self._needed.items()}
        if needed != self._needed:
            self._needed = needed
            self._fit_columns()

    def _fit_columns(self) -> None:
        """全部の列が窓に収まるように、幅を配る。余りは、まず失敗の理由に、残りを「場所」に回す。"""
        if not self._needed:
            return
        widths = {column: min(needed, self._WIDEST.get(column, needed)) for column, needed in self._needed.items()}
        missing = sum(widths.values()) - self.viewport().width()
        for column, narrowest in self._SHRINK:
            cut = max(0, min(missing, widths[column] - narrowest))
            widths[column] -= cut
            missing -= cut
        spare = max(0, -missing)
        reason = min(spare, self._needed[STATUS] - widths[STATUS])
        widths[STATUS] += reason
        widths[PLACE] += spare - reason
        self._suppress_width_signal = True
        try:
            for column, width in widths.items():
                self.setColumnWidth(column, width)
        finally:
            self._suppress_width_signal = False

    def _on_header_menu(self, pos: QtCore.QPoint) -> None:
        menu = QtWidgets.QMenu(self)
        fit_action = menu.addAction(t("list_fit_columns"))
        fit_action.setEnabled(not self._auto_resize_columns)
        if menu.exec(self.horizontalHeader().viewport().mapToGlobal(pos)) == fit_action:
            self._auto_resize_columns = True
            self._column_width_timer.stop()
            self._measure_columns()
            self.column_widths_changed.emit([])

    def showEvent(self, event: QtGui.QShowEvent) -> None:
        super().showEvent(event)
        self._measure_columns()

    def changeEvent(self, event: QtCore.QEvent) -> None:
        super().changeEvent(event)
        if event.type() in (QtCore.QEvent.FontChange, QtCore.QEvent.StyleChange):
            self._measure_timer.start(0)

    def resizeEvent(self, event: QtGui.QResizeEvent) -> None:
        super().resizeEvent(event)
        if self._auto_resize_columns:
            self._fit_columns()

    def paintEvent(self, event: QtGui.QPaintEvent) -> None:
        super().paintEvent(event)
        if self._job_manager.job_count() == 0:
            self._paint_hint()

    def _paint_hint(self) -> None:
        """何も並んでいないときに、最初の一歩を真ん中に出す。"""
        room = QtCore.QRectF(self.viewport().rect()).adjusted(24, 24, -24, -24)
        painter = QtGui.QPainter(self.viewport())
        option = QtGui.QTextOption(QtCore.Qt.AlignCenter)
        option.setWrapMode(QtGui.QTextOption.WrapAtWordBoundaryOrAnywhere)
        large = self.font()
        large.setPointSizeF(large.pointSizeF() * 1.4)
        half = room.height() / 2
        painter.setPen(QtGui.QColor(theme.look().text))
        painter.setFont(large)
        option.setAlignment(QtCore.Qt.AlignHCenter | QtCore.Qt.AlignBottom)
        painter.drawText(room.adjusted(0, 0, 0, -half - 6), t("list_empty"), option)
        painter.setPen(QtGui.QColor(theme.look().soft_text))
        painter.setFont(self.font())
        option.setAlignment(QtCore.Qt.AlignHCenter | QtCore.Qt.AlignTop)
        painter.drawText(room.adjusted(0, half + 6, 0, 0), t("list_empty_hint"), option)

    def _on_jobs_changed(self) -> None:
        self._check_sort_arrow()
        self._measure_timer.start(0)

    def _on_row_changed(self, row: int) -> None:
        self._widen_for_row(row)
        job = self._job_manager.get_job(row)
        if self._sorted.get(job.id) != self._sort_value(job):
            self._drop_sort_arrow()

    def _check_sort_arrow(self) -> None:
        """見出しの矢印は、その順に並んでいるあいだだけ。足す・動かす・並べた列の中身が変わる、のあとも残ると、
        順番を読み違える。"""
        now = {job.id: self._sort_value(job) for job in self._job_manager.jobs()}
        if self._model.sorting:
            self._sorted = now
        elif list(now.items()) != [(job_id, value) for job_id, value in self._sorted.items() if job_id in now]:
            self._drop_sort_arrow()

    def _sort_value(self, job) -> object:
        column = self.horizontalHeader().sortIndicatorSection()
        return job.enabled if column == CHECK else self._model.text(job, column)

    def _drop_sort_arrow(self) -> None:
        self.horizontalHeader().setSortIndicator(-1, QtCore.Qt.AscendingOrder)

    def mouseMoveEvent(self, event: QtGui.QMouseEvent) -> None:
        # 印を押した手が、離す前に滑ることがある。印を押したことを Qt は知らないので、渡すと、前に押した行から
        # ここまでを、全部選んでしまう。
        if not self._box_pressed:
            super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QtGui.QMouseEvent) -> None:
        self._box_pressed = False
        super().mouseReleaseEvent(event)

    def mousePressEvent(self, event: QtGui.QMouseEvent) -> None:
        self.leave_keyboard()
        if event.button() == QtCore.Qt.RightButton:
            index = self.indexAt(event.position().toPoint())
            if index.isValid() and not self.selectionModel().isRowSelected(index.row()):
                # 選んでいない行の上なら、その行のメニューにする（エクスプローラーと同じ）。
                self.selectionModel().select(
                    index, QtCore.QItemSelectionModel.ClearAndSelect | QtCore.QItemSelectionModel.Rows
                )
        if event.button() == QtCore.Qt.LeftButton:
            pos = event.position().toPoint() if hasattr(event, "position") else event.pos()
            index = self.indexAt(pos)
            if index.isValid() and index.column() == CHECK:
                self._box_pressed = True
                current = self.model().data(index, QtCore.Qt.CheckStateRole)
                new_state = QtCore.Qt.Unchecked if current == QtCore.Qt.Checked else QtCore.Qt.Checked
                rows = [idx.row() for idx in self.selectionModel().selectedRows()]
                if index.row() not in rows:
                    rows = [index.row()]
                job_ids = [self._job_manager.get_job(row).id for row in rows]
                self._job_manager.set_jobs_enabled(job_ids, new_state == QtCore.Qt.Checked)
                if index.row() in rows and len(rows) > 1:
                    self.selectionModel().setCurrentIndex(index, QtCore.QItemSelectionModel.NoUpdate)
                else:
                    self.selectionModel().select(
                        index,
                        QtCore.QItemSelectionModel.ClearAndSelect | QtCore.QItemSelectionModel.Rows,
                    )
                self.mark_handled(self._selected_job_ids())
                return
            if index.isValid() and not event.modifiers():  # Ctrl を押しながらなら、いつでも足す。
                handled, self._handled = self._handled, set()
                clicked_new = not self.selectionModel().isRowSelected(index.row())
                if clicked_new and handled.issuperset(self._selected_job_ids()):
                    self.clearSelection()
        super().mousePressEvent(event)

    def keyPressEvent(self, event: QtGui.QKeyEvent) -> None:
        if event.matches(QtGui.QKeySequence.SelectAll):
            self.selectAll()
            return
        if event.modifiers() & QtCore.Qt.AltModifier and event.key() == QtCore.Qt.Key_Up:
            self._move_selected(-1)
            return
        if event.modifiers() & QtCore.Qt.AltModifier and event.key() == QtCore.Qt.Key_Down:
            self._move_selected(1)
            return
        if event.key() == QtCore.Qt.Key_Space:
            rows = [idx.row() for idx in self.selectionModel().selectedRows()]
            framed = self.currentIndex()  # 並べ替えたあとは、どの行にも無い。
            if rows and self.by_keyboard and framed.isValid() and framed.row() not in rows:
                # 矢印キーで、選んだ行の外へ出ている。変わるのは、枠で囲んで見せている行。
                job = self._job_manager.get_job(framed.row())
                self._job_manager.set_job_enabled(job.id, not job.enabled)
                return
            if rows:
                jobs = [self._job_manager.get_job(row) for row in rows]
                enable = not all(job.enabled for job in jobs)
                self._job_manager.set_jobs_enabled([job.id for job in jobs], enable)
                self.mark_handled([job.id for job in jobs])
                return
            if not self.by_keyboard:
                return  # 色も枠も、どこにも付いていない。Qt に渡すと、最後に触った行の印が、気づかないうちに変わる。
        if event.key() == QtCore.Qt.Key_Delete:
            self._confirm_and_remove_selected()
            return
        super().keyPressEvent(event)

    def _on_context_menu(self, pos: QtCore.QPoint) -> None:
        selected_ids = self._selected_job_ids()
        excel_job = self._selected_excel_job()
        menu = QtWidgets.QMenu(self)
        # 上のボタンと同じことは、同じ名前で呼ぶ。
        print_selected_action = menu.addAction(t("action_print_selected"))
        menu.addSeparator()
        printer_selected_action = menu.addAction(t("action_set_printer"))
        pdf_options_action = menu.addAction(t("action_pdf_options"))
        sheet_action = menu.addAction(t("action_excel_sheets"))
        menu.addSeparator()
        move_up_action = menu.addAction(t("action_move_up"))
        move_down_action = menu.addAction(t("action_move_down"))
        menu.addSeparator()
        enable_action = menu.addAction(t("context_enable"))
        disable_action = menu.addAction(t("context_disable"))
        menu.addSeparator()
        delete_action = menu.addAction(t("action_delete_selected"))
        if not selected_ids:
            print_selected_action.setEnabled(False)
            printer_selected_action.setEnabled(False)
            sheet_action.setEnabled(False)
            enable_action.setEnabled(False)
            disable_action.setEnabled(False)
            delete_action.setEnabled(False)
        if excel_job is None:
            sheet_action.setEnabled(False)
        if not any(job.file_type == FileType.PDF for job in self._selected_jobs()):
            pdf_options_action.setEnabled(False)
        if not selected_ids:
            move_up_action.setEnabled(False)
            move_down_action.setEnabled(False)
        else:
            can_move_up, can_move_down = self._can_move_selected()
            move_up_action.setEnabled(can_move_up)
            move_down_action.setEnabled(can_move_down)
        action = menu.exec(self.viewport().mapToGlobal(pos))
        if action == print_selected_action:
            self.print_selected_requested.emit(selected_ids)
        elif action == printer_selected_action:
            self.printer_selected_requested.emit(selected_ids)
        elif action == pdf_options_action:
            self.pdf_options_requested.emit(selected_ids)
        elif action == move_up_action:
            self._move_selected(-1)
        elif action == move_down_action:
            self._move_selected(1)
        if action == sheet_action and excel_job is not None:
            self.excel_sheets_requested.emit(excel_job.id)
        if action in (enable_action, disable_action):
            self._job_manager.set_jobs_enabled(selected_ids, action == enable_action)
            self.mark_handled(selected_ids)
        elif action == delete_action:
            self._confirm_and_remove_selected()

    def _selected_job_ids(self) -> list[str]:
        rows = [idx.row() for idx in self.selectionModel().selectedRows()]
        return [self._job_manager.get_job(row).id for row in rows]

    def _selected_jobs(self) -> list:
        rows = [idx.row() for idx in self.selectionModel().selectedRows()]
        return [self._job_manager.get_job(row) for row in rows]

    def selected_job_ids(self) -> list[str]:
        return self._selected_job_ids()

    def selected_jobs(self) -> list:
        return self._selected_jobs()

    def move_selected(self, direction: int) -> None:
        self._move_selected(direction)

    def can_move_selected(self) -> tuple[bool, bool]:
        return self._can_move_selected()

    def confirm_and_remove_selected(self) -> None:
        self._confirm_and_remove_selected()

    def _move_selected(self, direction: int) -> None:
        ids = self._selected_job_ids()
        if not ids:
            return
        if direction < 0:
            self._job_manager.move_jobs_up(ids)
        else:
            self._job_manager.move_jobs_down(ids)
        self.mark_handled(ids)
        self.scrollTo(self.currentIndex())

    def _restore_selection(self, job_ids: list[str]) -> None:
        if not job_ids:
            return
        ids = set(job_ids)
        model = self.selectionModel()
        if model is None:
            return
        first_index = None
        selection = QtCore.QItemSelection()
        for row in range(self._job_manager.job_count()):
            job = self._job_manager.get_job(row)
            if job.id in ids:
                index = self._model.index(row, 0)
                selection.select(index, index)
                if first_index is None:
                    first_index = index
        model.select(selection, QtCore.QItemSelectionModel.ClearAndSelect | QtCore.QItemSelectionModel.Rows)
        if first_index is not None:
            # 見ているところは動かさない。選んだ行まで戻ると、続けて押した印が、別の行に付く。
            self.setAutoScroll(False)
            model.setCurrentIndex(first_index, QtCore.QItemSelectionModel.NoUpdate)
            self.setAutoScroll(True)

    def _can_move_selected(self) -> tuple[bool, bool]:
        rows = sorted({idx.row() for idx in self.selectionModel().selectedRows()})
        if not rows:
            return False, False
        selected = set(rows)
        can_move_up = any(row > 0 and (row - 1) not in selected for row in rows)
        max_row = self._job_manager.job_count() - 1
        can_move_down = any(row < max_row and (row + 1) not in selected for row in rows)
        return can_move_up, can_move_down

    def _selected_excel_job(self):
        rows = [idx.row() for idx in self.selectionModel().selectedRows()]
        if len(rows) != 1:
            return None
        job = self._job_manager.get_job(rows[0])
        return job if job.file_type == FileType.EXCEL else None

    def _confirm_and_remove_selected(self) -> None:
        selected_ids = self._selected_job_ids()
        if not selected_ids:
            return
        result = QtWidgets.QMessageBox.question(
            self,
            t("title_delete"),
            t("msg_delete_confirm_fmt", count=len(selected_ids)),
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No,
        )
        if result == QtWidgets.QMessageBox.Yes:
            self._job_manager.remove_jobs(selected_ids)
