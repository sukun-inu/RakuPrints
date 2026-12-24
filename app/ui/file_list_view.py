from __future__ import annotations

from typing import List

from PySide6 import QtCore, QtGui, QtWidgets

from app.controller.job_manager import JobManager
from app.model.print_job import JobStatus, FileType
from app.i18n import t


class JobTableModel(QtCore.QAbstractTableModel):
    def __init__(self, job_manager: JobManager) -> None:
        super().__init__()
        self._job_manager = job_manager
        self._job_manager.jobs_changed.connect(self._on_jobs_changed)
        self._job_manager.job_updated.connect(self._on_job_updated)
        self._status_icons = self._build_status_icons()
        self._file_icon_provider = QtWidgets.QFileIconProvider()
        self._file_icon_cache: dict[str, QtGui.QIcon] = {}
        self._status_colors = {
            JobStatus.WAITING: QtGui.QColor("#9AA0A6"),
            JobStatus.PRINTING: QtGui.QColor("#3B82F6"),
            JobStatus.SUCCESS: QtGui.QColor("#16A34A"),
            JobStatus.FAILED: QtGui.QColor("#DC2626"),
            JobStatus.CANCELLED: QtGui.QColor("#6B7280"),
            JobStatus.SKIPPED: QtGui.QColor("#6B7280"),
        }

    def rowCount(self, parent: QtCore.QModelIndex = QtCore.QModelIndex()) -> int:
        return self._job_manager.job_count()

    def columnCount(self, parent: QtCore.QModelIndex = QtCore.QModelIndex()) -> int:
        return len(self._headers())

    def headerData(self, section: int, orientation: QtCore.Qt.Orientation, role: int = QtCore.Qt.DisplayRole):
        if role == QtCore.Qt.DisplayRole and orientation == QtCore.Qt.Horizontal:
            return self._headers()[section]
        return None

    def data(self, index: QtCore.QModelIndex, role: int = QtCore.Qt.DisplayRole):
        if not index.isValid():
            return None
        job = self._job_manager.get_job(index.row())
        column = index.column()

        if role == QtCore.Qt.CheckStateRole and column == 0:
            return QtCore.Qt.Checked if job.enabled else QtCore.Qt.Unchecked

        if role == QtCore.Qt.DisplayRole:
            if column == 1:
                return job.file_name
            if column == 2:
                return job.file_path
            if column == 3:
                return self._format_file_type(job.file_type)
            if column == 4:
                return self._format_label(job)
            if column == 5:
                return self._format_sheets(job)
            if column == 6:
                return self._format_pages(job)
            if column == 7:
                return self._format_printer(job)
            if column == 8:
                return self._format_status(job)

        if role == QtCore.Qt.DecorationRole and column == 8:
            return self._status_icons.get(job.status)

        if role == QtCore.Qt.DecorationRole and column == 1:
            return self._file_icon(job.file_path, job.extension)

        if role == QtCore.Qt.ForegroundRole and column == 8:
            return self._status_colors.get(job.status)

        if role == QtCore.Qt.ToolTipRole:
            if column == 5 and job.excel_sheets:
                return "\n".join(job.excel_sheets)
            if job.message:
                return job.message

        return None

    def flags(self, index: QtCore.QModelIndex):
        if not index.isValid():
            return QtCore.Qt.ItemIsDropEnabled
        # 行そのものには落とせないと答える。落とせると言うと、Qt は「どの行の前か」を教えてくれない。
        flags = QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsEnabled | QtCore.Qt.ItemIsDragEnabled
        if index.column() == 0:
            flags |= QtCore.Qt.ItemIsUserCheckable
        return flags

    def setData(self, index: QtCore.QModelIndex, value, role: int = QtCore.Qt.EditRole) -> bool:
        if not index.isValid():
            return False
        if index.column() == 0 and role == QtCore.Qt.CheckStateRole:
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
        moved = False
        # 知らせるのは、全部動かしてから 1 回。1 行ごとに表を作り直すと、100 行を動かすだけで、画面が何分も固まる。
        with QtCore.QSignalBlocker(self._job_manager):
            # 上の行から順に、前に入れた行のすぐ後ろへ入れる（選んだ行どうしの並びは変わらない）。
            for job_id in job_ids:
                source_row = [job.id for job in self._job_manager.jobs()].index(job_id)
                if destination_row > source_row:
                    destination_row -= 1
                if destination_row != source_row:
                    self._job_manager.move_job(source_row, destination_row)
                    moved = True
                destination_row += 1
        if moved:
            self._job_manager.jobs_changed.emit()
        return moved

    def sort(self, column: int, order: QtCore.Qt.SortOrder = QtCore.Qt.AscendingOrder) -> None:
        descending = order == QtCore.Qt.DescendingOrder
        self._job_manager.sort_jobs(column, descending)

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

    def _build_status_icons(self) -> dict[JobStatus, QtGui.QIcon]:
        return {
            JobStatus.WAITING: self._dot_icon(QtGui.QColor("#9AA0A6")),
            JobStatus.PRINTING: self._spinner_icon(QtGui.QColor("#3B82F6")),
            JobStatus.SUCCESS: self._dot_icon(QtGui.QColor("#16A34A")),
            JobStatus.FAILED: self._dot_icon(QtGui.QColor("#DC2626")),
            JobStatus.CANCELLED: self._dot_icon(QtGui.QColor("#6B7280")),
            JobStatus.SKIPPED: self._dot_icon(QtGui.QColor("#6B7280")),
        }

    @staticmethod
    def _dot_icon(color: QtGui.QColor) -> QtGui.QIcon:
        pix = QtGui.QPixmap(10, 10)
        pix.fill(QtCore.Qt.transparent)
        painter = QtGui.QPainter(pix)
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        painter.setBrush(color)
        painter.setPen(QtCore.Qt.NoPen)
        painter.drawEllipse(1, 1, 8, 8)
        painter.end()
        return QtGui.QIcon(pix)

    @staticmethod
    def _spinner_icon(color: QtGui.QColor) -> QtGui.QIcon:
        pix = QtGui.QPixmap(12, 12)
        pix.fill(QtCore.Qt.transparent)
        painter = QtGui.QPainter(pix)
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        pen = QtGui.QPen(color, 2)
        painter.setPen(pen)
        painter.drawArc(1, 1, 10, 10, 30 * 16, 300 * 16)
        painter.end()
        return QtGui.QIcon(pix)


class FileListView(QtWidgets.QTableView):
    files_dropped = QtCore.Signal(list)
    printer_requested = QtCore.Signal(str)
    excel_sheets_requested = QtCore.Signal(str)
    print_selected_requested = QtCore.Signal(list)
    printer_selected_requested = QtCore.Signal(list)
    pdf_options_requested = QtCore.Signal(list)
    column_widths_changed = QtCore.Signal(list)

    def __init__(self, job_manager: JobManager, parent: QtWidgets.QWidget | None = None) -> None:
        super().__init__(parent)
        self._job_manager = job_manager
        self._auto_resize_columns = True
        self._suppress_width_signal = False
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

        self._model = JobTableModel(job_manager)
        self.setModel(self._model)
        self.setSortingEnabled(True)
        header = self.horizontalHeader()
        header.setStretchLastSection(False)
        header.setSectionsClickable(True)
        # Allow interactive resizing of columns and show horizontal scrollbar
        header.setSectionResizeMode(QtWidgets.QHeaderView.Interactive)
        self.setHorizontalScrollMode(QtWidgets.QAbstractItemView.ScrollPerPixel)
        self.setHorizontalScrollBarPolicy(QtCore.Qt.ScrollBarAsNeeded)
        self.verticalHeader().setDefaultSectionSize(28)
        self.verticalHeader().setVisible(False)
        self.setShowGrid(True)
        self.doubleClicked.connect(self._on_double_click)
        self.customContextMenuRequested.connect(self._on_context_menu)
        header.sectionResized.connect(self._on_section_resized)
        self._job_manager.jobs_changed.connect(self._on_jobs_changed)
        # 一覧が変わると、表は作り直され、選択が消える。選んであった行（の仕事）を、選び直しておく。
        self._remembered_ids: list[str] = []
        self.selectionModel().selectionChanged.connect(self._remember_selection)
        self._model.modelReset.connect(lambda: self._restore_selection(self._remembered_ids))

    def _remember_selection(self, *_args) -> None:
        self._remembered_ids = self._selected_job_ids()

    def retranslate(self) -> None:
        self._model.retranslate()
        if self._auto_resize_columns:
            QtCore.QTimer.singleShot(0, self._resize_columns_to_contents)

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
                self._resize_columns_to_contents()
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

    def _on_double_click(self, index: QtCore.QModelIndex) -> None:
        if not index.isValid():
            return
        if index.column() == 7:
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
        widths = [self.columnWidth(i) for i in range(self._model.columnCount())]
        self.column_widths_changed.emit(widths)

    def _resize_columns_to_contents(self) -> None:
        self._suppress_width_signal = True
        try:
            self.resizeColumnsToContents()
        finally:
            self._suppress_width_signal = False

    def _on_jobs_changed(self) -> None:
        if self._auto_resize_columns:
            QtCore.QTimer.singleShot(0, self._resize_columns_to_contents)

    def mousePressEvent(self, event: QtGui.QMouseEvent) -> None:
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
            if index.isValid() and index.column() == 0:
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
                return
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
            if rows:
                jobs = [self._job_manager.get_job(row) for row in rows]
                enable = not all(job.enabled for job in jobs)
                self._job_manager.set_jobs_enabled([job.id for job in jobs], enable)
                return
        if event.key() == QtCore.Qt.Key_Delete:
            self._confirm_and_remove_selected()
            return
        super().keyPressEvent(event)

    def _on_context_menu(self, pos: QtCore.QPoint) -> None:
        selected_ids = self._selected_job_ids()
        excel_job = self._selected_excel_job()
        menu = QtWidgets.QMenu(self)
        print_selected_action = menu.addAction(t("context_print_selected"))
        printer_selected_action = menu.addAction(t("context_printer_select"))
        sheet_action = menu.addAction(t("context_excel_sheets"))
        pdf_options_action = menu.addAction(t("context_pdf_options"))
        move_up_action = menu.addAction(t("context_move_up"))
        move_down_action = menu.addAction(t("context_move_down"))
        enable_action = menu.addAction(t("context_enable"))
        disable_action = menu.addAction(t("context_disable"))
        delete_action = menu.addAction(t("context_delete"))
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
        if action == enable_action:
            self._job_manager.set_jobs_enabled(selected_ids, True)
        elif action == disable_action:
            self._job_manager.set_jobs_enabled(selected_ids, False)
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
