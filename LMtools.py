# -*- coding: utf-8 -*-
# 目录模式打包命令：python -m PyInstaller --noconfirm --clean --distpath "D:\Microsoft Visual Studio\code" LMtools.spec
"""精益生产计划排版工具 LMtools v0.2.3。"""

import copy
import json
import os
import sys
import uuid
from datetime import datetime, timedelta

from PyQt5.QtCore import QDate, QEvent, QSettings, QTimer, Qt, pyqtSignal
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QAbstractItemDelegate,
    QAbstractItemView,
    QApplication,
    QCalendarWidget,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QSplitter,
    QStyledItemDelegate,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from excel_export import export_plan
from schedule import (
    date_to_text,
    is_workday,
    parse_date,
    schedule_products,
)


VERSION = "v0.2.3"
PRODUCT_COLUMNS = [
    "产品型号",
    "持续天数",
    "工位数量",
    "最早开始日期",
    "交付日期",
    "备注",
]
PRODUCT_COLORS = [
    "#FFF2CC",
    "#DDEBF7",
    "#E2F0D9",
    "#FCE4D6",
    "#E4DFEC",
    "#F4CCCC",
    "#D9EAD3",
    "#CFE2F3",
]
WEEKDAY_TEXT = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
QWIDGETSIZE_MAX = 16777215
AUTOSAVE_INTERVAL_MS = 60000
AUTOSAVE_MAX_FILES = 3
SETTINGS_FILE_NAME = "LMtools设置.ini"
DEFAULT_PREVIEW_CELL_WIDTH = 125
DEFAULT_PREVIEW_CELL_HEIGHT = 82


class MultilineItemDelegate(QStyledItemDelegate):
    """文字单元格编辑器：Alt+Enter换行，Enter完成编辑。"""

    def createEditor(self, parent, _option, _index):
        editor = QTextEdit(parent)
        editor.setAcceptRichText(False)
        editor.setTabChangesFocus(True)
        editor.installEventFilter(self)
        return editor

    def setEditorData(self, editor, index):
        editor.setPlainText(str(index.data(Qt.EditRole) or ""))
        editor.selectAll()

    def setModelData(self, editor, model, index):
        model.setData(index, editor.toPlainText(), Qt.EditRole)

    def updateEditorGeometry(self, editor, option, _index):
        editor.setGeometry(option.rect)

    def eventFilter(self, editor, event):
        if event.type() == QEvent.KeyPress and event.key() in (Qt.Key_Return, Qt.Key_Enter):
            if event.modifiers() & Qt.AltModifier:
                editor.insertPlainText("\n")
                return True
            self.commitData.emit(editor)
            self.closeEditor.emit(editor, QAbstractItemDelegate.NoHint)
            return True
        return super().eventFilter(editor, event)


class DateSelectionDialog(QDialog):
    """产品日期选择窗口：顶部手工输入，下面日历选择。"""

    def __init__(self, current_text="", title="选择日期", parent=None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setModal(True)

        layout = QVBoxLayout(self)
        self.date_edit = QLineEdit()
        self.date_edit.setMaxLength(8)
        self.date_edit.setPlaceholderText("请输入8位日期，例如20260102；可留空")
        layout.addWidget(self.date_edit)

        self.calendar = QCalendarWidget()
        self.calendar.setGridVisible(True)
        layout.addWidget(self.calendar)

        buttons = QDialogButtonBox(
            QDialogButtonBox.Ok | QDialogButtonBox.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

        try:
            selected_day = parse_date(current_text)
        except ValueError:
            selected_day = None
        if selected_day is None:
            selected_qdate = QDate.currentDate()
        else:
            selected_qdate = QDate(
                selected_day.year,
                selected_day.month,
                selected_day.day,
            )
            self.date_edit.setText(selected_qdate.toString("yyyyMMdd"))
        self.calendar.setSelectedDate(selected_qdate)

        self.calendar.clicked.connect(self._calendar_date_clicked)
        self.date_edit.editingFinished.connect(self._manual_input_changed)

    def _calendar_date_clicked(self, selected_day):
        self.date_edit.setText(selected_day.toString("yyyyMMdd"))

    def _manual_input_changed(self):
        text = self.date_edit.text().strip()
        if not text:
            return
        selected_day = QDate.fromString(text, "yyyyMMdd")
        if selected_day.isValid():
            self.calendar.setSelectedDate(selected_day)

    def date_text(self):
        return self.date_edit.text().strip()

    def accept(self):
        text = self.date_text()
        if text:
            selected_day = QDate.fromString(text, "yyyyMMdd")
            if len(text) != 8 or not text.isdigit() or not selected_day.isValid():
                QMessageBox.warning(
                    self,
                    "日期格式错误",
                    "日期必须填写8位数字，例如20260102。",
                )
                return
        super().accept()


class ProductTableWidget(QTableWidget):
    """支持整行拖拽排序的产品表。"""

    rows_move_requested = pyqtSignal(int, int)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._drag_source_row = -1
        self.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.setSelectionMode(QAbstractItemView.SingleSelection)
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QAbstractItemView.InternalMove)
        self.setDefaultDropAction(Qt.MoveAction)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            self._drag_source_row = self.indexAt(event.pos()).row()
        super().mousePressEvent(event)

    def dropEvent(self, event):
        source_row = self._drag_source_row
        self._drag_source_row = -1

        if source_row < 0 or source_row >= self.rowCount():
            event.ignore()
            return

        target_index = self.indexAt(event.pos())
        if target_index.isValid():
            target_row = target_index.row()
            target_rect = self.visualRect(target_index)
            insert_row = target_row
            if event.pos().y() >= target_rect.center().y():
                insert_row += 1
        else:
            insert_row = self.rowCount()

        destination_row = insert_row
        if source_row < insert_row:
            destination_row -= 1
        destination_row = max(0, min(destination_row, self.rowCount() - 1))

        event.setDropAction(Qt.IgnoreAction)
        event.accept()

        if destination_row == source_row:
            return

        QTimer.singleShot(
            0,
            lambda source=source_row, target=destination_row: (
                self.rows_move_requested.emit(source, target)
            ),
        )


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("精益生产计划排版工具 LMtools {}".format(VERSION))
        self.resize(1450, 900)

        self.products = []
        self.calendar_overrides = {}
        self.schedule_result = None
        self.current_project_path = ""
        self.current_detail_product_id = ""
        program_root = (
            os.path.dirname(sys.executable)
            if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__))
        )
        self.settings_path = os.path.join(program_root, SETTINGS_FILE_NAME)
        self.settings = QSettings(
            self.settings_path,
            QSettings.IniFormat,
        )
        self.settings.setFallbacksEnabled(False)
        self.settings.setIniCodec("UTF-8")
        self.autosave_directory = os.path.join(program_root, "临时缓存")

        self.live_refresh_timer = QTimer(self)
        self.live_refresh_timer.setSingleShot(True)
        self.live_refresh_timer.setInterval(300)
        self.live_refresh_timer.timeout.connect(self._refresh_schedule_silently)

        self.autosave_timer = QTimer(self)
        self.autosave_timer.setInterval(AUTOSAVE_INTERVAL_MS)
        self.autosave_timer.timeout.connect(self._auto_save_project)

        self._build_ui()
        self._restore_window_settings()
        self._new_product(append=True)
        self.autosave_timer.start()

    def _build_ui(self):
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        self.top_splitter = QSplitter(Qt.Horizontal)

        config_group = QGroupBox("计划设置")
        config_layout = QGridLayout(config_group)

        self.plan_name_edit = QLineEdit("生产计划")
        self.start_date_edit = QDateEdit(QDate.currentDate())
        self.start_date_edit.setCalendarPopup(True)
        self.start_date_edit.setDisplayFormat("yyyy-MM-dd")
        self.preview_cell_width_spin = QSpinBox()
        self.preview_cell_width_spin.setRange(60, QWIDGETSIZE_MAX)
        self.preview_cell_width_spin.setSuffix(" px")
        self.preview_cell_width_spin.setValue(
            int(
                self.settings.value(
                    "preview_cell_width",
                    DEFAULT_PREVIEW_CELL_WIDTH,
                )
            )
        )
        self.preview_cell_height_spin = QSpinBox()
        self.preview_cell_height_spin.setRange(30, QWIDGETSIZE_MAX)
        self.preview_cell_height_spin.setSuffix(" px")
        self.preview_cell_height_spin.setValue(
            int(
                self.settings.value(
                    "preview_cell_height",
                    DEFAULT_PREVIEW_CELL_HEIGHT,
                )
            )
        )

        new_button = QPushButton("新建计划")
        save_button = QPushButton("保存项目")
        open_button = QPushButton("打开项目")
        restore_layout_button = QPushButton("恢复布局")

        config_layout.addWidget(QLabel("计划名称"), 0, 0)
        config_layout.addWidget(self.plan_name_edit, 0, 1)
        config_layout.addWidget(QLabel("计划开始日期"), 0, 2)
        config_layout.addWidget(self.start_date_edit, 0, 3)
        config_layout.addWidget(new_button, 1, 0)
        config_layout.addWidget(save_button, 1, 1)
        config_layout.addWidget(open_button, 1, 2)
        config_layout.addWidget(restore_layout_button, 1, 3)
        config_layout.addWidget(QLabel("预览单元格宽"), 2, 0)
        config_layout.addWidget(self.preview_cell_width_spin, 2, 1)
        config_layout.addWidget(QLabel("预览单元格高"), 2, 2)
        config_layout.addWidget(self.preview_cell_height_spin, 2, 3)
        config_layout.setColumnStretch(1, 1)
        config_layout.setColumnStretch(3, 1)

        message_group = QGroupBox("排产信息")
        message_layout = QVBoxLayout(message_group)
        self.message_text = QTextEdit()
        self.message_text.setReadOnly(True)
        message_layout.addWidget(self.message_text)

        self.top_splitter.addWidget(config_group)
        self.top_splitter.addWidget(message_group)
        self.top_splitter.setStretchFactor(0, 3)
        self.top_splitter.setStretchFactor(1, 2)
        self.top_splitter.setSizes([900, 500])

        product_group = QGroupBox("产品录入（可拖拽整行调整顺序）")
        product_layout = QVBoxLayout(product_group)
        product_button_layout = QHBoxLayout()

        add_button = QPushButton("添加产品")
        insert_button = QPushButton("插入产品")
        delete_button = QPushButton("删除产品")
        up_button = QPushButton("上移")
        down_button = QPushButton("下移")
        schedule_button = QPushButton("刷新")
        export_button = QPushButton("导出表格")

        for button in [
            add_button,
            insert_button,
            delete_button,
            up_button,
            down_button,
            schedule_button,
            export_button,
        ]:
            product_button_layout.addWidget(button)
        product_button_layout.addStretch()
        product_layout.addLayout(product_button_layout)

        self.product_table = ProductTableWidget()
        self.product_table.setColumnCount(len(PRODUCT_COLUMNS))
        self.product_table.setHorizontalHeaderLabels(PRODUCT_COLUMNS)
        self.product_table.horizontalHeader().setSectionResizeMode(
            0,
            QHeaderView.Stretch,
        )
        for column in range(1, 5):
            self.product_table.horizontalHeader().setSectionResizeMode(
                column,
                QHeaderView.ResizeToContents,
            )
        self.product_table.horizontalHeader().setSectionResizeMode(
            5,
            QHeaderView.Stretch,
        )
        self.product_table.setWordWrap(True)
        self.product_table.setTextElideMode(Qt.ElideNone)
        self.product_text_delegate = MultilineItemDelegate(self.product_table)
        self.product_table.setItemDelegate(self.product_text_delegate)
        self.product_table.horizontalHeader().sectionResized.connect(
            lambda *_args: self.product_table.resizeRowsToContents()
        )
        product_layout.addWidget(self.product_table)

        detail_group = QGroupBox("工位明细（请选择产品）")
        self.detail_group = detail_group
        detail_layout = QVBoxLayout(detail_group)
        self.station_detail_table = QTableWidget(0, 3)
        self.station_detail_table.setHorizontalHeaderLabels(
            ["工位号", "简要操作内容", "操作者"]
        )
        self.station_detail_table.horizontalHeader().setSectionResizeMode(
            0,
            QHeaderView.ResizeToContents,
        )
        self.station_detail_table.horizontalHeader().setSectionResizeMode(
            1,
            QHeaderView.Stretch,
        )
        self.station_detail_table.horizontalHeader().setSectionResizeMode(
            2,
            QHeaderView.Stretch,
        )
        self.station_detail_table.setWordWrap(True)
        self.station_detail_table.setTextElideMode(Qt.ElideNone)
        self.detail_text_delegate = MultilineItemDelegate(
            self.station_detail_table
        )
        self.station_detail_table.setItemDelegate(self.detail_text_delegate)
        self.station_detail_table.horizontalHeader().sectionResized.connect(
            self._resize_station_detail_rows
        )
        detail_layout.addWidget(self.station_detail_table)

        self.product_splitter = QSplitter(Qt.Horizontal)
        self.product_splitter.addWidget(product_group)
        self.product_splitter.addWidget(detail_group)
        self.product_splitter.setStretchFactor(0, 3)
        self.product_splitter.setStretchFactor(1, 2)
        self.product_splitter.setSizes([900, 500])

        plan_group = QGroupBox(
            "生产计划预览（双击日期标题切换生产日/休息日）"
        )
        plan_layout = QVBoxLayout(plan_group)
        self.plan_table = QTableWidget()
        self.plan_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.plan_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.plan_table.verticalHeader().setDefaultAlignment(Qt.AlignCenter)
        self.plan_table.horizontalHeader().setSectionResizeMode(QHeaderView.Fixed)
        plan_layout.addWidget(self.plan_table)

        self.main_splitter = QSplitter(Qt.Vertical)
        self.main_splitter.addWidget(self.product_splitter)
        self.main_splitter.addWidget(plan_group)
        self.main_splitter.setStretchFactor(0, 2)
        self.main_splitter.setStretchFactor(1, 3)
        self.main_splitter.setSizes([360, 520])

        self.outer_splitter = QSplitter(Qt.Vertical)
        self.outer_splitter.addWidget(self.top_splitter)
        self.outer_splitter.addWidget(self.main_splitter)
        self.outer_splitter.setStretchFactor(0, 1)
        self.outer_splitter.setStretchFactor(1, 4)
        self.outer_splitter.setSizes([190, 700])
        main_layout.addWidget(self.outer_splitter)

        new_button.clicked.connect(self._new_project)
        save_button.clicked.connect(lambda: self._save_project())
        open_button.clicked.connect(self._open_project)
        restore_layout_button.clicked.connect(self._restore_default_layout)
        add_button.clicked.connect(lambda: self._new_product(append=True))
        insert_button.clicked.connect(lambda: self._new_product(append=False))
        delete_button.clicked.connect(self._delete_product)
        up_button.clicked.connect(lambda: self._move_product(-1))
        down_button.clicked.connect(lambda: self._move_product(1))
        schedule_button.clicked.connect(self._auto_schedule)
        export_button.clicked.connect(self._export_plan)
        self.product_table.rows_move_requested.connect(
            self._move_product_by_drag
        )
        self.product_table.cellChanged.connect(self._product_table_changed)
        self.product_table.cellDoubleClicked.connect(
            self._open_product_date_dialog
        )
        self.product_table.currentCellChanged.connect(
            self._product_selection_changed
        )
        self.station_detail_table.cellChanged.connect(
            self._station_detail_changed
        )
        self.plan_table.horizontalHeader().sectionDoubleClicked.connect(
            self._toggle_plan_day
        )
        self.start_date_edit.dateChanged.connect(self._schedule_live_refresh)
        self.preview_cell_width_spin.valueChanged.connect(
            self._apply_preview_cell_size
        )
        self.preview_cell_height_spin.valueChanged.connect(
            self._apply_preview_cell_size
        )
        self.outer_splitter.splitterMoved.connect(
            self._resize_station_detail_rows
        )
        self.main_splitter.splitterMoved.connect(
            self._resize_station_detail_rows
        )
        self.product_splitter.splitterMoved.connect(
            self._resize_station_detail_rows
        )

    def _restore_window_settings(self):
        geometry = self.settings.value("window_geometry")
        if geometry is not None:
            self.restoreGeometry(geometry)

        outer_state = self.settings.value("outer_splitter_state")
        if outer_state is not None:
            self.outer_splitter.restoreState(outer_state)

        top_state = self.settings.value("top_splitter_state")
        if top_state is not None:
            self.top_splitter.restoreState(top_state)

        main_state = self.settings.value("main_splitter_state")
        if main_state is not None:
            self.main_splitter.restoreState(main_state)

        product_state = self.settings.value("product_splitter_state")
        if product_state is not None:
            self.product_splitter.restoreState(product_state)

        QTimer.singleShot(0, self._apply_preview_cell_size)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "station_detail_table"):
            QTimer.singleShot(0, self._resize_station_detail_rows)

    def _save_window_settings(self):
        self.settings.setValue(
            "preview_cell_width",
            self.preview_cell_width_spin.value(),
        )
        self.settings.setValue(
            "preview_cell_height",
            self.preview_cell_height_spin.value(),
        )
        self.settings.setValue("window_geometry", self.saveGeometry())
        self.settings.setValue(
            "outer_splitter_state",
            self.outer_splitter.saveState(),
        )
        self.settings.setValue(
            "top_splitter_state",
            self.top_splitter.saveState(),
        )
        self.settings.setValue(
            "main_splitter_state",
            self.main_splitter.saveState(),
        )
        self.settings.setValue(
            "product_splitter_state",
            self.product_splitter.saveState(),
        )
        self.settings.sync()

    def closeEvent(self, event):
        answer = QMessageBox.question(
            self,
            "退出程序",
            "是否保存当前项目后退出？",
            QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel,
            QMessageBox.Save,
        )
        if answer == QMessageBox.Cancel:
            event.ignore()
            return
        if answer == QMessageBox.Save:
            if not self._save_project(
                use_current_path=True,
                show_message=False,
            ):
                event.ignore()
                return

        self.live_refresh_timer.stop()
        self.autosave_timer.stop()
        self._save_window_settings()
        event.accept()

    def _apply_preview_cell_size(self, *_args):
        cell_width = self.preview_cell_width_spin.value()
        cell_height = self.preview_cell_height_spin.value()
        self.settings.setValue("preview_cell_width", cell_width)
        self.settings.setValue("preview_cell_height", cell_height)
        self.plan_table.horizontalHeader().setDefaultSectionSize(cell_width)
        self.plan_table.verticalHeader().setDefaultSectionSize(cell_height)
        for column in range(self.plan_table.columnCount()):
            self.plan_table.setColumnWidth(column, cell_width)
        for row in range(self.plan_table.rowCount()):
            self.plan_table.setRowHeight(row, cell_height)

    def _resize_station_detail_rows(self, *_args):
        self.station_detail_table.resizeRowsToContents()
        maximum_height = max(24, self.station_detail_table.viewport().height())
        for row in range(self.station_detail_table.rowCount()):
            if self.station_detail_table.rowHeight(row) > maximum_height:
                self.station_detail_table.setRowHeight(row, maximum_height)

    def _restore_default_layout(self):
        self.settings.remove("outer_splitter_state")
        self.settings.remove("top_splitter_state")
        self.settings.remove("main_splitter_state")
        self.settings.remove("product_splitter_state")
        self.settings.remove("preview_cell_width")
        self.settings.remove("preview_cell_height")

        self.outer_splitter.setSizes([190, 700])
        self.top_splitter.setSizes([900, 500])
        self.product_splitter.setSizes([900, 500])
        self.main_splitter.setSizes([360, 520])

        self.preview_cell_width_spin.blockSignals(True)
        self.preview_cell_height_spin.blockSignals(True)
        self.preview_cell_width_spin.setValue(DEFAULT_PREVIEW_CELL_WIDTH)
        self.preview_cell_height_spin.setValue(DEFAULT_PREVIEW_CELL_HEIGHT)
        self.preview_cell_width_spin.blockSignals(False)
        self.preview_cell_height_spin.blockSignals(False)
        self._apply_preview_cell_size()
        self.settings.sync()

    def _new_product_data(self):
        station_count = 5
        start_text = self.start_date_edit.date().toString("yyyyMMdd")
        return {
            "id": uuid.uuid4().hex,
            "model": "新产品",
            "duration": 1,
            "station_count": station_count,
            "earliest_start": start_text,
            "due_date": "",
            "notes": "",
            "station_details": [
                {
                    "station": station_number,
                    "operation": "",
                    "operator": "",
                }
                for station_number in range(1, station_count + 1)
            ],
        }

    def _ensure_station_details(self, product, fallback_station_count=1):
        try:
            station_count = int(
                product.get("station_count", fallback_station_count)
            )
        except (TypeError, ValueError):
            station_count = int(fallback_station_count)
        station_count = max(1, station_count)
        product["station_count"] = station_count

        old_details = list(product.get("station_details", []))
        new_details = []
        for station_number in range(1, station_count + 1):
            index = station_number - 1
            if index < len(old_details):
                detail = dict(old_details[index])
            else:
                detail = {}
            new_details.append(
                {
                    "station": station_number,
                    "operation": str(detail.get("operation", "")),
                    "operator": str(detail.get("operator", "")),
                }
            )
        product["station_details"] = new_details

    def _new_product(self, append=True):
        self._sync_products_from_table(show_error=False)
        product = self._new_product_data()
        if append or self.product_table.currentRow() < 0:
            insert_row = len(self.products)
        else:
            insert_row = self.product_table.currentRow()
        self.products.insert(insert_row, product)
        self._render_product_table(selected_product_id=product["id"])
        self._schedule_live_refresh()

    def _delete_product(self):
        row = self.product_table.currentRow()
        if row < 0:
            return
        self._sync_products_from_table(show_error=False)
        if row < len(self.products):
            self.products.pop(row)
        self.current_detail_product_id = ""
        self._render_product_table()
        self._schedule_live_refresh()

    def _move_product(self, direction):
        row = self.product_table.currentRow()
        if row < 0:
            return
        if not self._sync_products_from_table():
            return
        target_row = row + direction
        if target_row < 0 or target_row >= len(self.products):
            return
        self.products[row], self.products[target_row] = (
            self.products[target_row],
            self.products[row],
        )
        selected_id = self.products[target_row].get("id", "")
        self._render_product_table(selected_product_id=selected_id)
        self._schedule_live_refresh()

    def _move_product_by_drag(self, source_row, target_row):
        if source_row == target_row:
            return
        if source_row < 0 or source_row >= self.product_table.rowCount():
            return
        if target_row < 0 or target_row >= self.product_table.rowCount():
            return
        if not self._sync_products_from_table(show_error=False):
            return
        if source_row >= len(self.products) or target_row >= len(self.products):
            return

        moved_product = self.products.pop(source_row)
        self.products.insert(target_row, moved_product)
        selected_id = moved_product.get("id", "")
        self.current_detail_product_id = selected_id
        self._render_product_table(selected_product_id=selected_id)
        self._schedule_live_refresh()

    def _open_product_date_dialog(self, row, column):
        if column not in (3, 4):
            return

        title = "选择最早开始日期" if column == 3 else "选择交付日期"
        dialog = DateSelectionDialog(
            current_text=self._table_text(row, column),
            title=title,
            parent=self,
        )
        if dialog.exec_() != QDialog.Accepted:
            return

        item = self.product_table.item(row, column)
        if item is None:
            item = QTableWidgetItem()
            self.product_table.setItem(row, column, item)
        item.setText(dialog.date_text())

    def _product_table_changed(self, row, column):
        self.product_table.resizeRowsToContents()
        if column == 0 and row == self.product_table.currentRow():
            model = self._table_text(row, 0) or "未命名产品"
            self.detail_group.setTitle("工位明细 - {}".format(model))
        if column == 2:
            if self._sync_products_from_table(show_error=False):
                self._load_station_details_for_row(row)
        self._schedule_live_refresh()

    def _schedule_live_refresh(self, *_args):
        self.schedule_result = None
        self.live_refresh_timer.start()

    def _refresh_schedule_silently(self):
        self._refresh_schedule(
            show_error=False,
            render_product_table=False,
        )

    def _table_text(self, row, column):
        item = self.product_table.item(row, column)
        return item.text().strip() if item else ""

    def _sync_products_from_table(self, show_error=True):
        self._sync_station_details_to_product()
        existing_by_id = {
            product.get("id", ""): product
            for product in self.products
        }
        new_products = []

        try:
            for row in range(self.product_table.rowCount()):
                first_item = self.product_table.item(row, 0)
                product_id = ""
                if first_item is not None:
                    product_id = str(first_item.data(Qt.UserRole) or "")
                if not product_id:
                    product_id = uuid.uuid4().hex

                old_product = existing_by_id.get(product_id, {})
                duration = int(self._table_text(row, 1))
                station_count = int(self._table_text(row, 2))

                product = {
                    "id": product_id,
                    "model": self._table_text(row, 0),
                    "duration": duration,
                    "station_count": station_count,
                    "earliest_start": self._table_text(row, 3),
                    "due_date": self._table_text(row, 4),
                    "notes": self._table_text(row, 5),
                    "station_details": copy.deepcopy(
                        old_product.get("station_details", [])
                    ),
                }
                self._ensure_station_details(product)
                new_products.append(product)
        except ValueError:
            if show_error:
                QMessageBox.warning(
                    self,
                    "输入错误",
                    "持续天数和工位数量必须填写整数。",
                )
            return False

        self.products = new_products
        return True

    def _compact_product_date(self, value):
        try:
            parsed = parse_date(value)
        except ValueError:
            return str(value).strip()
        return parsed.strftime("%Y%m%d") if parsed is not None else ""

    def _render_product_table(self, selected_product_id=""):
        if not selected_product_id:
            selected_product_id = self.current_detail_product_id

        self.product_table.blockSignals(True)
        self.product_table.setRowCount(len(self.products))
        selected_row = 0 if self.products else -1

        for row, product in enumerate(self.products):
            values = [
                product.get("model", ""),
                product.get("duration", ""),
                product.get("station_count", 1),
                self._compact_product_date(product.get("earliest_start", "")),
                self._compact_product_date(product.get("due_date", "")),
                product.get("notes", ""),
            ]
            for column, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                if column == 0:
                    item.setData(Qt.UserRole, product.get("id", ""))
                if column in (3, 4):
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                self.product_table.setItem(row, column, item)

            if product.get("id", "") == selected_product_id:
                selected_row = row

        if selected_row >= 0:
            self.product_table.setCurrentCell(selected_row, 0)
        self.product_table.blockSignals(False)
        self.product_table.resizeRowsToContents()
        self._load_station_details_for_row(selected_row)

    def _product_selection_changed(
        self,
        current_row,
        _current_column,
        _previous_row,
        _previous_column,
    ):
        self._sync_products_from_table(show_error=False)
        self._load_station_details_for_row(current_row)

    def _load_station_details_for_row(self, row):
        self.station_detail_table.blockSignals(True)
        if row < 0 or row >= self.product_table.rowCount():
            self.current_detail_product_id = ""
            self.station_detail_table.setRowCount(0)
            self.detail_group.setTitle("工位明细（请选择产品）")
            self.station_detail_table.blockSignals(False)
            return

        first_item = self.product_table.item(row, 0)
        product_id = str(first_item.data(Qt.UserRole) or "") if first_item else ""
        product = next(
            (
                item
                for item in self.products
                if item.get("id", "") == product_id
            ),
            None,
        )
        if product is None:
            self.station_detail_table.setRowCount(0)
            self.station_detail_table.blockSignals(False)
            return

        self._ensure_station_details(product)
        self.current_detail_product_id = product_id
        model = first_item.text().strip() if first_item else product.get("model", "")
        self.detail_group.setTitle("工位明细 - {}".format(model or "未命名产品"))
        self.station_detail_table.setRowCount(int(product.get("station_count", 1)))

        for index, detail in enumerate(product.get("station_details", [])):
            station_item = QTableWidgetItem("工位{}".format(index + 1))
            station_item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            self.station_detail_table.setItem(index, 0, station_item)
            self.station_detail_table.setItem(
                index,
                1,
                QTableWidgetItem(str(detail.get("operation", ""))),
            )
            self.station_detail_table.setItem(
                index,
                2,
                QTableWidgetItem(str(detail.get("operator", ""))),
            )

        self.station_detail_table.blockSignals(False)
        self._resize_station_detail_rows()

    def _sync_station_details_to_product(self):
        if not self.current_detail_product_id:
            return
        product = next(
            (
                item
                for item in self.products
                if item.get("id", "") == self.current_detail_product_id
            ),
            None,
        )
        if product is None:
            return

        details = []
        for row in range(self.station_detail_table.rowCount()):
            operation_item = self.station_detail_table.item(row, 1)
            operator_item = self.station_detail_table.item(row, 2)
            details.append(
                {
                    "station": row + 1,
                    "operation": operation_item.text().strip()
                    if operation_item
                    else "",
                    "operator": operator_item.text().strip()
                    if operator_item
                    else "",
                }
            )
        product["station_details"] = details
        self._ensure_station_details(product)

    def _station_detail_changed(self, _row, _column):
        self._resize_station_detail_rows()
        self._sync_station_details_to_product()
        self._schedule_live_refresh()

    def _current_config(self):
        return {
            "plan_name": self.plan_name_edit.text().strip() or "生产计划",
            "start_date": self.start_date_edit.date().toString("yyyy-MM-dd"),
            "calendar_overrides": dict(self.calendar_overrides),
        }

    def _toggle_plan_day(self, column):
        header_item = self.plan_table.horizontalHeaderItem(column)
        if header_item is None:
            return
        day_text = str(header_item.data(Qt.UserRole) or "")
        if not day_text:
            return
        day = parse_date(day_text)
        self.calendar_overrides[day_text] = not is_workday(
            day,
            self.calendar_overrides,
        )
        self._refresh_schedule(
            show_error=True,
            render_product_table=False,
        )

    def _auto_schedule(self):
        return self._refresh_schedule(
            show_error=True,
            render_product_table=True,
        )

    def _refresh_schedule(self, show_error=True, render_product_table=False):
        if not self._sync_products_from_table(show_error=show_error):
            return False
        if not self.products:
            if show_error:
                QMessageBox.information(self, "提示", "请先添加产品。")
            return False

        try:
            self.schedule_result = schedule_products(
                self.products,
                self._current_config(),
            )
        except Exception as error:
            if show_error:
                QMessageBox.warning(self, "排产失败", str(error))
            return False

        if render_product_table:
            self._render_product_table()
        self._render_plan_table()
        self._render_messages()
        return True

    def _render_plan_table(self):
        result = self.schedule_result
        if not result:
            return

        start_day = parse_date(result["plan_start"])
        end_day = parse_date(result["display_end"])
        dates = []
        current = start_day
        while current <= end_day:
            dates.append(current)
            current += timedelta(days=1)

        station_count = int(result["station_count"])
        self.plan_table.clear()
        self.plan_table.setRowCount(station_count)
        self.plan_table.setColumnCount(len(dates))
        self.plan_table.setVerticalHeaderLabels(
            ["工位{}".format(index) for index in range(1, station_count + 1)]
        )

        for column, day in enumerate(dates):
            workday = is_workday(day, self.calendar_overrides)
            header_text = "{}\n{}".format(
                day.strftime("%m-%d"),
                WEEKDAY_TEXT[day.weekday()],
            )
            if not workday:
                header_text += "\n休息"
            header_item = QTableWidgetItem(header_text)
            header_item.setData(Qt.UserRole, date_to_text(day))
            self.plan_table.setHorizontalHeaderItem(column, header_item)
            self.plan_table.setColumnWidth(
                column,
                self.preview_cell_width_spin.value(),
            )

        rest_color = QColor("#D9D9D9")
        for row in range(station_count):
            self.plan_table.setRowHeight(
                row,
                self.preview_cell_height_spin.value(),
            )
            for column, day in enumerate(dates):
                item = QTableWidgetItem("")
                item.setTextAlignment(Qt.AlignCenter)
                item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                if not is_workday(day, self.calendar_overrides):
                    item.setBackground(rest_color)
                self.plan_table.setItem(row, column, item)

        for product_index, product in enumerate(result.get("products", [])):
            color = QColor(PRODUCT_COLORS[product_index % len(PRODUCT_COLORS)])
            for assignment in product.get("assignments", []):
                station_row = assignment["station"] - 1
                for day_text in assignment.get("dates", []):
                    day = parse_date(day_text)
                    column = (day - start_day).days
                    if column < 0 or column >= len(dates):
                        continue
                    lines = [
                        product.get("model", ""),
                        assignment.get("operation", ""),
                        assignment.get("operator", ""),
                    ]
                    item = QTableWidgetItem("\n".join(lines))
                    item.setTextAlignment(Qt.AlignCenter)
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    item.setData(Qt.UserRole, product.get("product_id", ""))
                    item.setBackground(color)
                    self.plan_table.setItem(station_row, column, item)

        self.plan_table.verticalHeader().setMinimumWidth(72)

    def _render_messages(self):
        if not self.schedule_result:
            self.message_text.clear()
            return

        summary = self.schedule_result.get("summary", {})
        lines = [
            "排产总周期：{} 至 {}，共{}个自然日。".format(
                summary.get("period_start", ""),
                summary.get("period_end", ""),
                summary.get("calendar_days", 0),
            )
        ]

        warnings = self.schedule_result.get("warnings", [])
        lines.append("")
        if warnings:
            lines.append("排产提示：")
            lines.extend("- {}".format(item) for item in warnings)
        else:
            lines.append("无排产提示。")

        self.message_text.setPlainText("\n".join(lines))

    def _project_data(self):
        return {
            "version": VERSION,
            "plan_name": self.plan_name_edit.text().strip(),
            "config": self._current_config(),
            "products": self.products,
        }

    def _save_project(self, use_current_path=False, show_message=True):
        if not self._sync_products_from_table():
            return False

        file_path = self.current_project_path if use_current_path else ""
        if not file_path:
            default_name = "{}.lmplan".format(
                self.plan_name_edit.text().strip() or "生产计划"
            )
            if self.current_project_path:
                default_name = self.current_project_path

            file_path, _ = QFileDialog.getSaveFileName(
                self,
                "保存项目",
                default_name,
                "LMtools项目 (*.lmplan)",
            )
            if not file_path:
                return False
            if not file_path.lower().endswith(".lmplan"):
                file_path += ".lmplan"

        try:
            with open(file_path, "w", encoding="utf-8") as project_file:
                json.dump(
                    self._project_data(),
                    project_file,
                    ensure_ascii=False,
                    indent=2,
                )
        except Exception as error:
            QMessageBox.warning(self, "保存失败", str(error))
            return False

        self.current_project_path = file_path
        if show_message:
            QMessageBox.information(self, "保存完成", "项目已保存。")
        return True

    def _auto_save_project(self):
        if not self._sync_products_from_table(show_error=False):
            return

        try:
            os.makedirs(self.autosave_directory, exist_ok=True)
            file_name = "自动保存_{}.lmplan".format(
                datetime.now().strftime("%Y%m%d_%H%M%S")
            )
            file_path = os.path.join(self.autosave_directory, file_name)
            with open(file_path, "w", encoding="utf-8") as project_file:
                json.dump(
                    self._project_data(),
                    project_file,
                    ensure_ascii=False,
                    indent=2,
                )

            cache_files = [
                os.path.join(self.autosave_directory, name)
                for name in os.listdir(self.autosave_directory)
                if name.startswith("自动保存_") and name.endswith(".lmplan")
            ]
            cache_files.sort(key=os.path.getmtime, reverse=True)
            for old_file in cache_files[AUTOSAVE_MAX_FILES:]:
                os.remove(old_file)
        except Exception:
            return

    def _open_project(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "打开项目",
            "",
            "LMtools项目 (*.lmplan)",
        )
        if not file_path:
            return

        try:
            with open(file_path, "r", encoding="utf-8") as project_file:
                data = json.load(project_file)
            config = data.get("config", {})
            self.plan_name_edit.setText(
                data.get("plan_name", config.get("plan_name", "生产计划"))
            )
            self.start_date_edit.setDate(
                QDate.fromString(config.get("start_date", ""), "yyyy-MM-dd")
            )
            old_station_count = int(config.get("station_count", 5))
            self.calendar_overrides = dict(
                config.get("calendar_overrides", {})
            )
            self.products = list(data.get("products", []))
            for product in self.products:
                if "station_count" not in product:
                    product["station_count"] = old_station_count
                product.pop("quantity", None)
                product.pop("priority", None)
                product.pop("locked", None)
                product.pop("manual_start", None)
                self._ensure_station_details(
                    product,
                    fallback_station_count=old_station_count,
                )
        except Exception as error:
            QMessageBox.warning(self, "打开失败", str(error))
            return

        self.current_project_path = file_path
        self.schedule_result = None
        self.current_detail_product_id = ""
        self._render_product_table()
        self._schedule_live_refresh()

    def _new_project(self):
        if self.products:
            answer = QMessageBox.question(
                self,
                "新建计划",
                "新建计划会清空当前未保存内容，是否继续？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return

        self.plan_name_edit.setText("生产计划")
        self.start_date_edit.setDate(QDate.currentDate())
        self.calendar_overrides = {}
        self.products = []
        self.schedule_result = None
        self.current_project_path = ""
        self.current_detail_product_id = ""
        self.plan_table.clear()
        self.plan_table.setRowCount(0)
        self.plan_table.setColumnCount(0)
        self.message_text.clear()
        self._new_product(append=True)

    def _export_plan(self):
        if not self._auto_schedule():
            return

        plan_name = self.plan_name_edit.text().strip() or "生产计划"
        default_path = os.path.join(os.getcwd(), "{}.xlsx".format(plan_name))
        file_path, selected_filter = QFileDialog.getSaveFileName(
            self,
            "导出生产计划",
            default_path,
            "Excel工作簿 (*.xlsx);;Excel 97-2003 (*.xls);;CSV文件 (*.csv)",
        )
        if not file_path:
            return

        if not os.path.splitext(file_path)[1]:
            if "97-2003" in selected_filter:
                file_path += ".xls"
            elif "CSV" in selected_filter:
                file_path += ".csv"
            else:
                file_path += ".xlsx"

        try:
            export_plan(
                file_path,
                self.schedule_result,
                self._current_config(),
                self.products,
            )
        except Exception as error:
            QMessageBox.warning(self, "导出失败", str(error))
            return

        QMessageBox.information(
            self,
            "导出完成",
            "生产计划已导出到：\n{}".format(file_path),
        )


if __name__ == "__main__":
    application = QApplication(sys.argv)
    application.setApplicationName("LMtools")
    window = MainWindow()
    window.show()
    sys.exit(application.exec_())
