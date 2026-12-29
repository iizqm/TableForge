"""TableForge — Windows desktop interface for spreadsheet operations."""

from __future__ import annotations

from collections import deque
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import sys
from time import perf_counter

import pandas as pd
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, QObject, Signal, Slot, QRunnable, QThreadPool, QTimer, QSize, QRect, QRectF, QSettings, QByteArray
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPen, QPixmap, QBrush, QPalette, QFontMetrics, QShortcut, QKeySequence
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QLabel, QPushButton, QFrame, QVBoxLayout,
    QHBoxLayout, QGridLayout, QStackedWidget, QTableView, QListWidget, QListWidgetItem,
    QComboBox, QLineEdit, QFileDialog, QMessageBox, QProgressBar, QHeaderView,
    QSizePolicy, QAbstractItemView, QScrollArea, QSplitter, QStyledItemDelegate, QStyle,
    QDialog, QDialogButtonBox, QCheckBox, QFormLayout,
)

from tableforge_core import (FILTER_OPERATORS, read_sources, merge_frames, deduplicate,
                             filter_frame, sort_frame, compare_frames, display_value, export_frame, export_report)


ROOT = Path(__file__).resolve().parent
ACCENT = '#087F80'
NAVY = '#142C3B'
MUTED = '#647786'
FONT = 'Segoe UI'
UNDO_LIMIT = 5

STYLE = '''
QMainWindow, QWidget#workspace { background: #f5f7f8; color: #203545; }
QWidget { font-family: "Segoe UI"; font-size: 13px; color: #253b4c; }
QFrame#topbar { background: #fff; border-bottom: 1px solid #d8e1e5; }
QLabel#brand { color: #1b303a; font-size: 21px; font-weight: 700; }
QPushButton[nav="true"] { background: transparent; color: #536575; border: 0; border-radius: 5px; padding: 10px 14px; font-size: 14px; font-weight: 600; }
QPushButton[nav="true"]:hover { background: #eff3f5; color: #253b4c; }
QPushButton[nav="true"]:checked { background: #e0efed; color: #08736e; }
QFrame#card { background: #fff; border: 1px solid #dce4e8; border-radius: 7px; }
QLabel#cardTitle { color: #203545; font-weight: 600; font-size: 15px; }
QLabel#metricValue { font-size: 14px; color: #253b4c; font-weight: 700; }
QLabel#metricLabel { font-size: 12px; color: #536b7d; }
QLabel#reportValue { font-size: 32px; font-weight: 700; color: #223b47; }
QLabel#reportContext { font-size: 13px; color: #536b7d; }
QLabel#legendNumber { font-size: 20px; font-weight: 700; color: #203545; }
QLabel#legendLabel { font-size: 12px; color: #536b7d; }
QLabel#small { color: #687e8f; font-size: 12px; }
QLabel#fieldLabel { color: #445b69; font-size: 12px; font-weight: 600; }
QPushButton { background: #fff; color: #334d60; border: 1px solid #cfdae2; padding: 7px 12px; border-radius: 5px; font-weight: 600; min-height: 18px; }
QPushButton:hover { background: #ebf3f5; border-color: #9abdc5; }
QPushButton:pressed { background: #dae9ed; }
QPushButton:disabled { background: #edf1f3; color: #a3aeb6; border-color: #e2e8eb; }
QPushButton[primary="true"] { background: #087f80; color: white; border: 1px solid #087f80; }
QPushButton[primary="true"]:hover { background: #046c6d; }
QPushButton[primary="true"]:pressed { background: #065758; }
QPushButton[primary="true"]:disabled { background: #a3bdbc; border-color: #a3bdbc; color: #ecf4f4; }
QComboBox, QLineEdit { background: #fff; border: 1px solid #ccd9e2; border-radius: 6px; padding: 6px 9px; min-height: 20px; selection-background-color: #167f83; }
QComboBox:focus, QLineEdit:focus { border: 1px solid #087f80; }
QComboBox::drop-down { width: 24px; border: none; }
QComboBox::down-arrow { image: url("@ASSETS@/chevron.png"); width: 13px; height: 13px; }
QComboBox QAbstractItemView { background: #fff; border: 1px solid #ccd9e2; selection-background-color: #d8efed; selection-color: #174e57; padding: 3px; }
QListWidget { background: #fff; border: 1px solid #dfe7ed; border-radius: 5px; outline: 0; padding: 3px; }
QListWidget::item { border-radius: 4px; margin: 1px; padding: 7px 6px; color: #334b5b; }
QListWidget::item:selected { background: #dbeeed; color: #115c62; }
QListWidget::item:hover:!selected { background: #f1f5f7; }
QListWidget::indicator { width: 16px; height: 16px; }
QListWidget::indicator:checked, QCheckBox::indicator:checked { image: url("@ASSETS@/checked.png"); }
QListWidget::indicator:unchecked, QCheckBox::indicator:unchecked { image: url("@ASSETS@/unchecked.png"); }
QCheckBox::indicator { width: 16px; height: 16px; }
QTableView { background: #fff; alternate-background-color: #f7f9fa; border: 1px solid #dfe7ed; border-radius: 4px; gridline-color: #e5ecf1; selection-background-color: #d5efec; selection-color: #153d46; outline: 0; }
QTableView::item { padding: 5px; }
QHeaderView { background: #edf2f4; }
QHeaderView::section { color: #475f6d; background: #edf2f4; font-weight: 600; border: none; border-right: 1px solid #dce5eb; border-bottom: 1px solid #dce5eb; padding: 6px; }
QTableCornerButton::section { background: #edf2f4; border: 0; }
QScrollBar:vertical { width: 10px; background: #edf2f5; margin: 2px; border-radius: 4px; }
QScrollBar:horizontal { height: 10px; background: #edf2f5; margin: 2px; border-radius: 4px; }
QScrollBar::handle { background: #bdcdd7; min-height: 24px; min-width: 24px; border-radius: 4px; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
QProgressBar { border: none; background: #deeaee; border-radius: 4px; text-align: center; color: #244b55; font-size: 10px; }
QProgressBar::chunk { background: #168d8b; border-radius: 4px; }
QFrame#status { background: #ffffff; border-top: 1px solid #dfe7ed; }
QLabel#statusText { color: #536b7d; font-size: 12px; }
QFrame#separator { background: #e4eaed; border: none; }
QSplitter::handle { background: #f5f7f8; }
QSplitter::handle:hover { background: #d7e5e5; }
QScrollArea { border: none; background: transparent; }
QMessageBox { background: #f4f7f9; }
'''


def label(text='', name=''):
    result = QLabel(text)
    if name:
        result.setObjectName(name)
    return result


def button(text, callback=None, primary=False):
    result = QPushButton(text)
    result.setCursor(Qt.CursorShape.PointingHandCursor)
    if primary:
        result.setProperty('primary', True)
    if callback:
        result.clicked.connect(callback)
    return result


def horizontal(*items):
    layout = QHBoxLayout()
    layout.setSpacing(10)
    for item in items:
        if item is None:
            layout.addStretch()
        elif isinstance(item, QWidget):
            layout.addWidget(item)
        else:
            layout.addLayout(item)
    return layout


def card(title=None, margins=16):
    widget = QFrame()
    widget.setObjectName('card')
    layout = QVBoxLayout(widget)
    layout.setContentsMargins(margins, margins, margins, margins)
    layout.setSpacing(12)
    if title:
        layout.addWidget(label(title, 'cardTitle'))
    return widget, layout


def make_icon():
    pixmap = QPixmap(96, 96)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    painter.setPen(Qt.PenStyle.NoPen)
    painter.setBrush(QColor('#0d8c8a'))
    painter.drawRoundedRect(2, 2, 92, 92, 21, 21)
    painter.setPen(QPen(QColor('#e4fffa'), 5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    painter.drawRoundedRect(22, 24, 52, 48, 5, 5)
    painter.drawLine(23, 40, 73, 40)
    painter.drawLine(23, 56, 73, 56)
    painter.drawLine(45, 40, 45, 71)
    painter.setPen(QPen(QColor('#85ffdf'), 7, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
    painter.drawLine(56, 64, 77, 43)
    painter.end()
    return QIcon(pixmap)


def write_icon_assets(directory):
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    for name in ('chevron', 'checked', 'unchecked'):
        pixmap = QPixmap(24, 24)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        if name == 'chevron':
            painter.setPen(QPen(QColor('#607b8b'), 2.8, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
            painter.drawLine(5, 9, 12, 16)
            painter.drawLine(12, 16, 19, 9)
        else:
            checked = name == 'checked'
            painter.setPen(QPen(QColor('#087f80' if checked else '#93a8b7'), 1.8))
            painter.setBrush(QColor('#087f80' if checked else '#ffffff'))
            painter.drawRoundedRect(2, 2, 20, 20, 4, 4)
            if checked:
                painter.setPen(QPen(QColor('#ffffff'), 2.5, Qt.PenStyle.SolidLine, Qt.PenCapStyle.RoundCap))
                painter.drawLine(6, 12, 10, 16)
                painter.drawLine(10, 16, 18, 8)
        painter.end()
        if not pixmap.save(str(directory / f'{name}.png')):
            raise RuntimeError(f'Cannot write {name}.png')
    if not make_icon().pixmap(96, 96).save(str(directory / 'tableforge.ico'), 'ICO'):
        raise RuntimeError('Cannot write tableforge.ico')


class Metric(QFrame):
    def __init__(self, title, accent=None):
        super().__init__()
        box = QHBoxLayout(self)
        box.setContentsMargins(0, 0, 0, 0)
        box.setSpacing(5)
        self.value = label('0', 'metricValue')
        if accent:
            self.value.setStyleSheet(f'color: {accent};')
        box.addWidget(self.value)
        box.addWidget(label(title, 'metricLabel'))

    def set_value(self, value):
        self.value.setText(f'{value:,}'.replace(',', ' ') if isinstance(value, int) else str(value))


def separator():
    line = QFrame(objectName='separator')
    line.setFixedHeight(1)
    return line


class SegmentBar(QWidget):
    def __init__(self, colors):
        super().__init__()
        self.colors = colors
        self.values = [0] * len(colors)
        self.setFixedHeight(15)

    def set_values(self, values):
        self.values = values
        self.update()

    def paintEvent(self, event):
        from PySide6.QtGui import QPainterPath
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        bounds = QRectF(self.rect())
        shape = QPainterPath()
        shape.addRoundedRect(bounds, 5, 5)
        painter.fillPath(shape, QColor('#e9eef0'))
        painter.setClipPath(shape)
        total = sum(self.values)
        offset = 0.0
        if total:
            for value, color in zip(self.values, self.colors):
                width = bounds.width() * value / total
                painter.fillRect(QRectF(offset, 0, width, bounds.height()), QColor(color))
                offset += width
        painter.end()


class ReportSummary(QFrame):
    def __init__(self, title, categories):
        super().__init__()
        self.setObjectName('card')
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 15, 18, 15)
        layout.setSpacing(10)
        layout.addWidget(label(title, 'cardTitle'))
        self.headline = label('—', 'reportValue')
        self.context = label('', 'reportContext')
        layout.addWidget(self.headline)
        layout.addWidget(self.context)
        self.bar = SegmentBar([color for _, color in categories])
        layout.addWidget(self.bar)
        legends = QHBoxLayout()
        legends.setSpacing(12)
        self.values = []
        for name, color in categories:
            group = QVBoxLayout()
            group.setSpacing(1)
            value = label('—', 'legendNumber')
            value.setStyleSheet(f'color: {color};')
            group.addWidget(value)
            group.addWidget(label(name, 'legendLabel'))
            self.values.append(value)
            legends.addLayout(group, 1)
        layout.addLayout(legends)
        self.footer = label('', 'small')
        self.footer.setWordWrap(True)
        self.footer.setMinimumHeight(28)
        layout.addWidget(self.footer)

    def update_summary(self, headline, context, values, footer, active=True):
        self.headline.setText(headline if active else '—')
        self.context.setText(context)
        self.bar.set_values(values)
        for widget, value in zip(self.values, values):
            widget.setText(f'{value:,}'.replace(',', ' ') if active else '—')
        self.footer.setText(footer)


class SourceDelegate(QStyledItemDelegate):
    def paint(self, painter, option, index):
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        rect = option.rect.adjusted(1, 1, -1, -1)
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        if selected or option.state & QStyle.StateFlag.State_MouseOver:
            painter.setBrush(QColor('#dceeed' if selected else '#f1f5f7'))
            painter.setPen(Qt.PenStyle.NoPen)
            painter.drawRoundedRect(rect, 5, 5)
        file_name = index.data(Qt.ItemDataRole.UserRole)
        row_count = index.data(Qt.ItemDataRole.UserRole + 1)
        suffix = index.data(Qt.ItemDataRole.UserRole + 2)
        color = QColor('#28765c' if suffix in ('.xlsx', '.xlsm') else '#46758c')
        tile = QRect(rect.x() + 8, rect.y() + 9, 33, rect.height() - 18)
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QColor('#e5f1eb' if suffix in ('.xlsx', '.xlsm') else '#e5eef5'))
        painter.drawRoundedRect(tile, 5, 5)
        painter.setPen(QPen(color, 1.5))
        grid = QRect(tile.x() + 7, tile.y() + 7, tile.width() - 14, tile.height() - 14)
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawRoundedRect(grid, 2, 2)
        painter.drawLine(grid.left(), grid.y() + grid.height() // 3, grid.right(), grid.y() + grid.height() // 3)
        painter.drawLine(grid.left(), grid.y() + 2 * grid.height() // 3, grid.right(), grid.y() + 2 * grid.height() // 3)
        painter.drawLine(grid.center().x(), grid.y() + grid.height() // 3, grid.center().x(), grid.bottom())
        text_left = tile.right() + 10
        text_width = rect.right() - text_left - 5
        font = QFont(FONT, 10, QFont.Weight.DemiBold if selected else QFont.Weight.Normal)
        painter.setFont(font)
        painter.setPen(QColor('#203545'))
        name = QFontMetrics(font).elidedText(file_name, Qt.TextElideMode.ElideRight, text_width)
        painter.drawText(QRect(text_left, rect.y() + 6, text_width, 22), Qt.AlignmentFlag.AlignVCenter, name)
        painter.setFont(QFont(FONT, 9))
        painter.setPen(QColor('#627786'))
        painter.drawText(QRect(text_left, rect.y() + 27, text_width, 18), Qt.AlignmentFlag.AlignVCenter, f'{row_count} строк')
        painter.restore()


class FrameModel(QAbstractTableModel):
    def __init__(self, frame=None, comparison=None):
        super().__init__()
        self.frame = frame if frame is not None else pd.DataFrame()
        self.comparison = comparison
        self.numeric_columns = [pd.api.types.is_numeric_dtype(dtype) for dtype in self.frame.dtypes]
        self.columns = [self.frame[column].array for column in self.frame.columns]

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.frame)

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.frame.columns)

    def data(self, index, role=Qt.ItemDataRole.DisplayRole):
        if not index.isValid():
            return None
        row, col = index.row(), index.column()
        if not (0 <= row < len(self.frame) and 0 <= col < len(self.columns)):
            return None
        if role in (Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.ToolTipRole):
            return display_value(self.columns[col][row])
        if role == Qt.ItemDataRole.TextAlignmentRole:
            if self.numeric_columns[col]:
                return int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        if self.comparison and role in (Qt.ItemDataRole.BackgroundRole, Qt.ItemDataRole.ForegroundRole, Qt.ItemDataRole.FontRole):
            status = self.columns[0][row]
            changed = (self.frame.index[row], col) in self.comparison.changed_cells
            palette = {'Добавлено': ('#dff4e7', '#23764e'), 'Удалено': ('#fce5e4', '#a04746'),
                       'Изменено': ('#ffefcc', '#926113'), 'Совпадает': ('#e8eef2', '#617587')}
            if col == 0 or changed or status in ('Добавлено', 'Удалено'):
                if role == Qt.ItemDataRole.BackgroundRole:
                    return QBrush(QColor(palette[status][0]))
                if role == Qt.ItemDataRole.ForegroundRole:
                    return QBrush(QColor(palette[status][1]))
                if role == Qt.ItemDataRole.FontRole and (col == 0 or changed):
                    font = QFont(FONT, 10)
                    font.setBold(True)
                    return font
        return None

    def headerData(self, section, orientation, role=Qt.ItemDataRole.DisplayRole):
        size = len(self.columns) if orientation == Qt.Orientation.Horizontal else len(self.frame)
        if not 0 <= section < size:
            return None
        if role == Qt.ItemDataRole.TextAlignmentRole:
            if orientation == Qt.Orientation.Horizontal:
                alignment = Qt.AlignmentFlag.AlignRight if self.numeric_columns[section] else Qt.AlignmentFlag.AlignLeft
                return int(alignment | Qt.AlignmentFlag.AlignVCenter)
            return int(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignVCenter)
        if role != Qt.ItemDataRole.DisplayRole:
            return None
        if orientation == Qt.Orientation.Horizontal:
            return self.frame.columns[section]
        return str(section + 1)


class DataView(QTableView):
    def __init__(self):
        super().__init__()
        self.preferred_widths = []

    def fit_columns(self):
        if not self.preferred_widths:
            return
        total = sum(self.preferred_widths)
        available = self.viewport().width() - 2
        extra = max(0, available - total)
        for i, width in enumerate(self.preferred_widths):
            fitted = width + round(extra * width / total)
            if i == len(self.preferred_widths) - 1 and extra:
                fitted = max(width, available - sum(self.columnWidth(col) for col in range(i)))
            if self.columnWidth(i) != fitted:
                self.setColumnWidth(i, fitted)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.fit_columns()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self.fit_columns)


def table():
    view = DataView()
    view.setAlternatingRowColors(True)
    view.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    view.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    view.setWordWrap(False)
    view.setShowGrid(False)
    view.verticalHeader().setDefaultSectionSize(31)
    view.verticalHeader().setMinimumSectionSize(29)
    view.verticalHeader().setFixedWidth(40)
    view.horizontalHeader().setMinimumHeight(34)
    view.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
    view.horizontalHeader().setStretchLastSection(False)
    view.setModel(FrameModel())
    return view


def show_frame(view, frame, comparison=None):
    model = FrameModel(frame, comparison)
    view.preferred_widths = []
    view.setModel(model)
    view._frame_model = model
    metrics = QFontMetrics(view.font())
    bold_metrics = QFontMetrics(QFont(FONT, 10, QFont.Weight.Bold))
    for i, column in enumerate(frame.columns):
        samples = frame[column].head(100).map(display_value).astype('string')
        longest = max([bold_metrics.horizontalAdvance(str(column)), *samples.map(metrics.horizontalAdvance).tolist()])
        if comparison:
            changed_samples = samples[samples.str.contains('→', regex=False)]
            longest = max([longest, *changed_samples.map(bold_metrics.horizontalAdvance).tolist()])
        width = max(72, min(280, longest + 26))
        view.preferred_widths.append(width)
    view.fit_columns()
    view.scrollToTop()


class WorkerSignals(QObject):
    progress = Signal(int, str)
    success = Signal(object)
    failure = Signal(str)


class Worker(QRunnable):
    def __init__(self, work):
        super().__init__()
        self.work = work
        self.signals = WorkerSignals()

    @Slot()
    def run(self):
        try:
            self.signals.progress.emit(10, 'Выполняется операция…')
            result = self.work(self.signals.progress.emit)
            self.signals.progress.emit(100, 'Готово')
            self.signals.success.emit(result)
        except Exception as error:
            self.signals.failure.emit(str(error))


@dataclass
class ProcessingState:
    action: str
    result: pd.DataFrame | None
    base: pd.DataFrame | None
    sources: list[str]
    duplicates: int
    filtered: int


class MainWindow(QMainWindow):
    def __init__(self, auto_demo=None, settings=None):
        super().__init__()
        self.setWindowTitle('TableForge · Работа с таблицами')
        self.setWindowIcon(make_icon())
        self.resize(1500, 900)
        self.setMinimumSize(1080, 700)
        self.settings = settings if settings is not None else QSettings('TableForge', 'TableForge')
        self.sources = []
        self.result = None
        self.base = None
        self.comparison = None
        self.comparison_sources = None
        self.merged_sources = []
        self.history = []
        self.removed_duplicates = 0
        self.filtered_rows = 0
        self.undo_history = deque(maxlen=UNDO_LIMIT)
        self.busy = False
        self._active_worker = None
        self._completion = None
        self._job_started = 0.0
        self._job_duration = None
        self.pool = QThreadPool(self)
        self.pool.setMaxThreadCount(1)
        self.build_ui()
        self.refresh_sources()
        self.refresh_result()
        self.refresh_comparison()
        self.refresh_report()
        self.restore_preferences()
        if auto_demo is None:
            auto_demo = self.settings.value('startup/demo', True, type=bool)
        if auto_demo:
            QTimer.singleShot(100, self.load_demo)

    def build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)

        topbar = QFrame(objectName='topbar')
        topbar.setFixedHeight(64)
        nav = QHBoxLayout(topbar)
        nav.setContentsMargins(21, 0, 21, 0)
        nav.setSpacing(6)
        logo = QLabel()
        logo.setPixmap(make_icon().pixmap(QSize(34, 34)))
        nav.addWidget(logo)
        nav.addWidget(label('TableForge', 'brand'))
        nav.addSpacing(12)
        self.nav_buttons = []
        for index, name in enumerate(('Источники', 'Обработка', 'Сравнение', 'Отчёт')):
            item = button(name, lambda checked=False, i=index: self.goto(i))
            item.setProperty('nav', True)
            item.setCheckable(True)
            nav.addWidget(item)
            self.nav_buttons.append(item)
        nav.addStretch()
        self.toolbar_stack = QStackedWidget()
        self.toolbar_stack.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
        self.toolbar_stack.setFixedHeight(42)
        nav.addWidget(self.toolbar_stack)
        self.settings_button = button('⚙', self.show_preferences)
        self.settings_button.setFixedWidth(35)
        self.settings_button.setToolTip('Настройки')
        self.settings_button.setAccessibleName('Настройки')
        nav.addWidget(self.settings_button)
        layout.addWidget(topbar)

        main = QWidget(objectName='workspace')
        column = QVBoxLayout(main)
        column.setContentsMargins(0, 0, 0, 0)
        column.setSpacing(0)
        self.stack = QStackedWidget()
        for factory in (self.sources_page, self.processing_page, self.comparison_page, self.report_page):
            self.stack.addWidget(factory())
        column.addWidget(self.stack, 1)
        status = QFrame(objectName='status')
        status.setFixedHeight(33)
        status_layout = QHBoxLayout(status)
        status_layout.setContentsMargins(24, 0, 24, 0)
        self.status_text = label('Готово к работе', 'statusText')
        self.status_text.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setFixedSize(160, 10)
        self.progress.setTextVisible(False)
        self.progress.hide()
        self.progress_label = label('', 'statusText')
        status_layout.addWidget(self.status_text)
        status_layout.addWidget(self.progress)
        status_layout.addWidget(self.progress_label)
        column.addWidget(status)
        layout.addWidget(main, 1)
        self.undo_shortcut = QShortcut(QKeySequence.StandardKey.Undo, self)
        self.undo_shortcut.activated.connect(self.undo_result)
        self.goto(0)

    def page(self, title, *actions):
        widget = QWidget(objectName='workspace')
        widget.setAccessibleName(title)
        layout = QVBoxLayout(widget)
        layout.setContentsMargins(20, 15, 20, 15)
        layout.setSpacing(12)
        toolbar = QWidget()
        action_layout = QHBoxLayout(toolbar)
        action_layout.setContentsMargins(0, 0, 0, 0)
        action_layout.setSpacing(8)
        action_layout.addStretch()
        for action in actions:
            action_layout.addWidget(action)
        self.toolbar_stack.addWidget(toolbar)
        return widget, layout

    def sources_page(self):
        self.add_files_button = button('+  Загрузить файлы', self.choose_files, True)
        self.demo_button = button('Демо-набор', self.load_demo)
        widget, layout = self.page('Источники', self.demo_button, self.add_files_button)
        self.source_count = Metric('табл.', ACCENT)
        self.source_rows = Metric('строк')
        left, left_box = card(margins=12)
        left.setMinimumWidth(250)
        left_box.setSpacing(9)
        left_box.addLayout(horizontal(label('Файлы', 'cardTitle'), None, self.source_count))
        self.source_list = QListWidget()
        self.source_list.setItemDelegate(SourceDelegate(self.source_list))
        self.source_list.currentRowChanged.connect(self.preview_source)
        left_box.addWidget(self.source_list, 1)
        self.remove_button = button('Удалить', self.remove_source)
        left_box.addLayout(horizontal(self.source_rows, None, self.remove_button))

        right, right_box = card(margins=12)
        self.preview_title = label('Предпросмотр', 'cardTitle')
        self.preview_info = label('Выберите источник', 'small')
        right_box.addLayout(horizontal(self.preview_title, None, self.preview_info))
        self.source_table = table()
        right_box.addWidget(self.source_table, 1)
        body = QSplitter(Qt.Orientation.Horizontal)
        body.setHandleWidth(10)
        body.addWidget(left)
        body.addWidget(right)
        body.setChildrenCollapsible(False)
        body.setSizes([305, 1100])
        body.setStretchFactor(1, 1)
        self.sources_splitter = body
        layout.addWidget(body, 1)
        return widget

    def processing_page(self):
        self.undo_button = button('↶ Отменить', self.undo_result)
        self.undo_button.setToolTip('Отменить действие (Ctrl+Z)')
        self.reset_button = button('Сбросить', self.reset_result)
        self.reset_button.setToolTip('Вернуть результат объединения')
        self.export_result_button = button('Экспорт результата', lambda: self.choose_export('result'), True)
        widget, layout = self.page('Обработка', self.undo_button, self.reset_button, self.export_result_button)
        self.result_rows = Metric('строк', ACCENT)
        self.duplicate_metric = Metric('дублей удалено')
        self.filtered_metric = Metric('исключено фильтром')

        tools_panel, tool_layout = card(margins=13)
        tool_layout.setSpacing(8)
        tool_layout.addWidget(label('Объединение', 'cardTitle'))
        self.merge_list = QListWidget()
        self.merge_list.setMinimumHeight(116)
        self.merge_list.setMaximumHeight(162)
        tool_layout.addWidget(self.merge_list)
        self.merge_button = button('Объединить выбранные', self.merge, True)
        tool_layout.addWidget(self.merge_button)
        tool_layout.addSpacing(6)
        tool_layout.addWidget(separator())
        tool_layout.addSpacing(6)
        tool_layout.addWidget(label('Дубликаты', 'cardTitle'))
        self.dedup_column = QComboBox()
        self.dedup_button = button('Удалить', self.dedup)
        tool_layout.addLayout(horizontal(self.dedup_column, self.dedup_button))
        tool_layout.addSpacing(6)
        tool_layout.addWidget(separator())
        tool_layout.addSpacing(6)
        tool_layout.addWidget(label('Фильтр', 'cardTitle'))
        self.filter_column = QComboBox()
        self.filter_operator = QComboBox()
        self.filter_operator.addItems(FILTER_OPERATORS)
        self.filter_operator.currentTextChanged.connect(self.toggle_filter_value)
        self.filter_value = QLineEdit(placeholderText='Значение фильтра')
        self.filter_value.returnPressed.connect(self.apply_filter)
        self.filter_button = button('Применить фильтр', self.apply_filter)
        tool_layout.addLayout(horizontal(self.filter_column, self.filter_operator))
        tool_layout.addWidget(self.filter_value)
        tool_layout.addWidget(self.filter_button)
        tool_layout.addSpacing(6)
        tool_layout.addWidget(separator())
        tool_layout.addSpacing(6)
        tool_layout.addWidget(label('Сортировка', 'cardTitle'))
        self.sort_column = QComboBox()
        self.sort_order = QComboBox()
        self.sort_order.addItems(['По возрастанию', 'По убыванию'])
        self.sort_button = button('Сортировать', self.apply_sort)
        tool_layout.addLayout(horizontal(self.sort_column, self.sort_order))
        tool_layout.addWidget(self.sort_button)
        tool_layout.addStretch()
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(tools_panel)
        scroll.setMinimumWidth(310)

        right, right_box = card(margins=12)
        self.result_info = label('', 'small')
        right_box.addLayout(horizontal(label('Результат', 'cardTitle'), None, self.result_rows, self.result_info))
        self.result_table = table()
        right_box.addWidget(self.result_table, 1)
        right_box.addLayout(horizontal(self.duplicate_metric, label('·', 'small'), self.filtered_metric, None))
        body = QSplitter(Qt.Orientation.Horizontal)
        body.setHandleWidth(10)
        body.addWidget(scroll)
        body.addWidget(right)
        body.setChildrenCollapsible(False)
        body.setSizes([340, 1100])
        body.setStretchFactor(1, 1)
        self.processing_splitter = body
        layout.addWidget(body, 1)
        return widget

    def comparison_page(self):
        self.export_comparison_button = button('Экспорт сверки', lambda: self.choose_export('comparison'), True)
        widget, layout = self.page('Сравнение', self.export_comparison_button)
        options, option_layout = card(margins=12)
        options_row = QHBoxLayout()
        options_row.setSpacing(13)
        self.compare_left = QComboBox()
        self.compare_right = QComboBox()
        self.compare_key = QComboBox()
        self.compare_left.currentIndexChanged.connect(self.refresh_keys)
        self.compare_right.currentIndexChanged.connect(self.refresh_keys)
        for title, field in (('Исходная таблица', self.compare_left), ('Новая таблица', self.compare_right),
                             ('Ключ', self.compare_key)):
            field.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
            sub = QVBoxLayout()
            sub.setSpacing(5)
            sub.addWidget(label(title, 'fieldLabel'))
            sub.addWidget(field)
            options_row.addLayout(sub, 1)
        self.compare_button = button('Сравнить таблицы', self.compare, True)
        options_row.addWidget(self.compare_button, 0, Qt.AlignmentFlag.AlignBottom)
        option_layout.addLayout(options_row)
        layout.addWidget(options)
        self.comparison_metrics = {}
        for title, color in [('Добавлено', '#27805a'), ('Удалено', '#b05754'),
                             ('Изменено', '#aa751c'), ('Совпадает', '#527080')]:
            metric = Metric(title.lower(), color)
            self.comparison_metrics[title] = metric
        result, result_box = card(margins=12)
        self.comparison_filter = QComboBox()
        self.comparison_filter.addItems(['Все строки', 'Только различия', 'Добавлено', 'Удалено', 'Изменено', 'Совпадает'])
        self.comparison_filter.currentTextChanged.connect(self.refresh_comparison_view)
        self.comparison_info = label('Сверка ещё не выполнена', 'small')
        counts = horizontal(*self.comparison_metrics.values())
        counts.setSpacing(21)
        result_box.addLayout(horizontal(counts, None, self.comparison_info, self.comparison_filter))
        self.comparison_table = table()
        self.comparison_table.verticalHeader().setDefaultSectionSize(32)
        result_box.addWidget(self.comparison_table, 1)
        layout.addWidget(result, 1)
        return widget

    def report_page(self):
        self.export_report_button = button('Экспорт отчёта', lambda: self.choose_export('report'), True)
        widget, layout = self.page('Отчёт', self.export_report_button)
        self.processing_summary = ReportSummary('Обработка', [('В результате', '#087f80'),
                                                               ('Дубликаты', '#d2a34d'),
                                                               ('Исключено фильтром', '#8496a3')])
        self.comparison_summary = ReportSummary('Сверка', [('Совпало', '#6d8592'), ('Изменено', '#ca963a'),
                                                          ('Добавлено', '#36875e'), ('Удалено', '#ba6660')])
        layout.addLayout(horizontal(self.processing_summary, self.comparison_summary))
        journal, journal_box = card(margins=12)
        self.history_info = label('0 событий', 'small')
        journal_box.addLayout(horizontal(label('Журнал операций', 'cardTitle'), None, self.history_info))
        self.history_table = table()
        journal_box.addWidget(self.history_table, 1)
        layout.addWidget(journal, 1)
        return widget

    def goto(self, index):
        self.stack.setCurrentIndex(index)
        self.toolbar_stack.setCurrentIndex(index)
        for i, nav_button in enumerate(self.nav_buttons):
            nav_button.setChecked(i == index)
        self.update_undo_controls()

    def restore_preferences(self):
        for key, widget in (('layout/window', self), ('layout/sources', self.sources_splitter),
                            ('layout/processing', self.processing_splitter)):
            state = self.settings.value(key)
            if isinstance(state, QByteArray) and not state.isEmpty():
                if widget is self:
                    self.restoreGeometry(state)
                else:
                    widget.restoreState(state)

    def save_preferences(self):
        self.settings.setValue('layout/window', self.saveGeometry())
        self.settings.setValue('layout/sources', self.sources_splitter.saveState())
        self.settings.setValue('layout/processing', self.processing_splitter.saveState())
        self.settings.sync()

    def preferred_export_format(self):
        return 'csv' if self.settings.value('export/format', 'xlsx') == 'csv' else 'xlsx'

    def preferred_directory(self, key):
        directory = Path(self.settings.value(key, str(Path.home()), type=str))
        return directory if directory.is_dir() else Path.home()

    def show_preferences(self):
        dialog = QDialog(self)
        dialog.setWindowTitle('Настройки TableForge')
        dialog.setMinimumWidth(365)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(20, 20, 20, 16)
        layout.setSpacing(18)
        form = QFormLayout()
        form.setSpacing(12)
        demo = QCheckBox('Загружать при запуске')
        demo.setChecked(self.settings.value('startup/demo', True, type=bool))
        export_format = QComboBox()
        export_format.addItem('Excel (.xlsx)', 'xlsx')
        export_format.addItem('CSV (.csv)', 'csv')
        export_format.setCurrentIndex(export_format.findData(self.preferred_export_format()))
        form.addRow('Демо-набор', demo)
        form.addRow('Формат экспорта', export_format)
        layout.addLayout(form)
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.button(QDialogButtonBox.StandardButton.Save).setText('Сохранить')
        buttons.button(QDialogButtonBox.StandardButton.Save).setProperty('primary', True)
        buttons.button(QDialogButtonBox.StandardButton.Cancel).setText('Отмена')
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.settings.setValue('startup/demo', demo.isChecked())
            self.settings.setValue('export/format', export_format.currentData())
            self.save_preferences()
            self.notice('Настройки сохранены')

    def notice(self, text):
        self.status_text.setText(text)
        self.status_text.setStyleSheet('')

    def error(self, text):
        self.status_text.setText(text)
        self.status_text.setStyleSheet('color: #a04746;')
        QMessageBox.warning(self, 'TableForge', text)

    def submit(self, message, work, completion):
        if self.busy:
            return
        self.busy = True
        self._completion = completion
        self._job_started = perf_counter()
        self.stack.setEnabled(False)
        self.toolbar_stack.setEnabled(False)
        self.settings_button.setEnabled(False)
        self.update_undo_controls()
        self.status_text.setText(message)
        self.status_text.setStyleSheet('')
        self.progress.setValue(0)
        self.progress.show()
        self.progress_label.setText('0%')
        worker = Worker(work)
        self._active_worker = worker
        worker.signals.progress.connect(self.on_progress)
        worker.signals.success.connect(self.on_success)
        worker.signals.failure.connect(self.on_failure)
        self.pool.start(worker)

    @Slot(int, str)
    def on_progress(self, value, message):
        self.progress.setValue(value)
        self.progress_label.setText(f'{value}%')
        self.status_text.setText(message)

    def finish_job(self):
        self.busy = False
        self.stack.setEnabled(True)
        self.toolbar_stack.setEnabled(True)
        self.settings_button.setEnabled(True)
        self.update_undo_controls()
        self.progress.hide()
        self.progress_label.clear()
        self._active_worker = None

    @Slot(object)
    def on_success(self, result):
        callback = self._completion
        self._job_duration = round((perf_counter() - self._job_started) * 1000)
        self.finish_job()
        self._completion = None
        try:
            callback(result)
        except Exception as error:
            self.error(str(error))
        finally:
            self._job_duration = None

    @Slot(str)
    def on_failure(self, message):
        self.finish_job()
        self._completion = None
        self.error(message)

    def choose_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, 'Выберите таблицы', str(self.preferred_directory('files/open_dir')),
                                               'Таблицы (*.xlsx *.xlsm *.csv);;Все файлы (*)')
        if paths:
            self.settings.setValue('files/open_dir', str(Path(paths[0]).resolve().parent))
            self.load_files(paths)

    def load_demo(self):
        paths = [ROOT / 'demo_data' / name for name in ('Заказы_май.xlsx', 'Заказы_июнь.csv', 'Заказы_май_сверка.xlsx')]
        if any(not path.exists() for path in paths):
            self.error('Демо-файлы не найдены рядом с приложением.')
            return
        self.load_files(paths, demo=True)

    def load_files(self, paths, demo=False):
        existing = {source.path.resolve() for source in self.sources}
        paths = [Path(path) for path in dict.fromkeys(paths) if Path(path).resolve() not in existing]
        if not paths:
            self.notice('Выбранные файлы уже загружены.')
            return

        def loaded(sources):
            self.sources.extend(sources)
            self.refresh_sources()
            self.record('Загрузка', 0, sum(len(source.frame) for source in sources), f'Добавлено таблиц: {len(sources)}')
            self.notice('Демонстрационные файлы загружены' if demo else f'Загружено таблиц: {len(sources)}')

        self.submit('Загрузка таблиц…', lambda progress: read_sources(paths, progress), loaded)

    def refresh_sources(self):
        selected = self.source_list.currentRow()
        prior_checks = {self.merge_list.item(i).data(Qt.ItemDataRole.UserRole): self.merge_list.item(i).checkState()
                        for i in range(self.merge_list.count())}
        left_name = self.compare_left.currentData()
        right_name = self.compare_right.currentData()
        self.source_list.blockSignals(True)
        self.source_list.clear()
        self.merge_list.clear()
        self.compare_left.blockSignals(True)
        self.compare_right.blockSignals(True)
        self.compare_left.clear()
        self.compare_right.clear()
        for source in self.sources:
            identity = (str(source.path), source.name)
            item = QListWidgetItem(f'{source.name}\n{len(source.frame)} строк')
            item.setSizeHint(QSize(0, 54))
            item.setData(Qt.ItemDataRole.UserRole, source.name)
            item.setData(Qt.ItemDataRole.UserRole + 1, len(source.frame))
            item.setData(Qt.ItemDataRole.UserRole + 2, source.path.suffix.lower())
            item.setToolTip(str(source.path))
            self.source_list.addItem(item)
            merge_item = QListWidgetItem(source.name)
            merge_item.setFlags(merge_item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            merge_item.setData(Qt.ItemDataRole.UserRole, identity)
            merge_item.setCheckState(prior_checks.get(identity, Qt.CheckState.Unchecked if 'сверка' in source.name else Qt.CheckState.Checked))
            merge_item.setToolTip(source.name)
            self.merge_list.addItem(merge_item)
            self.compare_left.addItem(source.name, identity)
            self.compare_right.addItem(source.name, identity)
        self.source_list.blockSignals(False)
        self.compare_left.blockSignals(False)
        self.compare_right.blockSignals(False)
        if self.sources:
            self.source_list.setCurrentRow(min(max(0, selected), len(self.sources) - 1))
            for combo, old, fallback in ((self.compare_left, left_name, 0), (self.compare_right, right_name, len(self.sources) - 1)):
                index = combo.findData(old)
                combo.setCurrentIndex(index if index >= 0 else fallback)
        self.preview_source(self.source_list.currentRow())
        self.source_count.set_value(len(self.sources))
        self.source_rows.set_value(sum(len(source.frame) for source in self.sources))
        self.merge_button.setEnabled(bool(self.sources))
        self.remove_button.setEnabled(bool(self.sources))
        self.refresh_keys()

    def preview_source(self, index):
        if not 0 <= index < len(self.sources):
            self.preview_title.setText('Предпросмотр')
            self.preview_info.setText('Загрузите таблицы')
            show_frame(self.source_table, pd.DataFrame())
            return
        source = self.sources[index]
        self.preview_title.setText(source.name)
        self.preview_info.setText(f'{len(source.frame)} строк  •  {len(source.frame.columns)} столбцов')
        show_frame(self.source_table, source.frame)

    def remove_source(self):
        index = self.source_list.currentRow()
        if 0 <= index < len(self.sources):
            source = self.sources.pop(index)
            self.refresh_sources()
            self.record('Удаление источника', len(source.frame), 0, source.name)
            self.notice(f'Удалён из списка: {source.name}')

    def merge(self):
        selected = [source for i, source in enumerate(self.sources) if self.merge_list.item(i).checkState() == Qt.CheckState.Checked]
        if not selected:
            self.error('Отметьте хотя бы один источник.')
            return
        before = sum(len(source.frame) for source in selected)

        def merged(frame):
            self.remember_processing('Объединение')
            self.base = frame
            self.result = frame
            self.merged_sources = [source.name for source in selected]
            self.removed_duplicates = self.filtered_rows = 0
            self.refresh_result()
            self.record('Объединение', before, len(frame), f'Объединено таблиц: {len(selected)}')
            self.notice(f'Объединение завершено — {len(frame)} строк')

        self.submit('Объединение таблиц…', lambda _: merge_frames([source.frame for source in selected]), merged)

    def set_combo(self, combo, values):
        previous = combo.currentText()
        combo.clear()
        combo.addItems(values)
        index = combo.findText(previous)
        if index >= 0:
            combo.setCurrentIndex(index)

    def refresh_result(self):
        active = self.result is not None
        frame = self.result if active else pd.DataFrame()
        self.result_rows.set_value(len(frame))
        self.duplicate_metric.set_value(self.removed_duplicates)
        self.filtered_metric.set_value(self.filtered_rows)
        old_columns = [str(column) for column in frame.columns]
        self.set_combo(self.dedup_column, ['Все столбцы', *old_columns] if active else [])
        self.set_combo(self.filter_column, old_columns)
        self.set_combo(self.sort_column, old_columns)
        for control in (self.dedup_column, self.dedup_button, self.filter_column, self.filter_operator,
                        self.filter_button, self.sort_column, self.sort_order, self.sort_button,
                        self.reset_button, self.export_result_button):
            control.setEnabled(active and bool(old_columns))
        self.reset_button.setEnabled(active and self.result is not self.base)
        self.toggle_filter_value()
        self.update_undo_controls()
        self.result_info.setText(f'·  {len(frame.columns)} столбцов' if active else '')
        show_frame(self.result_table, frame)
        self.refresh_report()

    def toggle_filter_value(self, *_):
        self.filter_value.setEnabled(self.result is not None and self.filter_operator.currentText() not in ('Пусто', 'Не пусто'))

    def transform(self, action, description, function):
        if self.result is None:
            return
        before = len(self.result)
        current = self.result

        def done(frame):
            self.remember_processing(action)
            difference = before - len(frame)
            if action == 'Удаление дубликатов':
                self.removed_duplicates += difference
            if action == 'Фильтрация':
                self.filtered_rows += difference
            self.result = frame
            self.refresh_result()
            self.record(action, before, len(frame), description)
            self.notice(f'Выполнено · {action} · {len(frame)} строк')

        self.submit(f'{action}…', lambda _: function(current), done)

    def dedup(self):
        index = self.dedup_column.currentIndex()
        column = self.dedup_column.currentText() if index > 0 else None
        self.transform('Удаление дубликатов', f'По столбцу: {column}' if column else 'Полное совпадение строк',
                       lambda frame: deduplicate(frame, column))

    def apply_filter(self):
        column, operator, value = self.filter_column.currentText(), self.filter_operator.currentText(), self.filter_value.text()
        self.transform('Фильтрация', f'{column} · {operator.lower()} {value if operator not in ("Пусто", "Не пусто") else ""}',
                       lambda frame: filter_frame(frame, column, operator, value))

    def apply_sort(self):
        column, ascending = self.sort_column.currentText(), self.sort_order.currentIndex() == 0
        self.transform('Сортировка', f'{column} · {self.sort_order.currentText().lower()}',
                       lambda frame: sort_frame(frame, column, ascending))

    def reset_result(self):
        if self.base is None or self.busy or self.result is self.base:
            return
        before = len(self.result)
        self.remember_processing('Сброс обработки')
        self.result = self.base
        self.removed_duplicates = self.filtered_rows = 0
        self.refresh_result()
        self.record('Сброс обработки', before, len(self.result), 'Восстановлен результат объединения')
        self.notice('Результат восстановлен после объединения')

    def remember_processing(self, action):
        # All transformations return new frames; snapshots share read-only references.
        self.undo_history.append(ProcessingState(action, self.result, self.base, list(self.merged_sources),
                                                  self.removed_duplicates, self.filtered_rows))

    def update_undo_controls(self):
        available = bool(self.undo_history) and not self.busy
        self.undo_button.setEnabled(available)
        if available:
            self.undo_button.setToolTip(f'Отменить: {self.undo_history[-1].action} (Ctrl+Z)')
        else:
            self.undo_button.setToolTip('Нет действий для отмены')
        if hasattr(self, 'undo_shortcut'):
            self.undo_shortcut.setEnabled(available and self.stack.currentIndex() == 1)

    def undo_result(self):
        if self.busy or not self.undo_history or self.stack.currentIndex() != 1:
            return
        before = len(self.result) if self.result is not None else 0
        state = self.undo_history.pop()
        self.result, self.base = state.result, state.base
        self.merged_sources = state.sources
        self.removed_duplicates, self.filtered_rows = state.duplicates, state.filtered
        self.refresh_result()
        after = len(self.result) if self.result is not None else 0
        self.record('Отмена', before, after, state.action)
        self.notice(f'Отменено: {state.action.lower()}')

    def refresh_keys(self, *_):
        if not hasattr(self, 'compare_key'):
            return
        a, b = self.compare_left.currentIndex(), self.compare_right.currentIndex()
        if 0 <= a < len(self.sources) and 0 <= b < len(self.sources):
            common = [column for column in self.sources[a].frame.columns if column in self.sources[b].frame.columns]
        else:
            common = []
        self.set_combo(self.compare_key, common)
        self.compare_button.setEnabled(bool(common) and a != b)

    def compare(self):
        a, b = self.compare_left.currentIndex(), self.compare_right.currentIndex()
        key = self.compare_key.currentText()
        if not key or a == b or a < 0 or b < 0:
            self.error('Выберите две разные таблицы и общий ключ.')
            return
        old, new = self.sources[a], self.sources[b]

        def compared(result):
            self.comparison = result
            self.comparison_sources = (old.name, new.name)
            self.comparison_filter.setCurrentIndex(0)
            self.refresh_comparison()
            differences = sum(result.counts.values()) - result.counts['Совпадает']
            self.record('Сравнение', len(old.frame), len(new.frame), f'{key} · различий: {differences}')
            self.notice(f'Сверка завершена — {differences} различий')

        self.submit('Сравнение таблиц…', lambda progress: compare_frames(old.frame, new.frame, key, progress), compared)

    def refresh_comparison(self):
        for title, metric in self.comparison_metrics.items():
            metric.set_value(self.comparison.counts[title] if self.comparison else 0)
        self.comparison_filter.setEnabled(self.comparison is not None)
        self.export_comparison_button.setEnabled(self.comparison is not None)
        self.refresh_comparison_view()
        self.refresh_report()

    def refresh_comparison_view(self, *_):
        if self.comparison is None:
            show_frame(self.comparison_table, pd.DataFrame())
            self.comparison_info.setText('Сверка ещё не выполнена')
            return
        frame = self.comparison.frame
        mode = self.comparison_filter.currentText()
        if mode == 'Только различия':
            frame = frame[frame.iloc[:, 0] != 'Совпадает']
        elif mode != 'Все строки':
            frame = frame[frame.iloc[:, 0] == mode]
        self.comparison_info.setText(f'Показано {len(frame)} из {len(self.comparison.frame)}')
        show_frame(self.comparison_table, frame, self.comparison)

    def record(self, action, before, after, details):
        self.history.append({'Время': datetime.now().strftime('%H:%M:%S'), 'Операция': action,
                             'До': before, 'После': after, 'Разница': after - before,
                             'Длительность, мс': self._job_duration, 'Параметры': details})
        self.refresh_report()

    def journal_frame(self):
        return pd.DataFrame(self.history, columns=['Время', 'Операция', 'До', 'После', 'Разница', 'Длительность, мс', 'Параметры'])

    def report_summary_frame(self):
        base_count = len(self.base) if self.base is not None else 0
        result_count = len(self.result) if self.result is not None else 0
        rows = [
            ('Сеанс', 'Загружено таблиц', len(self.sources)),
            ('Сеанс', 'Строк в источниках', sum(len(source.frame) for source in self.sources)),
            ('Сеанс', 'Выполнено операций', len(self.history)),
            ('Сеанс', 'Время операций, мс', sum(item['Длительность, мс'] or 0 for item in self.history)),
        ]
        if self.base is not None:
            rows.extend([
                ('Обработка', 'Источники', ', '.join(self.merged_sources)),
                ('Обработка', 'Строк после объединения', base_count),
                ('Обработка', 'Строк в результате', result_count),
                ('Обработка', 'Столбцов в результате', len(self.result.columns)),
                ('Обработка', 'Удалено дубликатов', self.removed_duplicates),
                ('Обработка', 'Исключено фильтром', self.filtered_rows),
                ('Обработка', 'Сокращение, %', round((base_count - result_count) / base_count * 100, 1) if base_count else 0),
            ])
        if self.comparison:
            total = sum(self.comparison.counts.values())
            rows.extend([
                ('Сверка', 'Исходная таблица', self.comparison_sources[0]),
                ('Сверка', 'Новая таблица', self.comparison_sources[1]),
                ('Сверка', 'Ключ', self.comparison.key),
                ('Сверка', 'Всего записей', total),
                ('Сверка', 'Всего различий', total - self.comparison.counts['Совпадает']),
                ('Сверка', 'Совпадение, %', round(self.comparison.counts['Совпадает'] / total * 100, 1) if total else 0),
                ('Сверка', 'Изменено ячеек', len(self.comparison.changed_cells)),
                *[('Сверка', status, count) for status, count in self.comparison.counts.items()],
            ])
        return pd.DataFrame(rows, columns=['Раздел', 'Показатель', 'Значение'])

    def refresh_report(self):
        if not hasattr(self, 'processing_summary'):
            return
        count = len(self.result) if self.result is not None else 0
        base_count = len(self.base) if self.base is not None else 0
        reduction = (base_count - count) / base_count * 100 if base_count else 0
        percent = f'{reduction:.1f}'.replace('.', ',')
        self.processing_summary.update_summary(
            f'{base_count:,} → {count:,}'.replace(',', ' '),
            f'Строки · сокращение на {percent} %' if self.base is not None else 'Обработка ещё не выполнена',
            [count, self.removed_duplicates, self.filtered_rows],
            f'{len(self.merged_sources)} источника · {len(self.result.columns)} столбцов' if self.result is not None else '',
            self.base is not None)
        self.processing_summary.footer.setToolTip('\n'.join(self.merged_sources))
        if self.comparison:
            counts = self.comparison.counts
            total = sum(counts.values())
            match = counts['Совпадает'] / total * 100 if total else 0
            match_text = f'{match:.1f}'.replace('.', ',')
            self.comparison_summary.update_summary(
                f'{match_text} %' if total else '—',
                f'Совпадение · {total} записей · {total - counts["Совпадает"]} различий · {len(self.comparison.changed_cells)} изменённых ячеек',
                [counts[status] for status in ('Совпадает', 'Изменено', 'Добавлено', 'Удалено')],
                f'{self.comparison_sources[0]} → {self.comparison_sources[1]}  ·  {self.comparison.key}')
        else:
            self.comparison_summary.update_summary('', 'Сверка ещё не выполнена', [0, 0, 0, 0], '', False)
        elapsed = sum(item['Длительность, мс'] or 0 for item in self.history)
        elapsed_text = f'{elapsed / 1000:.2f}'.replace('.', ',')
        self.history_info.setText(f'{len(self.history)} операций  ·  {elapsed_text} с')
        show_frame(self.history_table, self.journal_frame())
        self.export_report_button.setEnabled(bool(self.history))

    def choose_export(self, kind):
        filename = {'result': 'TableForge_результат', 'comparison': 'TableForge_сверка', 'report': 'TableForge_отчёт'}[kind]
        export_format = self.preferred_export_format()
        filters = 'Excel (*.xlsx);;CSV (*.csv)'
        preferred_filter = 'CSV (*.csv)' if export_format == 'csv' else 'Excel (*.xlsx)'
        directory = self.preferred_directory('files/export_dir')
        path, selected_filter = QFileDialog.getSaveFileName(self, 'Экспорт таблицы', str(directory / filename),
                                                           filters, preferred_filter)
        if not path:
            return
        if not Path(path).suffix:
            path += '.csv' if 'CSV' in selected_filter else '.xlsx'
        self.settings.setValue('files/export_dir', str(Path(path).resolve().parent))
        self.export_to(kind, path)

    def export_to(self, kind, path):
        frame = {'result': self.result, 'comparison': self.comparison.frame if self.comparison else None,
                 'report': self.journal_frame()}[kind]
        if frame is None:
            return
        summary = self.report_summary_frame() if kind == 'report' else None

        def exported(_):
            self.record('Экспорт', len(frame), len(frame), Path(path).name)
            self.notice(f'Файл сохранён: {Path(path).name}')

        if kind == 'report':
            self.submit('Экспорт отчёта…', lambda progress: export_report(summary, frame, path, progress), exported)
        else:
            self.submit('Экспорт файла…', lambda progress: export_frame(frame, path, progress), exported)

    def closeEvent(self, event):
        if self.busy:
            self.notice('Дождитесь окончания операции перед закрытием.')
            event.ignore()
        else:
            self.save_preferences()
            event.accept()


def create_app():
    app = QApplication.instance() or QApplication(sys.argv)
    app.setStyle('Fusion')
    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor('#f0f4f7'))
    palette.setColor(QPalette.ColorRole.Base, QColor('#ffffff'))
    palette.setColor(QPalette.ColorRole.Text, QColor('#253b4c'))
    palette.setColor(QPalette.ColorRole.WindowText, QColor('#253b4c'))
    palette.setColor(QPalette.ColorRole.Button, QColor('#ffffff'))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor('#253b4c'))
    palette.setColor(QPalette.ColorRole.Highlight, QColor('#d5efec'))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor('#153d46'))
    app.setPalette(palette)
    app.setFont(QFont(FONT, 10))
    app.setStyleSheet(STYLE.replace('@ASSETS@', (ROOT / 'assets').as_posix()))
    app.setWindowIcon(make_icon())
    app.setApplicationName('TableForge')
    return app


if __name__ == '__main__':
    app = create_app()
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
