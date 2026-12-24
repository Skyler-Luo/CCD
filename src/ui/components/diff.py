"""A virtualized side-by-side source comparison with line numbers and one scroll position."""

from PyQt5.QtCore import Qt, QAbstractTableModel, QModelIndex
from PyQt5.QtGui import QColor, QFont
from PyQt5.QtWidgets import QTableView, QHeaderView, QAbstractItemView
from qfluentwidgets import isDarkTheme
from src.core.parser.redaction import mask
from src.core.code_processor import source_lines, get_language_by_extension


class DiffModel(QAbstractTableModel):
    def __init__(self, parent):
        super().__init__(parent)
        self.source = []
        self.redacted = []
        self.mapped = {}
        self.mode = 0
        self.shown = []

    def load(self, item, mode=0, path=None, omitted=None):
        self.beginResetModel()
        self.source = source_lines(item.text)
        self.omitted = omitted or set()
        self.redacted = (
            source_lines(mask(item.text, get_language_by_extension(path) if path else None))
            if mode == 3
            else []
        )
        self.mode = mode
        self.mapped = {n: (str(i + 1), line) for i, (n, line) in enumerate(zip(item.numbers, item.lines))}
        self.shown = item.numbers if mode == 2 else range(1, len(self.source) + 1)
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.shown)

    def columnCount(self, parent=QModelIndex()):
        return 4

    def headerData(self, i, orient, role):
        if role == Qt.DisplayRole and orient == Qt.Horizontal:
            return [
                "原行",
                "原始源码",
                "行号" if self.mode == 3 else "输出行",
                "脱敏效果" if self.mode == 3 else "过滤结果",
            ][i]

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid() or index.row() >= len(self.shown):
            return None
        n = self.shown[index.row()]
        col = index.column()
        original = self.source[n - 1]
        number, value = self.mapped.get(n, ("", ""))
        if self.mode == 3:
            number = str(n)
            value = self.redacted[n - 1] if len(self.redacted) >= n else ""
        if role == Qt.DisplayRole:
            return (str(n), original, number, value if number else "已过滤")[col]
        if n in self.omitted:
            if role == Qt.ToolTipRole:
                return "此行所在的页面未保留"
            if role == Qt.BackgroundRole:
                return QColor(230, 150, 42, 55)
            if role == Qt.ForegroundRole:
                return QColor("#a98a62")
        if role == Qt.ToolTipRole and col in (1, 3):
            return (original if col == 1 else value)[:500]
        if role == Qt.TextAlignmentRole and col % 2 == 0:
            return int(Qt.AlignRight | Qt.AlignVCenter)
        if role == Qt.ForegroundRole and (col % 2 == 0 or not number):
            return QColor("#8997ac" if isDarkTheme() else "#677689")
        if role == Qt.BackgroundRole and (not number or original != value) and self.mode in (0, 3):
            return QColor(225, 78, 85, 38) if col < 2 else QColor(63, 180, 116, 32)


class DiffView(QTableView):
    def __init__(self):
        super().__init__()
        self.setObjectName("sourceDiff")
        self.diff = DiffModel(self)
        self.setModel(self.diff)
        self.setShowGrid(False)
        self.setWordWrap(False)
        self.verticalHeader().hide()
        self.verticalHeader().setDefaultSectionSize(25)
        self.setFont(QFont("Consolas", 10))
        self.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)

    def display(self, item, mode, path=None, omitted=None):
        self.diff.load(item, mode, path, omitted)
        for i in range(4):
            self.setColumnHidden(i, (mode == 1 and i >= 2) or (mode == 2 and i < 2))
        for i in (0, 2):
            self.setColumnWidth(i, 54)
        self.adjust_columns()

    def adjust_columns(self):
        both = self.diff.mode in (0, 3)
        width = max(190, int(self.viewport().width() / (2 if both else 1)) - 57)
        for i in (1, 3):
            self.setColumnWidth(i, width)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.adjust_columns()

    def selection(self):
        return {self.diff.shown[idx.row()] for idx in self.selectionModel().selectedRows()}
