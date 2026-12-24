"""Localized application dialogs. System file pickers retain native behavior."""

from PyQt5.QtCore import Qt, QEvent, QObject, QTimer
from PyQt5.QtWidgets import (
    QDialog,
    QDialogButtonBox,
    QLabel,
    QLineEdit,
    QPushButton,
    QHBoxLayout,
    QVBoxLayout,
    QMessageBox as Standard,
    QPlainTextEdit,
    QFormLayout,
)
from qfluentwidgets import isDarkTheme
from src.utils.theme_utils import set_window_dark_title_bar


from PyQt5.QtWidgets import QComboBox, QSpinBox, QTreeWidget, QTableWidget
from qfluentwidgets import FluentIcon, Theme
from PyQt5.QtGui import QColor


class Panel(QDialog):
    """Shared native resize and keyboard behavior for CCD panels."""

    def __init__(self, parent=None, *args):
        super().__init__(parent, *args)
        self.setWindowFlag(Qt.WindowContextHelpButtonHint, False)
        self.setAttribute(Qt.WA_StyledBackground)
        self.setSizeGripEnabled(True)

    def showEvent(self, event):
        super().showEvent(event)
        if self.property("sized"):
            return
        self.setProperty("sized", True)
        area = self.screen().availableGeometry()
        if area.height() < 590 and self.layout():
            self.layout().setContentsMargins(16, 12, 16, 12)
            self.layout().setSpacing(8)
        self.resize(min(self.width(), area.width() - 40), min(self.height(), area.height() - 64))
        frame = self.frameGeometry()
        if not area.contains(frame):
            frame.moveCenter(area.center())
            self.move(frame.topLeft())


def header(layout, title, sub="", symbol="DOCUMENT"):
    row = QHBoxLayout()
    row.setSpacing(13)
    glyph = QLabel()
    glyph.setObjectName("dialogGlyph")
    glyph.setFixedSize(42, 42)
    glyph.setAlignment(Qt.AlignCenter)
    glyph.setPixmap(
        getattr(FluentIcon, symbol, FluentIcon.DOCUMENT)
        .icon(Theme.DARK, QColor("#8eb6ff" if isDarkTheme() else "#2861df"))
        .pixmap(22, 22)
    )
    row.addWidget(glyph)
    names = QVBoxLayout()
    names.setSpacing(4)
    name = QLabel(title)
    name.setObjectName("promptHeading")
    names.addWidget(name)
    if sub:
        hint = QLabel(sub)
        hint.setWordWrap(True)
        hint.setObjectName("dialogHint")
        names.addWidget(hint)
    row.addLayout(names, 1)
    layout.addLayout(row)
    return row


def search_list(layout, items, hint):
    edit = QLineEdit()
    edit.setPlaceholderText(hint)
    edit.setClearButtonEnabled(True)

    def update(text):
        for i in range(items.count()):
            item = items.item(i)
            item.setHidden(text.strip().casefold() not in item.text().casefold())

    edit.textChanged.connect(update)
    layout.addWidget(edit)


def finish(layout, dialog, text="完成"):
    row = QHBoxLayout()
    row.addStretch()
    b = QPushButton(text)
    b.setObjectName("primary")
    b.setMinimumWidth(92)
    b.clicked.connect(dialog.accept)
    row.addWidget(b)
    layout.addLayout(row)
    return row


class DialogStyle(QObject):
    def eventFilter(self, obj, event):
        if event.type() != QEvent.Show or not isinstance(obj, QDialog) or obj.property("styledCCD"):
            return False
        if obj.inherits("QFileDialog") or obj.inherits("QColorDialog"):
            return False
        obj.setProperty("styledCCD", True)
        layout = obj.layout()
        if layout:
            layout.setContentsMargins(22, 20, 22, 20)
            layout.setSpacing(14)
        for form in obj.findChildren(QFormLayout):
            form.setVerticalSpacing(12)
            form.setHorizontalSpacing(22)
            form.setLabelAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        for box in obj.findChildren(QDialogButtonBox):
            for key, title in [(box.Ok, "应用选择"), (box.Cancel, "取消"), (box.Close, "关闭")]:
                b = box.button(key)
                if b:
                    b.setText(title)
                    if key == box.Ok:
                        b.setObjectName("primary")
                        b.setDefault(True)
        for table in obj.findChildren(QTreeWidget):
            table.setUniformRowHeights(False)
            QTimer.singleShot(0, table.doItemsLayout)
            table.setIndentation(19)
        for table in obj.findChildren(QTableWidget):
            table.setShowGrid(False)
            table.verticalHeader().setDefaultSectionSize(36)
        for field in obj.findChildren(QLineEdit):
            if not isinstance(field.parent(), (QSpinBox, QComboBox)):
                field.setMinimumHeight(34)
                field.setClearButtonEnabled(True)
        for b in obj.findChildren(QPushButton):
            b.setCursor(Qt.PointingHandCursor)
            if b.maximumHeight() >= 34:
                b.setMinimumHeight(34)
            if b.text() in ("取消", "关闭", "返回") and not b.property("mainAction"):
                b.setObjectName("secondary")
            elif b.text().startswith(("清空日志", "重置偏好", "删除自定义")):
                b.setObjectName("danger")
            b.style().unpolish(b)
            b.style().polish(b)
        if obj.isWindow():
            set_window_dark_title_bar(obj, isDarkTheme())
        return False


class Prompt(QDialog):
    def __init__(self, parent, title, message, details=""):
        super().__init__(parent, Qt.Dialog | Qt.WindowCloseButtonHint)
        self.setWindowTitle("CCD")
        self.setMinimumWidth(440)
        self.setMaximumWidth(620)
        self.setAttribute(Qt.WA_StyledBackground)
        self.setObjectName("prompt")
        self.content = QVBoxLayout(self)
        self.content.setSpacing(14)
        self.content.setContentsMargins(24, 22, 24, 22)
        heading = QLabel(title)
        heading.setObjectName("promptHeading")
        heading.setTextFormat(Qt.PlainText)
        self.content.addWidget(heading)
        if len(message) > 220 or message.count("\n") > 5:
            details = message + "\n" + details
            message = "详细内容如下。"
        body = QLabel(message)
        body.setTextFormat(Qt.PlainText)
        body.setWordWrap(True)
        body.setTextInteractionFlags(Qt.TextSelectableByMouse)
        body.setObjectName("promptText")
        self.content.addWidget(body)
        self.actions = QHBoxLayout()
        self.actions.setSpacing(10)
        if details:
            field = QPlainTextEdit()
            field.setReadOnly(True)
            field.setPlainText(details)
            field.setFixedHeight(136)
            self.content.addWidget(field)
            field.setVisible(message == "详细内容如下。")
            if field.isHidden():
                toggle = QPushButton("查看详情")
                toggle.setObjectName("tool")

                def expand():
                    field.setVisible(field.isHidden())
                    toggle.setText("收起详情" if field.isVisible() else "查看详情")
                    self.adjustSize()

                toggle.clicked.connect(expand)
                self.actions.addWidget(toggle)
        self.actions.addStretch()
        self.content.addSpacing(6)
        self.content.addLayout(self.actions)

    def add(self, text, code, primary=False):
        b = QPushButton(text)
        b.setMinimumWidth(90)
        b.setAutoDefault(False)
        if primary:
            b.setObjectName("primary")
        b.clicked.connect(lambda: self.done(int(code)))
        self.actions.addWidget(b)
        return b


class Messages:
    Yes, No, Save, Discard, Cancel = (
        Standard.Yes,
        Standard.No,
        Standard.Save,
        Standard.Discard,
        Standard.Cancel,
    )
    Information, Warning, Critical = Standard.Information, Standard.Warning, Standard.Critical

    @staticmethod
    def question(parent, title, message, buttons=Standard.Yes | Standard.No, default=Standard.No):
        d = Prompt(parent, title, message)
        if buttons & Standard.Save:
            d.add("不保存", Standard.Discard)
            d.add("取消", Standard.Cancel)
            d.add("保存", Standard.Save, True).setDefault(True)
        else:
            d.add("取消", Standard.No).setDefault(True)
            verb = {
                "确认覆盖": "替换文件",
                "批量生成": "开始生成",
                "确认脱敏": "应用脱敏",
                "恢复工作区": "恢复项目",
                "应用技术栈建议？": "应用建议",
                "环境诊断": "导出报告",
                "重置": "重置设置",
                "清空日志": "清空日志",
            }
            d.add(verb.get(title, "确定"), Standard.Yes, True)
        return d.exec_()

    @staticmethod
    def information(parent, title, message):
        d = Prompt(parent, title, message)
        d.add("知道了", Standard.Ok, True).setDefault(True)
        return d.exec_()

    warning = information


class TextInput:
    @staticmethod
    def getText(parent, title, label, text=""):
        d = Prompt(parent, title, label)
        edit = QLineEdit(text)
        edit.selectAll()
        d.content.insertWidget(2, edit)
        d.add("取消", 0)
        d.add("确定", 1, True).setDefault(True)
        return_value = d.exec_()
        return edit.text(), bool(return_value)


def failure(parent, mode, detail):
    title = dict(
        scan="无法扫描源码",
        preview="无法生成预览",
        count="无法检查源码",
        tree="无法加载目录",
        inspect="无法读取分页",
        generate="文档生成失败",
    ).get(mode, "操作未完成")
    if "WinError 267" in detail or "WinError 32" in detail or "Permission denied" in detail:
        body = "文件可能被占用，或输出目录不可用。请关闭同名文档，确认目录可写后重试。"
    elif "超时" in detail:
        body = "Word 未及时响应。请检查是否有等待确认的 Word 窗口，再重试。"
    elif detail and len(detail) < 130 and "Traceback" not in detail:
        body = detail
    else:
        body = "请检查文件路径、访问权限与文档设置。可展开详情查看原因。"
    d = Prompt(parent, title, body, detail if body != detail else "")
    d.add("关闭", 0, True).setDefault(True)
    d.setAttribute(Qt.WA_DeleteOnClose)
    d.setWindowModality(Qt.NonModal)
    d.show()


def preview_fallback(parent, result):
    d = Prompt(
        parent,
        "暂时无法预览 PDF",
        "已生成临时 Word 文档。可直接打开查看，正式输出文件未更改。",
        result.get("pdf_warning", ""),
    )
    d.add("关闭", 0)
    d.add("打开文档", 1, True)
    d.accepted.connect(lambda: parent.open_document(result["outfile"]))
    d.setAttribute(Qt.WA_DeleteOnClose)
    d.show()


def option_switch(check, parent):
    from .shell import toggle

    check.setParent(parent)
    check.hide()
    sw = toggle(check)
    sw.source_check = check
    return sw
