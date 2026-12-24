"""Project controls, preflight reports and export history."""

import csv
import math
import os
from pathlib import Path

from PyQt5.QtCore import QSettings, QUrl, Qt
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QVBoxLayout,
    QProgressBar,
    QTableWidget,
    QTableWidgetItem,
    QAbstractItemView,
)
from qfluentwidgets import PushButton, CaptionLabel
from src.core.project import load_project, save_project, NUMBERS, FLAGS


from src.ui.prompts import Messages as QMessageBox


class Workspace:
    def setup_workspace(self):
        from src.utils.paths import portable, data_root

        self.settings = (
            QSettings(str(data_root() / "preferences.ini"), QSettings.IniFormat)
            if portable()
            else QSettings("CCD", "Workspace")
        )
        self.recent = self.settings.value("recent", [], type=list)
        self.history = self.settings.value("history", [], type=list)
        self.project_path = ""
        from src.services.preview import PreviewStore

        self.preview_store = PreviewStore()
        self.preview_full = False
        self.estimate = CaptionLabel()
        self.estimate.setWordWrap(True)
        self.progress = QProgressBar()
        self.progress.setFixedHeight(8)
        self.progress.setTextVisible(False)
        self.progress.setStyleSheet(
            "QProgressBar{border:0;background:#cbd5df;border-radius:4px} QProgressBar::chunk{background:#12988a;border-radius:4px}"
        )
        self.cancel_btn = PushButton("取消任务")
        self.cancel_btn.clicked.connect(self.cancel)
        self.cancel_btn.hide()
        self.progress.hide()
        self.indirs_edit.textChanged.connect(self.reset_scope)
        for edit in (self.exts_edit, self.excludes_edit):
            edit.textChanged.connect(self.scope_changed)
        self.comment_chars_edit.textChanged.connect(self.invalidate)
        for check in (self.skip_blank_check, self.skip_comment_check):
            check.toggled.connect(self.invalidate)
        self.encoding_combo.currentTextChanged.connect(self.invalidate)
        for name in NUMBERS:
            getattr(self, name + "_spin").valueChanged.connect(self.refresh_estimate)
        self.theme_combo.setCurrentText(self.settings.value("theme", "系统自适应"))

        self.refresh_estimate()

    def scope_changed(self):
        self.available_files = []
        self.last_scan_count = 0
        if not self.file_selection_explicit:
            self.selected_files = []
        self.invalidate()

    def reset_scope(self):
        if not getattr(self, "applying", False):
            self.options.locked = []
        if hasattr(self, "watcher"):
            self.watch([])
        self.file_selection_explicit = False
        self.selected_files = []
        self.available_files = []
        self.last_scan_count = 0
        self.invalidate()

    def invalidate(self):
        self.last_stats = None
        self._update_summary()
        self.refresh_estimate()

    def remember(self, path):
        self.recent = [path] + [p for p in self.recent if p != path][:9]
        self.settings.setValue("recent", self.recent)
        from time import time

        opened = self.settings.value("opened", {})
        if not isinstance(opened, dict):
            opened = {}
        opened[path] = time()
        retained = set(self.recent + self.settings.value("pins", [], type=list))
        self.settings.setValue("opened", {key: val for key, val in opened.items() if key in retained})
        self.project_path = path
        self.saved_config = self.build_config()
        self.setWindowTitle("CCD  ·  " + Path(path).name)
        self.project_label.setText(Path(path).name)
        self.update_dirty()

    def save_config(self, choose=False):
        path = self.project_path
        if choose or not path:
            path = QFileDialog.getSaveFileName(
                self,
                "保存项目",
                path
                or (
                    (self.project_label.text() if self.project_label.text() != "未命名项目" else "project")
                    + ".ccd.json"
                ),
                "CCD (*.ccd.json);;CCD 关联项目 (*.ccd)",
            )[0]
        if not path:
            return False
        if not path.lower().endswith((".json", ".ccd")):
            path += ".ccd.json"
        try:
            c = self.build_config()
            if not c["indirs"] or not c["exts"]:
                raise ValueError("请先添加源码目录和后缀")
            from src.services.projects import backup
            from src.core.validation.config import Project

            Project.parse(c, "edit", check_paths=False)
            backup(path)
            save_project(path, c)
            self.remember(path)
            self._notify("success", "已保存项目", path)
            return True
        except Exception as exc:
            self._notify("error", "保存失败", str(exc))
            return False

    def can_leave(self):
        if self.build_config() == self.saved_config:
            return True
        choice = QMessageBox.question(
            self,
            "项目尚未保存",
            "是否保存当前配置？",
            QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel,
            QMessageBox.Save,
        )
        return choice == QMessageBox.Discard or (choice == QMessageBox.Save and self.save_config())

    def apply_config(self, c):
        self.applying = True
        try:
            from src.core.studio import Options

            self.reset_scope()
            for name in ("indirs", "excludes"):
                getattr(self, name + "_edit").setPlainText("\n".join(c[name]))
            for name in ("exts", "comment_chars"):
                getattr(self, name + "_edit").setText(", ".join(c[name]))
            for name in ("title", "outfile", "template"):
                getattr(self, name + "_edit").setText(
                    c["template_path" if name == "template" else name] or ""
                )
            for name in NUMBERS:
                spin = getattr(self, name + "_spin")
                # A project created with the CLI may use a wider numerical range.
                spin.setRange(min(spin.minimum(), c[name]), max(spin.maximum(), c[name]))
                spin.setValue(c[name])
            for name, widget in zip(
                FLAGS,
                (self.pages_60_check, self.export_pdf_check, self.skip_blank_check, self.skip_comment_check),
            ):
                widget.setChecked(c[name])
            for widget, value in [
                (self.encoding_combo, "自动" if c["encoding"] == "auto" else c["encoding"]),
                (self.font_name_edit, c["font_name"]),
                (self.header_font_combo, c["header_font"]),
                (self.page_loc_combo, c["page_number_position"]),
                (self.title_align_combo, c["header_title_align"]),
                (self.page_align_combo, c["page_number_align"]),
            ]:
                if value not in [widget.itemText(i) for i in range(widget.count())]:
                    widget.addItem(value)
                widget.setCurrentText(value)
            fmt = c["page_number_format"]
            self.page_number_combo.setCurrentText(
                fmt
                if fmt in [self.page_number_combo.itemText(i) for i in range(self.page_number_combo.count())]
                else "自定义..."
            )
            self.custom_page_number_edit.setText(fmt)
            self.options = Options(**c.get("options", {}))
            self.file_selection_explicit = c["selected_files"] is not None
            self.selected_files = list(c["selected_files"] or [])
        finally:
            self.applying = False
        self.invalidate()

    def open_config(self, path=""):
        if not path:
            path = QFileDialog.getOpenFileName(self, "打开项目", "", "CCD (*.ccd *.json)")[0]
        if not path or not self.can_leave():
            return
        try:
            c = self.initial_config if path == "new" else load_project(path)
            self.apply_config(c)
            if path == str(self.draft):
                self.project_path = ""
                self.saved_config = self.initial_config
                self.setWindowTitle("CCD  ·  恢复的项目")
            elif path == "new":
                self.project_path = ""
                self.saved_config = self.build_config()
                self.setWindowTitle("CCD  ·  新项目")
            else:
                self.remember(path)
            self.invalidate()
            self.tab_switch(0)
            self.project_label.setText(Path(self.project_path).name or "未命名项目")
            self.previous_preview = None
            self.last_digests = None
            self.close_preview()
            self.preview_store.clear()
            self.preview_state.setText("版式示意")
            self.watch(self.selected_files)
            self.reset_history()
            return True
        except Exception as exc:
            self._notify("error", "项目读取失败", str(exc))

    def show_list(self, recent):
        from .prompts import Panel, header, search_list
        from PyQt5.QtWidgets import QListWidget, QPushButton

        items = self.recent if recent else self.history
        dialog = Panel(self)
        dialog.resize(680, 480)
        title = "最近项目" if recent else "生成记录"
        dialog.setWindowTitle(title)
        layout = QVBoxLayout(dialog)
        header(
            layout,
            title,
            "双击条目即可打开。" if items else "保存项目或生成文档后，记录会显示在这里。",
            "HISTORY",
        )
        view = QListWidget()
        search_list(layout, view, "搜索名称或路径")
        view.addItems(items)
        for i, entry in enumerate(items):
            view.item(i).setToolTip(entry)
        view.setTextElideMode(Qt.ElideMiddle)
        layout.addWidget(view)
        row = QHBoxLayout()
        row.addStretch()
        cancel = QPushButton("关闭")
        cancel.clicked.connect(dialog.reject)
        row.addWidget(cancel)
        open_btn = QPushButton("打开项目" if recent else "打开文档")
        open_btn.setEnabled(bool(items))
        open_btn.setObjectName("primary")
        open_btn.clicked.connect(dialog.accept)
        row.addWidget(open_btn)
        layout.addLayout(row)
        view.itemDoubleClicked.connect(lambda *_: dialog.accept())
        view.setCurrentRow(0)
        if dialog.exec_() and view.currentItem() and not view.currentItem().isHidden():
            item = view.currentItem().text()
            if recent:
                self.open_config(item)
            else:
                self.open_document(item.split("  |  ", 1)[1])

    def open_document(self, path):
        if not os.path.isfile(path) or not QDesktopServices.openUrl(
            QUrl.fromLocalFile(os.path.abspath(path))
        ):
            self._notify("warning", "无法打开文件", path)

    def batch(self):
        paths = QFileDialog.getOpenFileNames(self, "选择要依次生成的项目", "", "CCD (*.ccd *.json)")[0]
        if not paths:
            return
        try:
            configs = [load_project(p) for p in paths]
            targets = set()
            for c in configs:
                valid, error = self._validate_inputs(c, "generate")
                if not valid:
                    raise ValueError(error)
                key = os.path.realpath(c["outfile"]).casefold()
                if key in targets:
                    raise ValueError("多个项目输出路径相同：" + c["outfile"])
                targets.add(key)
            if targets.intersection(
                os.path.realpath(c["template_path"]).casefold() for c in configs if c["template_path"]
            ):
                raise ValueError("输出文件与项目模板冲突")
            details = "\n".join(
                ("【脱敏】" if c["options"]["redact"] else "")
                + c["outfile"]
                + (" + PDF" if c["export_pdf"] else "")
                for c in configs
            )
            if (
                QMessageBox.question(
                    self,
                    "批量生成",
                    "将依次写入以下路径，已有同名输出会被替换。继续吗？\n" + details,
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                == QMessageBox.Yes
            ):
                self.launch_task(configs, "batch")
        except Exception as exc:
            self._notify("error", "无法批量生成", str(exc))

    def fit(self, rows):
        height = 29.7 - self.top_margin_spin.value() - self.bottom_margin_spin.value()
        spacing = math.floor(height * 72 / 2.54 / rows * 10) / 10
        if spacing < self.font_size_spin.value():
            self._notify("warning", "行距不足", "请减小字号或上下页边距")
            return
        self.space_before_spin.setValue(0)
        self.space_after_spin.setValue(0)
        self.line_spacing_spin.setValue(spacing)

    def refresh_estimate(self):
        c = self.build_config()
        height = (29.7 - c["top_margin"] - c["bottom_margin"]) * 72 / 2.54
        rows = max(1, int(height / max(0.1, c["line_spacing"] + c["space_before"] + c["space_after"])))
        pages = math.ceil((self.last_stats or {}).get("total_lines", 0) / rows)
        self.estimate.setText(f"约 {rows} 行/页" + (f"  ·  约 {pages:,} 页" if pages else ""))
        self.estimate.setToolTip("根据 A4 可用高度估算，未计入折行和模板差异。以实际分页为准。")

    def cancel(self):
        self.worker.requestInterruption()
        self.cancel_btn.setEnabled(False)
        self.status_label.setText("正在等待当前步骤结束…")

    def inspect_doc(self):
        config = self.build_config()
        if not os.path.isfile(config["outfile"]):
            self._notify("warning", "暂无输出文档", "请先生成 DOCX 或选择已有文档")
            return
        self.launch_task(config, "inspect", dict(minimum=self.settings.value("minimum", 0, type=int)))

    def show_report(self, rows, pages=False):
        from .prompts import Panel, header

        dialog = Panel(self)
        dialog.resize(980, 540)
        dialog.setWindowTitle("Word 分页检查" if pages else "源码检查 · 本地分析")
        layout = QVBoxLayout(dialog)
        if pages:
            header(
                layout,
                f"分页检查   ·   {len(rows)} 页",
                f"{sum(bool(r[-1]) for r in rows)} 页需要复核。表格或图片可能影响行数。",
                "DOCUMENT",
            )
        else:
            header(
                layout,
                f"源码检查   ·   {len(rows)} 个文件",
                f"{sum(bool(r[-1]) for r in rows)} 个文件需要复核。敏感信息仅提示位置，未修改源码。",
                "CHECKBOX",
            )
        labels = (
            ["页序", "正文行数", "正文字符", "检查提示"]
            if pages
            else ["文件", "原始行", "代码", "注释", "空行", "输出行", "检查提示"]
        )
        table = QTableWidget(len(rows), len(labels))
        table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        table.setHorizontalHeaderLabels(labels)
        table.verticalHeader().hide()
        table.setAlternatingRowColors(True)
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        for i, row in enumerate(rows):
            for j, value in enumerate(row):
                item = QTableWidgetItem()
                item.setData(Qt.DisplayRole, value)
                item.setToolTip(str(value))
                table.setItem(i, j, item)
        table.setSortingEnabled(True)
        table.setColumnWidth(0, 94 if pages else 320)
        table.setTextElideMode(Qt.ElideMiddle)
        for j in range(1, len(labels) - 1):
            table.setColumnWidth(j, 70)
        table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(table)
        export = PushButton("导出 CSV")

        def write():
            name = QFileDialog.getSaveFileName(dialog, "导出检查报告", "CCD-report.csv", "CSV (*.csv)")[0]
            if name:
                try:
                    with open(name, "w", encoding="utf-8-sig", newline="") as f:
                        writer = csv.writer(f)
                        writer.writerow(labels)
                        writer.writerows(rows)
                except OSError as exc:
                    QMessageBox.warning(dialog, "导出失败", str(exc))

        export.clicked.connect(write)
        bar = QHBoxLayout()
        from PyQt5.QtWidgets import QCheckBox, QPushButton

        only = QCheckBox("仅查看需复核项")

        def filter_rows():
            for row in range(table.rowCount()):
                table.setRowHidden(row, only.isChecked() and not table.item(row, len(labels) - 1).text())

        only.toggled.connect(filter_rows)
        table.horizontalHeader().sortIndicatorChanged.connect(lambda *_: filter_rows())
        bar.addWidget(only)
        bar.addStretch()
        bar.addWidget(export)
        close = QPushButton("完成")
        close.setObjectName("primary")
        close.clicked.connect(dialog.accept)
        bar.addWidget(close)
        layout.addLayout(bar)
        dialog.exec_()
