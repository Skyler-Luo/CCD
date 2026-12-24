"""Editor actions, undo/redo and project source watches."""

from copy import deepcopy
from pathlib import Path
import time
from PyQt5.QtCore import Qt, QTimer, QFileSystemWatcher
from PyQt5.QtGui import QKeySequence
from PyQt5.QtWidgets import (
    QApplication,
    QShortcut,
    QLineEdit,
    QTextEdit,
    QPlainTextEdit,
    QFileDialog,
    QListWidget,
    QVBoxLayout,
    QListWidgetItem,
)
from src.ui.prompts import Panel, header, Messages
from src.services.cache import cache
from src.core.studio import detect
from src.core.project import NUMBERS
from src.ui.components.jobs import submit


class Commands:
    def setup_actions(self):
        cache.resize(self.settings.value("cacheMB", 64, type=int))
        self.last_digests = None
        self.previous_preview = None
        self.preview_source_changed = False
        self.active_viewer = None
        self.preview_resume = 1
        self.watcher = QFileSystemWatcher(self)
        self.watcher.fileChanged.connect(self.mark_stale)
        self.watcher.directoryChanged.connect(self.mark_stale)
        self.changes = QTimer(self)
        self.changes.setSingleShot(True)
        self.changes.timeout.connect(self.record)
        self.time_display = QTimer(self)
        self.time_display.timeout.connect(self.show_time)
        self.undo_stack, self.redo_stack = [], []
        self.reset_history()
        self.shortcuts = []
        self.command_list = [
            ("新建项目", "Ctrl+N", lambda: self.open_config("new")),
            ("打开项目", "Ctrl+O", self.open_config),
            ("保存项目", "Ctrl+S", self.save_config),
            ("另存为", "Ctrl+Shift+S", lambda: self.save_config(True)),
            ("生成文档", "Ctrl+Return", lambda: self.start_worker("generate")),
            ("预览文档", "Ctrl+P", lambda: self.start_worker("preview")),
            ("全屏预览", "F11", self.full_preview),
            ("刷新并扫描源码", "F5", self.rescan),
            ("搜索源码", "Ctrl+F", self.open_file_select_dialog),
            ("侧栏展开或收起", "Ctrl+B", self.rail.toggle),
            ("设置中心", "Ctrl+,", self.preferences),
            ("撤销配置修改", "Ctrl+Z", lambda: self.move_history(False)),
            ("重做配置修改", "Ctrl+Y", lambda: self.move_history(True)),
            ("命令面板", "Ctrl+Shift+P", self.command_palette),
            ("项目首页", "", self.show_home),
            ("生成前检查", "", self.check_dialog),
            ("源码检查与统计", "", lambda: self.start_worker("count")),
            ("应用排版模板", "", lambda: self.options_dialog(2)),
            ("智能排版", "", self.fit_dialog),
            ("打开输出目录", "", self.open_output_dir),
            ("归档与材料中心", "", self.materials),
            ("切换主题", "", self.toggle_appearance),
            ("分页检查", "", self.inspect_doc),
            ("环境诊断", "", self.diagnostics),
            ("批量生成", "", self.batch),
            ("下载文件校验", "", self.verify_files),
            ("历史配置", "", self.project_versions),
            ("最近项目", "", lambda: self.show_list(True)),
            ("生成记录", "", lambda: self.show_list(False)),
        ]
        for _title, key, fn in self.command_list:
            if key:
                self.bind(key, fn)
        self.bind("Escape", self.cancel_if_running, True)
        for edit in (self.title_edit, self.custom_page_number_edit, self.template_edit, self.outfile_edit):
            edit.textChanged.connect(self.changed_config)
        for widget in (
            self.header_font_combo,
            self.font_name_edit,
            self.page_number_combo,
            self.title_align_combo,
            self.page_align_combo,
            self.page_loc_combo,
        ):
            widget.currentTextChanged.connect(self.changed_config)
        for name in NUMBERS:
            getattr(self, name + "_spin").valueChanged.connect(self.changed_config)
        self.export_pdf_check.toggled.connect(self.changed_config)

    def toggle_appearance(self):
        from qfluentwidgets import isDarkTheme

        self.theme_combo.setCurrentText("浅色模式" if isDarkTheme() else "深色模式")

    def bind(self, key, fn, busy=False):
        shortcut = QShortcut(QKeySequence(key), self)

        def invoke():
            if busy or not self.busy():
                self.guarded(fn)

        shortcut.activated.connect(invoke)
        self.shortcuts.append(shortcut)

    def busy(self):
        return bool(self.worker and (self.worker.isRunning() or getattr(self, "task_active", False)))

    def cancel_if_running(self):
        if self.busy() and self.cancel_btn.isEnabled():
            self.cancel()

    def command_palette(self):
        d = Panel(self)
        d.setWindowTitle("命令面板")
        d.resize(590, 480)
        layout = QVBoxLayout(d)
        search = QLineEdit()
        search.setPlaceholderText("输入命令名称或快捷键")
        layout.addWidget(search)
        view = QListWidget()
        layout.addWidget(view)

        def render():
            view.clear()
            for i, (title, key, _fn) in enumerate(self.command_list):
                if search.text().lower() in (title + key).lower() and title != "命令面板":
                    item = QListWidgetItem(title + ("      " + key if key else ""))
                    item.setData(Qt.UserRole, i)
                    view.addItem(item)
            view.setCurrentRow(0)

        search.textChanged.connect(render)
        view.itemActivated.connect(lambda *_: d.accept())
        search.returnPressed.connect(d.accept)
        for key, step in [("Up", -1), ("Down", 1)]:
            cut = QShortcut(QKeySequence(key), d)
            cut.activated.connect(
                lambda n=step: view.setCurrentRow(max(0, min(view.count() - 1, view.currentRow() + n)))
            )
        render()
        search.setFocus()
        if d.exec_() and view.currentItem():
            self.guarded(self.command_list[view.currentItem().data(Qt.UserRole)][2])

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "titleBar"):
            self.titleBar.resize(self.width(), 48)
        if hasattr(self, "welcome"):
            self.responsive()

    def responsive(self):
        small = self.width() < 1140 or self.height() < 705
        desired = self.compact or small
        if self.rail.small != desired:
            self.rail.toggle(False)
        short = self.height() < 580
        self.rail.l.setSpacing(2 if short else 4)
        for button, _ in self.rail.buttons:
            button.setFixedHeight(24 if short else 30 if self.height() < 650 else 34)
        for i in range(self.pages.count()):
            lay = self.pages.widget(i).widget().layout()
            pad = 12 if self.width() < 1050 else 26
            lay.setContentsMargins(pad, pad, pad, pad)
        columns = 1 if self.width() < 900 else 2
        if columns != self.margin_columns:
            grid = self.margin_grid
            self.margin_columns = columns
            for field in self.margin_fields:
                grid.removeWidget(field)
            grid.setColumnMinimumWidth(2, 50 if columns == 2 else 0)
            grid.setColumnStretch(3, 1 if columns == 2 else 0)
            for i, field in enumerate(self.margin_fields):
                grid.addWidget(field, i // (2 * columns), i % (2 * columns))
        self.inspector.layout().setSpacing(4 if short else 7 if self.height() < 630 else 12)
        self.inspector.layout().setContentsMargins(18, 10 if short else 18, 18, 10 if short else 18)
        self.paper.setMinimumHeight(155 if short else 245)
        self.inspector.setMinimumWidth(268 if small else 300)
        self.inspector.setMaximumWidth(max(268, self.width() - self.rail.width() - 536))

    def show_home(self):
        self.home_button.setChecked(True)
        for nav in self.navs:
            nav.setChecked(False)
        self.welcome.refresh()
        self.splitter.hide()
        self.welcome.show()

    def reset_history(self):
        self.undo_stack.clear()
        self.redo_stack.clear()
        self.snapshot = deepcopy(self.build_config())
        self.changes.stop()
        self.update_dirty()

    def changed_config(self, *_):
        if not hasattr(self, "changes") or getattr(self, "applying", False):
            return
        self.changes.start(350)
        self.update_dirty()
        if self.previous_preview and not self.preview_source_changed:
            old = self.previous_preview
            new = self.build_config()
            dirty = any(
                new.get(key) != value for key, value in old.items() if key not in ("outfile", "export_pdf")
            )
            self.preview_state.setText("预览已过期" if dirty else "预览已同步")
            if self.active_viewer:
                self.active_viewer.setWindowTitle(
                    ("待刷新  ·  " if dirty else "") + self.active_viewer.base_title
                )

    def update_dirty(self):
        self.dirty_label.setText("●" if self.build_config() != self.saved_config else "")

    def record(self):
        self.changes.stop()
        current = self.build_config()
        if current != self.snapshot:
            self.undo_stack = (self.undo_stack + [self.snapshot])[-50:]
            self.redo_stack.clear()
            self.snapshot = deepcopy(current)
        self.update_dirty()

    def move_history(self, redo):
        focus = QApplication.focusWidget()
        if isinstance(focus, (QLineEdit, QTextEdit, QPlainTextEdit)) and not focus.isReadOnly():
            editor = focus if isinstance(focus, QLineEdit) else focus.document()
            if editor.isRedoAvailable() if redo else editor.isUndoAvailable():
                (focus.redo if redo else focus.undo)()
                return
        self.record()
        source, dest = (self.redo_stack, self.undo_stack) if redo else (self.undo_stack, self.redo_stack)
        if source:
            dest.append(self.snapshot)
            self.snapshot = source.pop()
            self.apply_config(deepcopy(self.snapshot))
            self.invalidate()
            self.update_dirty()

    def add_files(self):
        paths = QFileDialog.getOpenFileNames(self, "添加源码文件", "", "所有文件 (*)")[0]
        if paths:
            self.import_paths(paths)

    def import_paths(self, paths):
        self.tab_switch(0)
        self._append_lines(self.indirs_edit, paths)
        self.detect_source_types(paths)

    def detect_source_types(self, paths):
        exts = [Path(p).suffix.lstrip(".") for p in paths if Path(p).is_file()]
        if not self.exts_edit.text().strip():
            exts += detect(paths)[1]
        if exts:
            self.exts_edit.setText(
                ", ".join(dict.fromkeys(self.build_config()["exts"] + [x for x in exts if x]))
            )

    def watch(self, files):
        old = self.watcher.files() + self.watcher.directories()
        if old:
            self.watcher.removePaths(old)
        paths = dict.fromkeys(
            self.build_config()["indirs"] + [str(Path(f).parent) for f in files] + list(files)
        )
        # Cap native handles. A content hash is checked before every real preview.
        if paths:
            self.watcher.addPaths(list(paths)[:1800])

    def mark_stale(self, path):
        c = self.build_config()
        if (
            c.get("outfile")
            and Path(c["outfile"]).name
            and path in (c["outfile"], str(Path(c["outfile"]).with_suffix(".pdf")))
        ):
            return
        self.paper.source = None
        self.paper.schedule()
        self.last_stats = None
        self.refresh_estimate()
        self.preview_source_changed = True
        self.preview_state.setText("源码有变化")
        if self.active_viewer:
            self.active_viewer.setWindowTitle("源码有变化  ·  " + self.active_viewer.base_title)
        self.status_label.setText("目录内容有变化，按 F5 刷新")
        self.metrics.setText("待刷新")

    def show_time(self):
        duration = int(time.monotonic() - self.started_at)
        value = self.progress.value()
        eta = int(duration * (100 - value) / value) if duration >= 3 and 5 < value < 80 else 0
        self.elapsed.setText(f"{duration} 秒" + (f" · 约余 {eta} 秒" if eta else ""))

    def close_preview(self, remember=False):
        viewer = getattr(self, "active_viewer", None)
        self.preview_resume = viewer.page.value() if viewer and remember else 1
        if viewer:
            viewer.close()

    def rescan(self):
        self.close_preview()
        cache.clear()
        self.preview_store.clear()
        self.previous_preview = None
        self.preview_state.setText("版式示意")
        self.start_worker("scan")

    def full_preview(self):
        self.preview_full = True
        self.start_worker("preview")
        if not self.busy():
            self.preview_full = False

    def project_versions(self):
        from src.services.projects import versions
        from src.core.project import load_project

        path = (
            self.welcome.path()
            if self.welcome.isVisible() and self.welcome.view.currentItem()
            else self.project_path
        )
        files = versions(path) if path else []
        if not files:
            Messages.information(self, "历史配置", "每次覆盖保存项目前会保留旧配置，最多保留 10 份。")
            return
        d = Panel(self)
        d.resize(480, 350)
        d.setWindowTitle("历史配置")
        lay = QVBoxLayout(d)
        header(lay, "历史配置", "双击以载入副本。保存前不会替换当前项目。", "HISTORY")
        view = QListWidget()
        view.addItems([p.stem for p in files])
        view.itemDoubleClicked.connect(lambda *_: d.accept())
        lay.addWidget(view)
        if d.exec_() and view.currentRow() >= 0 and self.can_leave():
            self.apply_config(load_project(files[view.currentRow()]))
            self.close_preview()
            self.preview_store.clear()
            self.last_digests = self.previous_preview = None
            self.preview_state.setText("版式示意")
            self.watch(self.selected_files)
            self.setWindowTitle("CCD  ·  历史副本")
            self.project_path = ""
            self.project_label.setText("历史副本")
            self.saved_config = self.initial_config
            self.tab_switch(0)
            self.reset_history()

    def verify_files(self):
        from src.services.integrity import verify_downloads

        path = QFileDialog.getOpenFileName(
            self, "选择与下载文件同目录的校验清单", "", "SHA256 (*.txt *.sha256)"
        )[0]
        if path:
            self.status_label.setText("正在校验本地文件")

            def done(rows):
                self.status_label.setText("下载文件校验完成")
                Messages.information(
                    self,
                    "SHA-256 校验",
                    "\n".join(
                        {True: "一致  ", False: "不一致  ", None: "未下载，跳过  "}[ok] + p for p, ok in rows
                    ),
                )

            submit(self, "verify", lambda stop: list(verify_downloads(path, stop)), done)
