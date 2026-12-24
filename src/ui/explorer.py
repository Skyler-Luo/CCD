"""Single source manager for selection, ordering, inspection and per-file rules."""

from copy import deepcopy
from pathlib import Path
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtWidgets import (
    QVBoxLayout,
    QLabel,
    QLineEdit,
    QCheckBox,
    QComboBox,
    QTreeWidget,
    QTreeWidgetItem,
    QListWidget,
    QListWidgetItem,
    QAbstractItemView,
    QTabWidget,
    QSplitter,
    QSpinBox,
    QWidget,
    QShortcut,
    QToolButton,
    QMenu,
)
from PyQt5.QtGui import QKeySequence
from .components.controls import action, horizontal, flex_columns
from .components.diff import DiffView
from .components.jobs import submit
from .prompts import Panel, header, Messages
from src.services.cache import read_source
from src.services.recommend import classify, select_whole, refine
from src.core.validation.config import norm


class Explorer(Panel):
    def __init__(self, parent, entries, errors=None, similar=None):
        super().__init__(parent)
        self.setWindowTitle("源码管理")
        self.resize(1250, 785)
        self.config = parent.build_config()
        self.entries = entries
        self.errors = errors or {}
        self.similar = similar or {}
        self.manual = parent.file_selection_explicit
        self.rules = deepcopy(self.config["options"]["file_rules"])
        locked = {norm(p) for p in self.config["options"]["locked"]}
        self.locked = {p for p in entries if norm(p) in locked}
        paths = {norm(p): p for p in entries}
        previous = [paths[norm(p)] for p in parent.selected_files if norm(p) in paths]
        self.order = list(dict.fromkeys(previous + list(entries)))
        selected = set(previous if parent.file_selection_explicit else entries) | self.locked
        self.items, self.rank = {}, {}
        self.history, self.future = [], []
        self.path = self.record = None
        layout = QVBoxLayout(self)
        header(
            layout, "源码管理", "按目录勾选文件，在输出顺序中拖动排序。原始源码列显示未脱敏内容。", "FOLDER"
        )
        row = horizontal(layout)
        self.query = QLineEdit()
        self.query.setPlaceholderText("搜索文件、路径或源码")
        row.addWidget(self.query, 1)
        self.types = QComboBox()
        self.types.addItems(["全部类型"] + sorted({Path(p).suffix.lower() for p in entries}))
        row.addWidget(self.types)
        self.regex = QCheckBox("正则")
        self.content = QCheckBox("搜索正文")
        row.addWidget(self.regex)
        row.addWidget(self.content)
        action(row, "查找", self.search)
        action(row, "下一处", self.next_match)
        self.query.returnPressed.connect(self.search)
        self.types.currentIndexChanged.connect(self.search)
        QShortcut(QKeySequence("Ctrl+F"), self, activated=self.query.setFocus)
        self.split = QSplitter()
        layout.addWidget(self.split, 1)
        self.tabs = QTabWidget()
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["路径", "输出行", "建议"])
        flex_columns(self.tree, None, 64, 94)
        self.tree.setAlternatingRowColors(True)
        self.tabs.addTab(self.tree, "源码目录")
        self.chosen = QListWidget()
        self.chosen.setDragDropMode(QAbstractItemView.InternalMove)
        self.chosen.setDefaultDropAction(Qt.MoveAction)
        self.tabs.addTab(self.chosen, "输出顺序")
        self.split.addWidget(self.tabs)
        self.tabs.setMinimumWidth(290)
        pane = QWidget()
        pane.setObjectName("formPage")
        column = QVBoxLayout(pane)
        tools = horizontal(column)
        self.mode = QComboBox()
        self.mode.addItems(["差异对比", "原始源码", "过滤结果", "脱敏对比"])
        tools.addWidget(self.mode)
        self.lock = QCheckBox("锁定")
        self.lock.setToolTip("锁定后会始终包含此文件")
        self.lock.toggled.connect(self.change_lock)
        tools.addWidget(self.lock)
        self.rule_menu = QToolButton()
        self.rule_menu.setText("单文件规则")
        self.rule_menu.setPopupMode(QToolButton.InstantPopup)
        menu = QMenu(self.rule_menu)
        for name, k, v in [
            ("保留注释", "skip_comment_lines", False),
            ("过滤注释", "skip_comment_lines", True),
            ("保留空行", "skip_blank_lines", False),
            ("过滤空行", "skip_blank_lines", True),
        ]:
            menu.addAction(name, lambda checked=False, key=k, val=v: self.rule(key, val))
        encoding = menu.addMenu("文件编码")
        for name in ["auto", "utf-8", "gbk", "gb18030", "utf-16", "utf-32"]:
            encoding.addAction(name, lambda checked=False, v=name: self.rule("encoding", v))
        menu.addAction("恢复所选原始行", self.restore_lines)
        menu.addAction("跟随全局规则", lambda: self.rule("", None))
        self.rule_menu.setMenu(menu)
        tools.addWidget(self.rule_menu)
        tools.addStretch()
        self.diff = DiffView()
        column.addWidget(self.diff, 1)
        self.detail = QLabel("选择文件查看过滤效果")
        self.detail.setWordWrap(True)
        self.detail.setObjectName("dialogHint")
        column.addWidget(self.detail)
        self.split.addWidget(pane)
        self.split.setSizes([420, 740])
        self.split.splitterMoved.connect(self.adapt_tree)
        self.split.setChildrenCollapsible(False)
        self.mode.currentIndexChanged.connect(self.render)
        folders = {}
        seen = set()
        for file, (count, digest) in entries.items():
            path = Path(file)
            base, reason, self.rank[file] = classify(
                file, self.config["indirs"], digest, count, seen, file in self.similar
            )
            top = self.tree
            for folder in reversed([d for d in path.parents if d == base or d.is_relative_to(base)]):
                if folder not in folders:
                    node = QTreeWidgetItem(top, [folder.name or str(folder), "0"])
                    node.setFlags(node.flags() | Qt.ItemIsAutoTristate | Qt.ItemIsUserCheckable)
                    node.setToolTip(0, str(folder))
                    folders[folder] = node
                top = folders[folder]
                top.setText(1, str(int(top.text(1)) + count))
            item = QTreeWidgetItem(
                top, [path.name, str(count), "读取失败" if file in self.errors else reason]
            )
            item.setCheckState(0, Qt.Checked if file in selected else Qt.Unchecked)
            item.setData(0, Qt.UserRole, file)
            item.setToolTip(0, f"{file}\n{count:,} 行")
            hint = reason + (" · " + self.similar[file] if reason == "高度相似" else "")
            item.setToolTip(2, self.errors.get(file, hint))
            self.items[file] = item
        self.tree.expandToDepth(0)
        self.tree.currentItemChanged.connect(self.current_file)
        self.chosen.currentItemChanged.connect(self.current_file)
        self.chosen.model().rowsMoved.connect(self.reordered)
        self.selection_timer = QTimer(self)
        self.selection_timer.setSingleShot(True)
        self.selection_timer.timeout.connect(self.changed)
        self.tree.itemChanged.connect(lambda *_: self.selection_timer.start(0))
        row = horizontal(layout)
        for title, mode in [("选中可见", 1), ("清空可见", 0), ("反选", 2)]:
            action(row, title, lambda n=mode: self.toggle(n))
        action(row, "撤销", lambda: self.step(self.history, self.future)).setShortcut("Ctrl+Z")
        action(row, "重做", lambda: self.step(self.future, self.history)).setShortcut("Ctrl+Y")
        row.addStretch()
        self.sort = QComboBox()
        self.sort.addItems(
            ["当前顺序", "路径排序", "文件名排序", "行数降序", "行数升序", "大小降序", "大小升序", "核心优先"]
        )
        self.sort.currentIndexChanged.connect(self.sort_items)
        row.addWidget(self.sort)
        for title, direction in [("置顶", -2), ("上移", -1), ("下移", 1), ("置底", 2)]:
            action(row, title, lambda n=direction: self.move_item(n))
        row = horizontal(layout)
        row.addWidget(QLabel("目标页数"))
        self.pages = QSpinBox()
        self.pages.setRange(0, 99999)
        self.pages.setSpecialValueText("全部")
        self.pages.setValue(parent.settings.value("target", 60, type=int))
        row.addWidget(self.pages)
        self.policy = QComboBox()
        self.policy.addItems(["入口与核心优先", "按行数降序", "目录顺序", "当前输出顺序"])
        row.addWidget(self.policy)
        self.ignore = QCheckBox("跳过建议排除项")
        self.ignore.setChecked(True)
        self.policy.currentIndexChanged.connect(lambda idx: self.ignore.setEnabled(idx != 3))
        row.addWidget(self.ignore)
        action(row, "推荐选取", self.recommend)
        self.fit_button = action(row, "Word 实测选取", self.exact)
        row.addStretch()
        row = horizontal(layout)
        self.info = QLabel()
        self.info.setObjectName("dialogHint")
        row.addWidget(self.info, 1)
        action(row, "取消", self.reject)
        action(row, "应用选择", self.accept, True)
        self.matches = []
        self.current = self.snapshot()
        self.changed()
        if self.order:
            self.tree.setCurrentItem(self.items[self.order[0]])
        self.query.setFocus()
        self.tabs.setCurrentIndex(0)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "split"):
            self.adapt_tree()

    def adapt_tree(self, *_):
        self.tree.setColumnHidden(1, self.tabs.width() < 362)

    def config_copy(self):
        return dict(
            self.config,
            options=dict(self.config["options"], file_rules=deepcopy(self.rules), locked=list(self.locked)),
        )

    def snapshot(self):
        return tuple(p for p in self.order if p in self.locked or self.items[p].checkState(0) == Qt.Checked)

    def changed(self):
        self.selection_timer.stop()
        self.tree.blockSignals(True)
        for p in self.locked:
            self.items[p].setCheckState(0, Qt.Checked)
        self.tree.blockSignals(False)
        current = self.snapshot()
        if current != self.current:
            self.history = (self.history + [self.current])[-40:]
            self.future.clear()
            self.current = current
        total = sum(self.entries[p][0] for p in current)
        pages = -(-total // self.estimated_rows())
        self.info.setText(
            f"选中 {len(current)} / {len(self.items)} 个文件   ·   {total:,} 行   ·   约 {pages:,} 页   ·   锁定 {len(self.locked)} 个"
        )
        self.info.setToolTip("按 A4 估算，不计折行、分隔和模板差异。实际页数可使用 Word 实测选取。")
        self.chosen.blockSignals(True)
        self.chosen.clear()
        for i, p in enumerate(current, 1):
            item = QListWidgetItem(f"{i:03}   " + Path(p).name)
            item.setData(Qt.UserRole, p)
            item.setToolTip(p)
            self.chosen.addItem(item)
            if p == self.path:
                self.chosen.setCurrentItem(item)
        self.chosen.blockSignals(False)

    def apply(self, paths):
        paths = list(paths)
        self.order = list(dict.fromkeys(paths + self.order))
        active = set(paths) | self.locked
        self.tree.blockSignals(True)
        for p, item in self.items.items():
            item.setCheckState(0, Qt.Checked if p in active else Qt.Unchecked)
        self.tree.blockSignals(False)
        self.changed()

    def step(self, source, target):
        if source:
            target.append(self.current)
            self.current = source.pop()
            self.apply(self.current)

    def toggle(self, mode):
        self.apply(
            p
            for p in self.order
            if (
                self.items[p].checkState(0) == Qt.Checked
                if self.items[p].isHidden()
                else self.items[p].checkState(0) != Qt.Checked
                if mode == 2
                else mode
            )
        )

    def current_file(self, item, *_):
        if not item:
            return
        path = item.data(0, Qt.UserRole) if isinstance(item, QTreeWidgetItem) else item.data(Qt.UserRole)
        if path:
            self.show_file(path)

    def show_file(self, path):
        self.path = path
        self.record = None
        self.lock.blockSignals(True)
        self.lock.setChecked(path in self.locked)
        self.lock.blockSignals(False)
        self.detail.setText("正在读取 " + Path(path).name)
        self.diff.hide()
        config = self.config_copy()

        def ready(record):
            self.record = record
            self.errors.pop(path, None)
            self.diff.show()
            old = self.entries[path][0]
            self.entries[path] = len(record.lines), record.digest
            row = self.items[path]
            if old != len(record.lines):
                row.setText(1, str(len(record.lines)))
                row.setToolTip(0, f"{path}\n{len(record.lines):,} 行")
                root = row.parent()
                while root:
                    root.setText(1, str(int(root.text(1)) + len(record.lines) - old))
                    root = root.parent()
            self.render()
            self.jump_to_match()

        def failed(error):
            self.errors[path] = error
            self.detail.setText(error)

        submit(self, "file", lambda stop: read_source(path, config), ready, failed)

    def render(self, *_):
        if self.record:
            self.diff.display(self.record, self.mode.currentIndex(), path=self.path)
            self.detail.setText(
                f"{Path(self.path).name}   ·   {self.record.encoding}   ·   {self.record.size:,} B   ·   {len(self.record.lines)} 行"
                + ("   ·   独立规则" if norm(self.path) in self.rules else "")
            )
            self.detail.setToolTip(self.path)

    def change_lock(self, checked):
        if self.path:
            (self.locked.add if checked else self.locked.discard)(self.path)
            self.changed()

    def rule(self, key, value):
        if not self.path:
            return
        path = norm(self.path)
        if key:
            self.rules.setdefault(path, {})[key] = value
        else:
            self.rules.pop(path, None)
        self.show_file(self.path)

    def restore_lines(self):
        if not self.record:
            return
        lines = self.diff.selection()
        if not lines:
            self.detail.setText("请先点选差异视图中的源码行")
            return
        rule = self.rules.setdefault(norm(self.path), {})
        rule["restore_digest"] = self.record.digest
        self.rule("restore", sorted(set(rule.get("restore", [])) | lines))

    def manual_order(self, paths):
        if not self.manual:
            return paths
        chosen = set(paths)
        return [p for p in self.order if p in chosen]

    def reordered(self, *_):
        self.manual = True
        order = [self.chosen.item(i).data(Qt.UserRole) for i in range(self.chosen.count())]
        QTimer.singleShot(0, lambda: self.apply(order))

    def move_item(self, step):
        paths = list(self.snapshot())
        if self.path not in paths:
            return
        i = paths.index(self.path)
        j = max(0, min(len(paths) - 1, i + step)) if abs(step) == 1 else 0 if step < 0 else len(paths) - 1
        self.manual = True
        paths.insert(j, paths.pop(i))
        self.apply(paths)
        self.tabs.setCurrentIndex(1)

    def sort_items(self, i):
        if not i:
            return
        keys = [
            None,
            str.casefold,
            lambda p: Path(p).name.casefold(),
            lambda p: -self.entries[p][0],
            lambda p: self.entries[p][0],
            lambda p: -Path(p).stat().st_size,
            lambda p: Path(p).stat().st_size,
            self.rank.get,
        ]
        try:
            self.manual = True
            self.apply(sorted(self.snapshot(), key=keys[i]))
            self.tabs.setCurrentIndex(1)
        except OSError as exc:
            Messages.warning(self, "排序失败", str(exc))

    def search(self, *_):
        import regex

        query = self.query.text()
        ext = self.types.currentText() if self.types.currentIndex() else ""
        body = self.content.isChecked()
        term = query if self.regex.isChecked() else regex.escape(query)
        config, paths = self.config_copy(), list(self.items)
        skipped = []

        def find(stop):
            pat = regex.compile(term, regex.I)
            results = []
            for p in paths:
                if stop():
                    raise InterruptedError()
                if not p.lower().endswith(ext):
                    continue
                if not query or not body:
                    if not query or pat.search(p, timeout=0.25):
                        results.append((p, 0))
                else:
                    try:
                        text = read_source(p, config).text
                    except (OSError, ValueError):
                        skipped.append(p)
                        continue
                    offset, line = 0, 1
                    for hit in pat.finditer(text, timeout=0.35):
                        if stop():
                            raise InterruptedError()
                        line += text.count("\n", offset, hit.start())
                        offset = hit.start()
                        if not results or results[-1] != (p, line):
                            results.append((p, line))
            return results

        def show(found):
            self.matches = found
            self.match_index = -1
            active = {p for p, _ in found}
            for p, item in self.items.items():
                item.setHidden(p not in active)

            def hide(parent):
                for i in range(parent.childCount()):
                    child = parent.child(i)
                    if child.childCount():
                        hide(child)
                        child.setHidden(all(child.child(j).isHidden() for j in range(child.childCount())))

            hide(self.tree.invisibleRootItem())
            self.tree.expandAll()
            self.tabs.setCurrentIndex(0)
            self.info.setText(
                f"找到 {len(active)} 个文件 · {len(found)} 处匹配"
                + (f" · 跳过 {len(skipped)} 个不可读文件" if skipped else "")
            )
            if found:
                self.next_match()

        submit(self, "search", find, show)

    def next_match(self):
        if not self.matches:
            return
        self.match_index = (self.match_index + 1) % len(self.matches)
        path, line = self.matches[self.match_index]
        self.tree.setCurrentItem(self.items[path])
        if line:
            self.mode.setCurrentIndex(0)
            self.jump = (path, line)
            self.jump_to_match()

    def jump_to_match(self):
        if self.record and getattr(self, "jump", None) and self.path == self.jump[0]:
            self.diff.selectRow(self.jump[1] - 1)
            self.jump = None

    def candidates(self):
        if self.policy.currentIndex() == 3:
            return list(self.snapshot())
        keys = [self.rank.get, lambda p: -self.entries[p][0], str.casefold]
        return [
            p
            for p in sorted(self.items, key=keys[self.policy.currentIndex()])
            if p in self.locked
            or (p not in self.errors and (not self.ignore.isChecked() or not self.rank[p][0]))
        ]

    def estimated_rows(self):
        c = self.config
        return max(
            1,
            int(
                (29.7 - c["top_margin"] - c["bottom_margin"])
                * 72
                / 2.54
                / max(0.1, c["space_before"] + c["space_after"] + c["line_spacing"])
            ),
        )

    def recommend(self):
        chosen = select_whole(
            self.candidates(), self.entries, self.locked, self.pages.value() * self.estimated_rows()
        )
        self.apply(self.manual_order(chosen))
        self.tabs.setCurrentIndex(1)

    def exact(self):
        if "fit" in getattr(self, "jobs", {}):
            self.jobs.pop("fit").stop.set()
            self.fit_button.setText("Word 实测选取")
            self.changed()
            return
        cfg, paths, target = self.config_copy(), self.manual_order(self.candidates()), self.pages.value()
        locked = set(self.locked)
        revision = (self.snapshot(), self.config_copy(), self.policy.currentIndex(), self.ignore.isChecked())
        self.fit_button.setText("取消试排")
        self.info.setText("正在根据 Word 实际分页试排完整文件…")

        def done(result):
            self.fit_button.setText("Word 实测选取")
            if (
                revision
                != (self.snapshot(), self.config_copy(), self.policy.currentIndex(), self.ignore.isChecked())
                or target != self.pages.value()
            ):
                self.info.setText("选择或配置已更改，请重新试排")
                return
            selected, pages = result
            if (
                Messages.question(
                    self,
                    "实测选取",
                    f"目标 {target} 页，实测 {pages} 页，包含 {len(selected)} 个完整文件。应用此顺序和选取范围？",
                )
                == Messages.Yes
            ):
                self.apply(selected)
                self.tabs.setCurrentIndex(1)
            else:
                self.changed()

        def failed(message):
            self.fit_button.setText("Word 实测选取")
            self.changed()
            Messages.warning(self, "无法试排", message)

        submit(
            self, "fit", lambda stop: refine(cfg, paths, locked, target, lambda *_: None, stop), done, failed
        )

    def accept(self):
        if "fit" in getattr(self, "jobs", {}):
            self.info.setText("请等待试排结束或取消试排")
            return
        invalid = [p for p in self.snapshot() if p in self.errors]
        if invalid:
            Messages.warning(self, "有文件无法读取", self.errors[invalid[0]])
            return
        super().accept()
