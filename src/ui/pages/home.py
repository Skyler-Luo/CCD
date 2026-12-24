"""Project browser and saved layout presets."""

import json
from pathlib import Path
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QScrollArea,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QFileDialog,
    QHBoxLayout,
    QComboBox,
    QFrame,
)
from src.ui.shell import box, label, button
from src.ui.components.jobs import submit
from src.services.projects import recent_status
from src.core.project import load_project, save_project


class Home(QScrollArea):
    def __init__(self, window):
        super().__init__()
        self.w = window
        self.setFrameShape(QFrame.NoFrame)
        self.setWidgetResizable(True)
        main, layout = box(name="surface", gap=17, pad=32)
        self.setWidget(main)
        layout.addWidget(label("项目首页", "title"))
        layout.addWidget(label("打开现有项目，或从一个源码目录开始。", "sub"))
        row = QHBoxLayout()
        layout.addLayout(row)
        for text, fn, icon in [
            ("新建项目", lambda: window.open_config("new"), "ADD"),
            ("打开项目", window.open_config, "FOLDER"),
            ("导入源码", self.import_folder, "DOWNLOAD"),
            ("批量生成", window.batch, "LIBRARY"),
        ]:
            row.addWidget(button(text, fn, icon, "primary" if text == "新建项目" else "button"))
        pane, col = box(name="panel", gap=11, pad=18)
        layout.addWidget(pane, 1)
        head = QHBoxLayout()
        col.addLayout(head)
        head.addWidget(label("最近项目", "caption"))
        head.addStretch()
        self.query = QLineEdit()
        self.query.setPlaceholderText("搜索名称或路径")
        self.query.setClearButtonEnabled(True)
        self.query.textChanged.connect(self.refresh)
        head.addWidget(self.query)
        self.view = QListWidget()
        self.view.setTextElideMode(Qt.ElideMiddle)
        self.view.setMinimumHeight(145)
        self.view.setAlternatingRowColors(True)
        self.view.itemDoubleClicked.connect(lambda *_: self.open())
        col.addWidget(self.view, 1)
        self.empty = label("暂无最近项目   ·   导入源码或打开一个 .ccd.json 项目", "sub")
        self.empty.setAlignment(Qt.AlignCenter)
        self.empty.setMinimumHeight(110)
        col.addWidget(self.empty)
        self.controls = []
        row = QHBoxLayout()
        col.addLayout(row)
        for title, callback in [
            ("打开", self.open),
            ("固定 / 取消固定", self.pin),
            ("复制", self.duplicate),
            ("修复路径", self.relocate),
            ("历史版本", window.project_versions),
            ("移除记录", self.forget),
        ]:
            b = button(title, lambda fn=callback: window.guarded(fn), role="tool")
            row.addWidget(b)
            self.controls.append(b)
        row.addStretch()
        foot, fl = box(horizontal=True, name="panel", gap=12, pad=16)
        fl.addWidget(label("排版模板", "caption"))
        self.profiles = QComboBox()
        fl.addWidget(self.profiles, 1)
        fl.addWidget(button("应用到工作区", self.apply_preset))
        fl.addWidget(button("返回工作区", lambda: window.tab_switch(0)))
        layout.addWidget(foot)
        self.pinned = window.settings.value("pins", [], type=list)
        self.setObjectName("projectHome")

    def refresh(self, *_):
        from src.ui.studio import PRESETS

        self.view.clear()
        self.profiles.clear()
        self.profiles.addItems(list(PRESETS) + list(json.loads(self.w.settings.value("profiles", "{}"))))
        pending = {}
        for file in dict.fromkeys(self.pinned + self.w.recent):
            if self.query.text().casefold() not in file.casefold():
                continue
            path = Path(file)
            state = "固定    " if file in self.pinned else ""
            title = state + path.name.removesuffix(".ccd.json").removesuffix(".ccd")
            item = QListWidgetItem(title + "     ·     " + str(path.parent))
            item.setToolTip(file)
            item.setData(Qt.UserRole, file)
            self.view.addItem(item)
            pending[file] = (self.view.count() - 1, title)
        opened = self.w.settings.value("opened", {})
        if not isinstance(opened, dict):
            opened = {}
        changed = self.w.project_path if self.w.build_config() != self.w.saved_config else ""
        filenames = tuple(pending)

        def describe(stop):
            result = {}
            for filename in filenames:
                if stop():
                    raise InterruptedError()
                result[filename] = recent_status(filename, opened.get(filename))
            return result

        def ready(rows):
            for filename, (status, date) in rows.items():
                index, title = pending[filename]
                item = self.view.item(index)
                if not item or item.data(Qt.UserRole) != filename:
                    continue
                if filename == changed:
                    status = "有未保存修改"
                item.setText(
                    "     ·     ".join(x for x in [title, status, date, str(Path(filename).parent)] if x)
                )

        submit(self, "recent", describe, ready)
        self.empty.setText(
            "没有匹配的项目" if self.query.text() else "暂无最近项目   ·   导入源码或打开一个 .ccd.json 项目"
        )
        self.empty.setVisible(not self.view.count())
        self.view.setVisible(bool(self.view.count()))
        for b in self.controls:
            b.setVisible(bool(self.view.count()))
        self.view.setCurrentRow(0)

    def path(self):
        return self.view.currentItem().data(Qt.UserRole)

    def open(self):
        if not Path(self.path()).is_file():
            self.relocate()
        else:
            self.w.open_config(self.path())

    def pin(self):
        p = self.path()
        if p in self.pinned:
            self.pinned.remove(p)
        else:
            self.pinned.insert(0, p)
        self.store()

    def store(self):
        self.w.settings.setValue("pins", self.pinned)
        self.w.settings.setValue("recent", self.w.recent)
        self.refresh()

    def forget(self):
        p = self.path()
        self.pinned = [v for v in self.pinned if v != p]
        self.w.recent = [v for v in self.w.recent if v != p]
        self.store()

    def relocate(self):
        old = self.path()
        name = QFileDialog.getOpenFileName(
            self, "重新定位项目文件", str(Path(old).parent), "CCD (*.ccd *.ccd.json *.json)"
        )[0]
        if name:
            self.w.guarded(lambda: self.replace(old, name))

    def replace(self, old, name):
        load_project(name)
        self.w.recent = list(dict.fromkeys([name] + [p for p in self.w.recent if p != old]))
        self.pinned = list(dict.fromkeys(name if p == old else p for p in self.pinned))
        self.store()

    def duplicate(self):
        path = Path(self.path())
        c = load_project(path)
        dest = QFileDialog.getSaveFileName(
            self,
            "复制项目",
            str(path.with_name(path.name.removesuffix(".ccd.json").removesuffix(".ccd") + "-副本.ccd.json")),
            "CCD (*.ccd.json)",
        )[0]
        if not dest:
            return
        if not dest.endswith(".ccd.json"):
            dest += ".ccd.json"
        if Path(dest).exists():
            raise ValueError("请使用新的项目文件名")
        c["outfile"] = str(Path(dest).with_suffix("").with_suffix(".docx"))
        save_project(dest, c)
        self.w.recent = [dest] + self.w.recent[:9]
        self.store()

    def import_folder(self):
        path = QFileDialog.getExistingDirectory(self, "选择项目目录")
        if path and self.w.open_config("new"):
            self.w.indirs_edit.setPlainText(path)
            self.w.detect_source_types([path])

    def apply_preset(self):
        from src.ui.studio import PRESETS

        w, key = self.w, self.profiles.currentText()
        if key in PRESETS:
            font, size, pitch = PRESETS[key]
            w.font_name_edit.setCurrentText(font)
            w.font_size_spin.setValue(size)
            w.line_spacing_spin.setValue(pitch)
            w.space_before_spin.setValue(0)
            w.space_after_spin.setValue(0)
        else:
            w.apply_profile(json.loads(w.settings.value("profiles", "{}"))[key])
        w.tab_switch(2)
        w.invalidate()
