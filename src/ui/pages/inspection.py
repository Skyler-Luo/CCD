"""Interactive preflight and layout assistant."""

from PyQt5.QtGui import QFontDatabase, QColor
from PyQt5.QtWidgets import (
    QVBoxLayout,
    QLabel,
    QSpinBox,
    QDoubleSpinBox,
    QFormLayout,
    QTreeWidget,
    QTreeWidgetItem,
)
from src.ui.prompts import Panel, header
from src.ui.components.controls import action, horizontal


class Inspection:
    def check_dialog(self):
        if self.busy():
            return
        cfg = self.build_config()
        self.start_check(False, cfg)

    def start_check(self, inspect, cfg):
        self.launch_task(
            cfg,
            "preflight",
            dict(
                previous=self.last_digests,
                fonts=QFontDatabase().families(),
                inspect=inspect,
                target=self.settings.value("target", 60, type=int),
                minimum=self.settings.value("minimum", 0, type=int),
            ),
        )

    def show_checks(self, r):
        issues = r["issues"]
        errors = sum(row[0] == "错误" for row in issues)
        warnings = sum(row[0] == "警告" for row in issues)
        self.last_digests = r["digests"]
        self.last_stats = r.get("stats")
        self.refresh_estimate()
        self._update_summary()
        self.status_label.setText(f"生成前检查 · {errors} 个错误 · {warnings} 个警告")
        d = Panel(self)
        d.setWindowTitle("生成前检查")
        d.resize(900, 620)
        layout = QVBoxLayout(d)
        header(
            layout,
            "生成前检查",
            f"{errors} 个错误   ·   {warnings} 个警告   ·   双击项目可打开对应设置。",
            "CHECKBOX",
        )
        table = QTreeWidget()
        table.setRootIsDecorated(False)
        table.setHeaderLabels(["结果", "位置", "检查项"])
        table.setColumnWidth(0, 80)
        table.setColumnWidth(1, 115)
        table.setAlternatingRowColors(True)
        for level, area, tip in sorted(
            issues, key=lambda row: ["错误", "警告", "建议", "通过"].index(row[0])
        ):
            row = QTreeWidgetItem(table, [level, area, tip])
            row.setToolTip(2, tip)
            row.setForeground(
                0, QColor({"错误": "#ea6068", "警告": "#cf8b24", "通过": "#21a575", "建议": "#5286ea"}[level])
            )
        layout.addWidget(table, 1)
        row = horizontal(layout)
        action(row, "检查现有 Word / PDF", lambda: d.done(3))
        action(row, "详细统计", lambda: d.done(4)).setEnabled(bool(r["rows"]))
        row.addStretch()
        action(row, "关闭", d.reject)
        action(row, "继续生成", d.accept, True).setEnabled(not errors)
        table.itemDoubleClicked.connect(lambda *_: d.done(2))
        code = d.exec_()
        if code == 1:
            self.confirmed_digests = r["digests"]
            try:
                self.start_worker("generate")
            finally:
                self.confirmed_digests = None
        elif code == 2:
            area = table.currentItem().text(1)
            if area == "源码管理":
                self.open_file_select_dialog()
            elif area == "环境诊断":
                self.diagnostics()
            elif area == "分页检查":
                self.inspect_doc()
            else:
                self.tab_switch({"项目": 0, "文档设置": 1, "页面排版": 2}.get(area, 0))
        elif code == 3:
            self.start_check(True, self.build_config())
        elif code == 4:
            self.show_report(r["rows"])

    def fit_dialog(self):
        c = self.build_config()
        valid, message = self._validate_inputs(c, "preview")
        if not valid:
            self._notify("warning", "请先设置源码", message)
            return
        d = Panel(self)
        d.resize(520, 450)
        d.setWindowTitle("智能排版")
        layout = QVBoxLayout(d)
        header(layout, "智能排版", "以完整源码试排。仅在确认后应用建议，不覆盖已有文件。", "FONT")
        form = QFormLayout()
        layout.addLayout(form)
        target = QSpinBox()
        target.setRange(1, 100000)
        target.setValue(self.settings.value("target", 60, type=int))
        minimum = QSpinBox()
        minimum.setRange(0, 160)
        minimum.setSpecialValueText("不限制")
        minimum.setValue(self.settings.value("minimum", 0, type=int))
        form.addRow("目标页数", target)
        form.addRow("每页最低行数（末页除外）", minimum)
        size = QDoubleSpinBox()
        size.setRange(1, c["font_size"])
        size.setSingleStep(0.5)
        size.setValue(c["font_size"])
        size.setSuffix(" pt")
        margin = QDoubleSpinBox()
        margin.setRange(0, 2)
        margin.setSingleStep(0.1)
        margin.setSuffix(" cm")
        form.addRow("允许的最小字号", size)
        form.addRow("各边距最多缩小", margin)
        note = QLabel(
            "默认只调整行距和段落间距。自定义截取范围不参与试排。试排按照 Word 实测页数和每页正文行数进行，可能需要一些时间。"
        )
        note.setObjectName("dialogHint")
        note.setWordWrap(True)
        layout.addWidget(note)
        layout.addStretch()
        row = horizontal(layout)
        row.addStretch()
        action(row, "取消", d.reject)
        action(row, "开始试排", d.accept, True)
        if d.exec_():
            self.settings.setValue("target", target.value())
            self.settings.setValue("minimum", minimum.value())
            self.launch_task(
                c,
                "fit",
                dict(
                    target=target.value(),
                    minimum=minimum.value(),
                    base=c,
                    min_font=size.value(),
                    margin_delta=margin.value(),
                ),
            )

    def show_fit(self, r):
        d = Panel(self)
        d.setWindowTitle("排版建议")
        d.resize(520, 370)
        layout = QVBoxLayout(d)
        params = r["params"]
        met = r["pages"] == params["target"] and not r["short"]
        header(
            layout,
            "已达到目标" if met else "未找到完全匹配的方案",
            f"{r['total']:,} 行   ·   原文 {r['current']} 页    →    实测 {r['pages']} 页    ·    目标 {params['target']} 页",
            "FONT",
        )
        labels = dict(
            font_size="正文字号",
            space_before="段前间距",
            space_after="段后间距",
            line_spacing="固定行距",
            top_margin="上边距",
            bottom_margin="下边距",
            left_margin="左边距",
            right_margin="右边距",
        )
        for name, value in r["best"].items():
            unit = "cm" if "margin" in name else "pt"
            layout.addWidget(QLabel(f"{labels[name]}      {params['base'][name]:g}   →   {value:g} {unit}"))
        if not met:
            reason = (
                "部分页面行数不足，请检查文件分页或折行。"
                if r["short"]
                else "现有范围内无法精确达到目标，请调整目标、字号下限或页边距范围。"
            )
            reason_label = QLabel(reason)
            reason_label.setWordWrap(True)
            layout.addWidget(reason_label)
        if r["short"]:
            layout.addWidget(QLabel("行数不足的页码   " + ", ".join(map(str, r["short"][:10]))))
        if not r["best"]:
            layout.addWidget(QLabel("保留当前设置。"))
        layout.addStretch()
        row = horizontal(layout)
        row.addStretch()
        action(row, "关闭", d.reject)
        action(row, "预览方案", lambda: d.done(2))
        action(row, "应用方案", d.accept, True).setEnabled(bool(r["best"]))
        self.status_label.setText("试排完成")
        answer = d.exec_()
        if answer == 1:
            for key, value in r["best"].items():
                getattr(self, key + "_spin").setValue(value)
            self.tab_switch(2)
            self._update_summary()
        elif answer == 2:
            c = dict(params["base"], **r["best"])
            c.update(pages_60_mode=False, options=dict(c["options"], ranges=""))
            self.fit_return = r
            self.launch_task(c, "preview")
