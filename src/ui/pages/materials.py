"""Organise, verify and package project materials."""

from pathlib import Path
import hashlib
import json
import csv
from PyQt5.QtWidgets import (
    QVBoxLayout,
    QSplitter,
    QTreeWidget,
    QTreeWidgetItem,
    QFileDialog,
    QLabel,
    QPlainTextEdit,
    QLineEdit,
)
from PyQt5.QtCore import Qt
from src.ui.prompts import Panel, header, TextInput, Messages
from src.ui.components.controls import horizontal, action, flex_columns
from src.ui.components.jobs import submit
from src.services.materials import write_manual, compare, bundle, check_items, safe_name


class MaterialCenter(Panel):
    def __init__(self, parent, report):
        super().__init__(parent)
        self.w, self.opts = parent, parent.options
        self.c = parent.build_config()
        self.out = Path(self.c["outfile"]).absolute()
        self.setWindowTitle("材料中心")
        self.resize(1060, 680)
        self.report = report
        layout = QVBoxLayout(self)
        header(
            layout,
            "材料中心",
            "双击材料可更换文件。勾选需要打包的条目，名称规则仅影响压缩包内的副本。",
            "ZIP_FOLDER",
        )
        row = horizontal(layout)
        for title, fn in [
            ("添加材料", self.add),
            ("移除条目", self.remove),
            ("项目清单", lambda: self.text.setPlainText(report)),
            ("导出清单", self.export),
            ("检查报告", self.review),
            ("说明书框架", self.manual),
            ("版本对比", self.diff),
        ]:
            action(row, title, lambda f=fn: parent.guarded(f))
        body = QSplitter()
        layout.addWidget(body, 1)
        self.tree = QTreeWidget()
        self.tree.setRootIsDecorated(False)
        self.tree.setHeaderLabels(["材料", "文件名", "状态"])
        flex_columns(self.tree, 123, None, 77)
        self.tree.itemDoubleClicked.connect(lambda item, _: self.replace(item))
        body.addWidget(self.tree)
        self.text = QPlainTextEdit()
        self.text.setReadOnly(True)
        self.text.setPlainText(report)
        body.addWidget(self.text)
        body.setSizes([540, 470])
        identity = str(Path(parent.project_path).resolve()) if parent.project_path else str(self.out)
        self.key = "materials/" + hashlib.sha256(identity.casefold().encode()).hexdigest()
        saved = json.loads(parent.settings.value(self.key, "{}"))
        defaults = [
            ("源码文档", str(self.out), True),
            ("PDF 文档", str(self.out.with_suffix(".pdf")), self.c["export_pdf"]),
            ("使用说明书", "", False),
            ("项目信息", "", False),
            ("检查报告", "", False),
        ]
        for name, path, on in saved.get("items", defaults):
            if name == "源码文档" and path == saved.get("output"):
                path = str(self.out)
            if (
                name == "PDF 文档"
                and saved.get("output")
                and path == str(Path(saved["output"]).with_suffix(".pdf"))
            ):
                path = str(self.out.with_suffix(".pdf"))
            self.put(name, path, on)
        row = horizontal(layout)
        row.addWidget(QLabel("包内命名"))
        self.pattern = QLineEdit(saved.get("pattern", "{原文件名}"))
        self.pattern.setToolTip("{原文件名}、{软件名称}、{版本号}、{材料名}、{著作权人}")
        row.addWidget(self.pattern, 1)
        action(row, "完整性与名称核对", self.check)
        action(row, "打包材料", lambda: self.w.guarded(self.pack), True)
        action(row, "关闭", self.accept)
        self.finished.connect(self.store)

    def store(self, *_):
        values = [
            (item.text(0), item.data(0, Qt.UserRole), item.checkState(0) == Qt.Checked)
            for item in self.rows()
        ]
        self.w.settings.setValue(
            self.key, json.dumps(dict(items=values, pattern=self.pattern.text(), output=str(self.out)))
        )

    def rows(self):
        return [self.tree.topLevelItem(i) for i in range(self.tree.topLevelItemCount())]

    def put(self, label, path, on=True, existing=None):
        row = existing or QTreeWidgetItem(self.tree)
        row.setText(0, label)
        row.setData(0, Qt.UserRole, path)
        row.setCheckState(0, Qt.Checked if on else Qt.Unchecked)
        row.setText(1, Path(path).name if path else "双击选择文件")
        row.setToolTip(1, path)
        row.setText(2, "已就绪" if path and Path(path).is_file() else "待添加")

    def items(self):
        return [
            (item.text(0), item.data(0, Qt.UserRole))
            for item in self.rows()
            if item.checkState(0) == Qt.Checked
        ]

    def remember(self, label, path):
        self.put(label, path, True, next((r for r in self.rows() if r.text(0) == label), None))

    def add(self):
        paths = QFileDialog.getOpenFileNames(
            self, "选择已核对的材料", str(self.out.parent), "材料 (*.docx *.pdf *.txt *.csv *.png *.jpg)"
        )[0]
        for path in paths:
            name, ok = TextInput.getText(self, "添加材料", "材料名称", text=Path(path).stem)
            if ok and name.strip():
                self.put(name.strip(), path)

    def replace(self, item):
        path = QFileDialog.getOpenFileName(
            self, "关联材料", str(self.out.parent), "材料 (*.docx *.pdf *.txt *.csv *.png *.jpg)"
        )[0]
        if path:
            self.put(item.text(0), path, True, item)

    def remove(self):
        if self.tree.currentItem():
            self.tree.takeTopLevelItem(self.tree.currentIndex().row())

    def choose_dest(self, title, filename, kind):
        dest = QFileDialog.getSaveFileName(self, title, str(self.out.parent / filename), kind)[0]
        if dest and Path(dest).resolve() in (self.out.resolve(), self.out.with_suffix(".pdf").resolve()):
            raise ValueError("不能替换源码文档或 PDF")
        return dest

    def export(self):
        dest = self.choose_dest("导出清单", "软件信息与项目结构.txt", "Text (*.txt)")
        if dest:
            Path(dest).write_text(self.report, encoding="utf8")
            self.remember("项目信息", dest)

    def review(self):
        from src.services.tasks import scan

        dest = self.choose_dest("导出检查报告", "源码检查.csv", "CSV (*.csv)")
        if dest:

            def write_report(data):
                with open(dest, "w", encoding="utf-8-sig", newline="") as f:
                    writer = csv.writer(f)
                    writer.writerow(["文件名", "原始行", "代码行", "注释行", "空行", "输出行", "提示"])
                    for file, *values, note in data["rows"]:
                        name = Path(file).name
                        if name.startswith(("=", "+", "-", "@")):
                            name = "'" + name
                        writer.writerow(
                            [
                                name,
                                *values,
                                " / ".join(
                                    "与其他文件内容重复" if n.startswith("内容重复：") else n
                                    for n in note.split(" / ")
                                ),
                            ]
                        )

            def work(stop):
                def update(*_):
                    if stop():
                        raise InterruptedError()

                data = scan(self.c, "count", update, stop)
                if stop():
                    raise InterruptedError()
                write_report(data)

            submit(self, "review", work, lambda _: self.remember("检查报告", dest))

    def manual(self):
        source = QFileDialog.getOpenFileName(self, "选择说明书模板，取消则使用空白模板", "", "Word (*.docx)")[
            0
        ]
        dest = self.choose_dest("另存为", "使用说明书.docx", "Word (*.docx)")
        if dest:
            submit(
                self,
                "manual",
                lambda stop: write_manual(source, dest, self.opts, self.c["title"], self.out),
                lambda _: self.remember("使用说明书", dest),
            )

    def diff(self):
        paths = QFileDialog.getOpenFileNames(self, "选择两份 Word 文档", "", "Word (*.docx)")[0]
        if paths:
            self.run(lambda stop: compare(paths))

    def run(self, work):
        self.text.setPlainText("正在处理…")
        submit(self, "report", work, self.text.setPlainText, self.text.setPlainText)

    def check(self):
        items = self.items()
        if not items:
            self.text.setPlainText("请先勾选材料")
            return
        self.run(lambda stop: check_items(items, self.opts, self.c["title"], stop)[0])

    def pack(self):
        items = self.items()
        pattern = self.pattern.text().strip()
        if not items or not pattern:
            raise ValueError("请勾选材料并填写命名规则")
        dest = self.choose_dest(
            "保存材料包", safe_name(self.opts.expand("{软件名称}{版本号}") or "材料") + ".zip", "ZIP (*.zip)"
        )
        if dest:

            def ready(result):
                details, failed = result
                self.text.setPlainText(details)
                if failed:
                    self.text.setPlainText("检查不通过，未打包。\n" + details)
                    return
                if ("未找到" in details or "占位文字" in details) and Messages.question(
                    self, "材料还需复核", details + "\n\n仍要打包这些材料吗？"
                ) != Messages.Yes:
                    return
                self.run(lambda stop: bundle(items, dest, pattern, self.opts, stop) + "\n\n" + details)

            self.text.setPlainText("正在核对所选材料…")
            submit(self, "report", lambda stop: check_items(items, self.opts, self.c["title"], stop), ready)
