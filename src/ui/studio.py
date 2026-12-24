"""Navigation, layout profiles, project tools and local preferences."""

import os
import re
import sys
import json
import tempfile
from pathlib import Path
from dataclasses import asdict
from PyQt5.QtCore import Qt, QTimer, QUrl, QStandardPaths
from PyQt5.QtGui import QDesktopServices, QFont, QFontDatabase, QColor
from PyQt5.QtWidgets import (
    QVBoxLayout,
    QFormLayout,
    QLineEdit,
    QCheckBox,
    QSpinBox,
    QComboBox,
    QFileDialog,
    QTabWidget,
    QWidget,
    QTextBrowser,
    QLabel,
    QMenu,
    QScrollArea,
    QApplication,
)
from qfluentwidgets import PushButton, setThemeColor, isDarkTheme
from src.core.studio import Options, VERSION, detect, mask
from src.core.project import NUMBERS, save_project
from .components.controls import action, horizontal

REPO = "https://github.com/Skyler-Luo/CCD"
PRESETS = {
    "标准排版": ["宋体", 10.5, 14],
    "等宽代码": ["Consolas", 10.5, 14],
    "紧凑排版": ["宋体", 9, 12],
    "清晰阅读": ["微软雅黑", 11, 16],
}


from src.ui.prompts import (
    Panel,
    header,
    finish,
    option_switch,
    Messages as QMessageBox,
    TextInput as QInputDialog,
)


class Studio:
    def setup_studio(self):
        bounds = self.screen().availableGeometry()
        self.resize(min(1340, bounds.width() - 36), min(830, bounds.height() - 46))
        if self.settings.contains("geometry"):
            self.restoreGeometry(self.settings.value("geometry"))
        self.compact = self.settings.value("compact", False, type=bool)
        self.apply_preferences()
        from .shell import mount

        mount(self)
        self.initial_config = self.build_config()
        self.saved_config = self.initial_config
        self.autosave = QTimer(self)
        self.autosave.timeout.connect(self.save_draft)
        self.autosave.start(30000)
        from src.utils.paths import data_root, portable

        self.draft = (
            data_root()
            if portable()
            else Path(QStandardPaths.writableLocation(QStandardPaths.AppLocalDataLocation)) / "CCD"
        ) / "draft.ccd.json"
        QTimer.singleShot(100, self.restore_session)
        self.summary_body.setContextMenuPolicy(Qt.CustomContextMenu)
        self.summary_body.customContextMenuRequested.connect(self.summary_menu)

    def summary_menu(self, pos):
        menu = QMenu(self)
        menu.addAction("复制概览", lambda: QApplication.clipboard().setText(self.summary_body.text()))
        menu.addAction("打开输出目录", self.open_output_dir)
        menu.exec_(self.summary_body.mapToGlobal(pos))

    def guarded(self, callback):
        try:
            callback()
        except Exception as exc:
            QMessageBox.warning(self, "操作未完成", str(exc))

    def save_draft(self):
        c = self.build_config()
        if c["indirs"] and c["exts"] and c != self.saved_config:
            try:
                self.draft.parent.mkdir(parents=True, exist_ok=True)
                save_project(self.draft, c)
            except OSError as exc:
                self.status_label.setText(str(exc))
        elif self.draft.is_file():
            try:
                self.draft.unlink(missing_ok=True)
            except OSError as exc:
                self.status_label.setText(str(exc))

    def restore_session(self):
        if getattr(self, "startup_path", ""):
            self.open_config(self.startup_path)
            return
        if self.draft.is_file():
            if (
                QMessageBox.question(self, "恢复工作区", "检测到上次未完成的项目，恢复配置吗？")
                == QMessageBox.Yes
            ):
                self.open_config(str(self.draft))
        elif (
            self.settings.value("resume", False, type=bool) and self.recent and Path(self.recent[0]).is_file()
        ):
            self.open_config(self.recent[0])
        if not self.build_config()["indirs"]:
            self.show_home()

    def stack(self):
        stacks, exts, skip = detect(self.build_config()["indirs"])
        if not stacks:
            raise ValueError("请添加含有项目标记文件的根目录")
        text = " / ".join(stacks) + "\n推荐后缀  " + ", ".join(exts) + "\n排除目录\n" + "\n".join(skip)
        if QMessageBox.question(self, "应用技术栈建议？", text) == QMessageBox.Yes:
            self.exts_edit.setText(", ".join(exts))
            self._append_lines(self.excludes_edit, skip)
            self.schedule_extension_scan()

    def options_dialog(self, tab):
        dialog = Panel(self)
        dialog.setWindowTitle("项目与排版")
        dialog.resize(700, 740)
        layout = QVBoxLayout(dialog)
        header(layout, "项目与排版", "设置软件信息、源码样式与页面范围。", "FONT")
        tabs = QTabWidget()
        layout.addWidget(tabs)
        controls = {}

        def page(title):
            widget = QWidget()
            area = QScrollArea()
            area.setWidgetResizable(True)
            area.setFrameShape(QScrollArea.NoFrame)
            area.setWidget(widget)
            widget.setObjectName("formPage")
            tabs.addTab(area, title)
            form = QFormLayout(widget)
            form.setContentsMargins(20, 18, 20, 18)
            return form

        def field(name, title, choices=None):
            value = getattr(self.options, name)
            if choices:
                w = QComboBox()
                w.setEditable(name in ("chinese", "digits"))
                w.addItems(choices)
                w.setCurrentText(value)
                if w.isEditable():
                    w.lineEdit().setPlaceholderText("跟随正文字体")
            elif isinstance(value, bool):
                w = QCheckBox()
                w.setChecked(value)
            elif isinstance(value, int):
                w = QSpinBox()
                w.setRange(0, 32)
                w.setSpecialValueText("保留制表符")
                w.setValue(value)
            else:
                w = QLineEdit(value)
                w.setPlaceholderText(
                    dict(
                        name="例如  智能文档管理系统",
                        short="用于标题或文件名",
                        version="例如  V1.0",
                        owner="个人或单位全称",
                        ranges="例如  1-8,12,20-30",
                        footer="可选",
                    ).get(name, "")
                )
            controls[name] = w
            form.addRow(title, option_switch(w, dialog) if isinstance(w, QCheckBox) else w)

        form = page("软件信息")
        for key, label in [
            ("name", "软件名称"),
            ("short", "简称"),
            ("version", "版本号"),
            ("owner", "著作权人"),
            ("kind", "文档类型"),
            ("heading", "标题格式"),
            ("filename", "文件名格式"),
            ("automatic", "自动命名和页眉"),
        ]:
            field(key, label)
        form.addRow(QLabel("变量   {软件名称}  {软件简称}  {版本号}  {著作权人}  {文档类型}"))
        field("redact", "输出副本脱敏")
        form.addRow(QLabel("仅按规则替换疑似密钥与密码，请人工复核。源码保持原样。"))
        form = page("代码样式")
        fonts = [""] + QFontDatabase().families()
        field("chinese", "中文字体", fonts)
        field("digits", "数字字体", fonts)
        field("numbering", "行号", ["无", "连续", "按文件"])
        field("separator", "文件间隔", ["无", "空行", "分隔线", "分页"])
        field("labels", "文件标记", ["无", "文件名", "相对路径"])
        field("tabs", "制表符宽度")
        field("trim", "去除行尾空格")
        field("colors", "彩色语法高亮")
        field("rule", "页眉横线")
        field("footer", "附加页脚")
        sample = QTextBrowser()
        sample.setMaximumHeight(130)
        form.addRow("样式示例", sample)

        def refresh(*_):
            font = controls["chinese"].currentText() or self.font_name_edit.currentText()
            line = '    return "示例文本 123"'
            if controls["numbering"].currentIndex():
                line = "    1   " + line
            sample.setFont(QFont(font, int(self.font_size_spin.value())))
            sample.setTextColor(
                QColor(
                    "#2589ca"
                    if controls["colors"].isChecked()
                    else ("#bdc8db" if isDarkTheme() else "#43536c")
                )
            )
            sample.setPlainText(line)

        controls["chinese"].currentTextChanged.connect(refresh)
        controls["numbering"].currentIndexChanged.connect(refresh)
        controls["colors"].toggled.connect(refresh)
        refresh()
        form = page("范围与模板")
        field("ranges", "自定义页码")
        form.addRow(
            QLabel("例如 1-8,12,20-30 或 +10,-15（前 10 和后 15 页）\n留空使用主界面设置。自定义范围优先。")
        )
        field("original", "按原页码起始编号")
        profiles = json.loads(self.settings.value("profiles", "{}"))
        select = QComboBox()
        select.addItems(list(PRESETS) + list(profiles))
        form.addRow("排版模板", select)

        def apply():
            key = select.currentText()
            if key in PRESETS:
                font, size, pitch = PRESETS[key]
                self.font_name_edit.setCurrentText(font)
                for spin, value in [
                    (self.font_size_spin, size),
                    (self.line_spacing_spin, pitch),
                    (self.space_before_spin, 0),
                    (self.space_after_spin, 0),
                ]:
                    spin.setValue(value)
            elif key in profiles:
                self.apply_profile(profiles[key])
            dialog.accept()

        def store():
            name, ok = QInputDialog.getText(dialog, "保存模板", "名称")
            if ok and name.strip() and name not in PRESETS:
                profiles[name] = self.profile()
                self.settings.setValue("profiles", json.dumps(profiles))
                if select.findText(name) < 0:
                    select.addItem(name)
                select.setCurrentText(name)

        def remove():
            name = select.currentText()
            if name in profiles:
                del profiles[name]
                self.settings.setValue("profiles", json.dumps(profiles))
                select.removeItem(select.currentIndex())

        for label, callback in [
            ("应用模板并关闭", apply),
            ("保存主界面当前排版", store),
            ("删除自定义模板", remove),
        ]:
            b = PushButton(label)
            b.clicked.connect(callback)
            form.addRow(b)
        tabs.setCurrentIndex(tab)
        bar = horizontal(layout)
        bar.addStretch()
        action(bar, "取消", dialog.reject)

        def commit():
            values = {
                k: w.isChecked()
                if isinstance(w, QCheckBox)
                else w.value()
                if isinstance(w, QSpinBox)
                else w.currentText()
                if isinstance(w, QComboBox)
                else w.text().strip()
                for k, w in controls.items()
            }
            from src.core.validation.config import validate_options

            try:
                o = validate_options({**asdict(self.options), **values})
            except ValueError as exc:
                QMessageBox.warning(dialog, "设置无效", str(exc))
                return
            if o.automatic:
                name = re.sub(r'[\\/:*?"<>|]', "_", o.expand(o.filename)).strip(". ")
                if not o.name or not name:
                    QMessageBox.warning(dialog, "无法命名", "请填写软件名称和文件名格式")
                    return
                self.title_edit.setText(o.expand(o.heading))
                self.outfile_edit.setText(str(Path(self.build_config()["outfile"]).with_name(name + ".docx")))
            self.options = o
            self.invalidate()
            dialog.accept()

        action(bar, "应用设置", commit, True)
        dialog.exec_()

    def profile(self):
        c = self.build_config()
        result = {
            k: c[k]
            for k in NUMBERS
            + (
                "font_name",
                "header_font",
                "page_number_format",
                "header_title_align",
                "page_number_align",
                "page_number_position",
            )
        }
        result["style"] = {
            k: v
            for k, v in asdict(self.options).items()
            if k
            in (
                "chinese",
                "digits",
                "numbering",
                "separator",
                "labels",
                "tabs",
                "trim",
                "colors",
                "rule",
                "footer",
            )
        }
        return result

    def apply_profile(self, c):
        for name in NUMBERS:
            getattr(self, name + "_spin").setValue(c[name])
        for w, key in [
            (self.font_name_edit, "font_name"),
            (self.header_font_combo, "header_font"),
            (self.page_loc_combo, "page_number_position"),
            (self.title_align_combo, "header_title_align"),
            (self.page_align_combo, "page_number_align"),
        ]:
            if not any(w.itemText(i) == c[key] for i in range(w.count())):
                w.addItem(c[key])
            w.setCurrentText(c[key])
        fmt = c["page_number_format"]
        self.page_number_combo.setCurrentText(
            fmt
            if any(self.page_number_combo.itemText(i) == fmt for i in range(self.page_number_combo.count()))
            else "自定义..."
        )
        self.custom_page_number_edit.setText(c["page_number_format"])
        self.options = Options(**{**asdict(self.options), **c["style"]})
        if hasattr(self, "paper"):
            self.invalidate()

    def apply_preferences(self):
        setThemeColor(self.settings.value("accent", "#4062ed"))
        self.options.timeout = self.settings.value("timeout", 180, type=int)
        if self.settings.contains("defaults"):
            c = json.loads(self.settings.value("defaults"))
            self.apply_profile(c)
            self.indirs_edit.setPlainText("\n".join(c["indirs"]))
            self.exts_edit.setText(", ".join(c["exts"]))
            self.outfile_edit.setText(str(Path(c["folder"]) / "code.docx"))
            self.skip_blank_check.setChecked(c["blank"])
            self.skip_comment_check.setChecked(c["comments"])
            self.encoding_combo.setCurrentText(c["encoding"])
            self.comment_chars_edit.setText(c["prefix"])
            self.excludes_edit.setPlainText(c["excludes"])
            self.template_edit.setText(c["template"])
        from src.utils.logger import Logger

        Logger().clear_old_logs(self.settings.value("days", 30, type=int))

    def preferences(self):
        from PyQt5.QtWidgets import QColorDialog

        dialog = Panel(self)
        dialog.setWindowTitle("设置中心")
        dialog.resize(625, 620)
        layout = QVBoxLayout(dialog)
        header(layout, "设置", "更改后自动保存到本机。", "SETTING")
        sections = QTabWidget()
        layout.addWidget(sections)

        def section(title):
            panel = QWidget()
            panel.setObjectName("formPage")
            area = QScrollArea()
            area.setWidgetResizable(True)
            area.setFrameShape(QScrollArea.NoFrame)
            area.setWidget(panel)
            sections.addTab(area, title)
            form = QFormLayout(panel)
            form.setContentsMargins(20, 22, 20, 22)
            return form

        form = section("常规与外观")
        theme = QComboBox()
        theme.addItems(["系统自适应", "浅色模式", "深色模式"])
        theme.setCurrentText(self.theme_combo.currentText())
        theme.currentTextChanged.connect(self.theme_combo.setCurrentText)
        form.addRow("界面主题", theme)
        for key, title in [("resume", "启动时打开最近项目"), ("openAfter", "生成后打开文档")]:
            w = QCheckBox()
            w.setChecked(self.settings.value(key, False, type=bool))
            w.toggled.connect(lambda value, k=key: self.settings.setValue(k, value))
            form.addRow(title, option_switch(w, dialog))
        general = form
        if os.name == "nt" and getattr(sys, "frozen", False):
            from src.utils.paths import register_project

            def association(remove):
                register_project(remove)
                self._notify(
                    "success",
                    "项目关联已更新",
                    "可双击 .ccd 或右键打开 .ccd.json" if not remove else "当前版本的注册项已移除",
                )

            note = QLabel(
                "可双击 .ccd 项目，或右键打开 .ccd.json。普通 JSON 的默认应用保持不变。移动或卸载前可在此取消关联。"
            )
            note.setWordWrap(True)
            form.addRow(note)
            for name, remove in [("关联 .ccd 项目", False), ("取消项目关联", True)]:
                b = PushButton(name)
                b.clicked.connect(lambda checked=False, r=remove: self.guarded(lambda: association(r)))
                form.addRow(b)
        form = section("性能与维护")
        for key, title, default, minimum, maximum in [
            ("timeout", "Word 超时（秒）", 180, 10, 1800),
            ("days", "日志保留天数", 30, 1, 365),
            ("cacheMB", "源码缓存（MB）", 64, 0, 512),
        ]:
            w = QSpinBox()
            w.setRange(minimum, maximum)
            w.setValue(self.settings.value(key, default, type=int))
            w.valueChanged.connect(lambda v, k=key: self.settings.setValue(k, v))
            if key == "cacheMB":
                from src.services.cache import cache

                w.valueChanged.connect(cache.resize)
            form.addRow(title, w)

        def accent():
            color = QColorDialog.getColor(parent=dialog)
            if color.isValid():
                setThemeColor(color)
                self.settings.setValue("accent", color.name())
                self.apply_theme_stylesheet()

        def defaults():
            c = self.build_config()
            self.settings.setValue(
                "defaults",
                json.dumps(
                    dict(
                        self.profile(),
                        indirs=c["indirs"],
                        exts=c["exts"],
                        folder=str(Path(c["outfile"]).parent),
                        blank=c["skip_blank_lines"],
                        comments=c["skip_comment_lines"],
                        encoding=self.encoding_combo.currentText(),
                        prefix=self.comment_chars_edit.text(),
                        excludes=self.excludes_edit.toPlainText(),
                        template=self.template_edit.text(),
                    )
                ),
            )
            self._notify("success", "默认设置已保存", "下次启动生效")

        def clear():
            from src.core.code_scanner import _binary

            _binary.cache_clear()
            from src.services.cache import cache

            cache.clear()
            self.close_preview()
            self.preview_store.clear()
            self.previous_preview = None
            self.preview_state.setText("版式示意")
            self._notify("success", "已清空索引缓存", "下次扫描将重新读取文件")

        def reset():
            if (
                QMessageBox.question(dialog, "重置", "清除偏好、最近记录和自定义模板？项目文件将保留。")
                == QMessageBox.Yes
            ):
                self.settings.clear()
                self.history, self.recent = [], []
                self.welcome.pinned = []
                self.welcome.refresh()
                self.apply_theme_stylesheet()
                dialog.close()

        for title, fn in [
            ("选择强调色", accent),
            ("保存当前目录、过滤和排版为默认值", defaults),
            ("清除源码与预览缓存", clear),
            ("环境诊断与脱敏日志", self.diagnostics),
            ("重置偏好（重启生效）", reset),
        ]:
            b = PushButton(title)
            b.clicked.connect(lambda checked=False, f=fn: self.guarded(f))
            (general if fn in (accent, defaults) else form).addRow(b)
        finish(layout, dialog)
        dialog.exec_()
        self.options.timeout = self.settings.value("timeout", 180, type=int)
        self.changed_config()

    def diagnostics(self):
        import docx
        from src.core.office import run

        c = self.build_config()
        lines = [
            "CCD " + VERSION,
            "Python " + sys.version.split()[0],
            "python-docx " + docx.__version__,
            "输出目录  " + ("可写" if os.access(Path(c["outfile"]).parent, os.W_OK) else "不可写"),
            "临时目录  " + ("可写" if os.access(tempfile.gettempdir(), os.W_OK) else "不可写"),
        ]
        for font in (c["font_name"], c["header_font"]):
            lines.append(font + "  " + ("可用" if font in QFontDatabase().families() else "缺失"))
        from .components.jobs import submit

        def probe(stop):
            try:
                import pypdfium2 as pdf

                lines.append("PDFium 已载入" if pdf.PdfDocument else "PDFium 不可用")
            except Exception as exc:
                lines.append("PDFium 加载失败 " + str(exc))
            try:
                docx.Document(c["template_path"])
                lines.append("模板可读")
            except Exception as exc:
                lines.append(str(exc))
            try:
                lines.append(str(run("probe", timeout=15, cancelled=stop)[1]))
            except Exception as exc:
                lines.append(str(exc))
            return lines

        self.status_label.setText("正在后台检查 Word 和字体")
        submit(self, "diagnostics", probe, self.diagnostic_result)

    def diagnostic_result(self, lines):
        from src.utils.logger import Logger

        self.status_label.setText("环境诊断完成")
        if (
            QMessageBox.question(self, "环境诊断", "\n".join(lines) + "\n\n导出摘要与脱敏日志？")
            == QMessageBox.Yes
        ):
            name = QFileDialog.getSaveFileName(self, "导出诊断", "CCD-diagnostics.txt", "Text (*.txt)")[0]
            if name:
                file = Path(Logger().log_file)
                log = ""
                if file.is_file():
                    with file.open("rb") as source:
                        source.seek(max(0, file.stat().st_size - 30000))
                        log = source.read(30000).decode("utf8", errors="replace")
                text = re.sub(r"(?i)[a-z]:[\\/].*", "[路径已隐藏]", mask("\n".join(lines) + "\n" + log))
                Path(name).write_text(text, encoding="utf8")

    def about(self):
        dialog = Panel(self)
        dialog.setWindowTitle("关于 CCD  " + VERSION)
        layout = QVBoxLayout(dialog)
        dialog.resize(600, 360)
        header(layout, "CCD   " + VERSION, "源代码文档生成器", "CODE")
        text = QTextBrowser()
        text.setOpenExternalLinks(True)
        text.setPlainText(
            "本地处理源码。检查更新仅请求 GitHub 公开发布信息。\n\n组件与许可请见发布包 THIRD-PARTY.txt 和 LICENSE。"
        )
        layout.addWidget(text)
        row = horizontal(layout)
        for title, suffix in [("仓库", ""), ("更新记录与下载", "/releases"), ("问题反馈", "/issues")]:
            action(row, title, lambda s=suffix: QDesktopServices.openUrl(QUrl(REPO + s)))

        def retrieve(stop):
            import urllib.request

            with urllib.request.urlopen(
                "https://api.github.com/repos/Skyler-Luo/CCD/releases/latest", timeout=8
            ) as response:
                tag = json.load(response)["tag_name"]
            return tag

        def received(tag):
            latest = tuple(map(int, re.findall(r"\d+", tag)[:3]))
            text.setPlainText(
                f"当前 {VERSION}    GitHub {tag}\n"
                + (
                    "有更新，请前往发布页下载"
                    if latest > tuple(map(int, VERSION.split(".")))
                    else "未发现更高版本"
                )
            )

        def check():
            from .components.jobs import submit

            text.setPlainText("正在查询 GitHub 最新发布…")
            submit(
                dialog,
                "updates",
                retrieve,
                received,
                lambda msg: text.setPlainText("检查更新失败，请稍后重试。" + msg),
            )

        action(row, "检查更新", check, True)
        dialog.exec_()

    def materials(self):
        self.start_worker("materials")

    def show_materials(self, result):
        from .pages.materials import MaterialCenter

        MaterialCenter(self, result["report"]).exec_()
