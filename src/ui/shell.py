"""Desktop editor shell. The form controls share the existing project model."""

from PyQt5.QtCore import Qt, QSize, QRectF, QTimer, QPropertyAnimation, QEvent
from PyQt5.QtGui import QColor, QFont, QPainter, QPen, QPainterPath
from PyQt5.QtWidgets import (
    QWidget,
    QFrame,
    QVBoxLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QStackedWidget,
    QScrollArea,
    QMenu,
    QSizePolicy,
    QSplitter,
    QGraphicsOpacityEffect,
)
from qfluentwidgets import FluentIcon as Icon, Theme, isDarkTheme, setTheme


from src.ui.prompts import Messages as QMessageBox, TextInput as QInputDialog


def box(parent=None, horizontal=False, name="", gap=0, pad=0):
    w = QFrame(parent)
    w.setObjectName(name)
    layout = (QHBoxLayout if horizontal else QVBoxLayout)(w)
    layout.setSpacing(gap)
    layout.setContentsMargins(pad, pad, pad, pad)
    return w, layout


def label(text, name="body"):
    w = QLabel(text)
    w.setObjectName(name)
    return w


def icon(name, color="#a4b2ca"):
    return getattr(Icon, name, Icon.FOLDER).icon(Theme.DARK, QColor(color))


def button(title, fn, symbol=None, role="button"):
    b = QPushButton(title)
    b.setObjectName(role)
    b.setCursor(Qt.PointingHandCursor)
    if symbol:
        b.setProperty("symbol", symbol)
        b.setIcon(icon(symbol))
        if title:
            b.setText("  " + title)
        b.setIconSize(QSize(16, 16))
    b.clicked.connect(lambda checked=False: fn())
    return b


from PyQt5.QtWidgets import QLineEdit
from qfluentwidgets import SwitchButton
from src.core.code_processor import normalize_items


class Tags(QFrame):
    def __init__(self, edit, extensions=False):
        super().__init__()
        self.setObjectName("tags")
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setMinimumWidth(134)
        self.edit = edit
        self.extensions = extensions
        self.row = QHBoxLayout(self)
        self.row.setContentsMargins(8, 4, 6, 4)
        self.row.setSpacing(5)
        self.entry = QLineEdit()
        self.entry.setObjectName("tagEntry")
        self.entry.setPlaceholderText("添加后缀…" if extensions else "自动识别，或添加前缀…")
        self.entry.setMinimumWidth(60)
        self.row.addWidget(self.entry, 1)
        self.entry.textEdited.connect(self.sync)
        self.entry.editingFinished.connect(self.commit)
        self.entry.installEventFilter(self)
        self.tokens = []
        self.writing = False
        edit.textChanged.connect(self.refresh)
        self.refresh()

    def eventFilter(self, obj, e):
        if (
            e.type() == QEvent.KeyPress
            and e.key() == Qt.Key_Backspace
            and not self.entry.text()
            and self.tokens
        ):
            self.remove(len(self.tokens) - 1)
            return True
        return super().eventFilter(obj, e)

    def parsed(self):
        raw = normalize_items(self.entry.text().replace("，", ",").replace("；", ","))
        return [v.lstrip(".") if self.extensions else v for v in raw if not self.extensions or v.lstrip(".")]

    def sync(self, text):
        if text.endswith((",", ";", "，", "；", " ")):
            self.commit()
        else:
            self.writing = True
            self.edit.setText(", ".join(dict.fromkeys(self.tokens + self.parsed())))
            self.writing = False

    def commit(self):
        self.edit.setText(", ".join(dict.fromkeys(self.tokens + self.parsed())))
        self.refresh()

    def remove(self, i):
        self.edit.setText(", ".join(self.tokens[:i] + self.tokens[i + 1 :] + self.parsed()))

    def refresh(self, *args):
        if self.writing:
            return
        self.tokens = normalize_items(self.edit.text())
        self.entry.clear()
        while self.row.count() > 1:
            old = self.row.takeAt(0).widget()
            old.hide()
            old.deleteLater()
        self.chips = []
        for i, tok in enumerate(self.tokens[:3]):
            text = ("." if self.extensions else "") + tok[:12] + ("…" if len(tok) > 12 else "") + "  ×"
            chip = button(text, lambda n=i: self.remove(n), role="chip")
            chip.setToolTip("移除 " + tok)
            self.row.insertWidget(i, chip)
            self.chips.append(chip)
        self.more = button("", self.edit_all, role="chip")
        self.row.insertWidget(len(self.chips), self.more)
        self.fit_chips()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self.fit_chips()

    def fit_chips(self):
        # Reserve the entry first. Hidden tokens remain editable through the counter.
        width = self.contentsRect().width() - 14 - self.entry.minimumWidth()
        shown = len(self.chips)
        while shown:
            count = len(self.tokens) - shown
            if count:
                self.more.setText(f"+{count}")
            cost = sum(b.sizeHint().width() + 5 for b in self.chips[:shown])
            if cost + (self.more.sizeHint().width() + 5 if count else 0) <= width:
                break
            shown -= 1
        for i, b in enumerate(self.chips):
            b.setVisible(i < shown)
        self.more.setVisible(shown < len(self.tokens))
        self.more.setText(f"+{len(self.tokens) - shown}")
        self.more.setToolTip(", ".join(self.tokens[shown:]))

    def edit_all(self):
        value, ok = QInputDialog.getText(self, "编辑标签", "用逗号分隔", text=self.edit.text())
        if ok:
            self.edit.setText(value)


def toggle(check):
    sw = SwitchButton()
    sw.setOnText("")
    sw.setOffText("")
    sw.setChecked(check.isChecked())
    sw.checkedChanged.connect(check.setChecked)
    check.toggled.connect(sw.setChecked)
    sw.setFixedWidth(43)
    sw.setAccessibleName(check.text())
    return sw


from PyQt5.QtCore import QObject, QPointF, QRunnable, QThreadPool, pyqtSignal


class CaptionIcons(QObject):
    """Keep native window actions while painting within equal logical bounds."""

    def __init__(self, bar):
        super().__init__(bar)
        self.bar = bar
        for ctrl in (bar.minBtn, bar.maxBtn, bar.closeBtn):
            ctrl.setFixedSize(48, 48)
            ctrl.installEventFilter(self)

    def eventFilter(self, ctrl, event):
        if event.type() != QEvent.Paint:
            return False
        fg, bg = ctrl._getColors()
        p = QPainter(ctrl)
        p.fillRect(ctrl.rect(), bg)
        p.translate(ctrl.width() / 2, ctrl.height() / 2)
        p.setRenderHint(QPainter.Antialiasing)
        p.setPen(QPen(fg, 1.2, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
        if ctrl is self.bar.minBtn:
            p.drawLine(QPointF(-5, 0), QPointF(5, 0))
        elif ctrl is self.bar.closeBtn:
            for d in (-5, 5):
                p.drawLine(QPointF(-5, d), QPointF(5, -d))
        elif ctrl.window().isMaximized():
            p.drawRect(QRectF(-5, -2.5, 7.5, 7.5))
            path = QPainterPath(QPointF(-2.5, -2.5))
            path.lineTo(-2.5, -5)
            path.lineTo(5, -5)
            path.lineTo(5, 2.5)
            path.lineTo(2.5, 2.5)
            p.drawPath(path)
        else:
            p.drawRect(QRectF(-5, -5, 10, 10))
        p.end()
        return True


class SampleJob(QRunnable):
    def __init__(self, signal, seq, paths, c):
        super().__init__()
        self.signal, self.seq, self.paths, self.config = signal, seq, paths, c

    def run(self):
        from pathlib import Path
        from src.services.cache import read_source

        c = self.config
        rows = []
        for path in self.paths:
            try:
                if Path(path).stat().st_size > 1024 * 1024:
                    continue
                lines = read_source(path, c).lines
                rows.extend(lines[:160])
                if len(rows) > 100:
                    break
            except Exception:
                continue
        try:
            self.signal.emit(self.seq, rows)
        except RuntimeError:
            pass


class Paper(QWidget):
    ready = pyqtSignal(int, list)

    def __init__(self, w):
        super().__init__()
        self.window_ref = w
        self.setMinimumSize(215, 245)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.setToolTip("排版示意 · 点击查看 Word 实际分页")
        self.setCursor(Qt.PointingHandCursor)
        self.lines = []
        self.source = None
        self.sequence = 0
        self.ready.connect(self.render_sample)
        self.pool = QThreadPool(self)
        self.pool.setMaxThreadCount(1)
        self.timer = QTimer(self)
        self.timer.setSingleShot(True)
        self.timer.timeout.connect(self.sample)
        self.dark = True
        self.zoom = button("A4    ·    放大", lambda: w.start_worker("preview"), "ZOOM_IN", "zoom")
        self.zoom.setParent(self)
        self.zoom.setFixedSize(122, 32)
        self.zoom.setToolTip("查看 Word 分页预览")

    def resizeEvent(self, event):
        self.zoom.move(self.width() - 136, self.height() - 45)
        super().resizeEvent(event)

    def schedule(self):
        self.timer.start(220)

    def sample(self):
        w = self.window_ref
        config = w.build_config()
        files = tuple(w.selected_files[:6])
        key = (
            files,
            config["encoding"],
            config["skip_blank_lines"],
            config["skip_comment_lines"],
            tuple(config["comment_chars"]),
            w.options.redact,
            w.last_scan_count,
            repr(w.options.file_rules),
        )
        if key == self.source:
            return
        self.source = key
        self.sequence += 1
        self.pool.clear()
        self.pool.start(SampleJob(self.ready, self.sequence, files, config))

    def render_sample(self, seq, rows):
        if seq == self.sequence:
            self.lines = rows
            self.update()

    def mouseReleaseEvent(self, e):
        self.window_ref.start_worker("preview")

    def paintEvent(self, e):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        c = self.window_ref.build_config()
        k = min((self.width() - 42) / 210, (self.height() - 74) / 297)
        x = (self.width() - 210 * k) / 2
        y = (self.height() - 297 * k) / 2 - 9
        clip = QPainterPath()
        clip.addRoundedRect(QRectF(self.rect()), 12, 12)
        p.setClipPath(clip)
        p.fillRect(self.rect(), QColor("#191d25" if self.dark else "#eff2f6"))
        p.setPen(QColor("#353b47" if self.dark else "#ced5df"))
        for i in range(9, self.width(), 15):
            for j in range(9, self.height(), 15):
                p.drawPoint(i, j)
        p.setPen(Qt.NoPen)
        for i in range(12, 0, -1):
            p.setBrush(QColor(5, 15, 34, 4))
            p.drawRoundedRect(QRectF(x - i, y - i + 4, 210 * k + 2 * i, 297 * k + 2 * i), 4, 4)
        p.translate(x, y)
        p.scale(k, k)
        p.setBrush(QColor("#e8ecf2" if self.dark else "#ffffff"))
        p.drawRoundedRect(QRectF(0, 0, 210, 297), 1.5, 1.5)
        left, right = 10 * c["left_margin"], 210 - 10 * c["right_margin"]
        top, bottom = 10 * c["top_margin"], 297 - 10 * c["bottom_margin"]

        def font(family, pt):
            f = QFont(family)
            f.setPointSizeF(max(1, pt * 25.4 / p.device().logicalDpiY()))
            p.setFont(f)

        font(c["header_font"], c["header_font_size"])
        p.setPen(QColor("#303a50"))
        align = {"左对齐": Qt.AlignLeft, "居中": Qt.AlignHCenter, "右对齐": Qt.AlignRight}
        for text, side, dy in [
            (c["title"], c["header_title_align"], c["header_distance"] * 10),
            (
                c["page_number_format"].replace("{page}", "1").replace("{total}", "…"),
                c["page_number_align"],
                c["header_distance"] * 10
                if c["page_number_position"] == "页眉"
                else 297 - c["footer_distance"] * 10,
            ),
        ]:
            p.drawText(
                QRectF(left, dy - 4, right - left, 8), align.get(side, Qt.AlignLeft) | Qt.AlignVCenter, text
            )
        if self.window_ref.options.rule:
            p.setPen(QPen(QColor("#6e7d94"), 0.3))
            p.drawLine(int(left), int(top - 2), int(right), int(top - 2))
        font(c["font_name"], c["font_size"])
        p.setClipRect(QRectF(left, top, max(0, right - left), max(0, bottom - top)))
        pitch = max(1, c["line_spacing"] + c["space_before"] + c["space_after"]) * 25.4 / 72
        for n in range(int((bottom - top) / pitch)):
            yy = top + n * pitch
            if self.lines:
                if n >= len(self.lines):
                    break
                p.setPen(QColor("#303849"))
                p.drawText(
                    QRectF(left, yy, right - left, pitch), Qt.AlignVCenter | Qt.AlignLeft, self.lines[n]
                )
            else:
                if n % 12 == 10:
                    continue
                indent = [0, 0, 5, 10, 10, 15, 10, 10, 5, 5, 0, 0][n % 12]
                ratio = [0.55, 0.27, 0.62, 0.48, 0.74, 0.41, 0.53, 0.28, 0.44, 0.2, 0.32, 0.58][n % 12]
                p.setPen(Qt.NoPen)
                p.setBrush(QColor("#7488ab" if n % 12 == 0 else "#b9c2d1" if n % 3 else "#919fb7"))
                p.drawRoundedRect(
                    QRectF(left + indent, yy + pitch * 0.26, (right - left) * ratio, pitch * 0.43), 0.55, 0.55
                )
        p.end()


class Rail(QFrame):
    def __init__(self, w):
        super().__init__()
        self.w = w
        self.setObjectName("rail")
        self.buttons = []
        self.headings = []
        self.l = QVBoxLayout(self)
        self.l.setContentsMargins(10, 14, 10, 10)
        self.l.setSpacing(4)
        self.small = False

    def heading(self, title):
        t = label(title, "section")
        t.setFixedHeight(27)
        self.headings.append(t)
        self.l.addWidget(t)

    def add(self, title, symbol, fn):
        b = button(title, lambda: self.w.guarded(fn), symbol, "nav")
        b.setToolTip(title)
        b.setFixedHeight(34)
        self.buttons.append((b, title))
        self.l.addWidget(b)
        return b

    def toggle(self, persist=True):
        self.small = not self.small
        self.setFixedWidth(62 if self.small else 176)
        for b, title in self.buttons:
            b.setText("" if self.small else "  " + title)
            b.setProperty("small", self.small)
            b.style().unpolish(b)
            b.style().polish(b)
        for h in self.headings:
            h.setVisible(not self.small)
        if persist:
            self.w.compact = self.small
            self.w.settings.setValue("compact", self.small)


def mount(w):
    root, outer = box(name="desktop")
    w.setCentralWidget(root)
    top, t = box(horizontal=True, name="topbar", gap=6)
    w.topbar = top
    top.setFixedHeight(48)
    t.setContentsMargins(16, 0, 0, 0)
    outer.setContentsMargins(0, 48, 0, 0)
    w.titleBar.setFixedHeight(48)
    w.titleBar.hBoxLayout.takeAt(0)
    w.titleBar.hBoxLayout.insertWidget(0, top, 1)
    w.titleBar.raise_()
    w.caption_icons = CaptionIcons(w.titleBar)
    brand = QLabel()
    brand.setPixmap(w.windowIcon().pixmap(34, 34))
    brand.setFixedSize(34, 36)
    brand.setAlignment(Qt.AlignCenter)
    t.addWidget(brand)
    t.addWidget(label("CCD", "wordmark"))
    t.addSpacing(18)
    for title, fn, key, ico in [
        ("新建", lambda: w.open_config("new"), "Ctrl+N", "ADD"),
        ("打开", w.open_config, "Ctrl+O", "FOLDER"),
        ("保存", w.save_config, "Ctrl+S", "SAVE"),
    ]:
        b = button("", fn, ico, "tool")
        b.setAccessibleName(title)
        b.setToolTip(title + "   " + key)
        t.addWidget(b)
    more = button("", lambda: None, "MORE", "tool")
    menu = QMenu(more)
    menu.addAction("另存为…", lambda: w.save_config(True))
    menu.addAction("最近项目", lambda: w.show_list(True))
    menu.addAction("查看日志", w.view_logs)
    more.setMenu(menu)
    t.addWidget(more)
    palette = button("", w.command_palette, "SEARCH", "tool")
    palette.setToolTip("命令面板   Ctrl + Shift + P")
    t.addWidget(palette)
    t.addStretch()

    def rename():
        from pathlib import Path

        name, ok = QInputDialog.getText(
            w,
            "项目名称",
            "输入新名称",
            text=w.project_label.text().removesuffix(".ccd.json").removesuffix(".ccd"),
        )
        if not ok or not name.strip():
            return
        name = name.strip()
        if any(c in name for c in '/\\:*?"<>|') or name.endswith("."):
            QMessageBox.warning(w, "项目名无效", "请勿使用路径、特殊符号或结尾句点")
            return
        if w.project_path:
            source = Path(w.project_path)
            target = source.with_name(name + (".ccd" if source.suffix.lower() == ".ccd" else ".ccd.json"))
            if target == source:
                return
            if target.exists():
                QMessageBox.warning(w, "无法重命名", "已有同名项目")
                return
            source.rename(target)
            w.recent = [p for p in w.recent if p != str(source)]
            saved = w.saved_config
            w.remember(str(target))
            w.saved_config = saved
            w.welcome.pinned = [str(target) if p == str(source) else p for p in w.welcome.pinned]
            w.welcome.store()
            w.update_dirty()
        else:
            w.project_label.setText(name)
            w.setWindowTitle("CCD  ·  " + name)

    class ProjectTitle(QPushButton):
        def __init__(self):
            super().__init__()
            self.setObjectName("project")
            self.setCursor(Qt.PointingHandCursor)
            self.setText("未命名项目")
            self.clicked.connect(lambda *_: w.guarded(rename))

        def setText(self, text):
            self.full_name = text
            self.setAccessibleName(text)
            self.setToolTip(text + "  ·  点击重命名项目")
            width = max(1, self.width() - 22)
            elided = self.fontMetrics().elidedText(text, Qt.ElideMiddle, width)
            super().setText(elided.replace("&", "&&"))

        def text(self):
            return self.full_name

        def resizeEvent(self, event):
            super().resizeEvent(event)
            self.setText(self.full_name)

    w.project_label = ProjectTitle()
    w.project_label.setMaximumWidth(220)
    w.project_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
    w.project_label.setMinimumWidth(150)
    w.dirty_label = label("", "state")
    w.dirty_label.setToolTip("存在未保存的修改")
    t.addWidget(w.dirty_label)
    t.addWidget(w.project_label)
    t.addStretch()
    theme = button(
        "",
        lambda: w.theme_combo.setCurrentText("浅色模式" if isDarkTheme() else "深色模式"),
        "CONSTRACT",
        "tool",
    )
    theme.setToolTip("切换明暗主题")
    t.addWidget(theme)
    theme.setFixedSize(48, 48)
    theme.setIconSize(QSize(14, 14))
    generate = button("生成文档", lambda: w.start_worker("generate"), "DOWNLOAD", "primary")
    generate.setToolTip("生成文档   Ctrl + Enter")
    generate.setFixedHeight(44)
    main, row = box(horizontal=True)
    outer.addWidget(main, 1)
    rail = w.rail = Rail(w)
    row.addWidget(rail)
    rail.add("工作空间", "MENU", rail.toggle)
    w.home_button = rail.add("项目首页", "HOME", w.show_home)
    w.home_button.setCheckable(True)
    rail.heading("项  目")
    w.pages = QStackedWidget()
    splitter = w.splitter = QSplitter(Qt.Horizontal)
    splitter.setChildrenCollapsible(False)
    row.addWidget(splitter, 1)
    center, body = box(name="editor")
    splitter.addWidget(center)
    center.setMinimumWidth(428)
    body.addWidget(w.pages, 1)
    navs = w.navs = []

    def switch(i):
        if hasattr(w, "welcome"):
            w.home_button.setChecked(False)
            w.welcome.setVisible(False)
            w.splitter.show()
        w.pages.setCurrentIndex(i)
        for j, a in enumerate(navs):
            a.setChecked(i == j)
        effect = QGraphicsOpacityEffect(w.pages)
        w.pages.setGraphicsEffect(effect)
        w.fade = QPropertyAnimation(effect, b"opacity", effect)
        w.fade.setDuration(140)
        w.fade.setStartValue(0.68)
        w.fade.setEndValue(1.0)
        w.fade.finished.connect(lambda: w.pages.setGraphicsEffect(None))
        w.fade.start()

    for i, (title, sym) in enumerate([("源码配置", "CODE"), ("文档设置", "DOCUMENT"), ("页面排版", "FONT")]):
        navs.append(rail.add(title, sym, lambda n=i: switch(n)))
        navs[-1].setCheckable(True)
    rail.heading("工  具")
    rail.add("源码管理", "FOLDER", w.open_file_select_dialog)
    rail.add("技术栈识别", "DEVELOPER_TOOLS", w.stack)
    rail.add("打开输出目录", "FOLDER", w.open_output_dir)
    rail.add("材料中心", "ZIP_FOLDER", w.materials)
    rail.add("批量生成", "LIBRARY", w.batch)
    rail.add("生成记录", "HISTORY", lambda: w.show_list(False))
    rail.l.addStretch()
    rail.add("设置", "SETTING", w.preferences)
    rail.add("关于与更新", "INFO", w.about)
    rail.setFixedWidth(186)
    if w.compact or w.width() < 1140:
        rail.toggle(False)

    def page(title, sub):
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.NoFrame)
        panel, lay = box(name="surface", gap=16)
        lay.setContentsMargins(30, 26, 30, 28)
        sc.setWidget(panel)
        w.pages.addWidget(sc)
        lay.addWidget(label(title, "title"))
        lay.addWidget(label(sub, "sub"))
        return lay

    def group(parent, title):
        frame, layout = box(name="panel", gap=13, pad=19)
        parent.addWidget(frame)
        layout.addWidget(label(title, "caption"))
        return layout

    def line(layout, *items):
        line = QHBoxLayout()
        line.setSpacing(9)
        layout.addLayout(line)
        for item in items:
            if isinstance(item, str):
                lab = label(item, "body")
                lab.setFixedWidth(82)
                line.addWidget(lab)
            elif item is None:
                line.addStretch()
            else:
                line.addWidget(item)
        return line

    source = page("源码配置", "选择源码目录，设置文件范围与过滤规则。")
    drop, dl = box(name="drop", gap=10, pad=16)
    source.addWidget(drop)
    w.drop_zone = drop
    drop.setAcceptDrops(True)
    for target in (drop, w.indirs_edit.viewport(), w.excludes_edit.viewport()):
        target.installEventFilter(w)
    from PyQt5.QtGui import QTextOption

    w.indirs_edit.setWordWrapMode(QTextOption.WrapAnywhere)
    w.indirs_edit.setFixedHeight(58)
    w.indirs_edit.setPlaceholderText("拖入源码目录或文件")
    w.indirs_edit.setObjectName("dropEdit")
    folder = button("", w.add_indir, "FOLDER", "folder")
    folder.setFixedSize(46, 46)
    folder.setIconSize(QSize(25, 25))
    pick = button("添加目录", w.add_indir, "ADD", "primary")
    pick.setFixedHeight(36)
    line(dl, folder, w.indirs_edit, pick, button("添加文件", w.add_files))
    tools, tl = box(horizontal=True, name="dropTools", gap=6)
    dl.addWidget(tools)
    tl.addWidget(button("自动识别", lambda: w.guarded(w.stack), "DEVELOPER_TOOLS", "tool"))
    tl.addWidget(button("扫描源码", lambda: w.start_worker("scan"), "SYNC", "tool"))
    tl.addWidget(button("源码管理", w.open_file_select_dialog, "FOLDER", "tool"))
    tl.addStretch()
    clear_sources = button("", w.indirs_edit.clear, "DELETE", "danger")
    clear_sources.setToolTip("清空源码路径")
    clear_sources.setAccessibleName("清空源码路径")
    tl.addWidget(clear_sources)
    rules = group(source, "文件规则")
    line(rules, "文件后缀", Tags(w.exts_edit, True), button("选择", w.open_extension_dialog))
    line(rules, "注释前缀", Tags(w.comment_chars_edit), button("选择", w.open_comment_prefix_dialog))
    w.encoding_combo.setMinimumWidth(108)
    line(rules, "文件编码", w.encoding_combo, None)
    opts = QHBoxLayout()
    opts.setSpacing(12)
    rules.addLayout(opts)
    for text, check in [("过滤空行", w.skip_blank_check), ("过滤注释", w.skip_comment_check)]:
        cell, cl = box(horizontal=True, name="option", pad=11)
        cl.addWidget(label(text))
        cl.addStretch()
        cl.addWidget(toggle(check))
        opts.addWidget(cell)
    frame, excl = box(name="panel", gap=8, pad=16)
    source.addWidget(frame)
    w.ignore_button = button(".gitignore", w.load_gitignore_excludes, None, "tool")
    w.ignore_button.setCheckable(True)
    w.ignore_button.setChecked(w.options.gitignore)
    w.ignore_button.setToolTip("按各级 .gitignore 规则排除文件")
    w.ignore_button.clicked.connect(lambda *_: w.ignore_button.setChecked(w.options.gitignore))
    line(
        excl,
        label("排除路径", "caption"),
        None,
        button("目录", w.add_exclude_dir, None, "tool"),
        button("文件", w.add_exclude_file, None, "tool"),
        w.ignore_button,
        button("清空", w.excludes_edit.clear, None, "danger"),
    )
    w.excludes_edit.setFixedHeight(64)
    w.excludes_edit.setPlaceholderText("拖入文件或目录，或每行填写一个排除路径")
    excl.addWidget(w.excludes_edit)
    source.addStretch()
    output = page("文档设置", "定义软件标识、输出路径和页面范围。")
    info = group(output, "文档信息")
    line(info, "页眉标题", w.title_edit, w.title_align_combo)
    line(info, "输出文件", w.outfile_edit, button("浏览", w.choose_outfile))
    line(
        info,
        "模板文件",
        w.template_edit,
        button("浏览", w.choose_template),
        button("清空", w.template_edit.clear, None, "tool"),
    )
    line(
        info,
        button("软件信息与自动命名", lambda: w.options_dialog(0), "EDIT"),
        button("自定义页码范围", lambda: w.options_dialog(2), "DOCUMENT"),
        None,
    )
    overview = group(output, "运行概览")
    overview.addWidget(w.summary_title)
    w.summary_body.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
    overview.addWidget(w.summary_body)
    line(
        overview,
        button("打开输出目录", w.open_output_dir, "FOLDER"),
        button("分页检查", w.inspect_doc),
        button("运行日志", w.view_logs),
        None,
    )
    output.addStretch()
    style = page("页面排版", "调整正文与页眉字体、页边距和行距。右侧同步显示版式示意。")
    line(
        style,
        button("代码样式", lambda: w.options_dialog(1), "FONT"),
        button("排版模板", lambda: w.options_dialog(2), "LIBRARY"),
        button("50 行", lambda: w.fit(50)),
        button("55 行", lambda: w.fit(55)),
        None,
    )
    line(
        style,
        button("智能排版", w.fit_dialog, "FONT", "primary"),
        button("生成前检查", w.check_dialog, "CHECKBOX"),
        None,
    )
    style.addWidget(w.styles_panel)
    style.addStretch()
    preview, pr = box(name="inspector", gap=12, pad=18)
    w.inspector = preview
    preview.setMinimumWidth(288)
    preview.setMaximumWidth(980)
    splitter.addWidget(preview)
    splitter.setStretchFactor(0, 3)
    splitter.setStretchFactor(1, 1)
    splitter.setSizes([760, 356])
    if w.settings.contains("splitter"):
        splitter.restoreState(w.settings.value("splitter"))
    splitter.splitterMoved.connect(lambda *_: w.settings.setValue("splitter", splitter.saveState()))
    w.preview_state = label("版式示意", "caption")
    line(pr, w.preview_state, None, button("智能排版", w.fit_dialog, "FONT", "tool"))
    w.paper = Paper(w)
    pr.addWidget(w.paper, 1)
    w.estimate.setObjectName("estimate")
    w.estimate.setWordWrap(False)
    w.estimate.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
    line(pr, label("A4", "badge"), None, w.estimate)
    pr.addSpacing(8)
    pr.addWidget(label("导出选项", "caption"))
    line(pr, label("前 30 页 + 后 30 页"), None, toggle(w.pages_60_check))
    line(pr, label("同时导出 PDF"), None, toggle(w.export_pdf_check))
    pr.addSpacing(6)
    for name, fn, symbol in [
        ("预览", lambda: w.start_worker("preview"), "VIEW"),
        ("生成前检查", w.check_dialog, "CHECKBOX"),
    ]:
        if name == "预览":
            actions = QHBoxLayout()
            actions.setSpacing(8)
            pr.addLayout(actions)
        b = button("", fn, symbol, "square")
        b.setToolTip(name)
        b.setAccessibleName(name)
        b.setFixedSize(44, 44)
        actions.addWidget(b)
    actions.addWidget(generate, 1)
    foot, f = box(horizontal=True, name="status", gap=14)
    foot.setFixedHeight(28)
    f.setContentsMargins(16, 0, 16, 0)
    outer.addWidget(foot)
    w.dot = label("●", "state")
    f.addWidget(w.dot)
    glow = QGraphicsOpacityEffect(w.dot)
    w.dot.setGraphicsEffect(glow)
    w.pulse = QPropertyAnimation(glow, b"opacity", w)
    w.pulse.setDuration(2600)
    w.pulse.setStartValue(0.6)
    w.pulse.setKeyValueAt(0.5, 1.0)
    w.pulse.setEndValue(0.6)
    w.pulse.setLoopCount(-1)
    w.pulse.start()
    w.status_label.setText("就绪")
    w.status_label.setWordWrap(False)
    w.status_label.setMinimumWidth(0)
    w.status_label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
    f.addWidget(w.status_label, 1)
    w.progress.setFixedWidth(150)
    w.elapsed = label("", "metrics")
    f.addWidget(w.elapsed)
    f.addWidget(w.progress)
    f.addWidget(w.cancel_btn)
    w.metrics = label("", "metrics")
    f.addWidget(w.metrics)
    f.addWidget(button("日志", w.view_logs, None, "mini"))
    for obj in (
        w.title_edit,
        w.header_font_combo,
        w.font_name_edit,
        w.page_number_combo,
        w.custom_page_number_edit,
        w.page_loc_combo,
        w.page_align_combo,
        w.title_align_combo,
    ):
        (obj.currentTextChanged if hasattr(obj, "currentTextChanged") else obj.textChanged).connect(
            lambda *_: w.paper.update()
        )
    for key in (
        "font_size",
        "header_font_size",
        "line_spacing",
        "top_margin",
        "bottom_margin",
        "left_margin",
        "right_margin",
        "space_before",
        "space_after",
        "header_distance",
        "footer_distance",
    ):
        getattr(w, key + "_spin").valueChanged.connect(lambda *_: w.paper.update())
    w.tab_switch = switch
    from PyQt5.QtCore import QTimer

    w.system_timer = QTimer(w)

    def sync_theme():
        if w.theme_combo.currentText() == "系统自适应":
            import darkdetect

            if bool(darkdetect.isDark()) != isDarkTheme():
                setTheme(Theme.AUTO)
                w.apply_theme_stylesheet()

    w.system_timer.timeout.connect(sync_theme)
    w.system_timer.start(4000)
    navs[0].setChecked(True)

    if not w.settings.contains("appearance"):
        w.theme_combo.setCurrentText("深色模式")
    else:
        w.theme_combo.setCurrentText(w.settings.value("appearance"))
    w.theme_combo.currentTextChanged.connect(lambda v: w.settings.setValue("appearance", v))
    QTimer.singleShot(100, w.apply_theme_stylesheet)
    w.setMinimumSize(820, 466)
    w.metrics.setFocus(Qt.OtherFocusReason)
    rail.buttons[0][0].setFocus()
    w.setWindowTitle("CCD   ·   源码工作台")
    w.status_label.setText("就绪")
    from .pages.home import Home

    w.welcome = Home(w)
    row.addWidget(w.welcome, 1)
    w.welcome.hide()
    w.responsive()


from .themes.desktop import colors as colors
