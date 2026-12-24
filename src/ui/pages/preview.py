"""Independent, zoomable document viewer. Only visible pages and neighbours are rendered."""

from collections import OrderedDict
from pathlib import Path
from PyQt5.QtCore import Qt, QTimer, QSize, QEvent, QRect
from PyQt5.QtGui import QPixmap, QColor, QKeySequence
from PyQt5.QtWidgets import (
    QListWidget,
    QListWidgetItem,
    QStyledItemDelegate,
    QAbstractItemView,
    QLabel,
    QVBoxLayout,
    QSpinBox,
    QTreeWidget,
    QTreeWidgetItem,
    QTabWidget,
    QSplitter,
    QComboBox,
    QLineEdit,
    QShortcut,
)
from src.ui.prompts import Panel, header
from src.ui.components.controls import horizontal, action, flex_columns
from src.ui.components.jobs import submit, cancel_jobs
from src.services import pdfview
from src.services.cache import read_source


class Pages(QStyledItemDelegate):
    def __init__(self, viewer, view, thumb=False):
        super().__init__(view)
        self.viewer, self.view, self.thumb = viewer, view, thumb

    def paint(self, painter, option, index):
        v = self.viewer
        row = index.row()
        if not 0 <= row < self.view.count():
            return
        n = self.view.item(row).data(Qt.UserRole)
        if n is None:
            return
        width = v.thumb_width if self.thumb else v.width_px
        count = 2 if not self.thumb and v.layout_mode.currentIndex() == 1 else 1
        start = option.rect.x() + max(4, (option.rect.width() - count * (width + 12)) // 2)
        painter.save()
        for i in range(count):
            page = n + i
            if page > v.pages:
                break
            rect = QRect(start + 6 + i * (width + 12), option.rect.y() + 8, width, int(width * v.ratio))
            painter.fillRect(rect.translated(1, 3), QColor(0, 0, 0, 35))
            painter.fillRect(rect, QColor("#f8f9fa"))
            image = v.request(page, width)
            if image is not None:
                painter.drawPixmap(rect, image)
            else:
                painter.setPen(QColor("#6b7385"))
                painter.drawText(rect, Qt.AlignCenter, str(page))
            if self.thumb:
                painter.setPen(QColor("#5286ed") if page == v.page.value() else QColor("#8895aa"))
                painter.drawText(QRect(rect.left(), rect.bottom() + 4, width, 20), Qt.AlignCenter, str(page))
                if page == v.page.value():
                    painter.drawRect(rect.adjusted(-1, -1, 1, 1))
        painter.restore()


class Viewer(Panel):
    thumb_width = 126

    def __init__(self, parent, result):
        super().__init__(parent)
        self.result = result
        self.config = parent.previous_preview or parent.build_config()
        self.path = result["pdf_path"]
        self.pdf_source = parent.preview_store.pdf_source(self.path)
        self.setWindowTitle("文档预览")
        self.resize(1280, 850)
        self.setWindowFlag(Qt.WindowMinMaxButtonsHint, True)
        self.base_title = "文档预览  ·  " + self.config["title"][:68]
        self.setWindowTitle(self.base_title)
        self.cache = OrderedDict()
        self.pending = {}
        self.rendering = False
        self.total_cost = 0
        self.render_errors = set()
        self.closing = False
        self.pages = result["pdf_pages"]
        self.locations = result.get("locations", [])
        self.page_sources = result.get("page_sources", {})
        self.ratio = result.get("page_ratio", 297 / 210)
        self.width_px = 710
        self.base_width = result.get("page_width", 595) * 96 / 72
        layout = QVBoxLayout(self)
        header(
            layout, "文档预览", f"共 {self.pages} 页    ·    点击正文定位源码，双击文件可查看原文。", "VIEW"
        )
        row = horizontal(layout)
        action(row, "上一页", lambda: self.step(-1))
        self.page = QSpinBox()
        self.page.setRange(1, self.pages)
        self.page.setSuffix(f" / {self.pages}")
        self.page.setKeyboardTracking(False)
        row.addWidget(self.page)
        action(row, "下一页", lambda: self.step(1))
        self.layout_mode = QComboBox()
        self.layout_mode.addItems(["连续滚动", "双页", "单页"])
        row.addWidget(self.layout_mode)
        self.fit = QComboBox()
        self.fit.addItems(["适应宽度", "适应页面", "实际大小", "手动缩放"])
        self.fit.setCurrentIndex(1)
        row.addWidget(self.fit)
        self.zoom = QSpinBox()
        self.zoom.setRange(10, 300)
        self.zoom.setSuffix("%")
        self.zoom.setKeyboardTracking(False)
        row.addWidget(self.zoom)
        row.addStretch()
        if not getattr(parent, "fit_return", None):
            refresh = action(row, "刷新预览", self.refresh_document)
            refresh.setToolTip("根据主窗口的当前设置重新预览  ·  Ctrl+R")
            QShortcut(QKeySequence("Ctrl+R"), self, activated=self.refresh_document)
        action(row, "全屏", self.toggle_screen)
        action(row, "关闭", self.accept, True)
        body = QSplitter()
        layout.addWidget(body, 1)
        self.tabs = QTabWidget()
        self.tabs.setMinimumWidth(246)
        self.tabs.tabBar().setUsesScrollButtons(False)
        body.addWidget(self.tabs)
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["源文件", "页码"])
        flex_columns(self.tree, None, 85)
        self.tree.setTextElideMode(Qt.ElideMiddle)
        self.tree.setRootIsDecorated(False)
        self.tree.setAlternatingRowColors(True)
        self.tabs.addTab(self.tree, "文件")
        self.thumbs = QListWidget()
        self.tabs.addTab(self.thumbs, "缩略图")
        self.results = QListWidget()
        self.tabs.addTab(self.results, "匹配")
        self.file_items = []
        for i, name in enumerate(result.get("sources", [])):
            source = self.locations[i]
            selected = source.get("pages", [])
            original = source.get("original", [])
            text = self.page_label(selected)
            if original and len(selected) < len(original) and selected:
                text += " · 部分"
            item = QTreeWidgetItem(self.tree, [name, text])
            item.setData(0, Qt.UserRole, i)
            hint = "原页码 " + self.page_label(original) + "  →  " + text
            if source.get("omitted"):
                hint += "\n未保留的源码行 " + self.page_label(source["omitted"], 12)
            item.setToolTip(0, source["path"] + "\n" + hint)
            item.setToolTip(1, hint)
            self.file_items.append(item)
        self.tree.itemClicked.connect(self.jump_file)
        self.tree.itemDoubleClicked.connect(lambda item, _: self.open_source(item.data(0, Qt.UserRole), None))
        self.thumbs.itemClicked.connect(lambda item: self.goto(item.data(Qt.UserRole)))
        self.results.itemClicked.connect(lambda item: self.goto(item.data(Qt.UserRole)))
        self.view = QListWidget()
        self.view.setObjectName("paperPages")
        for view in (self.view, self.thumbs):
            view.setItemDelegate(Pages(self, view, view is self.thumbs))
            view.setSelectionMode(QAbstractItemView.NoSelection)
            view.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
            view.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
            view.setUniformItemSizes(True)
        for i in range(1, self.pages + 1):
            self.new_item(self.thumbs, i, self.thumb_width + 24, int(self.ratio * self.thumb_width) + 36)
        self.view.viewport().installEventFilter(self)
        body.addWidget(self.view)
        body.setSizes([322, 930])
        body.setChildrenCollapsible(False)
        row = horizontal(layout)
        self.query = QLineEdit()
        self.query.setPlaceholderText("搜索文档内容  Ctrl+F")
        row.addWidget(self.query, 1)
        action(row, "搜索", self.search)
        self.query.returnPressed.connect(self.search)
        if self.pages >= 31:
            action(row, "第 30 页", lambda: self.goto(30))
            action(row, "第 31 页", lambda: self.goto(31))
        self.indicator = QLabel()
        self.indicator.setObjectName("dialogHint")
        self.indicator.setWordWrap(True)
        self.indicator.setTextFormat(Qt.PlainText)
        self.indicator.setMaximumHeight(51)
        layout.addWidget(self.indicator)
        self.resize_timer = QTimer(self)
        self.resize_timer.setSingleShot(True)
        self.resize_timer.timeout.connect(self.rebuild)
        self.page.valueChanged.connect(self.goto)
        self.layout_mode.currentIndexChanged.connect(self.rebuild)
        self.fit.currentIndexChanged.connect(self.rebuild)
        self.zoom.valueChanged.connect(self.manual_zoom)
        self.view.verticalScrollBar().valueChanged.connect(self.scrolled)
        self.rebuilding = False
        for key, callback in [
            ("Ctrl+F", self.query.setFocus),
            ("F11", self.toggle_screen),
            ("PgDown", lambda: self.step(1)),
            ("PgUp", lambda: self.step(-1)),
        ]:
            QShortcut(QKeySequence(key), self, activated=callback)
        self.rebuild()

    @staticmethod
    def page_label(pages, limit=8):
        if not pages:
            return "未保留"
        spans = []
        for page in pages:
            if spans and spans[-1][1] + 1 == page:
                spans[-1][1] = page
            elif len(spans) >= limit:
                break
            else:
                spans.append([page, page])
        return "、".join(str(a) if a == b else f"{a}–{b}" for a, b in spans) + (
            "…" if spans[-1][1] != pages[-1] else ""
        )

    def new_item(self, target, n, width, height):
        item = QListWidgetItem()
        item.setData(Qt.UserRole, n)
        item.setSizeHint(QSize(width, height))
        target.addItem(item)

    def refresh_document(self):
        owner = self.parentWidget()
        if owner.busy():
            self.indicator.setText("请等待当前任务完成")
            return
        owner.preview_full = self.isFullScreen()
        owner.start_worker("preview")
        if not owner.busy():
            owner.preview_full = False

    def toggle_screen(self):
        self.showNormal() if self.isFullScreen() else self.showFullScreen()

    def manual_zoom(self, *_):
        self.fit.blockSignals(True)
        self.fit.setCurrentIndex(3)
        self.fit.blockSignals(False)
        self.resize_timer.start(65)

    def eventFilter(self, obj, event):
        if obj is self.view.viewport():
            if event.type() == QEvent.Resize and hasattr(self, "resize_timer"):
                self.resize_timer.start(85)
            if event.type() == QEvent.Wheel and event.modifiers() & Qt.ControlModifier:
                self.zoom.setValue(self.zoom.value() + (10 if event.angleDelta().y() > 0 else -10))
                return True
            if event.type() == QEvent.MouseButtonRelease and event.button() == Qt.LeftButton:
                item = self.view.itemAt(event.pos())
                if item:
                    rect = self.view.visualItemRect(item)
                    count = 2 if self.layout_mode.currentIndex() == 1 else 1
                    start = rect.x() + max(4, (rect.width() - count * (self.width_px + 12)) // 2)
                    x = event.pos().x() - start - 6
                    side = x // (self.width_px + 12)
                    page = item.data(Qt.UserRole) + side
                    if 0 <= side < count and page <= self.pages:
                        self.locate(page, (event.pos().y() - rect.y() - 8) / self.width_px / self.ratio)
        return super().eventFilter(obj, event)

    def rebuild(self, *_):
        if self.closing:
            return
        self.rebuilding = True
        n = self.page.value()
        self.pending.clear()
        mode = self.layout_mode.currentIndex()
        count = 2 if mode == 1 else 1
        width = (self.view.viewport().width() - 32) // count - 12
        if self.fit.currentIndex() == 1:
            width = min(width, (self.view.viewport().height() - 24) / self.ratio)
        elif self.fit.currentIndex() == 2:
            width = self.base_width
        elif self.fit.currentIndex() == 3:
            width = self.zoom.value() * self.base_width / 100
        self.width_px = min(3000, max(120, int(width)))
        self.zoom.blockSignals(True)
        self.zoom.setValue(round(100 * self.width_px / self.base_width))
        self.zoom.blockSignals(False)
        self.view.clear()
        for i in [n] if mode == 2 else range(1, self.pages + 1, count):
            self.new_item(
                self.view, i, (self.width_px + 12) * count + 10, int(self.width_px * self.ratio) + 16
            )
        self.rebuilding = False
        self.goto(n)

    def row(self, n):
        return (
            (n - 1) // 2
            if self.layout_mode.currentIndex() == 1
            else 0
            if self.layout_mode.currentIndex() == 2
            else n - 1
        )

    def step(self, delta):
        self.goto(self.page.value() + delta * (2 if self.layout_mode.currentIndex() == 1 else 1))

    def goto(self, n):
        if self.rebuilding:
            return
        n = min(self.pages, max(1, n))
        self.rebuilding = True
        item = self.view.item(self.row(n))
        if item:
            if self.layout_mode.currentIndex() == 2:
                item.setData(Qt.UserRole, n)
                self.view.viewport().update()
            self.view.scrollToItem(item, QAbstractItemView.PositionAtTop)
        self.rebuilding = False
        self.sync(n)

    def scrolled(self, *_):
        if self.rebuilding:
            return
        idx = self.view.indexAt(self.view.viewport().rect().center())
        if idx.isValid():
            n = self.view.item(idx.row()).data(Qt.UserRole)
            if n and self.row(self.page.value()) != idx.row():
                self.sync(n)

    def sync(self, n):
        self.page.blockSignals(True)
        self.page.setValue(n)
        self.page.blockSignals(False)
        self.thumbs.scrollToItem(self.thumbs.item(n - 1))
        self.thumbs.viewport().update()
        parts = self.page_sources.get(n, [])
        labels = []
        self.tree.clearSelection()
        for idx, lines in parts:
            labels.append(f"{self.result['sources'][idx]}   L{lines[0]}–{lines[-1]}")
        if parts:
            self.tree.setCurrentItem(self.file_items[parts[0][0]])
            self.tree.scrollToItem(self.file_items[parts[0][0]])
        self.indicator.setText("     ·     ".join(labels[:3]) or "当前页无可定位的源文件")
        self.indicator.setToolTip("\n".join(labels))
        self.view.viewport().update()
        for v in (n, n + 1, n - 1):
            if 1 <= v <= self.pages:
                self.request(v, self.width_px)

    def jump_file(self, item, _):
        pages = self.locations[item.data(0, Qt.UserRole)]["pages"]
        if pages:
            self.goto(pages[0])
            self.tree.setCurrentItem(item)
        else:
            self.indicator.setText("此文件没有保留在当前范围中")

    def request(self, n, width):
        key = n, width
        if key in self.cache:
            self.cache.move_to_end(key)
            return self.cache[key]
        if self.closing or key in self.render_errors or not hasattr(self, "resize_timer"):
            return None
        self.pending[key] = True
        if not self.rendering:
            QTimer.singleShot(0, self.pump)
        return None

    def pump(self):
        if self.closing or self.rendering or not self.pending:
            return
        n, width = min(
            self.pending, key=lambda k: abs(k[0] - self.page.value()) if k[1] != self.thumb_width else 1.5
        )
        self.pending.pop((n, width))
        if width == self.thumb_width:
            visible = self.thumbs.isVisible() and self.thumbs.visualItemRect(
                self.thumbs.item(n - 1)
            ).intersects(self.thumbs.viewport().rect())
        else:
            visible = abs(n - self.page.value()) <= 2 or (
                self.layout_mode.currentIndex() != 2
                and self.view.visualItemRect(self.view.item(self.row(n))).intersects(
                    self.view.viewport().rect()
                )
            )
        if not visible:
            QTimer.singleShot(0, self.pump)
            return
        self.rendering = True
        path = self.pdf_source

        def ready(image):
            self.rendering = False
            if self.closing:
                return
            key = n, width
            self.pending.pop(key, None)
            if width not in (self.thumb_width, self.width_px):
                QTimer.singleShot(0, self.pump)
                return
            self.cache[key] = QPixmap.fromImage(image)
            self.total_cost += image.width() * image.height() * 4
            while self.total_cost > 100 * 1024**2 and len(self.cache) > 1:
                _, old = self.cache.popitem(last=False)
                self.total_cost -= old.width() * old.height() * 4
            (self.thumbs if width == self.thumb_width else self.view).viewport().update()
            QTimer.singleShot(0, self.pump)

        def fail(message):
            self.rendering = False
            self.render_errors.add((n, width))
            self.indicator.setText("页面渲染失败 · " + message)
            QTimer.singleShot(0, self.pump)

        # Bound four concurrent cached pages even in a two-page, high-DPI spread.
        max_pixels = int((23 * 1024**2 / max(0.1, self.ratio) / 4) ** 0.5)
        pixels = min(max_pixels, max(width, round(width * self.devicePixelRatioF())))
        submit(self, "image", lambda stop: pdfview.render(path, n - 1, pixels), ready, fail)

    def search(self):
        query, path = self.query.text().strip(), self.pdf_source
        if not query:
            return
        self.indicator.setText("正在全文搜索…")

        def done(matches):
            self.results.clear()
            for n, text in matches[:2000]:
                item = QListWidgetItem(f"{n}    ·    {text}")
                item.setData(Qt.UserRole, n)
                item.setToolTip(text)
                self.results.addItem(item)
            self.tabs.setCurrentIndex(2)
            if matches:
                self.goto(matches[0][0])
            self.indicator.setText(
                f"找到 {len(matches)} 处匹配" + ("，显示前 2,000 处" if len(matches) > 2000 else "")
            )

        submit(self, "search", lambda stop: pdfview.search(path, query, stop), done)

    def locate(self, n, ratio):
        records = self.page_sources.get(n, [])
        if not records:
            return

        def find(stop):
            candidates = []
            for idx, numbers in records:
                src = self.locations[idx]
                entry = read_source(src["path"], self.config, verify=True)
                if entry.digest != src["digest"]:
                    raise ValueError("源码已修改，请刷新预览")
                lines = dict(zip(entry.numbers, entry.lines))
                candidates.extend((idx, k, lines[k]) for k in numbers if k in lines)
            return pdfview.locate(self.pdf_source, n - 1, ratio, candidates)

        def show(match):
            if match:
                self.open_source(*match)
            else:
                self.indicator.setText("该行无法唯一匹配。双击文件名可查看此页的源码范围。")

        submit(self, "locate", find, show)

    def open_source(self, idx, line):
        source = self.locations[idx]
        if line is None:
            line = next(
                (numbers[0] for k, numbers in self.page_sources.get(self.page.value(), []) if k == idx), 1
            )
        config = self.config

        def show(entry):
            if source["digest"] != entry.digest:
                raise ValueError("源码已修改，请刷新预览")
            d = Panel(self)
            d.resize(880, 650)
            d.setWindowTitle("源码定位")
            layout = QVBoxLayout(d)
            status = f"原始第 {line} 行 · 双击正文行跳到预览页。"
            if source.get("omitted"):
                status += f" 橙色标记的 {len(source['omitted'])} 行未保留。"
            header(layout, Path(source["path"]).name, status, "CODE")
            from src.ui.components.diff import DiffView

            diff = DiffView()
            diff.display(
                entry, 2 if config["options"]["redact"] else 1, omitted=set(source.get("omitted", []))
            )
            layout.addWidget(diff)

            def jump(index):
                selected = diff.diff.shown[index.row()]
                dest = next(
                    (
                        page
                        for page, parts in self.page_sources.items()
                        if any(k == idx and selected in numbers for k, numbers in parts)
                    ),
                    None,
                )
                if dest:
                    self.goto(dest)
                    d.accept()
                else:
                    d.setWindowTitle("该行已过滤或未保留")

            diff.doubleClicked.connect(jump)
            if line in diff.diff.shown:
                row = diff.diff.shown.index(line)
                QTimer.singleShot(0, lambda: diff.selectRow(row))
            d.exec_()

        submit(self, "source", lambda stop: read_source(source["path"], config, verify=True), show)

    def done(self, code):
        self.closing = True
        self.resize_timer.stop()
        self.cache.clear()
        self.pending.clear()
        cancel_jobs(self)
        store = self.parentWidget().preview_store
        store.release(self.path)
        if store.retired:
            QTimer.singleShot(900, store.sweep)
        super().done(code)


def preview(parent, result, fullscreen=False):
    viewer = Viewer(parent, result)
    if fullscreen:
        viewer.setWindowState(viewer.windowState() | Qt.WindowFullScreen)
    try:
        if getattr(parent, "fit_return", None):
            viewer.exec_()
            return
        parent.active_viewer = viewer

        def released(*_):
            if getattr(parent, "active_viewer", None) is viewer:
                parent.active_viewer = None
            viewer.deleteLater()

        viewer.finished.connect(released)
        viewer.show()
        viewer.goto(getattr(parent, "preview_resume", 1))
        viewer.raise_()
        viewer.activateWindow()
    except Exception:
        if getattr(parent, "active_viewer", None) is viewer:
            parent.active_viewer = None
        viewer.close()
        raise
    finally:
        if getattr(parent, "active_viewer", None) is not viewer:
            viewer.deleteLater()
