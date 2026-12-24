from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import QPushButton


def colors(w, dark):
    bg, rail, panel, edge, field, fg, muted, hover, active, accent, soft = (
        (
            "#161920",
            "#111318",
            "#1d212b",
            "#292e39",
            "#171b23",
            "#e1e6ef",
            "#99a4b6",
            "#292f3a",
            "#28354e",
            "#91b5ff",
            "#222f47",
        )
        if dark
        else (
            "#ffffff",
            "#f7f8fa",
            "#f9fafb",
            "#e8ebf1",
            "#ffffff",
            "#202b42",
            "#647188",
            "#e1e8f4",
            "#dce7ff",
            "#275cc7",
            "#eaf1ff",
        )
    )
    custom = QColor(w.settings.value("accent", "#416be1"))
    has_custom = w.settings.contains("accent") and custom.isValid()
    if has_custom:

        def blend(start, end, part):
            a, b = QColor(start), QColor(end)
            return QColor(
                *(int(x * (1 - part) + y * part) for x, y in zip(a.getRgb()[:3], b.getRgb()[:3]))
            ).name()

        base = custom.name()
        # Preserve white label contrast, even for very light custom colours.
        while QColor(base).lightnessF() > 0.54 or QColor(base).greenF() > 0.55:
            base = blend(base, "#000000", 0.08)
        if QColor(base).lightnessF() < 0.19:
            base = blend(base, "#ffffff", 0.23)
        soft = blend(panel, base, 0.18 if dark else 0.07)
        active = blend(panel, base, 0.31 if dark else 0.13)
        hover = blend(panel, base, 0.23 if dark else 0.09)
        accent = blend(base, "#ffffff", 0.5) if dark else blend(base, "#000000", 0.1)
    from ..shell import Tags, icon
    from PyQt5.QtGui import QPalette

    for tags in w.pages.findChildren(Tags):
        palette = tags.entry.palette()
        palette.setColor(QPalette.PlaceholderText, QColor(muted))
        tags.entry.setPalette(palette)
    w.paper.dark = dark
    w.paper.update()
    for ctrl in (w.titleBar.minBtn, w.titleBar.maxBtn, w.titleBar.closeBtn):
        ctrl.setNormalBackgroundColor(QColor(rail))
        ctrl.setNormalColor(QColor(fg))
        ctrl.setHoverColor(QColor(fg if ctrl != w.titleBar.closeBtn else "#ffffff"))
        if ctrl != w.titleBar.closeBtn:
            ctrl.setHoverBackgroundColor(QColor(hover))
    for b in w.centralWidget().findChildren(QPushButton) + w.topbar.findChildren(QPushButton):
        sym = b.property("symbol")
        if sym:
            b.setIcon(
                icon(
                    sym,
                    "#ffffff"
                    if b.objectName() in ("primary", "zoom")
                    else accent
                    if b.objectName() in ("folder", "soft")
                    else fg,
                )
            )
    css = """
    #projectHome QListWidget,#projectHome QLineEdit,#projectHome QComboBox,#projectHome QAbstractItemView {
        background:FIELD; color:FG; alternate-background-color:RAIL; selection-background-color:ACTIVE;
        selection-color:ACCENT; padding:7px; border:1px solid EDGE; border-radius:7px}
    #projectHome QListWidget::item {height:40px;padding-left:8px}
    #projectHome QListWidget::item:hover {background:HOVER}
    #projectHome QComboBox::drop-down {border:0}
    #projectHome QComboBox {min-width:120px}
    QDialog QPlainTextEdit {background:FIELD;color:FG;border:1px solid EDGE;border-radius:7px;padding:6px}
    QDialog QDoubleSpinBox {background:FIELD;color:FG;min-height:32px;padding-left:8px;border:1px solid EDGE;border-radius:6px}
    QScrollBar:horizontal {background:transparent;height:8px}
    QScrollBar::handle:horizontal {background:EDGE;min-width:28px;border-radius:4px}
    QScrollBar::add-line:horizontal,QScrollBar::sub-line:horizontal {width:0}
    QFrame#desktop,QFrame#editor,QFrame#surface,QStackedWidget,QScrollArea {background:BG;border:none}
    QFrame#topbar,QFrame#tabs,QFrame#status {background:RAIL;border-bottom:1px solid EDGE}
    QFrame#rail {background:RAIL;border-right:1px solid EDGE}
    QFrame#status {border-top:1px solid EDGE;border-bottom:none}
    QFrame#inspector {background:PANEL;border-left:1px solid EDGE}
    QFrame#panel {background:PANEL;border:1px solid EDGE;border-radius:9px}
    QFrame#drop {background:SOFT;border:1px dashed ACCENT;border-radius:10px}
    QFrame#drop:hover {background:ACTIVE}
    QSplitter::handle {background:EDGE;width:1px}
    QLabel {color:FG;font-family:'Microsoft YaHei UI';font-size:13px;background:transparent}
    QLabel#wordmark {font:700 19px 'Segoe UI';letter-spacing:1px}
    QLabel#brand {font:700 21px 'Consolas';color:white;background:#4975e8;border-radius:7px}
    QLabel#section {font-size:11px;color:MUTED;padding-left:13px;padding-top:10px}
    QLabel#title {font-size:23px;font-weight:600}
    QLabel#caption {font-size:15px;font-weight:600}
    QLabel#sub,QLabel#project,QLabel#metrics,QLabel#estimate {font-size:12px;color:MUTED}
    QLabel#state,QLabel#badge {font:600 12px 'Segoe UI';color:ACCENT}
    QLabel#badge {background:SOFT;border-radius:4px;padding:3px 8px}
    QPushButton {color:FG;background:PANEL;border:1px solid EDGE;border-radius:6px;padding:7px 13px;font:13px 'Microsoft YaHei UI'}
    QPushButton:hover,QToolButton:hover {background:HOVER;border-color:MUTED}
    QPushButton:pressed {background:ACTIVE}
    QPushButton:disabled {color:MUTED}
    QPushButton#nav,QPushButton#tool,QPushButton#tab {border:0;background:transparent;color:MUTED}
    QPushButton#tool {padding:6px 9px}
    QPushButton#nav {text-align:left;padding:0 12px;font-size:14px}
    QPushButton#nav[small="true"] {padding:0;text-align:center}
    QPushButton#tab {border-radius:0;border-right:1px solid EDGE;border-top:2px solid transparent}
    QPushButton#nav:hover,QPushButton#tool:hover,QPushButton#tab:hover {background:HOVER;color:FG}
    QPushButton#tool:checked {background:ACTIVE;color:ACCENT}
    QPushButton#nav:checked {background:ACTIVE;color:ACCENT;font-weight:600}
    QPushButton#tab:checked {background:BG;color:FG;border-top:2px solid #699aff}
    QPushButton#soft,QPushButton#folder {color:ACCENT;background:SOFT;border:1px solid ACTIVE;padding:9px 14px}
    QPushButton#folder {padding:10px;background:ACTIVE;border-radius:10px}
    QPushButton#soft:hover,QPushButton#folder:hover {background:ACTIVE;border-color:ACCENT}
    QPushButton#primary {background:#416be1;border:none;font-weight:600;color:white;padding:9px 16px}
    QPushButton#primary:hover {background:#537ff7}
    QPushButton::menu-indicator {width:0}
    TitleBar,QFrame#topbar,QFrame#status,QFrame#rail,QFrame#inspector {background:RAIL;border:0}
    QFrame#panel {background:PANEL;border:1px solid EDGE;border-radius:12px}
    QFrame#option,QFrame#tags {background:FIELD;border-radius:8px;border:none}
    QFrame#drop {border-radius:12px;border:1px dashed ACCENT;background:SOFT}
    QFrame#dropTools {border-top:1px solid EDGE;padding-top:4px}
    QLineEdit#tagEntry {background:transparent;color:FG;font:13px 'Microsoft YaHei UI';border:none;padding:4px}
    QPushButton#chip {border:none;color:ACCENT;background:ACTIVE;font:13px Consolas;border-radius:6px;padding:5px 9px}
    QPushButton#chip:hover {background:HOVER}
    QPushButton#nav:checked {border-left:3px solid #699aff;padding-left:9px}
    QPushButton#nav[small="true"]:checked {padding:0}
    QPushButton#project,QPushButton#mini,QPushButton#danger {color:MUTED;background:transparent;border:none;padding:4px 8px}
    QPushButton#project:hover,QPushButton#mini:hover {background:HOVER;color:FG}
    QPushButton#danger:hover {background:rgba(235,75,88,32);color:#ef5860}
    QPushButton#primary {background:qlineargradient(x1:0,y1:0,x2:0,y2:1,stop:0 #4285fa,stop:1 #2563eb);border-radius:8px;border-top:1px solid #69a2ff}
    QPushButton#primary:hover {background:#3b82f6}
    QPushButton#square {background:PANEL;border-radius:9px;padding:0}
    QPushButton#square:hover {background:ACTIVE}
    QPushButton#zoom {background:rgba(34,40,54,225);color:white;border:1px solid rgba(255,255,255,30);border-radius:16px;padding:0}
    QPushButton#zoom:hover {background:#2563eb}
    QLabel#state {color:#25c78c;font-size:11px}
    QLabel#metrics {font:12px Consolas;color:MUTED}
    QSplitter::handle {background:RAIL}
    QDialog,QMessageBox,QInputDialog {background:BG;color:FG}
    QDialog QWidget {color:FG;font-family:'Microsoft YaHei UI';font-size:13px}
    QDialog QAbstractSpinBox {background:FIELD;color:FG;border:1px solid EDGE;border-radius:7px;padding:6px}
    QDialog QLabel#promptHeading {font:600 18px 'Microsoft YaHei UI';color:FG}
    QDialog QLabel#promptText {font:14px 'Microsoft YaHei UI';color:MUTED;padding:3px 0}
    QDialog QPlainTextEdit {background:FIELD;color:FG;border:1px solid EDGE;padding:9px;border-radius:8px;font:13px Consolas}
    QDialog QPushButton {min-width:54px;padding:1px 13px;border-radius:8px}
    QDialog QPushButton#action {min-width:30px;padding:1px 10px}
    QDialog QPushButton#primary,QDialog PrimaryPushButton {color:white;background:#2563eb;border:0;padding:1px 13px}
    QDialog QPushButton#primary:hover,QDialog PrimaryPushButton:hover {background:#3b82f6}
    QDialog QAbstractItemView {outline:0;selection-color:FG;selection-background-color:ACTIVE}
    QDialog QComboBox::drop-down {border:0;background:transparent;width:28px}
    QDialog QSpinBox::up-button,QDialog QSpinBox::down-button {background:transparent;border:0;width:24px}
    QDialog QComboBox QAbstractItemView {color:FG;background:PANEL;border:1px solid EDGE}
    QDialog QTreeWidget::item:hover,QDialog QListWidget::item:hover {background:HOVER}
    QDialog QLineEdit:focus,QDialog QPlainTextEdit:focus,QDialog QComboBox:focus,QDialog QSpinBox:focus {border:1px solid ACCENT}
    QDialog QHeaderView::section {font-weight:600}
    QDialog QCheckBox {spacing:8px;padding:4px}
    QDialog QCheckBox::indicator,QDialog QTreeView::indicator {width:15px;height:15px;border-radius:4px}
    QDialog QCheckBox::indicator:unchecked,QDialog QTreeView::indicator:unchecked {background:FIELD;border:1px solid MUTED}
    QDialog QCheckBox::indicator:checked,QDialog QTreeView::indicator:checked {background:#3267e8;border:1px solid #3267e8}
    QDialog QTreeView::indicator:indeterminate {background:ACTIVE;border:1px solid ACCENT}
    QDialog QTreeView::item:selected,QDialog QListWidget::item:selected {background:ACTIVE;color:FG}
    QDialog QTableView QTableCornerButton::section {background:RAIL;border:0}
    QScrollBar::add-page:vertical,QScrollBar::sub-page:vertical,QScrollBar::add-page:horizontal,QScrollBar::sub-page:horizontal {background:transparent}
    QDialog QToolButton::menu-indicator {width:0}
    QDialog QToolButton:hover {background:HOVER}
    QDialog QTableView#sourceDiff {font:13px Consolas}
    QDialog QTabWidget QWidget#formPage {background:PANEL}
    QDialog QToolTip {background:PANEL;color:FG;border:1px solid EDGE;padding:6px}
    QDialog QLabel#dialogGlyph {background:SOFT;border-radius:11px}
    QDialog QLabel#dialogHint {color:MUTED;font-size:12px}
    QDialog QWidget#formPage {background:PANEL}
    QDialog QScrollArea#canvas {background:RAIL;border-radius:10px}
    QDialog QTextEdit#codeView {background:FIELD;color:FG;border:1px solid EDGE;border-radius:9px;font:13px Consolas;padding:12px}
    QDialog QTabWidget::pane {background:PANEL;border:1px solid EDGE;border-radius:6px}
    QDialog QTabBar::tab {background:RAIL;color:MUTED;border:0;padding:11px 16px}
    QDialog QTabBar::tab:selected {background:PANEL;color:ACCENT;border-top:2px solid ACCENT}
    QDialog QComboBox,QDialog QSpinBox,QDialog QLineEdit,QDialog QTextBrowser,
    QDialog QToolButton,QDialog QTableView,QDialog QTreeWidget,QDialog QTableWidget,QDialog QListWidget {background:FIELD;color:FG;alternate-background-color:PANEL;border:1px solid EDGE;border-radius:6px;padding:7px;selection-background-color:ACTIVE;selection-color:FG}
    QDialog QTreeWidget::item {height:30px}
    QDialog QListWidget::item {padding:5px}
    QDialog QListWidget#paperPages::item {padding:0;border:0;background:transparent}
    QDialog QListWidget#paperPages {background:RAIL;padding:0;border:0}
    QDialog QHeaderView::section {background:RAIL;color:MUTED;padding:8px 5px;border:0;border-right:1px solid EDGE}
    QMenu {background:PANEL;color:FG;border:1px solid EDGE;padding:5px}
    QMenu::item {padding:8px 22px}
    QMenu::item:selected {background:ACTIVE;color:FG}
    QScrollBar:vertical {background:transparent;width:8px}
    QScrollBar::handle:vertical {background:EDGE;border-radius:4px;min-height:32px}
    QScrollBar::handle:vertical:hover {background:MUTED}
    QScrollBar::add-line:vertical,QScrollBar::sub-line:vertical {height:0}
    """
    for key, value in [
        ("BG", bg),
        ("RAIL", rail),
        ("PANEL", panel),
        ("EDGE", edge),
        ("FIELD", field),
        ("FG", fg),
        ("MUTED", muted),
        ("HOVER", hover),
        ("ACTIVE", active),
        ("ACCENT", accent),
        ("SOFT", soft),
    ]:
        css = css.replace(key, value)
    from pathlib import Path

    assets = (Path(__file__).resolve().parents[3] / "assets").as_posix()
    css += (
        'QDialog QComboBox::down-arrow,QDialog QSpinBox::down-arrow {image:url("'
        + assets
        + '/down.svg");width:14px;height:14px;}'
    )
    css += 'QDialog QSpinBox::up-arrow {image:url("' + assets + '/up.svg");width:14px;height:14px;}'
    css += (
        'QDialog QTreeView::indicator:checked,QDialog QCheckBox::indicator:checked {image:url("'
        + assets
        + '/check.svg");}'
    )
    css += 'QDialog QTreeView::indicator:indeterminate {image:url("' + assets + '/partial.svg");}'
    if has_custom:
        for source, dest in [
            ("#416be1", base),
            ("#699aff", accent),
            ("#3267e8", base),
            ("#2563eb", base),
            ("#4285fa", blend(base, "#ffffff", 0.09)),
            ("#69a2ff", blend(base, "#ffffff", 0.25)),
            ("#537ff7", blend(base, "#000000", 0.07)),
            ("#3b82f6", blend(base, "#000000", 0.10)),
        ]:
            css = css.replace(source, dest)
    w.setStyleSheet(css)
    w.pages.setStyleSheet(css)
    w.titleBar.setStyleSheet("TitleBar {background:" + rail + ";} " + css)
    for edit in [
        w.indirs_edit,
        w.excludes_edit,
        w.title_edit,
        w.exts_edit,
        w.comment_chars_edit,
        w.outfile_edit,
        w.template_edit,
    ]:
        edit.setStyleSheet(
            'QTextEdit,QLineEdit{font:13px "Microsoft YaHei UI";background:'
            + field
            + ";color:"
            + fg
            + ";border:1px solid "
            + edge
            + ";border-radius:6px;padding:6px} QTextEdit:focus,QLineEdit:focus{border:1px solid "
            + accent
            + "}"
        )
    w.indirs_edit.setStyleSheet(
        "QTextEdit{background:transparent;color:"
        + fg
        + ';border:0;font:14px "Microsoft YaHei UI";padding:9px 0}'
    )
    w.estimate.setStyleSheet("color:" + muted + ";font-size:12px")
    w.excludes_edit.setStyleSheet(
        "QTextEdit{background:transparent;color:"
        + fg
        + ';border:none;padding:4px;font:13px "Microsoft YaHei UI"}'
    )
    w.status_label.setStyleSheet("color:" + muted + ";font-size:12px")
