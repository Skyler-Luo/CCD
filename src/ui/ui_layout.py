# -*- coding: utf-8 -*-
"""
UI 布局装配模块
负责主窗口静态组件的创建和排版布局，与逻辑解耦
"""

import os
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QWidget, QFrame, QVBoxLayout, QHBoxLayout, QGridLayout
from qfluentwidgets import (
    PushButton,
    LineEdit,
    TextEdit,
    DoubleSpinBox,
    ComboBox,
    CheckBox,
    HorizontalSeparator,
    BodyLabel,
    StrongBodyLabel,
)


class GeneratorWindowUI:
    """主窗口 UI 布局装配类"""

    def setup_ui(self, window):
        from PyQt5.QtWidgets import QLabel

        window.indirs_edit = TextEdit()
        window.excludes_edit = TextEdit()
        for box in (window.indirs_edit, window.excludes_edit):
            box.setAcceptRichText(False)
        window.exts_edit = LineEdit()
        window.comment_chars_edit = LineEdit()
        window.encoding_combo = ComboBox()
        window.encoding_combo.addItems(["自动", "utf-8", "utf-8-sig", "gbk", "gb18030", "utf-16", "utf-32"])
        window.theme_combo = ComboBox()
        window.theme_combo.addItems(["系统自适应", "浅色模式", "深色模式"])
        window.title_edit = LineEdit()
        window.title_edit.setText("软件著作权程序鉴别材料生成器V1.0")
        window.title_align_combo = ComboBox()
        window.title_align_combo.addItems(["左对齐", "居中", "右对齐"])
        window.outfile_edit = LineEdit()
        window.outfile_edit.setText(os.path.abspath("code.docx"))
        window.template_edit = LineEdit()
        window.template_edit.setPlaceholderText("使用默认 A4，或选择 Word 模板")
        window.skip_blank_check = CheckBox("过滤空行")
        window.skip_comment_check = CheckBox("过滤注释")
        window.skip_blank_check.setChecked(True)
        window.skip_comment_check.setChecked(True)
        window.pages_60_check = CheckBox("前 30 页 + 后 30 页")
        window.export_pdf_check = CheckBox("同时导出 PDF")
        window.summary_title = StrongBodyLabel("尚未执行任务")
        window.summary_body = QLabel()
        window.summary_body.setWordWrap(True)
        window.summary_body.setTextInteractionFlags(Qt.TextSelectableByMouse)
        window.status_label = QLabel("就绪")
        for label in (window.summary_body, window.status_label):
            label.setTextFormat(Qt.PlainText)
        for hidden in (
            window.exts_edit,
            window.comment_chars_edit,
            window.skip_blank_check,
            window.skip_comment_check,
            window.pages_60_check,
            window.export_pdf_check,
            window.theme_combo,
        ):
            hidden.setParent(window)
            hidden.hide()

        # 7. 排版设置卡片
        style_group = QFrame()
        style_group.setObjectName("panel")
        style_layout = QVBoxLayout(style_group)
        style_layout.setSpacing(12)

        # === 字体设置 ===
        font_section = StrongBodyLabel("字体设置")
        font_section.setStyleSheet("font-size: 12px; margin-top: 4px;")
        style_layout.addWidget(font_section)

        font_grid = QGridLayout()
        font_grid.setHorizontalSpacing(12)
        font_grid.setVerticalSpacing(10)
        font_grid.setColumnStretch(1, 1)
        font_grid.setColumnMinimumWidth(0, 120)
        style_layout.addLayout(font_grid)

        from PyQt5.QtGui import QFontDatabase

        families = list(
            dict.fromkeys(
                [
                    "Consolas",
                    "宋体",
                    "微软雅黑",
                    "黑体",
                    "仿宋",
                    "楷体",
                    "Arial",
                    "Courier New",
                    "Times New Roman",
                ]
                + [f for f in QFontDatabase().families() if not f.startswith("@")]
            )
        )
        window.font_name_edit = ComboBox()
        window.font_name_edit.addItems(families)
        window.font_name_edit.setCurrentText("Consolas")
        window.font_name_edit.setMinimumHeight(32)
        font_grid.addWidget(BodyLabel("正文字体"), 0, 0)
        font_grid.addWidget(window.font_name_edit, 0, 1)

        window.font_size_spin = DoubleSpinBox()
        window.font_size_spin.setRange(1.0, 72.0)
        window.font_size_spin.setValue(10.5)
        window.font_size_spin.setMinimumHeight(32)
        font_grid.addWidget(BodyLabel("正文字号"), 1, 0)
        font_grid.addWidget(window.font_size_spin, 1, 1)

        window.header_font_combo = ComboBox()
        window.header_font_combo.addItems(families)
        window.header_font_combo.setCurrentText("宋体")
        window.header_font_combo.setMinimumHeight(32)
        font_grid.addWidget(BodyLabel("页眉与页脚字体"), 2, 0)
        font_grid.addWidget(window.header_font_combo, 2, 1)

        window.header_font_size_spin = DoubleSpinBox()
        window.header_font_size_spin.setRange(1.0, 72.0)
        window.header_font_size_spin.setValue(10.5)
        window.header_font_size_spin.setMinimumHeight(32)
        font_grid.addWidget(BodyLabel("页眉与页脚字号"), 3, 0)
        font_grid.addWidget(window.header_font_size_spin, 3, 1)

        # 分隔线
        style_layout.addSpacing(8)
        style_layout.addWidget(HorizontalSeparator())
        style_layout.addSpacing(8)

        # === 段落设置 ===
        para_section = StrongBodyLabel("段落设置")
        para_section.setStyleSheet("font-size: 12px;")
        style_layout.addWidget(para_section)

        para_grid = QGridLayout()
        para_grid.setHorizontalSpacing(12)
        para_grid.setVerticalSpacing(10)
        para_grid.setColumnStretch(1, 1)
        para_grid.setColumnMinimumWidth(0, 120)
        style_layout.addLayout(para_grid)

        window.space_before_spin = DoubleSpinBox()
        window.space_before_spin.setRange(0.0, 72.0)
        window.space_before_spin.setValue(0.0)
        window.space_before_spin.setMinimumHeight(32)
        para_grid.addWidget(BodyLabel("段前间距（磅）"), 0, 0)
        para_grid.addWidget(window.space_before_spin, 0, 1)

        window.space_after_spin = DoubleSpinBox()
        window.space_after_spin.setRange(0.0, 72.0)
        window.space_after_spin.setValue(2.3)
        window.space_after_spin.setMinimumHeight(32)
        para_grid.addWidget(BodyLabel("段后间距（磅）"), 1, 0)
        para_grid.addWidget(window.space_after_spin, 1, 1)

        window.line_spacing_spin = DoubleSpinBox()
        window.line_spacing_spin.setRange(1.0, 72.0)
        window.line_spacing_spin.setValue(10.5)
        window.line_spacing_spin.setMinimumHeight(32)
        para_grid.addWidget(BodyLabel("固定行距（磅）"), 2, 0)
        para_grid.addWidget(window.line_spacing_spin, 2, 1)

        # 分隔线
        style_layout.addSpacing(8)
        style_layout.addWidget(HorizontalSeparator())
        style_layout.addSpacing(8)

        # === 页面边距 ===
        margin_section = StrongBodyLabel("页面边距")
        margin_section.setStyleSheet("font-size: 12px;")
        style_layout.addWidget(margin_section)

        window.margin_grid = margin_grid = QGridLayout()
        margin_grid.setHorizontalSpacing(12)
        margin_grid.setVerticalSpacing(10)
        margin_grid.setColumnStretch(1, 1)
        margin_grid.setColumnStretch(3, 1)
        margin_grid.setColumnMinimumWidth(0, 50)
        margin_grid.setColumnMinimumWidth(2, 50)
        style_layout.addLayout(margin_grid)

        window.top_margin_spin = DoubleSpinBox()
        window.top_margin_spin.setRange(0.0, 10.0)
        window.top_margin_spin.setValue(2.5)
        window.top_margin_spin.setSingleStep(0.1)
        window.top_margin_spin.setDecimals(2)
        window.top_margin_spin.setSuffix(" cm")
        window.top_margin_spin.setMinimumHeight(32)
        margin_grid.addWidget(BodyLabel("上边距"), 0, 0)
        margin_grid.addWidget(window.top_margin_spin, 0, 1)

        window.bottom_margin_spin = DoubleSpinBox()
        window.bottom_margin_spin.setRange(0.0, 10.0)
        window.bottom_margin_spin.setValue(2.5)
        window.bottom_margin_spin.setSingleStep(0.1)
        window.bottom_margin_spin.setDecimals(2)
        window.bottom_margin_spin.setSuffix(" cm")
        window.bottom_margin_spin.setMinimumHeight(32)
        margin_grid.addWidget(BodyLabel("下边距"), 0, 2)
        margin_grid.addWidget(window.bottom_margin_spin, 0, 3)

        window.left_margin_spin = DoubleSpinBox()
        window.left_margin_spin.setRange(0.0, 10.0)
        window.left_margin_spin.setValue(2.5)
        window.left_margin_spin.setSingleStep(0.1)
        window.left_margin_spin.setDecimals(2)
        window.left_margin_spin.setSuffix(" cm")
        window.left_margin_spin.setMinimumHeight(32)
        margin_grid.addWidget(BodyLabel("左边距"), 1, 0)
        margin_grid.addWidget(window.left_margin_spin, 1, 1)

        window.right_margin_spin = DoubleSpinBox()
        window.right_margin_spin.setRange(0.0, 10.0)
        window.right_margin_spin.setValue(2.5)
        window.right_margin_spin.setSingleStep(0.1)
        window.right_margin_spin.setDecimals(2)
        window.right_margin_spin.setSuffix(" cm")
        window.right_margin_spin.setMinimumHeight(32)
        margin_grid.addWidget(BodyLabel("右边距"), 1, 2)
        margin_grid.addWidget(window.right_margin_spin, 1, 3)

        window.header_distance_spin = DoubleSpinBox()
        window.header_distance_spin.setRange(0.0, 10.0)
        window.header_distance_spin.setValue(1.5)
        window.header_distance_spin.setSingleStep(0.1)
        window.header_distance_spin.setDecimals(2)
        window.header_distance_spin.setSuffix(" cm")
        window.header_distance_spin.setMinimumHeight(32)
        margin_grid.addWidget(BodyLabel("页眉距离"), 2, 0)
        margin_grid.addWidget(window.header_distance_spin, 2, 1)

        window.footer_distance_spin = DoubleSpinBox()
        window.footer_distance_spin.setRange(0.0, 10.0)
        window.footer_distance_spin.setValue(1.75)
        window.footer_distance_spin.setSingleStep(0.1)
        window.footer_distance_spin.setDecimals(2)
        window.footer_distance_spin.setSuffix(" cm")
        window.footer_distance_spin.setMinimumHeight(32)
        margin_grid.addWidget(BodyLabel("页脚距离"), 2, 2)
        margin_grid.addWidget(window.footer_distance_spin, 2, 3)
        window.margin_fields = [margin_grid.itemAt(i).widget() for i in range(margin_grid.count())]
        for editor in window.margin_fields[1::2]:
            # Qt's Windows/offscreen styles reserve very different space for steppers.
            editor.setMinimumWidth(154)
        window.margin_columns = 2

        # 分隔线
        style_layout.addSpacing(8)
        style_layout.addWidget(HorizontalSeparator())
        style_layout.addSpacing(8)

        # === 页码格式 ===
        page_section = StrongBodyLabel("页码格式")
        page_section.setStyleSheet("font-size: 12px;")
        style_layout.addWidget(page_section)

        page_grid = QGridLayout()
        page_grid.setHorizontalSpacing(12)
        page_grid.setVerticalSpacing(10)
        page_grid.setColumnStretch(1, 1)
        page_grid.setColumnMinimumWidth(0, 120)
        style_layout.addLayout(page_grid)

        window.page_number_combo = ComboBox()
        window.page_number_combo.addItems(
            [
                "{page}",
                "第 {page} 页 共 {total} 页",
                "{page} / {total}",
                "Page {page} of {total}",
                "自定义...",
            ]
        )
        window.page_number_combo.setMinimumHeight(32)

        window.custom_page_number_edit = LineEdit()
        window.custom_page_number_edit.setPlaceholderText("使用 {page} 和 {total} 作为占位符")
        window.custom_page_number_edit.setMinimumHeight(32)
        window.custom_page_number_edit.setVisible(False)
        page_grid.addWidget(BodyLabel("格式"), 0, 0)
        page_grid.addWidget(window.page_number_combo, 0, 1)
        page_grid.addWidget(window.custom_page_number_edit, 1, 1)

        window.page_loc_combo = ComboBox()
        window.page_loc_combo.addItems(["页眉", "页脚"])
        window.page_loc_combo.setCurrentText("页眉")
        window.page_loc_combo.setMinimumHeight(32)
        page_grid.addWidget(BodyLabel("页码位置"), 2, 0)
        page_grid.addWidget(window.page_loc_combo, 2, 1)

        window.page_align_combo = ComboBox()
        window.page_align_combo.addItems(["左对齐", "居中", "右对齐"])
        window.page_align_combo.setCurrentText("右对齐")
        window.page_align_combo.setMinimumHeight(32)
        page_grid.addWidget(BodyLabel("页码对齐"), 3, 0)
        page_grid.addWidget(window.page_align_combo, 3, 1)

        # 恢复默认按钮
        style_layout.addSpacing(8)
        style_btn_row = QWidget()
        style_btn_layout = QHBoxLayout(style_btn_row)
        style_btn_layout.setContentsMargins(0, 0, 0, 0)
        style_btn_layout.setSpacing(8)
        window.reset_style_btn = PushButton("恢复默认")
        window.reset_style_btn.setMinimumHeight(32)
        style_btn_layout.addWidget(window.reset_style_btn)
        style_btn_layout.addStretch(1)
        style_layout.addWidget(style_btn_row)

        window.styles_panel = style_group
        style_layout.setContentsMargins(20, 18, 20, 18)
        window.reset_style_btn.clicked.connect(window.reset_style_defaults)
        window.outfile_edit.textChanged.connect(window._update_summary)
        window.indirs_edit.textChanged.connect(window._update_summary)
        window.indirs_edit.textChanged.connect(window.schedule_extension_scan)
        window.exts_edit.textChanged.connect(window._update_summary)
        window.comment_chars_edit.textChanged.connect(window._update_summary)
        window.excludes_edit.textChanged.connect(window._update_summary)
        window.excludes_edit.textChanged.connect(window.schedule_extension_scan)
        window.encoding_combo.currentTextChanged.connect(window._update_summary)
        window.skip_blank_check.toggled.connect(window._update_summary)
        window.skip_comment_check.toggled.connect(window._update_summary)
        window.pages_60_check.toggled.connect(window._update_summary)

        window.title_align_combo.currentTextChanged.connect(
            lambda: window._validate_header_footer_positions("title_align")
        )
        window.title_align_combo.currentTextChanged.connect(window._update_summary)
        window.page_loc_combo.currentTextChanged.connect(
            lambda: window._validate_header_footer_positions("page_loc")
        )
        window.page_loc_combo.currentTextChanged.connect(window._update_summary)
        window.page_align_combo.currentTextChanged.connect(
            lambda: window._validate_header_footer_positions("page_align")
        )
        window.page_align_combo.currentTextChanged.connect(window._update_summary)

        window.page_number_combo.currentTextChanged.connect(window._on_page_number_format_changed)
        window.theme_combo.currentTextChanged.connect(window._on_theme_changed)

        for widget in (window.indirs_edit, window.excludes_edit):
            widget.installEventFilter(window)
