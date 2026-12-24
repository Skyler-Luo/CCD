# -*- coding: utf-8 -*-
"""
UI主窗口模块
包含主界面窗口和启动函数
"""

import os
import sys
import time

# 抑制 libpng 警告
os.environ["QT_LOGGING_RULES"] = "*.debug=false;qt.qpa.*=false"

from PyQt5.QtCore import QEvent, Qt, QTimer, QUrl
from PyQt5.QtGui import QDesktopServices, QIcon, QFont
from PyQt5.QtWidgets import QApplication, QFileDialog, QDialog
from qfluentwidgets import InfoBar, InfoBarPosition, setTheme, Theme, isDarkTheme

from src.core.code_processor import (
    path_lines,
    normalize_items,
    normalize_exts,
    normalize_paths,
    LANGUAGE_BY_EXT,
)
from .workspace import Workspace
from .studio import Studio
from src.core.studio import Options
from dataclasses import asdict
from datetime import datetime
from src.ui.ui_tasks import GenerateWorker, ExtensionScanWorker
from src.ui.ui_layout import GeneratorWindowUI
from src.ui.dialogs import ExtensionSelectDialog, CommentPrefixDialog, LogViewDialog, COMMENT_PREFIX_BY_LANG
from src.utils.logger import get_logger
from src.utils.theme_utils import set_window_dark_title_bar

from qframelesswindow import FramelessMainWindow

from src.ui.prompts import Messages as QMessageBox


from .pages.commands import Commands
from .pages.inspection import Inspection


class GeneratorWindow(Commands, Inspection, Studio, Workspace, FramelessMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("软著源代码文档生成器")
        self.resize(1020, 720)

        # 设置窗口图标
        project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        icon_path = os.path.join(project_root, "assets", "logo.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        self.worker = None
        self.ext_worker = None
        self.pending_ext_scan = False
        self.available_exts = []
        self.available_files = []  # 存储可用文件列表
        self.selected_files = []  # 存储用户选择的文件列表
        self.file_selection_explicit = False
        self.file_order = []  # 存储文件顺序
        self.last_scan_count = 0
        self.last_stats = None  # 存储上次统计的详细信息
        self.ext_scan_timer = QTimer(self)
        self.ext_scan_timer.setSingleShot(True)
        self.ext_scan_timer.timeout.connect(self.start_extension_scan)

        # 初始化日志
        self.logger = get_logger("GUI")
        self.logger.info("=" * 50)
        self.logger.info("软著源代码文档生成器启动")
        self.logger.info("=" * 50)

        # 装配 UI 布局
        self.ui = GeneratorWindowUI()
        self.options = Options()
        self.ui.setup_ui(self)
        setTheme(Theme.AUTO)
        self.setup_workspace()
        from .prompts import DialogStyle

        self.dialog_style = DialogStyle(self)
        QApplication.instance().installEventFilter(self.dialog_style)
        self.setup_studio()
        self.setup_actions()
        self.apply_theme_stylesheet()
        self._update_summary()

    def _on_page_number_format_changed(self, text):
        """当页码格式改变时显示/隐藏自定义输入框"""
        if text == "自定义...":
            self.custom_page_number_edit.setVisible(True)
        else:
            self.custom_page_number_edit.setVisible(False)

    def _validate_header_footer_positions(self, changed_source):
        """
        验证和自动调整页眉标题和页码位置，防止重叠
        changed_source 可以是 'title_align', 'page_loc', 'page_align'
        """
        if getattr(self, "applying", False) or self.page_loc_combo.currentText() == "页脚":
            return

        t_align = self.title_align_combo.currentText()
        p_align = self.page_align_combo.currentText()

        if t_align == p_align:
            # 冲突了，需要调整
            aligns = ["左对齐", "居中", "右对齐"]
            aligns.remove(t_align)

            if changed_source == "title_align":
                # 用户改了标题，调整页码
                next_align = "右对齐" if "右对齐" in aligns else aligns[0]
                self.page_align_combo.blockSignals(True)
                self.page_align_combo.setCurrentText(next_align)
                self.page_align_combo.blockSignals(False)
                self._notify(
                    "warning", "对齐方式冲突", f"标题和页码不能在同一位置，已自动将页码调整为【{next_align}】"
                )
            else:
                # 用户改了页码，调整标题
                next_align = "左对齐" if "左对齐" in aligns else aligns[0]
                self.title_align_combo.blockSignals(True)
                self.title_align_combo.setCurrentText(next_align)
                self.title_align_combo.blockSignals(False)
                self._notify(
                    "warning", "对齐方式冲突", f"标题和页码不能在同一位置，已自动将标题调整为【{next_align}】"
                )

    def add_indir(self):
        directory = QFileDialog.getExistingDirectory(self, "选择源码目录", os.getcwd())
        if directory:
            self.import_paths([directory])

    def add_exclude_dir(self):
        directory = QFileDialog.getExistingDirectory(self, "选择排除目录", os.getcwd())
        if directory:
            self._append_line(self.excludes_edit, directory)

    def add_exclude_file(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "选择排除文件", os.getcwd())
        if file_path:
            self._append_line(self.excludes_edit, file_path)

    def load_gitignore_excludes(self):
        indirs = path_lines(self.indirs_edit.toPlainText())
        if not indirs:
            self._notify("warning", "未选择源码目录", "请先添加源码目录")
            return
        self.options.gitignore = not self.options.gitignore
        self.scope_changed()
        self.schedule_extension_scan()
        self._notify(
            "success",
            "已启用 .gitignore" if self.options.gitignore else "已停用 .gitignore",
            "每次扫描和导出都会重新计算排除规则" if self.options.gitignore else "仍会保留手动设置的排除路径",
        )

    def choose_outfile(self):
        file_path, _ = QFileDialog.getSaveFileName(
            self, "选择输出文件", self.outfile_edit.text() or os.getcwd(), "Word 文档 (*.docx)"
        )
        if file_path:
            file_path = os.path.normpath(file_path)
            if not file_path.lower().endswith(".docx"):
                file_path += ".docx"
            self.outfile_edit.setText(file_path)

    def choose_template(self):
        file_path, _ = QFileDialog.getOpenFileName(self, "选择模板文件", os.getcwd(), "Word 文档 (*.docx)")
        if file_path:
            file_path = os.path.normpath(file_path)
            self.template_edit.setText(file_path)

    def open_output_dir(self):
        path = self.outfile_edit.text().strip()
        if not path:
            self._notify("warning", "输出路径为空", "请先选择或填写输出文件路径")
            return
        directory = os.path.dirname(path) or os.getcwd()
        if not os.path.isdir(directory):
            self._notify("warning", "输出目录不存在", directory)
            return
        self.logger.info(f"打开输出目录: {directory}")
        QDesktopServices.openUrl(QUrl.fromLocalFile(directory))

    def view_logs(self):
        """打开日志查看对话框"""
        self.logger.info("打开日志查看对话框")
        dialog = LogViewDialog(self)
        dialog.exec_()

    def _append_line(self, widget, text):
        """追加单行文本到widget（格式化为本地路径格式并去重）"""
        norm_text = os.path.normpath(text.strip())
        current = widget.toPlainText().strip()
        if current:
            lines = [os.path.normpath(line.strip()) for line in current.splitlines() if line.strip()]
            if norm_text not in lines:
                lines.append(norm_text)
            widget.setText("\n".join(lines))
        else:
            widget.setText(norm_text)

    def _append_lines(self, widget, lines):
        """追加多行文本到widget（格式化为本地路径格式并去重）"""
        current = [
            os.path.normpath(item.strip()) for item in path_lines(widget.toPlainText()) if item.strip()
        ]
        norm_lines = [os.path.normpath(item.strip()) for item in lines if item.strip()]

        merged = []
        for item in current + norm_lines:
            if item not in merged:
                merged.append(item)
        widget.setText("\n".join(merged))

    def build_config(self):
        indirs = path_lines(self.indirs_edit.toPlainText())
        exts = normalize_exts(normalize_items(self.exts_edit.text()))
        comment_chars = normalize_items(self.comment_chars_edit.text())
        excludes = path_lines(self.excludes_edit.toPlainText())
        title = self.title_edit.text().strip() or "软件著作权程序鉴别材料生成器V1.0"
        outfile = self.outfile_edit.text().strip() or os.path.abspath("code.docx")
        if not outfile.lower().endswith(".docx"):
            outfile += ".docx"
        template_path = self.template_edit.text().strip() or None
        encoding = self.encoding_combo.currentText().strip() or "utf-8"
        if encoding == "自动":
            encoding = "auto"

        # 获取页码格式
        page_number_format = self.page_number_combo.currentText()
        if page_number_format == "自定义...":
            page_number_format = self.custom_page_number_edit.text().strip() or "{page}"

        return {
            "options": asdict(self.options),
            "title": title,
            "indirs": indirs,
            "exts": exts,
            "comment_chars": comment_chars,
            "font_name": self.font_name_edit.currentText().strip() or "Consolas",
            "font_size": self.font_size_spin.value(),
            "space_before": self.space_before_spin.value(),
            "space_after": self.space_after_spin.value(),
            "line_spacing": self.line_spacing_spin.value(),
            "excludes": excludes,
            "outfile": outfile,
            "template_path": template_path,
            "skip_blank_lines": self.skip_blank_check.isChecked(),
            "skip_comment_lines": self.skip_comment_check.isChecked(),
            "encoding": encoding,
            "header_font": self.header_font_combo.currentText().strip() or "宋体",
            "header_font_size": self.header_font_size_spin.value(),
            "top_margin": self.top_margin_spin.value(),
            "bottom_margin": self.bottom_margin_spin.value(),
            "left_margin": self.left_margin_spin.value(),
            "right_margin": self.right_margin_spin.value(),
            "header_distance": self.header_distance_spin.value(),
            "footer_distance": self.footer_distance_spin.value(),
            "page_number_format": page_number_format,
            "selected_files": list(self.selected_files) if self.file_selection_explicit else None,
            "pages_60_mode": self.pages_60_check.isChecked(),
            "export_pdf": self.export_pdf_check.isChecked(),
            "header_title_align": self.title_align_combo.currentText().strip() or "左对齐",
            "page_number_position": self.page_loc_combo.currentText().strip() or "页眉",
            "page_number_align": self.page_align_combo.currentText().strip() or "右对齐",
        }

    def schedule_extension_scan(self):
        if self.ext_scan_timer.isActive():
            self.ext_scan_timer.stop()
        self.ext_scan_timer.start(300)

    def start_extension_scan(self):
        if self.ext_worker and self.ext_worker.isRunning():
            self.pending_ext_scan = True
            return
        config = self.build_config()
        if not config["indirs"]:
            self.available_exts = []
            return
        excludes = normalize_paths(config["excludes"])
        self.ext_worker = ExtensionScanWorker(config["indirs"], excludes, self.options.gitignore)
        self.ext_worker.finished.connect(self.finish_extensions)
        self.ext_worker.start()

    def finish_extensions(self):
        job = self.sender()
        if getattr(self, "closing_after_scan", False) and job is self.ext_worker:
            self.closing_after_scan = False
            self.ext_worker = None
            job.deleteLater()
            QTimer.singleShot(0, self.close)
            return
        if job is self.ext_worker:
            if job.error:
                self.handle_extension_scan_failed(job.error)
            elif job.indirs == self.build_config()["indirs"]:
                self.handle_extension_scan_finished(job.value)
            elif self.pending_ext_scan:
                self.pending_ext_scan = False
                self.ext_scan_timer.start(80)
        job.deleteLater()
        if job is self.ext_worker:
            self.ext_worker = None

    def handle_extension_scan_finished(self, exts):
        self.available_exts = exts
        if self.pending_ext_scan:
            self.pending_ext_scan = False
            self.ext_scan_timer.start(80)

    def handle_extension_scan_failed(self, message):
        self._notify("warning", "后缀扫描失败", message)
        if self.pending_ext_scan:
            self.pending_ext_scan = False
            self.ext_scan_timer.start(80)

    def open_extension_dialog(self):
        if not self.available_exts:
            self._notify("warning", "暂无可选后缀", "请先添加源码目录以自动收集后缀")
            return
        current = set(normalize_exts(normalize_items(self.exts_edit.text())))
        dialog = ExtensionSelectDialog(self.available_exts, current, self)
        if dialog.exec_() == QDialog.Accepted:
            selected = dialog.get_selected()
            self.exts_edit.setText(", ".join(selected))

    def _get_available_languages(self):
        langs = []
        for ext in self.available_exts:
            lang = LANGUAGE_BY_EXT.get(ext)
            if lang and lang in COMMENT_PREFIX_BY_LANG and lang not in langs:
                langs.append(lang)
        if not langs:
            langs = sorted(COMMENT_PREFIX_BY_LANG.keys())
        return langs

    def _get_selected_languages_from_prefixes(self):
        current_prefixes = normalize_items(self.comment_chars_edit.text())
        selected_langs = []
        for lang, prefixes in COMMENT_PREFIX_BY_LANG.items():
            if any(prefix in current_prefixes for prefix in prefixes):
                selected_langs.append(lang)
        return selected_langs

    def open_comment_prefix_dialog(self):
        langs = self._get_available_languages()
        dialog = CommentPrefixDialog(langs, self._get_selected_languages_from_prefixes(), self)
        if dialog.exec_() == QDialog.Accepted:
            prefixes = dialog.get_selected_prefixes()
            self.comment_chars_edit.setText(", ".join(prefixes))

    def open_file_select_dialog(self):
        self.start_worker("tree")

    def _update_summary(self):
        config = self.build_config()
        indir_count = len(config["indirs"])
        ext_count = len(config["exts"])
        exclude_count = len(config["excludes"])
        filters = []
        if config["skip_blank_lines"]:
            filters.append("空行")
        if config["skip_comment_lines"]:
            filters.append("注释")
        filter_text = "、".join(filters) if filters else "无"
        output_path = config["outfile"]
        if output_path:
            output_path = os.path.abspath(output_path)
        else:
            output_path = "未设置"

        summary = [
            "源码目录：{} 个".format(indir_count),
            "文件后缀：{} 个".format(ext_count) if ext_count else "文件后缀：未填写",
            "排除路径：{} 条".format(exclude_count),
            "过滤规则：{}".format(filter_text),
            "输出路径：{}".format(output_path),
            "上次扫描：{} 个文件".format(self.last_scan_count),
        ]

        if self.file_selection_explicit or self.selected_files:
            summary.append("已选文件：{} 个".format(len(self.selected_files)))

        if self.last_stats:
            summary.append("原始总行数：{} 行".format(self.last_stats.get("raw_lines", 0)))
            summary.append("代码行数：{} 行".format(self.last_stats.get("code_lines", 0)))
            summary.append("注释行数：{} 行".format(self.last_stats.get("comment_lines", 0)))
            summary.append("空行数：{} 行".format(self.last_stats.get("blank_lines", 0)))
            summary.append("过滤后行数：{} 行".format(self.last_stats.get("total_lines", 0)))

        if self.options.gitignore:
            summary.append("按 .gitignore 动态排除文件")
        if self.options.redact:
            summary.append("输出副本脱敏已启用")
        if self.options.ranges:
            summary.append("自定义页码：" + self.options.ranges)
        elif config["pages_60_mode"]:
            summary.append("60页模式：已启用")

        self.summary_body.setToolTip(output_path)
        self.outfile_edit.setToolTip(output_path)
        self.template_edit.setToolTip(config.get("template_path") or "默认 A4")
        self.indirs_edit.setToolTip("\n".join(config["indirs"]))
        summary[4] = "输出路径：" + self.summary_body.fontMetrics().elidedText(
            output_path, Qt.ElideMiddle, max(210, self.summary_body.width() - 82)
        )
        self.summary_body.setText("\n".join(summary))
        if hasattr(self, "paper"):
            self.changed_config()
            if hasattr(self, "ignore_button"):
                self.ignore_button.setChecked(self.options.gitignore)
            self.paper.update()
            self.paper.schedule()
            self.metrics.setText(
                f"{len(self.selected_files)} 个文件    ·    {(self.last_stats or {}).get('total_lines', 0):,} 行"
            )

    def eventFilter(self, obj, event):
        if (
            hasattr(self, "excludes_edit")
            and event.type() in (QEvent.DragEnter, QEvent.DragMove, QEvent.Drop)
            and obj
            in (
                self.indirs_edit,
                self.excludes_edit,
                getattr(self, "drop_zone", None),
                self.indirs_edit.viewport(),
                self.excludes_edit.viewport(),
            )
        ):
            if event.type() == QEvent.DragEnter:
                if event.mimeData().hasUrls():
                    event.acceptProposedAction()
                    return True
            elif event.type() == QEvent.DragMove:
                event.acceptProposedAction()
                return True
            elif event.type() == QEvent.Drop:
                urls = event.mimeData().urls()
                paths = []
                for url in urls:
                    if not url.isLocalFile():
                        continue
                    path = os.path.normpath(url.toLocalFile())
                    if path:
                        paths.append(path)
                if paths:
                    target = (
                        self.excludes_edit
                        if obj in (self.excludes_edit, self.excludes_edit.viewport())
                        else self.indirs_edit
                    )
                    if target is self.indirs_edit:
                        if (
                            len(paths) == 1
                            and paths[0].lower().endswith((".ccd", ".ccd.json"))
                            and os.path.isfile(paths[0])
                        ):
                            self.open_config(paths[0])
                        else:
                            self.import_paths(paths)
                    else:
                        self._append_lines(target, paths)
                    self._update_summary()
                    event.accept()
                    return True

        return super().eventFilter(obj, event)

    def closeEvent(self, event):
        """有后台任务时阻止关闭，避免中断文档写入。"""
        if self.ext_worker and self.ext_worker.isRunning() and not self.busy():
            self.ext_scan_timer.stop()
            self.closing_after_scan = True
            self.ext_worker.requestInterruption()
            event.ignore()
            return
        if self.busy():
            self._notify("warning", "任务仍在运行", "请等待后台任务完成后再关闭窗口，避免输出文件损坏。")
            event.ignore()
            return
        if not self.can_leave():
            event.ignore()
            return
        self.ext_scan_timer.stop()
        self.settings.setValue("geometry", self.saveGeometry())
        try:
            self.draft.unlink(missing_ok=True)
        except OSError:
            self.logger.warning("无法清理草稿")
        from .components.jobs import cancel_jobs

        cancel_jobs(self)
        cancel_jobs(self.welcome)
        if getattr(self, "fade", None) and self.pages.graphicsEffect():
            self.fade.stop()
            self.pages.setGraphicsEffect(None)
        self.close_preview()
        self.preview_store.close()
        event.accept()

    def start_worker(self, mode):
        if self.busy():
            self._notify("warning", "任务进行中", "请等待当前任务完成后再操作")
            return
        config = self.build_config()
        valid, message = self._validate_inputs(config, mode)
        if not valid:
            self._notify("warning", "请检查输入", message)
            return
        if not config["exts"]:
            self._notify("warning", "未选择后缀", "请点击“选择”添加文件后缀")
            return

        if mode in ("generate", "preview") and config["options"]["redact"]:
            if (
                QMessageBox.question(
                    self, "确认脱敏", "替换输出副本中的疑似密码、私钥和连接凭据？请复核输出内容。"
                )
                != QMessageBox.Yes
            ):
                return
        if mode == "generate":
            targets = [config["outfile"]]
            if config["export_pdf"]:
                targets.append(os.path.splitext(config["outfile"])[0] + ".pdf")
            existing = [path for path in targets if os.path.exists(path)]
            if (
                existing
                and QMessageBox.question(
                    self,
                    "确认覆盖",
                    "继续生成将替换以下文件：\n" + "\n".join(existing),
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                != QMessageBox.Yes
            ):
                return
        extra = {}
        if mode == "generate" and getattr(self, "confirmed_digests", None):
            extra["expected_sources"] = self.confirmed_digests
        self.launch_task(config, mode, extra)

    def launch_task(self, config, mode, extra=None):
        if self.busy():
            return
        if mode == "preview":
            self.close_preview(remember=True)
        self.task_active = True
        self.set_buttons_enabled(False)
        self.started_at = time.monotonic()
        self.time_display.start(1000)
        caption = dict(
            preview="正在准备预览",
            inspect="正在检查分页",
            tree="正在整理源码目录",
            batch="正在批量生成",
            scan="正在扫描源码",
            count="正在统计代码行数",
            generate="正在生成文档",
            materials="正在准备材料",
            preflight="正在执行生成前检查",
            fit="正在试排",
        ).get(mode, "正在处理")
        self.status_label.setText(caption)
        self.summary_title.setText(caption)
        self.worker = GenerateWorker(config, mode, self.preview_store, extra)
        self.worker.progress.connect(self.show_progress)
        self.worker.finished.connect(self.task_finished)
        self.worker.start()

    def task_finished(self):
        job = self.sender()
        if job is not self.worker:
            return
        self.task_active = False
        self.time_display.stop()
        self.elapsed.clear()
        try:
            if job.error:
                self.preview_full = False
                self.fit_return = None
                self.handle_failed(job.error)
            else:
                self.handle_finished(job.value)
        except Exception as exc:
            self.logger.exception("显示任务结果失败")
            self.handle_failed(str(exc))

    def show_progress(self, value, message):
        self.progress.setValue(value)
        if not self.worker.isInterruptionRequested():
            self.status_label.setText(message)
        self.cancel_btn.setEnabled(value < 98 and not self.worker.isInterruptionRequested())

    def handle_finished(self, result):
        self.set_buttons_enabled(True)
        mode = result.get("mode")
        if mode in ("preflight", "materials", "fit"):
            self.summary_title.setText("任务完成")
            self.status_label.setText("任务完成")
            return {"preflight": self.show_checks, "materials": self.show_materials, "fit": self.show_fit}[
                mode
            ](result)
        if mode == "tree":
            self.paper.source = None
            from .explorer import Explorer

            self.available_files = list(result["entries"])
            if not self.file_selection_explicit:
                self.selected_files = self.available_files[:]
            self.last_scan_count = len(self.available_files)
            self.status_label.setText(f"目录扫描完成 · {self.last_scan_count} 个文件")
            self.summary_title.setText("源码目录")
            self.watch(self.available_files)
            dialog = Explorer(self, result["entries"], result.get("errors", {}), result.get("similar"))
            if dialog.exec_() == QDialog.Accepted:
                self.options.file_rules = dialog.rules
                self.options.locked = sorted(dialog.locked)
                self.selected_files = list(dialog.snapshot())
                self.file_selection_explicit = True
                self.invalidate()
            self._update_summary()
            return
        if mode == "inspect":
            self.status_label.setText(f"Word 分页完成 · {result['pages']} 页")
            self.summary_title.setText("分页检查完成")
            if result.get("pdf_error") and result["page_rows"]:
                result["page_rows"][0][-1] += " " + result["pdf_error"]
            if "pdf_pages" in result:
                self.status_label.setText(f"Word {result['pages']} 页 · PDF {result['pdf_pages']} 页")
                if result["pdf_pages"] != result["pages"]:
                    result["page_rows"][0][-1] += " PDF 与 Word 页数不一致"
            for page in result.get("page_gaps", []):
                result["page_rows"][page - 1][-1] += " 逻辑页码不连续"
            self.show_report(result["page_rows"], pages=True)
            return
        if mode == "batch":
            self.status_label.setText("批量任务结束")
            self.summary_title.setText("批量结果")
            QMessageBox.information(self, "批量结果", "\n".join(result["messages"]))
            return
        if mode == "preview":
            self.last_digests = result["digests"]
            self.watch(list(self.last_digests))
            self.status_label.setText("已复用上次预览" if result.get("cached") else "临时预览已生成")
            self.summary_title.setText("文档预览")
            if result.get("warning"):
                self._notify("warning", "已保留完整文档", result["warning"])
            if result.get("pdf_path"):
                from .pages.preview import preview

                try:
                    self.preview_source_changed = False
                    self.previous_preview = self.worker.config
                    self.preview_state.setText(
                        "预览已同步" if self.previous_preview == self.build_config() else "试排预览"
                    )
                    preview(self, result, self.preview_full)
                except Exception as exc:
                    self._notify("warning", "内嵌预览失败", str(exc))
                    self.preview_store.detach()
                    self.open_document(result["pdf_path"])
            else:
                from .prompts import preview_fallback

                self.status_label.setText("分页预览不可用，已保留临时文档")
                self.preview_store.detach()
                preview_fallback(self, result)
            self.preview_full = False
            if getattr(self, "fit_return", None):
                data, self.fit_return = self.fit_return, None
                self.show_fit(data)
            return

        if mode == "scan":
            self.paper.source = None
            self.last_scan_count = result.get("file_count", 0)
            self.available_files = result.get("files", [])
            if not self.file_selection_explicit:
                self.selected_files = self.available_files[:]
            else:
                lookup = {os.path.normcase(f): f for f in self.available_files}
                kept = [
                    lookup[os.path.normcase(f)] for f in self.selected_files if os.path.normcase(f) in lookup
                ]
                if len(kept) != len(self.selected_files):
                    self._notify("warning", "文件范围变化", "部分文件已失效，请重新确认选择")
                else:
                    self.selected_files = kept
            self.watch(self.available_files)
            self.preview_state.setText("版式示意")
            self.last_stats = None
            self.refresh_estimate()
            self._update_summary()
            self.status_label.setText("扫描完成，共找到 {} 个文件".format(self.last_scan_count))
            self.summary_title.setText("扫描完成")
            self._notify("success", "扫描完成", "共找到 {} 个文件".format(self.last_scan_count))
            return

        if mode == "count":
            stats = result.get("stats", {})
            self.last_stats = stats
            self.refresh_estimate()
            self._update_summary()
            content_text = "代码：{} 行，注释：{} 行，空行：{} 行".format(
                stats.get("code_lines", 0), stats.get("comment_lines", 0), stats.get("blank_lines", 0)
            )
            self.status_label.setText("统计完成，" + content_text)
            self.summary_title.setText("统计完成")
            self.show_report(result["rows"])
            return

        # generate 模式
        total_lines_info = result.get("total_lines", {})
        if isinstance(total_lines_info, dict):
            self.last_stats = total_lines_info
            total_lines = total_lines_info.get("total_lines", 0)
        else:
            total_lines = total_lines_info

        self._update_summary()
        self.refresh_estimate()
        entry = datetime.now().strftime("%Y-%m-%d %H:%M") + "  |  " + os.path.abspath(result["outfile"])
        self.history = [entry] + self.history[:19]
        self.settings.setValue("history", self.history)
        if result.get("output_pages"):
            self.summary_body.setText(
                self.summary_body.text()
                + f"\n实际页数：{result['original_pages']} → {result['output_pages']}"
            )
        # 检查 PDF 导出结果
        pdf_path = result.get("pdf_path")
        pdf_warning = result.get("pdf_warning")
        generation_warning = result.get("warning") or result.get("error")
        if generation_warning or pdf_warning:
            self.status_label.setText("文档已生成，但所选功能未完成")
            self.summary_title.setText("生成未完全成功")
        else:
            self.status_label.setText(
                "生成完成，共写入 {} 个文件，{} 行代码".format(result.get("file_count", 0), total_lines)
            )
            self.summary_title.setText("生成完成")
        if generation_warning:
            details = ["60页模式未完成，已生成完整文档。", str(generation_warning)]
            if pdf_warning:
                details.append("PDF 导出失败：" + str(pdf_warning))
            self._notify("warning", "文档已生成，但部分功能未完成", "\n".join(details))
        elif pdf_path:
            self._notify(
                "success", "生成完成", "输出文件：{}\nPDF：{}".format(result.get("outfile", ""), pdf_path)
            )
        elif pdf_warning:
            self._notify("warning", "文档已生成，PDF导出失败", pdf_warning)
        else:
            self._notify("success", "生成完成", "输出文件：{}".format(result.get("outfile", "")))
        if self.settings.value("openAfter", False, type=bool):
            self.open_document(result["outfile"])

    def handle_failed(self, message):
        self.set_buttons_enabled(True)
        if message == "任务已取消":
            self.status_label.setText(message)
            self.summary_title.setText(message)
            return
        from .prompts import failure

        mode = self.worker.mode if self.worker else ""
        self.status_label.setText("任务未完成，详情已写入日志")
        self.summary_title.setText("任务未完成")
        failure(self, mode, message)

    def set_buttons_enabled(self, enabled):
        self.inspector.setEnabled(enabled)
        self.welcome.setEnabled(enabled)
        if hasattr(self, "rail"):
            self.rail.setEnabled(enabled)
            self.pages.setEnabled(enabled)
            self.topbar.setEnabled(enabled)
        self.pages_60_check.setEnabled(enabled)
        self.export_pdf_check.setEnabled(enabled)
        self.cancel_btn.setVisible(not enabled)
        self.cancel_btn.setEnabled(True)
        self.progress.setValue(0)
        self.progress.setVisible(not enabled)

    def reset_style_defaults(self):
        self.font_name_edit.setCurrentText("Consolas")
        self.font_size_spin.setValue(10.5)
        self.header_font_combo.setCurrentText("宋体")
        self.header_font_size_spin.setValue(10.5)
        self.space_before_spin.setValue(0.0)
        self.space_after_spin.setValue(2.3)
        self.line_spacing_spin.setValue(10.5)
        self.top_margin_spin.setValue(2.5)
        self.bottom_margin_spin.setValue(2.5)
        self.left_margin_spin.setValue(2.5)
        self.right_margin_spin.setValue(2.5)
        self.header_distance_spin.setValue(1.5)
        self.footer_distance_spin.setValue(1.75)
        self.page_number_combo.setCurrentText("{page}")
        self.title_align_combo.setCurrentText("左对齐")
        self.page_loc_combo.setCurrentText("页眉")
        self.page_align_combo.setCurrentText("右对齐")

    def _notify(self, level, title, content):
        """统一的通知方法"""
        duration = 5000 if level == "error" else 3500
        notify_func = {"success": InfoBar.success, "error": InfoBar.error, "warning": InfoBar.warning}.get(
            level, InfoBar.info
        )
        notify_func(
            title=title,
            content=content,
            duration=duration,
            isClosable=True,
            position=InfoBarPosition.TOP,
            parent=self,
        )

    def _validate_inputs(self, config, mode):
        from src.core.validation.config import Project

        try:
            Project.parse(config, mode)
            return True, ""
        except (ValueError, OSError) as exc:
            return False, str(exc)

    def apply_theme_stylesheet(self):
        """根据主题动态更新主窗口背景样式"""
        is_dark = isDarkTheme()
        bg_color = "rgb(24, 29, 36)" if is_dark else "rgb(239, 244, 249)"
        # 同时作用于主窗口和中央包裹容器，确保背景色深度一致
        if not hasattr(self, "rail"):
            self.setStyleSheet(f"GeneratorWindow, #centralWrapper {{ background-color: {bg_color}; }}")

        # 动态设置操作系统窗口标题栏样式（暗黑模式 / 浅色模式）
        set_window_dark_title_bar(self, is_dark)
        if hasattr(self, "rail"):
            from .shell import colors

            colors(self, is_dark)

    def _on_theme_changed(self, text):
        """当手动更改主题模式时触发"""
        if text == "浅色模式":
            setTheme(Theme.LIGHT)
        elif text == "深色模式":
            setTheme(Theme.DARK)
        else:
            setTheme(Theme.AUTO)
        self.apply_theme_stylesheet()


def launch_gui(project=None):
    """启动GUI应用"""
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps)
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(sys.argv)

    # 设置全局字体以保持默认与浅/深色模式下的字体表现一致
    app.setFont(QFont("Microsoft YaHei", 9))

    window = GeneratorWindow()
    window.startup_path = project or (
        sys.argv[1] if len(sys.argv) == 2 and sys.argv[1].lower().endswith((".json", ".ccd")) else ""
    )
    window.show()
    result = app.exec_()
    from PyQt5 import sip

    if not sip.isdeleted(window):
        sip.delete(window)
    sys.exit(result)
