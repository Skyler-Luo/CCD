# -*- coding: utf-8 -*-
"""
UI主窗口模块
包含主界面窗口和启动函数
"""
import os
import sys

# 抑制 libpng 警告
os.environ['QT_LOGGING_RULES'] = '*.debug=false;qt.qpa.*=false'

from PyQt5.QtCore import QEvent, Qt, QTimer, QUrl
from PyQt5.QtGui import QDesktopServices, QIcon, QFont
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QFileDialog, QMainWindow, QDialog, QMessageBox
)
from qfluentwidgets import (
    PrimaryPushButton, PushButton, LineEdit, TextEdit,
    DoubleSpinBox, ComboBox, CheckBox, InfoBar, InfoBarPosition,
    TitleLabel, BodyLabel, CaptionLabel, StrongBodyLabel, CardWidget,
    setTheme, Theme, isDarkTheme, ScrollArea, MessageBox
)

from src.core.code_processor import (
    path_lines, normalize_items, normalize_exts, normalize_paths, read_gitignore_excludes,
    DEFAULT_SKIP_DIRS, DEFAULT_SKIP_FILES, LANGUAGE_BY_EXT
)
from .workspace import Workspace
from .studio import Studio
from src.core.studio import Options, asdict
import tempfile
from datetime import datetime
from src.ui.ui_tasks import GenerateWorker, ExtensionScanWorker
from src.ui.ui_layout import GeneratorWindowUI
from src.ui.dialogs import (
    ExtensionSelectDialog, CommentPrefixDialog, FileSelectDialog, LogViewDialog,
    COMMENT_PREFIX_BY_LANG
)
from src.utils.logger import get_logger
from src.utils.theme_utils import set_window_dark_title_bar

from qframelesswindow import FramelessMainWindow

from src.ui.prompts import Messages as QMessageBox, TextInput as QInputDialog


class GeneratorWindow(Studio, Workspace, FramelessMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('软著源代码文档生成器')
        self.resize(1020, 720)
        
        # 设置窗口图标
        project_root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        icon_path = os.path.join(project_root, 'assets', 'logo.ico')
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))
        self.worker = None
        self.ext_worker = None
        self.pending_ext_scan = False
        self.available_exts = []
        self.available_files = []  # 存储可用文件列表
        self.selected_files = []   # 存储用户选择的文件列表
        self.file_selection_explicit = False
        self.file_order = []       # 存储文件顺序
        self.last_scan_count = 0
        self.last_stats = None  # 存储上次统计的详细信息
        self.ext_scan_timer = QTimer(self)
        self.ext_scan_timer.setSingleShot(True)
        self.ext_scan_timer.timeout.connect(self.start_extension_scan)
        
        # 初始化日志
        self.logger = get_logger('GUI')
        self.logger.info('=' * 50)
        self.logger.info('软著源代码文档生成器启动')
        self.logger.info('=' * 50)
        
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
        self.apply_theme_stylesheet()
        self._update_summary()

    def _on_page_number_format_changed(self, text):
        """当页码格式改变时显示/隐藏自定义输入框"""
        if text == '自定义...':
            self.custom_page_number_edit.setVisible(True)
        else:
            self.custom_page_number_edit.setVisible(False)

    def _validate_header_footer_positions(self, changed_source):
        """
        验证和自动调整页眉标题和页码位置，防止重叠
        changed_source 可以是 'title_align', 'page_loc', 'page_align'
        """
        if self.page_loc_combo.currentText() == '页脚':
            return
            
        t_align = self.title_align_combo.currentText()
        p_align = self.page_align_combo.currentText()
        
        if t_align == p_align:
            # 冲突了，需要调整
            aligns = ['左对齐', '居中', '右对齐']
            aligns.remove(t_align)
            
            if changed_source == 'title_align':
                # 用户改了标题，调整页码
                next_align = '右对齐' if '右对齐' in aligns else aligns[0]
                self.page_align_combo.blockSignals(True)
                self.page_align_combo.setCurrentText(next_align)
                self.page_align_combo.blockSignals(False)
                self._notify('warning', '对齐方式冲突', f'标题和页码不能在同一位置，已自动将页码调整为【{next_align}】')
            else:
                # 用户改了页码，调整标题
                next_align = '左对齐' if '左对齐' in aligns else aligns[0]
                self.title_align_combo.blockSignals(True)
                self.title_align_combo.setCurrentText(next_align)
                self.title_align_combo.blockSignals(False)
                self._notify('warning', '对齐方式冲突', f'标题和页码不能在同一位置，已自动将标题调整为【{next_align}】')

    def _create_group(self, title):
        group = CardWidget()
        layout = QVBoxLayout(group)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)
        header = StrongBodyLabel(title)
        header.setStyleSheet('font-size: 13px;')
        layout.addWidget(header)
        return group, layout

    def add_indir(self):
        directory = QFileDialog.getExistingDirectory(self, '选择源码目录', os.getcwd())
        if directory:
            self._append_line(self.indirs_edit, directory)

    def add_exclude_dir(self):
        directory = QFileDialog.getExistingDirectory(self, '选择排除目录', os.getcwd())
        if directory:
            self._append_line(self.excludes_edit, directory)

    def add_exclude_file(self):
        file_path, _ = QFileDialog.getOpenFileName(self, '选择排除文件', os.getcwd())
        if file_path:
            self._append_line(self.excludes_edit, file_path)

    def load_gitignore_excludes(self):
        indirs = path_lines(self.indirs_edit.toPlainText())
        if not indirs:
            self._notify('warning', '未选择源码目录', '请先添加源码目录')
            return
        excludes = read_gitignore_excludes(indirs)
        if not excludes:
            self._notify('warning', '未读取到排除项', '请确认 .gitignore 是否存在或包含可解析路径')
            return
        self._append_lines(self.excludes_edit, excludes)
        self._notify('success', '读取完成', '已添加 {} 条排除路径'.format(len(excludes)))

    def choose_outfile(self):
        file_path, _ = QFileDialog.getSaveFileName(
            self, '选择输出文件', self.outfile_edit.text() or os.getcwd(), 'Word 文档 (*.docx)'
        )
        if file_path:
            file_path = os.path.normpath(file_path)
            if not file_path.lower().endswith('.docx'):
                file_path += '.docx'
            self.outfile_edit.setText(file_path)

    def choose_template(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, '选择模板文件', os.getcwd(), 'Word 文档 (*.docx)'
        )
        if file_path:
            file_path = os.path.normpath(file_path)
            self.template_edit.setText(file_path)

    def open_output_dir(self):
        path = self.outfile_edit.text().strip()
        if not path:
            self._notify('warning', '输出路径为空', '请先选择或填写输出文件路径')
            return
        directory = os.path.dirname(path) or os.getcwd()
        if not os.path.isdir(directory):
            self._notify('warning', '输出目录不存在', directory)
            return
        self.logger.info(f'打开输出目录: {directory}')
        QDesktopServices.openUrl(QUrl.fromLocalFile(directory))
    
    def view_logs(self):
        """打开日志查看对话框"""
        self.logger.info('打开日志查看对话框')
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
            widget.setText('\n'.join(lines))
        else:
            widget.setText(norm_text)

    def _append_lines(self, widget, lines):
        """追加多行文本到widget（格式化为本地路径格式并去重）"""
        current = [os.path.normpath(item.strip()) for item in path_lines(widget.toPlainText()) if item.strip()]
        norm_lines = [os.path.normpath(item.strip()) for item in lines if item.strip()]
        
        merged = []
        for item in current + norm_lines:
            if item not in merged:
                merged.append(item)
        widget.setText('\n'.join(merged))

    def build_config(self):
        indirs = path_lines(self.indirs_edit.toPlainText())
        exts = normalize_exts(normalize_items(self.exts_edit.text()))
        comment_chars = normalize_items(self.comment_chars_edit.text())
        excludes = path_lines(self.excludes_edit.toPlainText())
        title = self.title_edit.text().strip() or '软件著作权程序鉴别材料生成器V1.0'
        outfile = self.outfile_edit.text().strip() or os.path.abspath('code.docx')
        if not outfile.lower().endswith('.docx'):
            outfile += '.docx'
        template_path = self.template_edit.text().strip() or None
        encoding = self.encoding_combo.currentText().strip() or 'utf-8'
        if encoding == '自动':
            encoding = 'auto'
        
        # 获取页码格式
        page_number_format = self.page_number_combo.currentText()
        if page_number_format == '自定义...':
            page_number_format = self.custom_page_number_edit.text().strip() or '{page}'
        
        return {
            'options': asdict(self.options),
            'title': title,
            'indirs': indirs,
            'exts': exts,
            'comment_chars': comment_chars,
            'font_name': self.font_name_edit.currentText().strip() or 'Consolas',
            'font_size': self.font_size_spin.value(),
            'space_before': self.space_before_spin.value(),
            'space_after': self.space_after_spin.value(),
            'line_spacing': self.line_spacing_spin.value(),
            'excludes': excludes,
            'outfile': outfile,
            'template_path': template_path,
            'skip_blank_lines': self.skip_blank_check.isChecked(),
            'skip_comment_lines': self.skip_comment_check.isChecked(),
            'encoding': encoding,
            'header_font': self.header_font_combo.currentText().strip() or '宋体',
            'header_font_size': self.header_font_size_spin.value(),
            'top_margin': self.top_margin_spin.value(),
            'bottom_margin': self.bottom_margin_spin.value(),
            'left_margin': self.left_margin_spin.value(),
            'right_margin': self.right_margin_spin.value(),
            'header_distance': self.header_distance_spin.value(),
            'footer_distance': self.footer_distance_spin.value(),
            'page_number_format': page_number_format,
            'selected_files': self.selected_files if self.file_selection_explicit else None,
            'pages_60_mode': self.pages_60_check.isChecked(),
            'export_pdf': self.export_pdf_check.isChecked(),
            'header_title_align': self.title_align_combo.currentText().strip() or '左对齐',
            'page_number_position': self.page_loc_combo.currentText().strip() or '页眉',
            'page_number_align': self.page_align_combo.currentText().strip() or '右对齐'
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
        if not config['indirs']:
            self.available_exts = []
            return
        excludes = normalize_paths(config['excludes'])
        self.ext_worker = ExtensionScanWorker(config['indirs'], excludes)
        self.ext_worker.finished.connect(self.handle_extension_scan_finished)
        self.ext_worker.failed.connect(self.handle_extension_scan_failed)
        self.ext_worker.start()

    def handle_extension_scan_finished(self, exts):
        self.available_exts = exts
        if self.pending_ext_scan:
            self.pending_ext_scan = False
            self.ext_scan_timer.start(80)

    def handle_extension_scan_failed(self, message):
        self._notify('warning', '后缀扫描失败', message)
        if self.pending_ext_scan:
            self.pending_ext_scan = False
            self.ext_scan_timer.start(80)

    def open_extension_dialog(self):
        if not self.available_exts:
            self._notify('warning', '暂无可选后缀', '请先添加源码目录以自动收集后缀')
            return
        current = set(normalize_exts(normalize_items(self.exts_edit.text())))
        dialog = ExtensionSelectDialog(self.available_exts, current, self)
        if dialog.exec_() == QDialog.Accepted:
            selected = dialog.get_selected()
            self.exts_edit.setText(', '.join(selected))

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
            self.comment_chars_edit.setText(', '.join(prefixes))
    
    def open_file_select_dialog(self):
        """打开文件选择对话框"""
        if not self.available_files:
            self._notify('warning', '无可选文件', '请先扫描文件以获取可选文件列表')
            return
        
        # 获取当前配置
        encoding = self.encoding_combo.currentText().strip() or 'utf-8'
        if encoding == '自动':
            encoding = 'auto'
        
        comment_chars = normalize_items(self.comment_chars_edit.text())
        skip_blank_lines = self.skip_blank_check.isChecked()
        skip_comment_lines = self.skip_comment_check.isChecked()
        
        # 创建对话框并传递过滤配置
        config_dict = {
            'redact': self.options.redact,
            'skip_blank_lines': skip_blank_lines,
            'skip_comment_lines': skip_comment_lines,
            'comment_chars': comment_chars,
            'encoding': encoding
        }
        dialog = FileSelectDialog(
            self.available_files, 
            self.selected_files,
            config_dict,
            parent=self
        )
        
        if dialog.exec_() == QDialog.Accepted:
            self.selected_files = dialog.get_selected()
            self.file_selection_explicit = True
            self.invalidate()
            # 保存文件顺序
            self.file_order = dialog.get_all_ordered()
            self._notify('success', '文件选择完成', f'已选择 {len(self.selected_files)} 个文件')
            self._update_summary()

    def _update_summary(self):
        config = self.build_config()
        indir_count = len(config['indirs'])
        ext_count = len(config['exts'])
        exclude_count = len(config['excludes'])
        filters = []
        if config['skip_blank_lines']:
            filters.append('空行')
        if config['skip_comment_lines']:
            filters.append('注释')
        filter_text = '、'.join(filters) if filters else '无'
        output_path = config['outfile']
        if output_path:
            output_path = os.path.abspath(output_path)
        else:
            output_path = '未设置'
        
        summary = [
            '源码目录：{} 个'.format(indir_count),
            '文件后缀：{} 个'.format(ext_count) if ext_count else '文件后缀：未填写',
            '排除路径：{} 条'.format(exclude_count),
            '过滤规则：{}'.format(filter_text),
            '输出路径：{}'.format(output_path),
            '上次扫描：{} 个文件'.format(self.last_scan_count)
        ]
        
        if self.file_selection_explicit or self.selected_files:
            summary.append('已选文件：{} 个'.format(len(self.selected_files)))
        
        if self.last_stats:
            summary.append('原始总行数：{} 行'.format(self.last_stats.get('raw_lines', 0)))
            summary.append('代码行数：{} 行'.format(self.last_stats.get('code_lines', 0)))
            summary.append('注释行数：{} 行'.format(self.last_stats.get('comment_lines', 0)))
            summary.append('空行数：{} 行'.format(self.last_stats.get('blank_lines', 0)))
            summary.append('过滤后行数：{} 行'.format(self.last_stats.get('total_lines', 0)))
        
        if self.options.redact:
            summary.append('输出副本脱敏已启用')
        if self.options.ranges:
            summary.append('自定义页码：'+self.options.ranges)
        elif config['pages_60_mode']:
            summary.append('60页模式：已启用')
        
        self.summary_body.setText('\n'.join(summary))
        if hasattr(self,'paper'):
            self.paper.update()
            self.paper.schedule()
            self.metrics.setText(f'{len(self.selected_files)} 个文件    ·    {(self.last_stats or {}).get("total_lines",0):,} 行')

    def eventFilter(self, obj, event):
        if hasattr(self,'excludes_edit') and event.type() in (QEvent.DragEnter,QEvent.DragMove,QEvent.Drop) and obj in (self.indirs_edit, self.excludes_edit,getattr(self,'drop_zone',None),self.indirs_edit.viewport(),self.excludes_edit.viewport()):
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
                    path = os.path.normpath(url.toLocalFile())
                    if path:
                        paths.append(path)
                if paths:
                    target = self.excludes_edit if obj in (self.excludes_edit,self.excludes_edit.viewport()) else self.indirs_edit
                    self._append_lines(target, paths)
                    self._update_summary()
                    event.accept()
                    return True

        return super().eventFilter(obj, event)

    def closeEvent(self, event):
        """有后台任务时阻止关闭，避免中断文档写入。"""
        workers = (self.worker, self.ext_worker)
        if any(worker and worker.isRunning() for worker in workers):
            self._notify('warning', '任务仍在运行', '请等待后台任务完成后再关闭窗口，避免输出文件损坏。')
            event.ignore()
            return
        if not self.can_leave():
            event.ignore()
            return
        self.settings.setValue('geometry',self.saveGeometry())
        self.draft.unlink(missing_ok=True)
        for folder in self.preview_dirs:
            try:
                folder.cleanup()
            except OSError:
                pass
        event.accept()

    def start_worker(self, mode):
        if self.worker and self.worker.isRunning():
            self._notify('warning', '任务进行中', '请等待当前任务完成后再操作')
            return
        config = self.build_config()
        valid, message = self._validate_inputs(config, mode)
        if not valid:
            self._notify('warning', '请检查输入', message)
            return
        if not config['exts']:
            self._notify('warning', '未选择后缀', '请点击“选择”添加文件后缀')
            return
        
        if mode in ('generate','preview') and config['options']['redact']:
            if QMessageBox.question(self,'确认脱敏','替换输出副本中的疑似密码、私钥和连接凭据？请复核输出内容。')!=QMessageBox.Yes:
                return
        if mode == 'generate':
            targets = [config['outfile']]
            if config['export_pdf']:
                targets.append(os.path.splitext(config['outfile'])[0]+'.pdf')
            existing = [path for path in targets if os.path.exists(path)]
            if existing and QMessageBox.question(self, '确认覆盖', '继续生成将替换以下文件：\n'+'\n'.join(existing),
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
                return
        if mode == 'preview':
            folder = tempfile.TemporaryDirectory(prefix='ccd-preview-', ignore_cleanup_errors=True)
            self.preview_dirs.append(folder)
            config['outfile'] = os.path.join(folder.name,'preview.docx')
            config['export_pdf'] = True
        self.launch_task(config, mode)

    def launch_task(self, config, mode):
        self.set_buttons_enabled(False)
        if mode in ('preview','inspect','tree','batch'):
            title = {'preview':'正在准备预览','inspect':'正在检查分页','tree':'正在整理源码目录','batch':'正在批量生成'}[mode]
            self.status_label.setText(title)
            self.summary_title.setText(title)
        elif mode == 'scan':
            self.status_label.setText('正在扫描文件，请稍候...')
            self.summary_title.setText('正在扫描文件')
        elif mode == 'count':
            self.status_label.setText('正在统计代码行数，请稍候...')
            self.summary_title.setText('正在统计代码')
        else:
            self.status_label.setText('正在生成文档，请稍候...')
            self.summary_title.setText('正在生成文档')
        self.worker = GenerateWorker(config, mode)
        self.worker.finished.connect(self.handle_finished)
        self.worker.failed.connect(self.handle_failed)
        self.worker.progress.connect(self.show_progress)
        self.worker.start()

    def show_progress(self, value, message):
        self.progress.setValue(value)
        if not self.worker.isInterruptionRequested():
            self.status_label.setText(message)
        self.cancel_btn.setEnabled(value < 95 and not self.worker.isInterruptionRequested())

    def handle_finished(self, result):
        self.set_buttons_enabled(True)
        mode = result.get('mode')
        if mode == 'tree':
            self.paper.source = None
            from .explorer import Explorer
            self.available_files = list(result['entries'])
            if not self.file_selection_explicit:
                self.selected_files = self.available_files[:]
            self.last_scan_count = len(self.available_files)
            self.status_label.setText(f'目录扫描完成 · {self.last_scan_count} 个文件')
            self.summary_title.setText('源码目录')
            dialog = Explorer(self,result['entries'])
            if dialog.exec_()==QDialog.Accepted:
                self.selected_files = list(dialog.snapshot())
                self.file_selection_explicit = True
                self.invalidate()
            self._update_summary()
            return
        if mode == 'inspect':
            self.status_label.setText(f"Word 分页完成 · {result['pages']} 页")
            self.summary_title.setText('分页检查完成')
            self.show_report(result['page_rows'], pages=True)
            return
        if mode == 'batch':
            self.status_label.setText('批量任务结束')
            self.summary_title.setText('批量结果')
            QMessageBox.information(self,'批量结果','\n'.join(result['messages']))
            return
        if mode == 'preview':
            self.status_label.setText('临时预览已生成')
            self.summary_title.setText('文档预览')
            if result.get('warning'):
                self._notify('warning','已保留完整文档',result['warning'])
            if result.get('pdf_path'):
                from .explorer import preview
                try:
                    preview(self,result)
                except Exception as exc:
                    self._notify('warning','内嵌预览失败',str(exc))
                    self.open_document(result['pdf_path'])
            else:
                from .prompts import preview_fallback
                self.status_label.setText('分页预览不可用，已保留临时文档')
                preview_fallback(self,result)
            return
        
        if mode == 'scan':
            self.paper.source = None
            self.last_scan_count = result.get('file_count', 0)
            self.available_files = result.get('files', [])
            if not self.file_selection_explicit:
                self.selected_files = self.available_files[:]
            else:
                lookup = {os.path.normcase(f):f for f in self.available_files}
                kept = [lookup[os.path.normcase(f)] for f in self.selected_files if os.path.normcase(f) in lookup]
                if len(kept) != len(self.selected_files):
                    self._notify('warning','文件范围变化','部分文件已失效，请重新确认选择')
                self.selected_files = kept
            self.file_order = self.available_files[:]
            self.last_stats = None
            self.refresh_estimate()
            self._update_summary()
            self.status_label.setText('扫描完成，共找到 {} 个文件'.format(self.last_scan_count))
            self.summary_title.setText('扫描完成')
            self._notify('success', '扫描完成', '共找到 {} 个文件'.format(self.last_scan_count))
            return
        
        if mode == 'count':
            stats = result.get('stats', {})
            self.last_stats = stats
            self.refresh_estimate()
            self._update_summary()
            content_text = '代码：{} 行，注释：{} 行，空行：{} 行'.format(
                stats.get('code_lines', 0), stats.get('comment_lines', 0), stats.get('blank_lines', 0)
            )
            self.status_label.setText('统计完成，' + content_text)
            self.summary_title.setText('统计完成')
            self.show_report(result['rows'])
            return
        
        # generate 模式
        total_lines_info = result.get('total_lines', {})
        if isinstance(total_lines_info, dict):
            self.last_stats = total_lines_info
            total_lines = total_lines_info.get('total_lines', 0)
        else:
            total_lines = total_lines_info
        
        self._update_summary()
        self.refresh_estimate()
        entry = datetime.now().strftime('%Y-%m-%d %H:%M')+'  |  '+os.path.abspath(result['outfile'])
        self.history = [entry]+self.history[:19]
        self.settings.setValue('history', self.history)
        if result.get('output_pages'):
            self.summary_body.setText(self.summary_body.text()+f"\n实际页数：{result['original_pages']} → {result['output_pages']}")
        # 检查 PDF 导出结果
        pdf_path = result.get('pdf_path')
        pdf_warning = result.get('pdf_warning')
        generation_warning = result.get('warning') or result.get('error')
        if generation_warning or pdf_warning:
            self.status_label.setText('文档已生成，但所选功能未完成')
            self.summary_title.setText('生成未完全成功')
        else:
            self.status_label.setText('生成完成，共写入 {} 个文件，{} 行代码'.format(
                result.get('file_count', 0), total_lines))
            self.summary_title.setText('生成完成')
        if generation_warning:
            details = ['60页模式未完成，已生成完整文档。', str(generation_warning)]
            if pdf_warning:
                details.append('PDF 导出失败：' + str(pdf_warning))
            self._notify('warning', '文档已生成，但部分功能未完成', '\n'.join(details))
        elif pdf_path:
            self._notify('success', '生成完成', '输出文件：{}\nPDF：{}'.format(
                result.get('outfile', ''), pdf_path))
        elif pdf_warning:
            self._notify('warning', '文档已生成，PDF导出失败', pdf_warning)
        else:
            self._notify('success', '生成完成', '输出文件：{}'.format(result.get('outfile', '')))
        if self.settings.value('openAfter',False,type=bool):
            self.open_document(result['outfile'])
        self._update_open_output_enabled()

    def handle_failed(self, message):
        self.set_buttons_enabled(True)
        if message == '任务已取消':
            self.status_label.setText(message)
            self.summary_title.setText(message)
            return
        from .prompts import failure
        mode = self.worker.mode if self.worker else ''
        self.status_label.setText('任务未完成，详情已写入日志')
        self.summary_title.setText('任务未完成')
        failure(self,mode,message)

    def set_buttons_enabled(self, enabled):
        self.inspector.setEnabled(enabled)
        self.scroll_area.setEnabled(enabled)
        if hasattr(self,"rail"):
            self.rail.setEnabled(enabled)
            self.pages.setEnabled(enabled)
            self.topbar.setEnabled(enabled)
        self.pages_60_check.setEnabled(enabled)
        self.export_pdf_check.setEnabled(enabled)
        for button in self.extra_buttons:
            button.setEnabled(enabled)
        self.cancel_btn.setVisible(not enabled)
        self.cancel_btn.setEnabled(True)
        self.progress.setValue(0)
        self.progress.setVisible(not enabled)
        self.scan_btn.setEnabled(enabled)
        self.generate_btn.setEnabled(enabled)
        self.select_files_btn.setEnabled(enabled)
        self.count_lines_btn.setEnabled(enabled)
        self.open_output_btn.setEnabled(enabled)

    def reset_style_defaults(self):
        self.font_name_edit.setCurrentText('Consolas')
        self.font_size_spin.setValue(10.5)
        self.header_font_combo.setCurrentText('宋体')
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
        self.page_number_combo.setCurrentText('{page}')
        self.title_align_combo.setCurrentText('左对齐')
        self.page_loc_combo.setCurrentText('页眉')
        self.page_align_combo.setCurrentText('右对齐')

    def _notify(self, level, title, content):
        """统一的通知方法"""
        duration = 5000 if level == 'error' else 3500
        notify_func = {
            'success': InfoBar.success,
            'error': InfoBar.error,
            'warning': InfoBar.warning
        }.get(level, InfoBar.info)
        notify_func(
            title=title, 
            content=content, 
            duration=duration,
            isClosable=True,
            position=InfoBarPosition.TOP, 
            parent=self
        )

    def _validate_inputs(self, config, mode):
        if not config['indirs']:
            return False, '请至少选择一个源码目录'
        for indir in config['indirs']:
            if not os.path.isdir(indir):
                return False, '无效源码目录：{}'.format(indir)
        for exclude in config['excludes']:
            if not os.path.exists(exclude):
                return False, '排除路径不存在：{}'.format(exclude)
        if mode in ('generate','preview'):
            if config.get('selected_files') == []:
                return False, '当前没有选中的源码文件，请重新选择文件'
            outfile = config['outfile']
            output_dir = os.path.dirname(outfile) if outfile else ''
            if mode != 'preview' and output_dir and not os.path.isdir(output_dir):
                return False, '输出目录不存在：{}'.format(output_dir)
            if config['template_path'] and not os.path.isfile(config['template_path']):
                return False, '模板文件不存在：{}'.format(config['template_path'])
            if config.get('page_number_position') == '页眉' and config.get('header_title_align') == config.get('page_number_align'):
                return False, '页眉标题和页码不能在同一位置（目前同为【{}】）'.format(config.get('header_title_align'))
        return True, ''

    def _update_open_output_enabled(self):
        path = self.outfile_edit.text().strip()
        if not path:
            self.open_output_btn.setEnabled(False)
            return
        directory = os.path.dirname(path)
        if not directory:
            directory = os.getcwd()
        self.open_output_btn.setEnabled(os.path.isdir(directory))

    def apply_theme_stylesheet(self):
        """根据主题动态更新主窗口背景样式"""
        is_dark = isDarkTheme()
        bg_color = "rgb(24, 29, 36)" if is_dark else "rgb(239, 244, 249)"
        # 同时作用于主窗口和中央包裹容器，确保背景色深度一致
        if not hasattr(self,"rail"):
            self.setStyleSheet(f"GeneratorWindow, #centralWrapper {{ background-color: {bg_color}; }}")
        
        # 动态设置操作系统窗口标题栏样式（暗黑模式 / 浅色模式）
        set_window_dark_title_bar(self, is_dark)
        if hasattr(self,"rail"):
            from .shell import colors
            colors(self,is_dark)
        
        # 确保滚动区域及其内部容器背景透明且能够重绘，防止 QSS 重置导致左侧卡片区保留白色底色
        if hasattr(self, 'scroll_area') and self.scroll_area:
            self.scroll_area.enableTransparentBackground()
            if self.scroll_area.widget():
                self.scroll_area.widget().setStyleSheet("#scrollContainer { background-color: transparent; }")

    def _on_theme_changed(self, text):
        """当手动更改主题模式时触发"""
        if text == '浅色模式':
            setTheme(Theme.LIGHT)
        elif text == '深色模式':
            setTheme(Theme.DARK)
        else:
            setTheme(Theme.AUTO)
        self.apply_theme_stylesheet()


def launch_gui():
    """启动GUI应用"""
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps)
    app = QApplication(sys.argv)
    
    # 设置全局字体以保持默认与浅/深色模式下的字体表现一致
    app.setFont(QFont("Microsoft YaHei", 9))
    
    window = GeneratorWindow()
    window.show()
    sys.exit(app.exec_())
