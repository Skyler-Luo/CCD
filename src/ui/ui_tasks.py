# -*- coding: utf-8 -*-
"""
UI后台任务模块
负责在后台线程中执行耗时操作
"""
import os
from PyQt5.QtCore import QThread, pyqtSignal

from src.core.code_processor import normalize_paths, DEFAULT_SKIP_DIRS, DEFAULT_SKIP_FILES
from src.core.code_scanner import collect_code_files, collect_all_file_extensions
from src.core.doc_generator import generate_code_doc
from src.utils.logger import get_logger


class GenerateWorker(QThread):
    """文档生成/扫描/统计后台任务"""
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, config, mode):
        super().__init__()
        self.config = config
        self.mode = mode
        self.logger = get_logger('Worker')

    def update(self, value, message):
        if self.isInterruptionRequested():
            raise InterruptedError('任务已取消')
        self.progress.emit(value, message)

    def generate(self, config):
        return generate_code_doc(**config, preview=self.mode=='preview', progress=self.progress.emit,
                                 cancelled=self.isInterruptionRequested)

    def run(self):
        from src.core.project import review
        from src.core.code_scanner import select_files
        try:
            self.update(0, '正在读取项目')
            c = self.config
            if self.mode == 'inspect':
                from src.core.word_com_helper import diagnose_document_pages, check_word_available
                available, reason = check_word_available()
                if not available:
                    raise RuntimeError(reason)
                from src.core.office import run
                result = run('inspect',c['outfile'],timeout=c.get('options',{}).get('timeout',180),
                             cancelled=self.isInterruptionRequested)
                if result.get('error'):
                    raise RuntimeError(result['error'])
                result['mode'] = 'inspect'
            elif self.mode == 'tree':
                from src.core.studio import index
                files = collect_code_files(c['indirs'],c['exts'],normalize_paths(c['excludes']+[c['outfile']]),
                                           DEFAULT_SKIP_DIRS,DEFAULT_SKIP_FILES)
                entries = {}
                for i,file in enumerate(files):
                    self.update(i*90//len(files),os.path.basename(file))
                    entries[file] = index(file,c)
                result = dict(mode='tree',entries=entries)
            elif self.mode == 'batch':
                messages = []
                for index, item in enumerate(c):
                    self.update(0, f'项目 {index+1}/{len(c)}')
                    try:
                        r = self.generate(item)
                        state = ' / '.join(filter(None, (r.get('warning'),r.get('pdf_warning')))) or '完成'
                    except InterruptedError:
                        raise
                    except Exception as exc:
                        state = str(exc)
                    messages.append(item['outfile'] + ' · ' + state)
                result = dict(mode='batch', messages=messages)
            elif self.mode in ('scan','count'):
                files = collect_code_files(c['indirs'], c['exts'],
                    normalize_paths(c['excludes']+[c['outfile']]), DEFAULT_SKIP_DIRS, DEFAULT_SKIP_FILES)
                self.update(5, '扫描完成')
                if self.mode == 'scan':
                    result = dict(mode='scan', files=files, file_count=len(files))
                else:
                    files = select_files(files, c['selected_files'])
                    if not files:
                        raise ValueError('没有可检查的文件')
                    result = review(files, c, self.update)
            else:
                result = self.generate(c)
                result['mode'] = self.mode
            self.finished.emit(result)
        except InterruptedError:
            self.failed.emit("任务已取消")
        except Exception as exc:
            self.logger.exception("任务未完成 %s", self.mode)
            self.failed.emit(str(exc))


class ExtensionScanWorker(QThread):
    """文件后缀扫描后台任务"""
    finished = pyqtSignal(list)
    failed = pyqtSignal(str)

    def __init__(self, indirs, excludes):
        super().__init__()
        self.indirs = indirs
        self.excludes = excludes
        self.logger = get_logger('ExtensionWorker')

    def run(self):
        try:
            self.logger.debug(f'开始扫描文件后缀: {len(self.indirs)} 个目录')
            exts = collect_all_file_extensions(
                self.indirs, self.excludes,
                DEFAULT_SKIP_DIRS, DEFAULT_SKIP_FILES
            )
            self.logger.debug(f'扫描完成: 找到 {len(exts)} 种后缀')
            self.finished.emit(exts)
        except Exception as exc:
            error_msg = str(exc)
            self.logger.error(f'后缀扫描失败: {error_msg}', exc_info=True)
            self.failed.emit(error_msg)


class FileInfoWorker(QThread):
    """文件详细信息异步统计任务（用于文件选择对话框）"""
    file_processed = pyqtSignal(str, dict)
    finished = pyqtSignal(dict)

    def __init__(self, files, skip_blank_lines, skip_comment_lines, comment_chars, encoding):
        super().__init__()
        self.files = files
        self.skip_blank_lines = skip_blank_lines
        self.skip_comment_lines = skip_comment_lines
        self.comment_chars = comment_chars
        self.encoding = encoding
        self.logger = get_logger('FileInfoWorker')

    def run(self):
        self.logger.info(f'开始异步统计 {len(self.files)} 个文件信息')
        cache = {}
        for file_path in self.files:
            if self.isInterruptionRequested():
                self.logger.info('收到中断请求，停止统计')
                break
            try:
                from src.core.code_processor import decode_content, get_language_by_extension, filter_lines
                info = {
                    'path': file_path,
                    'name': os.path.basename(file_path),
                    'size': os.path.getsize(file_path) if os.path.exists(file_path) else 0,
                    'lines': 0,
                    'filtered_lines': 0
                }
                if os.path.exists(file_path):
                    content = decode_content(file_path, self.encoding)
                    info['lines'] = len(content.splitlines())
                    language = get_language_by_extension(file_path)
                    filtered = filter_lines(
                        content,
                        language,
                        self.skip_blank_lines,
                        self.skip_comment_lines,
                        self.comment_chars
                    )
                    info['filtered_lines'] = len(filtered)
            except Exception as e:
                self.logger.error(f'处理文件出错 {file_path}: {e}')
                info = {
                    'path': file_path,
                    'name': os.path.basename(file_path),
                    'size': 0,
                    'lines': 0,
                    'filtered_lines': 0
                }
            cache[file_path] = info
            self.file_processed.emit(file_path, info)
        self.finished.emit(cache)

