# -*- coding: utf-8 -*-
"""
文档生成主流程模块
负责协调整个文档生成过程
"""
import os
import tempfile
import shutil
from os.path import abspath

from src.core.code_processor import (
    DEFAULT_INDIRS, DEFAULT_EXTS, DEFAULT_COMMENT_CHARS,
    DEFAULT_SKIP_DIRS, DEFAULT_SKIP_FILES,
    normalize_paths, normalize_exts
)
from src.core.code_scanner import collect_code_files, select_files
from src.core.doc_writer import CodeWriter
from src.utils.logger import get_logger

logger = get_logger(__name__)


def generate_code_doc(
        title, indirs, exts, comment_chars,
        font_name, font_size, space_before,
        space_after, line_spacing, excludes,
        outfile, template_path=None,
        skip_blank_lines=True, skip_comment_lines=True,
        encoding='auto', skip_dir_names=None, skip_file_names=None,
        header_font='宋体', header_font_size=10.5,
        top_margin=2.5, bottom_margin=2.5,
        left_margin=2.5, right_margin=2.5,
        header_distance=1.5, footer_distance=1.75,
        page_number_format='{page}',
        selected_files=None, pages_60_mode=False,
        export_pdf=False,
        header_title_align='左对齐',
        page_number_position='页眉',
        page_number_align='右对齐', progress=None, cancelled=None, options=None, preview=False
):
    """
    生成 docx 源代码文档
    
    Args:
        title: 页眉标题
        indirs: 源码目录列表
        exts: 后缀列表
        comment_chars: 注释前缀列表（language 未识别时使用）
        font_name/font_size/space_before/space_after/line_spacing: 排版参数
        excludes: 排除路径列表
        outfile: 输出 docx 路径
        template_path: 模板 docx 路径
        skip_blank_lines: 是否过滤空行
        skip_comment_lines: 是否过滤注释
        encoding: 源码文件编码；支持 'auto'
        skip_dir_names/skip_file_names: 跳过目录名/文件名列表
        header_font: 页眉和页脚字体
        header_font_size: 页眉和页脚字号
        top_margin: 上边距(cm)
        bottom_margin: 下边距(cm)
        left_margin: 左边距(cm)
        right_margin: 右边距(cm)
        header_distance: 页眉距离页面顶端(cm)
        footer_distance: 页脚距离页面底端(cm)
        page_number_format: 页码格式
        selected_files: 用户选择的文件列表（如果为 None 则使用所有文件）
        pages_60_mode: 是否启用60页模式（前30页+后30页）
        export_pdf: 是否同时导出 PDF 文件
        
    Returns:
        dict：包含 file_count、outfile、total_lines，若导出 PDF 则含 pdf_path
    """
    if line_spacing <= 0 or font_size <= 0 or header_font_size <= 0:
        raise ValueError('字号和行距必须大于零')
    if template_path and not os.path.isfile(template_path):
        raise ValueError('模板文件不存在')
    if not indirs:
        indirs = DEFAULT_INDIRS
    if not exts:
        exts = DEFAULT_EXTS
    else:
        exts = normalize_exts(exts)
    if not comment_chars:
        comment_chars = DEFAULT_COMMENT_CHARS
    indirs = [abspath(indir) for indir in indirs]
    excludes = normalize_paths(excludes)
    if outfile:
        excludes = normalize_paths(excludes + [outfile])
    if not skip_dir_names:
        skip_dir_names = DEFAULT_SKIP_DIRS
    if not skip_file_names:
        skip_file_names = DEFAULT_SKIP_FILES
    
    files = collect_code_files(indirs, exts, excludes, skip_dir_names, skip_file_names)
    
    files = select_files(files, selected_files)
    if not files:
        raise ValueError('没有匹配的源码文件，请检查目录、后缀和选择范围')
    if not outfile or not outfile.lower().endswith('.docx'):
        raise ValueError('输出文件必须使用 .docx 后缀')
    if template_path and os.path.realpath(template_path).casefold() == os.path.realpath(outfile).casefold():
        raise ValueError('输出路径不能覆盖模板')
    def update(value, label):
        if cancelled and cancelled():
            raise InterruptedError('任务已取消')
        if progress:
            progress(value, label)

    writer = CodeWriter(
        command_chars=comment_chars,
        font_name=font_name,
        font_size=font_size,
        space_before=space_before,
        space_after=space_after,
        line_spacing=line_spacing,
        template_path=template_path,
        skip_blank_lines=skip_blank_lines,
        skip_comment_lines=skip_comment_lines,
        encoding=encoding,
        header_font=header_font,
        header_font_size=header_font_size,
        top_margin=top_margin,
        bottom_margin=bottom_margin,
        left_margin=left_margin,
        right_margin=right_margin,
        header_distance=header_distance,
        footer_distance=footer_distance,
        page_number_format=page_number_format,
        header_title_align=header_title_align,
        page_number_position=page_number_position,
        page_number_align=page_number_align
    )
    writer.write_header(title)
    writer.write_footer()
    from .studio import Options, configure
    from .office import run
    prefs = Options(**(options or {}))
    configure(writer,prefs,indirs)
    
    from pathlib import Path
    from zipfile import ZipFile
    target = Path(outfile).absolute()
    with tempfile.TemporaryDirectory(dir=target.parent, prefix='.ccd-',ignore_cleanup_errors=True) as folder:
        full = Path(folder) / "full.docx"
        cropped = Path(folder) / "cropped.docx"
        for index, file in enumerate(files):
            update(index * 80 // len(files), f'写入 {index+1}/{len(files)} · {Path(file).name}')
            writer.write_file(file)
        if not writer.total_lines:
            raise ValueError('过滤后没有源码行，已保留原有文档')
        update(80, '保存文档')
        writer.save(str(full))
        result = dict(file_count=len(files), outfile=outfile, total_lines=writer.stats,
                      pages_60_mode=False, sources=writer.sources)
        stage = full
        if pages_60_mode or prefs.ranges:
            update(85, 'Word 正在分页')
            from .word_com_helper import extract_60_pages, check_word_available
            available, reason = check_word_available()
            if available:
                try:
                    working = str(Path(folder)/'word-copy.docx')
                    info = run('crop',str(full),working,prefs.ranges or '+30,-30',
                               prefs.original,timeout=min(60,prefs.timeout) if preview else prefs.timeout,cancelled=cancelled)
                except InterruptedError:
                    raise
                except Exception as exc:
                    info = dict(success=False, message=str(exc))
                if info['success']:
                    shutil.copyfile(working,cropped)
                    stage = cropped
                    result.update(pages_60_mode=True, original_pages=info['total_pages'],
                                  output_pages=info['output_pages'])
                else:
                    reason = info.get('message') or '页数校验失败'
            if stage == full:
                if prefs.ranges:
                    raise RuntimeError(reason or '自定义页码提取失败')
                result['warning'] = reason or 'Word 分页失败'
        update(89, '检查文档结构')
        with ZipFile(stage) as archive:
            if 'word/document.xml' not in archive.namelist() or archive.testzip():
                raise ValueError('文档结构不完整')
        update(90 if preview else 95, '正在准备预览' if preview else '正在保存文档')
        # Publish before opening the file in Word. Never move an open Word file.
        os.replace(stage, target)
    if export_pdf:
        if preview:
            update(92,'正在生成分页预览，可随时取消')
        result = _try_export_pdf(outfile, result, min(prefs.timeout,60) if preview else prefs.timeout,
                                 cancelled if preview else None,preview)
    return result


def _try_export_pdf(docx_path, result_dict, timeout, cancelled, preview):
    """
    尝试将 docx 导出为 PDF，将结果合并到 result_dict 中。
    失败时记录警告而非抛出异常。
    """
    try:
        from src.core.word_com_helper import convert_docx_to_pdf, check_word_available
        
        available, error_msg = check_word_available()
        if not available:
            logger.warning(f"PDF 导出跳过 - Word COM 不可用: {error_msg}")
            result_dict['pdf_warning'] = f'PDF 导出跳过: {error_msg}'
            return result_dict
        
        logger.info(f"正在导出 PDF...")
        from .office import run
        pdf_result = run('pdf',docx_path,None,preview,timeout=timeout,cancelled=cancelled)
        result_dict['mapping'] = pdf_result.get('mapping',{})
        
        if pdf_result['success']:
            logger.info(f"PDF 导出成功: {pdf_result['pdf_path']}")
            result_dict['pdf_path'] = pdf_result['pdf_path']
        else:
            logger.warning(f"PDF 导出失败: {pdf_result['message']}")
            result_dict['pdf_warning'] = pdf_result['message']
    except InterruptedError:
        raise
    except Exception as e:
        logger.warning(f"PDF 导出异常: {str(e)}")
        result_dict['pdf_warning'] = f'PDF 导出异常: {str(e)}'
    
    return result_dict
