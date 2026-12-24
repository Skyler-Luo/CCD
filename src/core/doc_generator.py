# -*- coding: utf-8 -*-
"""
文档生成主流程模块
负责协调整个文档生成过程
"""

import tempfile
import shutil

from src.core.code_processor import DEFAULT_INDIRS, DEFAULT_EXTS, DEFAULT_COMMENT_CHARS
from src.core.doc_writer import CodeWriter
from src.utils.logger import get_logger

logger = get_logger(__name__)


def generate_code_doc(
    title,
    indirs,
    exts,
    comment_chars,
    font_name,
    font_size,
    space_before,
    space_after,
    line_spacing,
    excludes,
    outfile,
    template_path=None,
    skip_blank_lines=True,
    skip_comment_lines=True,
    encoding="auto",
    skip_dir_names=None,
    skip_file_names=None,
    header_font="宋体",
    header_font_size=10.5,
    top_margin=2.5,
    bottom_margin=2.5,
    left_margin=2.5,
    right_margin=2.5,
    header_distance=1.5,
    footer_distance=1.75,
    page_number_format="{page}",
    selected_files=None,
    pages_60_mode=False,
    export_pdf=False,
    header_title_align="左对齐",
    page_number_position="页眉",
    page_number_align="右对齐",
    progress=None,
    cancelled=None,
    options=None,
    preview=False,
    expected_sources=None,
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
    from .validation.config import Project
    from src.services.sources import collect

    indirs = indirs or DEFAULT_INDIRS
    exts = exts or DEFAULT_EXTS
    comment_chars = comment_chars or DEFAULT_COMMENT_CHARS
    config = dict(
        indirs=indirs,
        exts=exts,
        excludes=excludes,
        outfile=outfile,
        template_path=template_path,
        selected_files=selected_files,
        encoding=encoding,
        comment_chars=comment_chars,
        options=options,
        skip_blank_lines=skip_blank_lines,
        skip_comment_lines=skip_comment_lines,
        skip_dir_names=skip_dir_names,
        skip_file_names=skip_file_names,
        font_size=font_size,
        header_font_size=header_font_size,
        line_spacing=line_spacing,
        space_before=space_before,
        space_after=space_after,
        top_margin=top_margin,
        bottom_margin=bottom_margin,
        left_margin=left_margin,
        right_margin=right_margin,
        header_distance=header_distance,
        footer_distance=footer_distance,
        header_title_align=header_title_align,
        page_number_position=page_number_position,
        page_number_align=page_number_align,
    )
    project = Project.parse(config)
    config = project.config
    indirs = config["indirs"]
    files = collect(config, cancelled)
    if expected_sources is not None and list(expected_sources) != files:
        raise ValueError("项目文件列表已变化，请重新检查或预览")

    def update(value, label):
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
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
        page_number_align=page_number_align,
    )
    writer.write_header(title)
    writer.write_footer()
    from .studio import configure
    from .office import run

    prefs = project.options
    writer.cancelled = cancelled
    writer.source_config = config
    writer.locations = []
    writer.expected_sources = expected_sources
    configure(writer, prefs, indirs)

    from pathlib import Path
    from zipfile import ZipFile

    target = Path(outfile).absolute()
    with tempfile.TemporaryDirectory(dir=target.parent, prefix=".ccd-", ignore_cleanup_errors=True) as folder:
        full = Path(folder) / "full.docx"
        cropped = Path(folder) / "cropped.docx"
        for index, file in enumerate(files):
            update(index * 80 // len(files), f"写入 {index + 1}/{len(files)} · {Path(file).name}")
            writer.write_file(file)
        if not writer.total_lines:
            raise ValueError("过滤后没有源码行，已保留原有文档")
        update(80, "保存文档")
        writer.save(str(full))
        result = dict(
            style_name=writer.code_style.name,
            file_count=len(writer.sources),
            selected_count=len(files),
            skipped_empty=len(files) - len(writer.sources),
            locations=writer.locations if preview else [],
            outfile=outfile,
            total_lines=writer.stats,
            pages_60_mode=False,
            sources=writer.sources,
        )
        stage = full
        if pages_60_mode or prefs.ranges:
            update(85, "Word 正在分页")
            from .word_com_helper import check_word_available

            available, reason = check_word_available()
            if available:
                try:
                    working = str(Path(folder) / "word-copy.docx")
                    info = run(
                        "crop",
                        str(full),
                        working,
                        prefs.ranges or "+30,-30",
                        prefs.original,
                        preview,
                        timeout=prefs.timeout,
                        cancelled=cancelled,
                    )
                except InterruptedError:
                    raise
                except Exception as exc:
                    info = dict(success=False, message=str(exc))
                if info["success"]:
                    shutil.copyfile(working, cropped)
                    stage = cropped
                    result.update(
                        original_map=info.get("original_map", {}), kept_pages=info.get("kept_pages")
                    )
                    result.update(
                        pages_60_mode=True,
                        original_pages=info["total_pages"],
                        output_pages=info["output_pages"],
                    )
                else:
                    reason = info.get("message") or "页数校验失败"
            if stage == full:
                raise RuntimeError("未完成指定页码提取，未替换原文件。" + (reason or "请检查 Word 环境"))
        update(89, "检查文档结构")
        with ZipFile(stage) as archive:
            if "word/document.xml" not in archive.namelist() or archive.testzip():
                raise ValueError("文档结构不完整")
        if export_pdf:
            update(91, "正在转换 PDF，可取消")
            result = _try_export_pdf(
                str(stage), result, min(prefs.timeout, 90) if preview else prefs.timeout, cancelled, preview
            )
        if preview:
            from .pagination import bind_locations

            bind_locations(result)
            update(98, "正在准备预览")
        else:
            update(98, "正在保存已验证的文档")
        from src.services.export import publish

        staged = [(stage, target)]
        if result.get("pdf_path"):
            from src.services.pdfview import guard, pdf

            with guard, pdf.PdfDocument(result["pdf_path"]) as pdf_doc:
                if not len(pdf_doc) or any(
                    result.get(k, len(pdf_doc)) != len(pdf_doc) for k in ("word_pages", "output_pages")
                ):
                    raise ValueError("PDF 页数与 Word 提取结果不一致")
                result["pdf_pages"] = len(pdf_doc)
                width, height = pdf_doc.get_page_size(0)
                result.update(page_ratio=height / width, page_width=width)
            pdf_target = target.with_suffix(".pdf")
            staged.append((Path(result["pdf_path"]), pdf_target))
            result["pdf_path"] = str(pdf_target)
        elif export_pdf and not preview:
            raise RuntimeError("PDF 导出失败，未替换已有文件。" + result.get("pdf_warning", "请检查 Word"))
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        publish(staged)
    return result


def _try_export_pdf(docx_path, result_dict, timeout, cancelled, preview):
    """
    尝试将 docx 导出为 PDF，将结果合并到 result_dict 中。
    失败时记录警告而非抛出异常。
    """
    try:
        from src.core.word_com_helper import check_word_available

        available, error_msg = check_word_available()
        if not available:
            logger.warning(f"PDF 导出跳过 - Word COM 不可用: {error_msg}")
            result_dict["pdf_warning"] = f"PDF 导出跳过: {error_msg}"
            return result_dict

        logger.info("正在导出 PDF...")
        from .office import run

        pdf_result = run("pdf", docx_path, None, preview, timeout=timeout, cancelled=cancelled)
        result_dict["page_map"] = pdf_result.get("page_map", {})
        result_dict["mapping"] = pdf_result.get("mapping", {})

        if pdf_result.get("word_pages"):
            result_dict["word_pages"] = pdf_result["word_pages"]
        if pdf_result["success"]:
            logger.info(f"PDF 导出成功: {pdf_result['pdf_path']}")
            result_dict["pdf_path"] = pdf_result["pdf_path"]
        else:
            logger.warning(f"PDF 导出失败: {pdf_result['message']}")
            result_dict["pdf_warning"] = pdf_result["message"]
    except InterruptedError:
        raise
    except Exception as e:
        logger.warning(f"PDF 导出异常: {str(e)}")
        result_dict["pdf_warning"] = f"PDF 导出异常: {str(e)}"

    return result_dict
