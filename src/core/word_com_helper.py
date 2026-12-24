# -*- coding: utf-8 -*-
"""
Word COM 自动化辅助模块
用于精确控制Word文档的页面操作
仅支持Windows系统
"""

import os
import sys
import tempfile
from src.utils.logger import get_logger
from .office import checkpoint

logger = get_logger(__name__)


def is_windows():
    """检查是否为Windows系统"""
    return sys.platform.startswith("win")


def check_word_available():
    """
    检查Word是否可用

    Returns:
        tuple: (是否可用, 错误信息)
    """
    if not is_windows():
        return False, "Word COM自动化仅支持Windows系统"

    try:
        import win32com.client  # noqa: F401

        return True, None
    except ImportError:
        return False, "未安装pywin32，请运行: pip install pywin32"
    except Exception as e:
        return False, f"检查Word时出错: {str(e)}"


def extract_60_pages(input_docx, output_docx, spec="+30,-30", original=False, trace=False):
    """
    原地从Word文档中提取前30页和后30页，微调生成新的60页文档，无需依赖剪贴板复制粘贴

    Args:
        input_docx: 输入的完整文档路径
        output_docx: 输出的60页文档路径

    Returns:
        dict: 包含操作结果的字典
            - success: 是否成功
            - total_pages: 原文档总页数
            - output_pages: 输出文档页数
            - message: 操作信息
    """
    available, error_msg = check_word_available()
    if not available:
        raise RuntimeError(error_msg)

    import pythoncom
    import win32com.client

    # Word常量定义
    wdStatisticPages = 2

    word = None
    doc = None
    com_initialized = False

    try:
        # 初始化 COM 为 STA 模式，避免 Word 占用时弹出无法关闭的 Server Busy 弹窗导致卡死
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        com_initialized = True
        import shutil

        input_docx = os.path.abspath(input_docx)
        output_docx = os.path.abspath(output_docx)

        # 第一步：直接把原文档拷贝至目标路径，转为原地操作
        logger.info("直接复制原文档到输出路径进行原地裁剪...")
        shutil.copy2(input_docx, output_docx)

        logger.info("以 DispatchEx 独立进程启动 Word 应用程序...")
        word = win32com.client.DispatchEx("Word.Application")
        word.AutomationSecurity = 3
        word.Visible = False  # 不显示Word窗口
        word.DisplayAlerts = False  # 不显示警告

        # 打开输出文档
        logger.info(f"打开文档: {output_docx}")
        checkpoint()
        doc = word.Documents.Open(output_docx, AddToRecentFiles=False)

        # 重新分页计算
        checkpoint()
        doc.Repaginate()
        total_pages = doc.ComputeStatistics(wdStatisticPages)
        logger.info(f"原文档总页数: {total_pages}")

        from .studio import page_groups

        groups = page_groups(spec, total_pages)
        from .pagination import page_map

        original_map = page_map(doc, total_pages) if trace else {}
        selected = [n for a, b in groups for n in range(a, b + 1)]
        expected = sum(b - a + 1 for a, b in groups)

        def position(page):
            return doc.GoTo(What=1, Which=1, Count=page).Start if page <= total_pages else doc.Content.End - 1

        # Capture offsets before modifying the document. Work backwards.
        spans = [(position(a), position(b + 1), a) for a, b in groups]
        if selected != list(range(1, total_pages + 1)):
            # Compare the actual text, not just page counts. Automatic Word edits
            # can otherwise leave an extra trailing space or lose a source line.
            retained = [doc.Range(a, b).Text for a, b, _ in spans]
        else:
            retained = None
        limit = doc.Content.End - 1
        for idx in range(len(spans) - 1, -1, -1):
            checkpoint()
            start, end, page = spans[idx]
            if end < limit:
                # Range.Delete performs Word's smart cut and may preserve a
                # space. Empty replacement preserves the exact character range.
                boundary = end > start and doc.Range(end - 1, end).Text == "\r"
                suffix = idx == len(spans) - 1
                doc.Range(end - int(suffix and boundary), limit).Text = ""
                if original and not suffix:
                    doc.Range(end, end).InsertBreak(2)
                    if boundary and doc.Range(end - 1, end).Text == "\r":
                        doc.Range(end - 1, end).Text = ""
            limit = start
        if limit:
            doc.Range(0, limit).Text = ""
        if original:
            if doc.Sections.Count != len(groups):
                raise ValueError("多节模板无法可靠保留原页码")
            for idx, (a, _end) in enumerate(groups, 1):
                section = doc.Sections(idx)
                for field in (section.Headers(1), section.Footers(1)):
                    if field.PageNumbers.Count:
                        field.PageNumbers.RestartNumberingAtSection = True
                        field.PageNumbers.StartingNumber = a
        checkpoint()
        if retained is not None:
            expected_text = "".join(retained)
            actual_text = doc.Content.Text[:-1]
            if expected_text.endswith("\r"):
                expected_text = expected_text[:-1]
            if original:
                actual_text = actual_text.replace("\x0c", "\r")
                expected_text = expected_text.replace("\x0c", "\r")
            if actual_text != expected_text:
                raise ValueError("截取后的正文与所选页面内容不一致，请检查跨页长行或模板分节")
        doc.Repaginate()
        doc.Save()
        output_pages = doc.ComputeStatistics(wdStatisticPages)
        doc.Close(False)
        doc = None
        return dict(
            original_map=original_map,
            kept_pages={p: i for i, p in enumerate(selected, 1)},
            success=output_pages == expected,
            total_pages=total_pages,
            output_pages=output_pages,
            message=f"提取后为 {output_pages} 页，目标 {expected} 页",
        )
    except InterruptedError:
        raise
    except Exception as e:
        logger.error(f"原地裁剪 Word COM 操作失败: {str(e)}", exc_info=True)
        return {"success": False, "total_pages": 0, "output_pages": 0, "message": f"原地操作失败: {str(e)}"}

    finally:
        try:
            if doc:
                doc.Close(False)
        except Exception:
            pass
        try:
            if word:
                word.Quit()
        except Exception:
            pass
        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def test_word_com():
    """
    测试Word COM是否正常工作

    Returns:
        tuple: (是否成功, 消息)
    """
    available, error_msg = check_word_available()
    if not available:
        return False, error_msg

    import win32com.client

    try:
        # 尝试创建Word应用程序
        word = win32com.client.DispatchEx("Word.Application")
        try:
            version = word.Version
        finally:
            word.Quit()
        return True, f"Word {version} 可用"
    except Exception as e:
        return False, f"无法启动Word: {str(e)}"


def diagnose_document_pages(docx_path):
    """
    诊断文档页数问题

    Args:
        docx_path: 文档路径

    Returns:
        dict: 诊断信息
    """
    available, error_msg = check_word_available()
    if not available:
        return {"error": error_msg}

    import win32com.client

    # Word常量
    wdStatisticPages = 2
    wdStatisticParagraphs = 4
    wdStatisticWords = 0
    wdHeaderFooterPrimary = 1

    word = None
    doc = None

    try:
        logger.info("启动Word进行诊断...")
        word = win32com.client.DispatchEx("Word.Application")
        word.AutomationSecurity = 3
        word.Visible = False
        word.DisplayAlerts = False

        logger.info(f"打开文档: {docx_path}")
        checkpoint()
        doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True, AddToRecentFiles=False)

        # 强制重新分页
        checkpoint()
        doc.Repaginate()

        # 收集统计信息
        pages = doc.ComputeStatistics(wdStatisticPages)
        paragraphs = doc.ComputeStatistics(wdStatisticParagraphs)
        words = doc.ComputeStatistics(wdStatisticWords)

        # 检查节信息
        sections_count = doc.Sections.Count

        # 检查每一节的页眉页脚
        sections_info = []
        for i in range(1, sections_count + 1):
            section = doc.Sections(i)
            header = section.Headers(wdHeaderFooterPrimary)
            footer = section.Footers(wdHeaderFooterPrimary)

            sections_info.append(
                {
                    "section": i,
                    "header_paragraphs": header.Range.Paragraphs.Count,
                    "footer_paragraphs": footer.Range.Paragraphs.Count,
                    "header_text_length": len(header.Range.Text),
                    "footer_text_length": len(footer.Range.Text),
                }
            )

        page_rows = []
        logical = []
        for i in range(1, pages + 1):
            checkpoint()
            start = doc.GoTo(What=1, Which=1, Count=i).Start
            end = doc.GoTo(What=1, Which=1, Count=i + 1).Start if i < pages else doc.Content.End
            body = doc.Range(start, end)
            logical.append(doc.Range(start, start).Information(1))
            line_count = body.ComputeStatistics(1)
            label = (
                "无正文文字" if not body.Text.strip() else "正文偏短" if i < pages and line_count < 10 else ""
            )
            page_rows.append([i, line_count, len(body.Text.strip()), label])
        # 检查文档末尾内容
        doc_content = doc.Content.Text

        mapping = {}
        for mark in doc.Bookmarks:
            if mark.Name.startswith("CCDFile"):
                region = mark.Range
                mapping[mark.Name] = [
                    doc.Range(region.Start, region.Start).Information(3),
                    doc.Range(region.End, region.End).Information(3),
                ]
        result = {
            "mapping": mapping,
            "pages": pages,
            "page_rows": page_rows,
            "page_gaps": [i + 1 for i in range(1, len(logical)) if logical[i] != logical[i - 1] + 1],
            "paragraphs": paragraphs,
            "words": words,
            "sections": sections_count,
            "sections_info": sections_info,
            "document_length": len(doc_content),
            "has_trailing_breaks": "\f" in doc_content[-100:],
        }

        doc.Close(False)
        doc = None

        return result

    except InterruptedError:
        raise
    except Exception as e:
        logger.error(f"诊断失败: {str(e)}", exc_info=True)
        return {"error": str(e)}

    finally:
        try:
            if doc:
                doc.Close(False)
        except Exception:
            pass

        try:
            if word:
                word.Quit()
        except Exception:
            pass


def convert_docx_to_pdf(docx_path, pdf_path=None, preview=False):
    from pathlib import Path

    target = Path(pdf_path or Path(docx_path).with_suffix(".pdf")).absolute()
    if target.suffix.lower() != ".pdf" or target.resolve() == Path(docx_path).resolve():
        raise ValueError("PDF 输出路径无效")
    with tempfile.TemporaryDirectory(dir=target.parent, prefix=".ccd-", ignore_cleanup_errors=True) as folder:
        stage = Path(folder) / "export.pdf"
        result = _export_pdf(str(docx_path), str(stage), preview)
        if result["success"]:
            with stage.open("rb") as stream:
                if stream.read(5) != b"%PDF-":
                    return dict(success=False, message="PDF 文件头无效")
                stream.seek(max(0, stage.stat().st_size - 2048))
                if b"%%EOF" not in stream.read():
                    return dict(success=False, message="PDF 文件不完整")
            os.replace(stage, target)
            result["pdf_path"] = str(target)
        return result


def _export_pdf(docx_path, pdf_path=None, preview=False):
    """
    将 docx 文档转换为 PDF 格式

    使用 Word COM 自动化实现高保真转换，页眉、页脚、页码、字体均完美保留。

    Args:
        docx_path: 输入的 docx 文件路径
        pdf_path: 输出的 PDF 文件路径，默认为同目录同名 .pdf 文件

    Returns:
        dict: 包含操作结果的字典
            - success: 是否成功
            - pdf_path: 输出 PDF 的路径
            - message: 操作信息
    """
    available, error_msg = check_word_available()
    if not available:
        return {"success": False, "pdf_path": None, "message": f"Word COM 不可用: {error_msg}"}

    docx_path = os.path.abspath(docx_path)
    if not os.path.isfile(docx_path):
        return {"success": False, "pdf_path": None, "message": f"docx 文件不存在: {docx_path}"}

    if pdf_path is None:
        pdf_path = os.path.splitext(docx_path)[0] + ".pdf"
    pdf_path = os.path.abspath(pdf_path)

    import pythoncom
    import win32com.client

    word = None
    doc = None
    com_initialized = False

    try:
        # 在子线程中需要初始化 COM (STA 模式，避免 Word 占用时弹出无法关闭的 Server Busy 弹窗导致卡死)
        pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        com_initialized = True

        logger.info("启动 Word 进行 PDF 转换...")
        word = win32com.client.DispatchEx("Word.Application")
        word.AutomationSecurity = 3
        word.Visible = False
        word.DisplayAlerts = False

        logger.info(f"打开文档: {docx_path}")
        checkpoint()
        doc = word.Documents.Open(docx_path, ReadOnly=True, AddToRecentFiles=False)

        logger.info(f"导出 PDF: {pdf_path}")
        checkpoint()
        doc.Repaginate()
        word_pages = doc.ComputeStatistics(2)
        checkpoint()
        doc.ExportAsFixedFormat(
            OutputFileName=pdf_path,
            ExportFormat=17,  # wdExportFormatPDF
        )

        mapping = {}
        spans = {}
        checkpoint()
        if preview:
            try:
                from .pagination import page_map

                spans = page_map(doc, word_pages)
                mapping = {name: [parts[0][0], parts[-1][0]] for name, parts in spans.items() if parts}
            except Exception:
                logger.warning("书签不可用，仍可预览 PDF")
        # ExportAsFixedFormat 后 COM 连接可能断开，Close 失败是正常的
        try:
            doc.Close(False)
            doc = None
        except Exception:
            doc = None

        # 以 PDF 文件是否实际存在来判断成功
        if os.path.isfile(pdf_path) and os.path.getsize(pdf_path) > 0:
            logger.info(f"PDF 导出成功: {pdf_path}")
            return {
                "success": True,
                "pdf_path": pdf_path,
                "mapping": mapping,
                "page_map": spans,
                "word_pages": word_pages,
                "message": "PDF 导出成功",
            }
        else:
            logger.error("PDF 文件未生成或为空")
            return {"success": False, "pdf_path": None, "message": "PDF 文件未生成"}

    except InterruptedError:
        raise
    except Exception as e:
        logger.error(f"PDF 转换失败: {str(e)}", exc_info=True)
        return {"success": False, "pdf_path": None, "message": f"PDF 转换失败: {str(e)}"}

    finally:
        try:
            if doc:
                doc.Close(False)
        except Exception:
            pass

        try:
            if word:
                word.Quit()
        except Exception:
            pass

        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
