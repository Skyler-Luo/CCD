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

logger = get_logger(__name__)


def is_windows():
    """检查是否为Windows系统"""
    return sys.platform.startswith('win')


def check_word_available():
    """
    检查Word是否可用
    
    Returns:
        tuple: (是否可用, 错误信息)
    """
    if not is_windows():
        return False, "Word COM自动化仅支持Windows系统"
    
    try:
        import win32com.client
        return True, None
    except ImportError:
        return False, "未安装pywin32，请运行: pip install pywin32"
    except Exception as e:
        return False, f"检查Word时出错: {str(e)}"


def extract_60_pages(input_docx, output_docx, spec='+30,-30', original=False):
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
    wdGoToPage = 1
    wdGoToAbsolute = 1
    wdStory = 6
    wdHeaderFooterPrimary = 1
    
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
        logger.info(f"直接复制原文档到输出路径进行原地裁剪...")
        shutil.copy2(input_docx, output_docx)
        
        logger.info(f"以 DispatchEx 独立进程启动 Word 应用程序...")
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False  # 不显示Word窗口
        word.DisplayAlerts = False  # 不显示警告
        
        # 打开输出文档
        logger.info(f"打开文档: {output_docx}")
        doc = word.Documents.Open(output_docx, AddToRecentFiles=False)
        
        # 重新分页计算
        doc.Repaginate()
        total_pages = doc.ComputeStatistics(wdStatisticPages)
        logger.info(f"原文档总页数: {total_pages}")
        
        from .studio import page_groups
        groups = page_groups(spec,total_pages)
        expected = sum(b-a+1 for a,b in groups)
        def position(page):
            return doc.GoTo(What=1, Which=1, Count=page).Start if page<=total_pages else doc.Content.End-1
        # Capture offsets before modifying the document. Work backwards.
        spans = [(position(a),position(b+1),a) for a,b in groups]
        limit = doc.Content.End-1
        for idx in range(len(spans)-1,-1,-1):
            start,end,page = spans[idx]
            if end < limit:
                doc.Range(end,limit).Delete()
                if original and idx+1 < len(spans):
                    doc.Range(end,end).InsertBreak(2)
            limit = start
        if limit:
            doc.Range(0,limit).Delete()
        if original:
            if doc.Sections.Count != len(groups):
                raise ValueError('多节模板无法可靠保留原页码')
            for idx,(a,b) in enumerate(groups,1):
                section = doc.Sections(idx)
                for field in (section.Headers(1),section.Footers(1)):
                    if field.PageNumbers.Count:
                        field.PageNumbers.RestartNumberingAtSection = True
                        field.PageNumbers.StartingNumber = a
        doc.Repaginate()
        doc.Save()
        output_pages = doc.ComputeStatistics(wdStatisticPages)
        doc.Close(False)
        doc = None
        return dict(success=output_pages==expected,total_pages=total_pages,output_pages=output_pages,
                    message=f'提取后为 {output_pages} 页，目标 {expected} 页')
    except Exception as e:
        logger.error(f"原地裁剪 Word COM 操作失败: {str(e)}", exc_info=True)
        return {
            'success': False,
            'total_pages': 0,
            'output_pages': 0,
            'message': f'原地操作失败: {str(e)}'
        }
        
    finally:
        try:
            if doc:
                doc.Close(False)
        except:
            pass
        try:
            if word:
                word.Quit()
        except:
            pass
        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except:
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
        version = word.Version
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
        return {'error': error_msg}
    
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
        word.Visible = False
        word.DisplayAlerts = False
        
        logger.info(f"打开文档: {docx_path}")
        doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True, AddToRecentFiles=False)
        
        # 强制重新分页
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
            
            sections_info.append({
                'section': i,
                'header_paragraphs': header.Range.Paragraphs.Count,
                'footer_paragraphs': footer.Range.Paragraphs.Count,
                'header_text_length': len(header.Range.Text),
                'footer_text_length': len(footer.Range.Text)
            })
        
        page_rows = []
        for i in range(1, pages+1):
            start = doc.GoTo(What=1, Which=1, Count=i).Start
            end = doc.GoTo(What=1, Which=1, Count=i+1).Start if i < pages else doc.Content.End
            body = doc.Range(start, end)
            page_rows.append([i, body.ComputeStatistics(1), len(body.Text.strip()),
                              '' if body.Text.strip() else '无正文文字'])
        # 检查文档末尾内容
        doc_content = doc.Content
        last_100_chars = doc_content.Text[-100:] if len(doc_content.Text) > 100 else doc_content.Text
        
        mapping = {}
        for mark in doc.Bookmarks:
            if mark.Name.startswith('CCDFile'):
                region = mark.Range
                mapping[mark.Name] = [doc.Range(region.Start,region.Start).Information(3),
                                      doc.Range(region.End,region.End).Information(3)]
        result = {
            'mapping':mapping,
            'pages': pages,
            'page_rows': page_rows,
            'paragraphs': paragraphs,
            'words': words,
            'sections': sections_count,
            'sections_info': sections_info,
            'document_length': len(doc_content.Text),
            'last_100_chars': repr(last_100_chars),
            'has_trailing_breaks': '\f' in last_100_chars or '\x0c' in last_100_chars
        }
        
        doc.Close(False)
        doc = None
        
        return result
        
    except Exception as e:
        logger.error(f"诊断失败: {str(e)}", exc_info=True)
        return {'error': str(e)}
        
    finally:
        try:
            if doc:
                doc.Close(False)
        except:
            pass
        
        try:
            if word:
                word.Quit()
        except:
            pass


def convert_docx_to_pdf(docx_path, pdf_path=None, preview=False):
    import tempfile
    from pathlib import Path
    target = Path(pdf_path or Path(docx_path).with_suffix('.pdf')).absolute()
    if target.suffix.lower() != '.pdf' or target.resolve() == Path(docx_path).resolve():
        raise ValueError('PDF 输出路径无效')
    with tempfile.TemporaryDirectory(dir=target.parent, prefix='.ccd-',ignore_cleanup_errors=True) as folder:
        stage = Path(folder) / 'export.pdf'
        result = _export_pdf(str(docx_path), str(stage), preview)
        if result['success']:
            with stage.open('rb') as stream:
                if stream.read(5) != b'%PDF-':
                    return dict(success=False, message='PDF 文件头无效')
                stream.seek(max(0, stage.stat().st_size - 2048))
                if b'%%EOF' not in stream.read():
                    return dict(success=False, message='PDF 文件不完整')
            os.replace(stage, target)
            result['pdf_path'] = str(target)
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
        return {
            'success': False,
            'pdf_path': None,
            'message': f'Word COM 不可用: {error_msg}'
        }
    
    docx_path = os.path.abspath(docx_path)
    if not os.path.isfile(docx_path):
        return {
            'success': False,
            'pdf_path': None,
            'message': f'docx 文件不存在: {docx_path}'
        }
    
    if pdf_path is None:
        pdf_path = os.path.splitext(docx_path)[0] + '.pdf'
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
        
        logger.info(f"启动 Word 进行 PDF 转换...")
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        
        logger.info(f"打开文档: {docx_path}")
        doc = word.Documents.Open(docx_path, ReadOnly=True, AddToRecentFiles=False)
        
        logger.info(f"导出 PDF: {pdf_path}")
        doc.ExportAsFixedFormat(
            OutputFileName=pdf_path,
            ExportFormat=17,  # wdExportFormatPDF
        )
        
        mapping = {}
        if preview:
            try:
                import time
                deadline = time.monotonic()+4
                for mark in doc.Bookmarks:
                    if time.monotonic() > deadline:
                        break
                    name = mark.Name
                    if name.startswith('CCDFile'):
                        region = mark.Range
                        mapping[name] = [doc.Range(region.Start,region.Start).Information(3),
                                         doc.Range(region.End,region.End).Information(3)]
            except Exception:
                logger.warning('书签不可用，仍可预览 PDF')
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
                'success': True,
                'pdf_path': pdf_path,
                'mapping': mapping,
                'message': 'PDF 导出成功'
            }
        else:
            logger.error("PDF 文件未生成或为空")
            return {
                'success': False,
                'pdf_path': None,
                'message': 'PDF 文件未生成'
            }
        
    except Exception as e:
        logger.error(f"PDF 转换失败: {str(e)}", exc_info=True)
        return {
            'success': False,
            'pdf_path': None,
            'message': f'PDF 转换失败: {str(e)}'
        }
        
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
