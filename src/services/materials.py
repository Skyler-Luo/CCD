"""User-managed submission files. Never add project source or unselected files automatically."""

import difflib
from pathlib import Path
import re
import tempfile
import zipfile
import docx
from src.services.export import publish


def material_text(file):
    document = docx.Document(file)
    parts = [document]
    for section in document.sections:
        parts.extend(
            (
                section.header,
                section.footer,
                section.first_page_header,
                section.first_page_footer,
                section.even_page_header,
                section.even_page_footer,
            )
        )
    rows = []
    for part in parts:
        rows.extend(p.text for p in part.paragraphs)
        for table in part.tables:
            rows.extend(cell.text for row in table.rows for cell in row.cells)
    return rows


def _fill_paragraph(p, opts):
    """Replace tokens split across runs, leaving adjacent text and its styling intact."""
    runs = p.runs
    chunks = [r.text for r in runs]
    text = "".join(chunks)
    offsets = []
    start = 0
    for s in chunks:
        offsets.append((start, start + len(s)))
        start += len(s)
    for m in reversed(list(re.finditer(r"\{(?:软件名称|软件简称|版本号|著作权人|文档类型)\}", text))):
        for run, (start, end) in zip(runs, offsets):
            if end <= m.start() or start >= m.end():
                continue
            a, b = max(0, m.start() - start), min(end, m.end()) - start
            replacement = opts.expand(m[0]) if start <= m.start() else ""
            run.text = run.text[:a] + replacement + run.text[b:]


def write_manual(source, dest, opts, title, outfile):
    if (
        Path(dest).resolve() == Path(outfile).resolve()
        or source
        and Path(dest).resolve() == Path(source).resolve()
    ):
        raise ValueError("不能覆盖模板或源码文档，请使用其他文件名")
    doc = docx.Document(source or None)
    parts = [doc]
    for section in doc.sections:
        parts.extend(
            part
            for part in (
                section.header,
                section.footer,
                section.first_page_header,
                section.first_page_footer,
                section.even_page_header,
                section.even_page_footer,
            )
            if not part.is_linked_to_previous
        )
    for part in parts:
        paragraphs = list(part.paragraphs)
        for table in part.tables:
            paragraphs.extend(p for row in table.rows for cell in row.cells for p in cell.paragraphs)
        for p in paragraphs:
            _fill_paragraph(p, opts)
    doc.add_heading(title + "  使用说明书", 0)
    for name in ("软件概述", "运行环境与安装", "主要功能", "操作流程", "常见问题"):
        doc.add_heading(name, 1)
        doc.add_paragraph("请填写实际操作说明并插入对应截图。")
    dest = Path(dest)
    with tempfile.TemporaryDirectory(dir=dest.parent) as folder:
        tmp = Path(folder) / "manual.docx"
        doc.save(tmp)
        publish([(tmp, dest)])


def compare(paths):
    if len(paths) != 2:
        raise ValueError("请选择两份 Word 文档")
    left, right = map(material_text, paths)
    detail = [f"正文、表格与页眉页脚文本   {len(left)} → {len(right)} 行"]
    for file in paths:
        candidate = Path(file).with_suffix(".pdf")
        if candidate.is_file():
            from src.services.pdfview import pdf, guard

            with guard, pdf.PdfDocument(str(candidate)) as d:
                detail.append(f"{candidate.name} · {len(d)} 页（同名 PDF）")
    changes = list(
        difflib.unified_diff(
            left, right, fromfile=Path(paths[0]).name, tofile=Path(paths[1]).name, lineterm=""
        )
    )
    return "\n".join(detail + (changes or ["未发现文本差异"]))


def check_items(items, opts, title, stop):
    details, failed = [], False
    for label, path in items:
        if stop():
            raise InterruptedError()
        p = Path(path)
        if not path or not p.is_file() or not p.stat().st_size:
            details.append(label + "    缺失或为空")
            failed = True
            continue
        try:
            if p.suffix.lower() == ".docx":
                text = "\n".join(material_text(path))
                missing = [v for v in (opts.name or title, opts.version) if v and v not in text]
                if missing:
                    details.append(label + "    未找到 " + "、".join(missing))
                if "请填写实际操作说明并插入对应截图。" in text:
                    details.append(label + "    使用说明书仍有占位文字")
                if not missing and "请填写实际操作说明并插入对应截图。" not in text:
                    details.append(label + "    可读取，已找到所填名称和版本信息")
            elif p.suffix.lower() == ".pdf":
                from src.services.pdfview import pdf, guard

                with guard, pdf.PdfDocument(path) as doc:
                    details.append(label + f"    可读取 · {len(doc)} 页")
            else:
                details.append(label + f"    {p.stat().st_size:,} 字节")
        except Exception as exc:
            failed = True
            details.append(label + "    无法读取 · " + str(exc))
    return "\n".join(details), failed


def safe_name(text):
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", text).strip(" .")
    if not name or Path(name).is_reserved():
        raise ValueError("请使用有效的文件名")
    return name


def bundle(items, dest, pattern, opts, stop):
    target = Path(dest)
    names = set()
    if not items:
        raise ValueError("请先勾选材料")
    with tempfile.TemporaryDirectory(dir=target.parent) as folder:
        temp = Path(folder) / "files.zip"
        with zipfile.ZipFile(temp, "w", compression=zipfile.ZIP_DEFLATED) as z:
            for label, path in items:
                if stop():
                    raise InterruptedError()
                p = Path(path)
                if not path or not p.is_file() or target.resolve() == p.resolve() or not p.stat().st_size:
                    raise ValueError("材料无效或缺失：" + label)
                name = (
                    safe_name(opts.expand(pattern).replace("{原文件名}", p.stem).replace("{材料名}", label))
                    + p.suffix
                )
                if name.casefold() in names:
                    raise ValueError("压缩包内存在同名文件：" + name)
                with p.open("rb") as inp, z.open(name, "w", force_zip64=True) as out:
                    for chunk in iter(lambda: inp.read(1024 * 1024), b""):
                        if stop():
                            raise InterruptedError()
                        out.write(chunk)
                names.add(name.casefold())
        with zipfile.ZipFile(temp) as z:
            if z.testzip():
                raise ValueError("ZIP 文件校验失败")
        if stop():
            raise InterruptedError()
        if stop():
            raise InterruptedError()
        publish([(temp, target)])
    return "已打包并校验 " + str(len(items)) + " 份材料\n" + str(target)
