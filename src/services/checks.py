"""Non-destructive checks shared by the app, CLI and material reports."""

import os
from pathlib import Path
from collections import Counter
from src.core.validation.config import Project
from src.core.project import review
from src.core.studio import SKIP
from .cache import read_source
from .sources import collect


def inspect_existing(path, timeout, cancelled, minimum=0):
    from src.core.office import run

    info = run("inspect", str(path), timeout=timeout, cancelled=cancelled)
    if info.get("error"):
        raise RuntimeError(info["error"])
    pdf = Path(path).with_suffix(".pdf")
    if pdf.exists():
        from .pdfview import guard, pdf as pypdfium2

        try:
            with guard, pypdfium2.PdfDocument(str(pdf)) as d:
                info["pdf_pages"] = len(d)
        except Exception:
            info["pdf_error"] = "同名 PDF 无法读取，请检查文件是否损坏或被占用"
    for row in info["page_rows"][:-1]:
        if minimum and row[1] < minimum and not row[3]:
            row[3] = f"低于 {minimum} 行"
    return info


def preflight(
    c,
    progress=lambda *_: None,
    cancelled=None,
    fonts=None,
    previous=None,
    inspect=False,
    minimum=0,
    target=None,
):
    issues = []

    def add(level, area, msg):
        issues.append((level, area, msg))

    report = dict(mode="preflight", issues=issues, digests={}, rows=[])
    try:
        model = Project.parse(c)
        opts = model.options
        c = model.config
        files = collect(c, cancelled)
    except InterruptedError:
        raise
    except (ValueError, OSError) as exc:
        add("错误", "项目", str(exc))
        return report
    for name, value in [("名称", opts.name), ("版本", opts.version)]:
        if not value:
            add("建议", "文档设置", f"尚未单独填写软件{name}")
        elif value not in c["title"] or value not in Path(c["outfile"]).stem:
            add("警告", "文档设置", f"请核对页眉和文件名中的{name} · {value}")
        else:
            add("通过", "文档设置", name + "一致")
    out = Path(c["outfile"]).absolute()
    targets = [out] + ([out.with_suffix(".pdf")] if c.get("export_pdf") else [])
    if not os.access(out.parent, os.W_OK):
        add("错误", "文档设置", "输出目录不可写")
    else:
        add("通过", "文档设置", "输出目录可写")
    for path in targets:
        if path.exists():
            try:
                with path.open("r+b"):
                    pass
            except OSError:
                add("错误", "文档设置", f"文件只读或被占用 · {path.name}")
            else:
                add("警告", "文档设置", f"已有同名文档 · {path.name}")
    if c.get("title") and c["title"].strip() not in out.stem and out.stem not in c["title"].strip():
        add("建议", "文档设置", "页眉标题和输出文件名不同，请核对软件标识")
    if c.get("template_path"):
        try:
            from docx import Document

            doc = Document(c["template_path"])
            if any(p.text.strip() for p in doc.paragraphs) or doc.tables:
                add("警告", "文档设置", "模板包含正文或表格，将保留在源码之前")
            else:
                add("通过", "文档设置", "模板可读")
        except Exception as e:
            add("错误", "文档设置", "模板读取失败 · " + str(e))
    if fonts is not None:
        names = {f.casefold() for f in fonts}
        for font in dict.fromkeys((c.get("font_name"), c.get("header_font"), opts.chinese, opts.digits)):
            if font:
                exists = font.casefold() in names
                add(
                    "通过" if exists else "警告",
                    "页面排版",
                    font + (" 可用" if exists else " 未安装或使用了字体别名"),
                )
    if c.get("export_pdf") or c.get("pages_60_mode") or opts.ranges or inspect:
        from src.core.office import run

        try:
            ok, message = run("probe", timeout=15, cancelled=cancelled)
            add("通过" if ok else "错误", "环境诊断", message)
        except InterruptedError:
            raise
        except Exception as exc:
            add("错误", "环境诊断", str(exc))
    valid = []
    encodings = Counter()
    for i, file in enumerate(files):
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        progress(5 + 40 * i // len(files), "正在核对 · " + Path(file).name)
        try:
            source = read_source(file, c, verify=True)
            valid.append(file)
            report["digests"][file] = source.digest
            encodings[source.encoding] += 1
        except (ValueError, OSError) as e:
            add("错误", "源码管理", str(e))
    if not valid:
        add("错误", "源码管理", "没有可读源码")
        return report
    add("通过", "源码管理", "文件编码 · " + "，".join(f"{k} × {v}" for k, v in encodings.items()))
    if previous is not None and previous != report["digests"]:
        diff = set(previous.items()) ^ set(report["digests"].items())
        add("警告", "源码管理", f"与上次检查或预览相比，{len({x[0] for x in diff})} 个文件发生增删或修改")

    def review_progress(pct, msg):
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        progress(45 + pct * 45 // 100, msg)

    data = review(valid, c, review_progress)
    report.update(rows=data["rows"], stats=data["stats"])
    suspect = []
    for path, *_, note in data["rows"]:
        if note:
            add("警告" if "敏感" in note else "建议", "源码管理", Path(path).name + " · " + note)
        parts = {p.lower() for p in Path(path).parts}
        if parts & (SKIP | {"test", "tests", "examples"}) or ".min." in path or ".generated." in path:
            suspect.append(path)
    if suspect:
        add("建议", "源码管理", f"发现 {len(suspect)} 个依赖、测试或生成文件，例如 {Path(suspect[0]).name}")
    total = data["stats"]["total_lines"]
    if not total:
        add("错误", "源码管理", "过滤后没有源码行")
    else:
        add("通过", "源码管理", f"{len(valid)} 个可读文件 · {total:,} 行输出")
        height = (29.7 - c.get("top_margin", 2.5) - c.get("bottom_margin", 2.5)) * 72 / 2.54
        rows = max(
            1,
            int(
                height / (c.get("line_spacing", 10.5) + c.get("space_before", 0) + c.get("space_after", 2.3))
            ),
        )
        estimate = (total + rows - 1) // rows
        if target and not opts.ranges:
            add(
                "通过" if estimate >= target else "建议",
                "页面排版",
                f"目标 {target} 页 · 按 A4 估算约 {estimate} 页，折行、分页符与模板以 Word 试排为准",
            )
        if minimum and rows < minimum:
            add("警告", "页面排版", f"当前行距约可排 {rows} 行/页，低于设定的每页 {minimum} 行")
        if c.get("pages_60_mode") and not opts.ranges and total < 60 * rows:
            add("建议", "页面排版", "按 A4 估算不足 60 页，实际不足时将保留全文")
    if inspect and not out.exists():
        add("建议", "分页检查", "当前输出位置还没有 Word 文档")
    if inspect and out.exists():
        progress(93, "正在检查现有 Word 和 PDF")
        try:
            info = inspect_existing(out, opts.timeout, cancelled, minimum)
            rows = info["page_rows"]
            for page, lines, _, note in rows:
                if note:
                    add("警告", "分页检查", f"现有文档第 {page} 页 · {lines} 行 · {note}")
            if info.get("pdf_error"):
                add("警告", "分页检查", info["pdf_error"])
            elif c.get("export_pdf") and "pdf_pages" not in info:
                add("建议", "分页检查", "未找到对应的 PDF 文档")
            if info.get("pdf_pages") is not None:
                same = info["pdf_pages"] == info["pages"]
                add(
                    "通过" if same else "警告",
                    "分页检查",
                    f"已有 Word {info['pages']} 页 · 同名 PDF {info['pdf_pages']} 页",
                )
            skipped = info.get("page_gaps", [])
            add(
                "警告" if skipped else "通过",
                "分页检查",
                f"现有文档逻辑页码跳变于第 {skipped[:12]} 页，请核对是否保留了原页码"
                if skipped
                else "现有文档逻辑页码连续",
            )
        except InterruptedError:
            raise
        except Exception as exc:
            add("警告", "分页检查", str(exc))
    return report
