"""Shared project options, incremental source index and document formatting."""

import re
from pathlib import Path
from dataclasses import dataclass, field

VERSION = "2.1.0"


@dataclass
class Options:
    name: str = ""
    short: str = ""
    version: str = ""
    owner: str = ""
    kind: str = "源程序鉴别材料"
    heading: str = "{软件名称}{版本号}"
    filename: str = "{软件名称}{版本号}-源代码"
    automatic: bool = False
    chinese: str = ""
    digits: str = ""
    footer: str = ""
    numbering: str = "无"
    separator: str = "无"
    labels: str = "无"
    tabs: int = 0
    trim: bool = False
    colors: bool = False
    rule: bool = False
    redact: bool = False
    ranges: str = ""
    original: bool = False
    timeout: int = 180
    file_rules: dict = field(default_factory=dict)
    locked: list = field(default_factory=list)
    gitignore: bool = False

    def expand(self, pattern):
        for key, value in zip(
            ("软件名称", "软件简称", "版本号", "著作权人", "文档类型"),
            (self.name, self.short, self.version, self.owner, self.kind),
        ):
            pattern = pattern.replace("{" + key + "}", value)
        return pattern


STACK = {
    "requirements.txt": ("Python", "py pyw pyi"),
    "pyproject.toml": ("Python", "py pyw pyi"),
    "package.json": ("Node / Web", "js ts jsx tsx vue css html"),
    "pom.xml": ("Maven", "java"),
    "build.gradle": ("Gradle", "java kt"),
    "go.mod": ("Go", "go"),
    "Cargo.toml": ("Rust", "rs"),
    "pubspec.yaml": ("Flutter / Dart", "dart"),
    "CMakeLists.txt": ("C / C++", "c cpp h hpp"),
    "*.csproj": ("C#", "cs"),
    "build.gradle.kts": ("Kotlin", "kt kts"),
}
SKIP = {
    "vendor",
    "site-packages",
    "venv",
    "dist",
    "build",
    "target",
    "node_modules",
    "generated",
    "third_party",
    "__pycache__",
}


def detect(roots):
    stacks, extensions, excludes = set(), set(), set()
    for root in map(Path, roots):
        for marker, (stack, exts) in STACK.items():
            if next(root.glob(marker), None):
                stacks.add(stack)
                extensions.update(exts.split())
        excludes.update(str(root / d) for d in SKIP if (root / d).is_dir())
    return sorted(stacks), sorted(extensions), sorted(excludes)


def index(path, c):
    from src.services.cache import read_source

    item = read_source(path, c)
    return len(item.lines), item.digest


from .parser.redaction import mask as mask


def page_groups(spec, total):
    pages = set()
    for part in spec.replace("，", ",").split(","):
        part = part.strip()
        if re.fullmatch(r"[+-]\d+", part):
            n = int(part[1:])
            if n < 1:
                raise ValueError("页数必须大于零")
            a, b = (1, min(n, total)) if part[0] == "+" else (max(1, total - n + 1), total)
        elif re.fullmatch(r"\d+(-\d+)?", part):
            ends = part.split("-")
            a, b = int(ends[0]), int(ends[-1])
        else:
            raise ValueError("请使用 1-5,8,10-15 或 +30,-30")
        if not 1 <= a <= b <= total:
            raise ValueError(f"页码超出原文范围 1–{total}")
        pages.update(range(a, b + 1))
    groups = []
    for page in sorted(pages):
        if groups and page == groups[-1][1] + 1:
            groups[-1][1] = page
        else:
            groups.append([page, page])
    return groups


def configure(writer, options, roots):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    writer.cancelled = getattr(writer, "cancelled", None)
    writer.options = options
    writer.roots = roots
    writer.sources = []
    if options.chinese:
        writer.code_style._element.rPr.rFonts.set(qn("w:eastAsia"), options.chinese)
    section = writer.document.sections[0]
    if options.footer:
        section.footer.add_paragraph(options.expand(options.footer))
    if options.rule:
        borders = OxmlElement("w:pBdr")
        line = OxmlElement("w:bottom")
        for key, value in [("val", "single"), ("sz", "6"), ("space", "4"), ("color", "777777")]:
            line.set(qn("w:" + key), value)
        borders.append(line)
        section.header.paragraphs[0]._p.get_or_add_pPr().append(borders)


def write_lines(writer, path, lines):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import RGBColor

    if not lines:
        return
    o = writer.options
    doc = writer.document
    label = next(
        (
            str(Path(path).relative_to(r))
            for r in writer.roots
            if Path(path) != Path(r) and Path(path).is_relative_to(r)
        ),
        Path(path).name,
    )
    if writer.sources:
        if o.separator == "分页":
            doc.add_page_break()
        elif o.separator != "无":
            doc.add_paragraph("─" * 32 if o.separator == "分隔线" else "")
    if o.labels != "无":
        doc.add_paragraph(Path(path).name if o.labels == "文件名" else label)
    ident = len(writer.sources) + 10000
    writer.sources.append(label)
    lexer = None
    if o.colors:
        from pygments.lexers import get_lexer_for_filename
        from pygments.token import Keyword, String, Number, Comment

        try:
            lexer = get_lexer_for_filename(path, stripnl=False, ensurenl=False)
        except LookupError:
            pass
    style_id = writer.code_style.style_id
    for i, text in enumerate(lines):
        if i % 64 == 0 and writer.cancelled and writer.cancelled():
            raise InterruptedError("任务已取消")
        if o.tabs:
            text = text.expandtabs(o.tabs)
        if o.trim:
            text = text.rstrip()
        # Avoid a full style lookup on every source line.
        para = doc.add_paragraph()
        para._p.style = style_id
        if i == 0:
            start = OxmlElement("w:bookmarkStart")
            start.set(qn("w:id"), str(ident))
            start.set(qn("w:name"), f"CCDFile{ident}")
            para._p.append(start)
        if o.numbering != "无":
            para.add_run(str(i + 1 + (writer.total_lines if o.numbering == "连续" else 0)).rjust(5) + "  ")
        if not lexer and not o.digits:
            para.add_run(text)
        else:
            for _, kind, value in lexer.get_tokens_unprocessed(text) if lexer else [(0, None, text)]:
                for chunk in re.split(r"(\d+)", value) if o.digits else [value]:
                    if not chunk:
                        continue
                    run = para.add_run(chunk)
                    if o.digits and chunk.isdigit():
                        run.font.name = o.digits
                    if lexer:
                        for group, color in [
                            (Keyword, "1549AD"),
                            (String, "96402C"),
                            (Number, "6C3898"),
                            (Comment, "377055"),
                        ]:
                            if kind in group:
                                run.font.color.rgb = RGBColor.from_string(color)
                                break
        if i == len(lines) - 1:
            end = OxmlElement("w:bookmarkEnd")
            end.set(qn("w:id"), str(ident))
            para._p.append(end)
