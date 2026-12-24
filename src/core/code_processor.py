# -*- coding: utf-8 -*-
"""
代码处理工具模块
包含常量定义和通用工具函数
"""

import ast
import codecs
import io
import logging
import os
import re
import tokenize
from os.path import abspath

logger = logging.getLogger(__name__)

# ==================== 常量定义 ====================

DEFAULT_INDIRS = ["."]
DEFAULT_EXTS = ["py"]
DEFAULT_COMMENT_CHARS = ("#", "//")
DEFAULT_SKIP_DIRS = ["node_modules", "uni_modules", "__pycache__", ".git", ".venv", "venv"]
DEFAULT_SKIP_FILES = ["package.json", "package-lock.json", "pnpm-lock.yaml", "yarn.lock"]

LANGUAGE_BY_EXT = {
    "py": "python",
    "pyw": "python",
    "pyi": "python",
    "vue": "vue",
    "mjs": "javascript",
    "cjs": "javascript",
    "hh": "cpp",
    "cxx": "cpp",
    "js": "javascript",
    "jsx": "javascript",
    "ts": "typescript",
    "tsx": "tsx",
    "go": "go",
    "php": "php",
    "cs": "csharp",
    "kt": "kotlin",
    "kts": "kotlin",
    "swift": "swift",
    "rs": "rust",
    "dart": "dart",
    "scala": "scala",
    "sql": "sql",
    "r": "r",
    "lua": "lua",
    "ps1": "powershell",
    "psm1": "powershell",
    "json": "json",
    "yaml": "yaml",
    "yml": "yaml",
    "java": "java",
    "c": "c",
    "h": "c",
    "cpp": "cpp",
    "hpp": "cpp",
    "cc": "cpp",
    "html": "html",
    "htm": "html",
    "xml": "xml",
    "css": "css",
    "sh": "shellscript",
    "zsh": "shellscript",
    "bash": "shellscript",
    "rb": "ruby",
    "pl": "perl",
}

COMMENT_REGEX_BY_LANG = {
    "javascript": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "typescript": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "go": re.compile(r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|//.*|/\*[\s\S]*?\*/', re.MULTILINE),
    "php": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|//.*|#.*|/\*[\s\S]*?\*/', re.MULTILINE
    ),
    "csharp": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "kotlin": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|//.*|/\*[\s\S]*?\*/', re.MULTILINE
    ),
    "swift": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|//.*|/\*[\s\S]*?\*/', re.MULTILINE
    ),
    "rust": re.compile(r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|//.*|/\*[\s\S]*?\*/', re.MULTILINE),
    "dart": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "scala": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|//.*|/\*[\s\S]*?\*/', re.MULTILINE
    ),
    "sql": re.compile(r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|--.*|/\*[\s\S]*?\*/', re.MULTILINE),
    "r": re.compile(r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|#.*', re.MULTILINE),
    "lua": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|--\\[\\[[\\s\\S]*?\\]\\]|--.*', re.MULTILINE
    ),
    "powershell": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|#.*|<#[\\s\\S]*?#>', re.MULTILINE
    ),
    "yaml": re.compile(r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\')|#.*', re.MULTILINE),
    "java": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "c": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "cpp": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|//.*|/\*[\s\S]*?\*/',
        re.MULTILINE,
    ),
    "html": re.compile(r"<!--[\s\S]*?-->", re.MULTILINE),
    "xml": re.compile(r"<!--[\s\S]*?-->", re.MULTILINE),
    "css": re.compile(r"/\*[\s\S]*?\*/", re.MULTILINE),
    "shellscript": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|#.*|=begin[\s\S]*?=end',
        re.MULTILINE,
    ),
    "ruby": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|#.*|=begin[\s\S]*?=end',
        re.MULTILINE,
    ),
    "perl": re.compile(
        r'("(?:(?:\\.|[^"\\])*)"|\'(?:(?:\\.|[^\'\\])*)\'|`(?:(?:\\.|[^`\\])*)`)|#.*|=begin[\s\S]*?=end',
        re.MULTILINE,
    ),
}

# ==================== 路径处理工具 ====================


def normalize_paths(paths):
    """将路径转为绝对路径并去重（大小写不敏感）"""
    if not paths:
        return []
    normalized = [os.path.normpath(abspath(item)) for item in paths if item]
    seen = set()
    unique = []
    for item in normalized:
        key = os.path.normcase(item)
        if key not in seen:
            seen.add(key)
            unique.append(item)
    return unique


def read_gitignore_excludes(indirs, cancelled=None):
    """Resolve nested rules in source archives as well as Git worktrees."""
    from pathlib import Path
    from pathspec import GitIgnoreSpec

    result = []

    def visit(folder, specs):
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        rules = folder / ".gitignore"
        if rules.is_file() and not rules.is_symlink():
            specs = specs + [
                (folder, GitIgnoreSpec.from_lines(rules.read_text(encoding="utf-8-sig").splitlines()))
            ]
        for child in folder.iterdir():
            if cancelled and cancelled():
                raise InterruptedError("任务已取消")
            if (
                child.name.startswith(".")
                or child.is_symlink()
                or getattr(child.lstat(), "st_file_attributes", 0) & 1024
            ):
                continue
            is_dir = child.is_dir()
            ignore = False
            for root, spec in specs:
                matched = spec.check_file(
                    child.relative_to(root).as_posix() + ("/" if is_dir else "")
                ).include
                if matched is not None:
                    ignore = matched
            if ignore:
                result.append(str(child))
            elif is_dir and child.name not in DEFAULT_SKIP_DIRS:
                visit(child, specs)

    for root in indirs:
        if Path(root).is_dir():
            visit(Path(root).absolute(), [])
    return normalize_paths(result)


# ==================== 文件处理工具 ====================


def is_binary_file(file_path):
    """粗略判断文件是否为二进制文件"""
    try:
        with open(file_path, "rb") as fp:
            chunk = fp.read(2048)
        return not chunk.startswith((b"\xff\xfe", b"\xfe\xff", codecs.BOM_UTF32_BE)) and b"\x00" in chunk
    except OSError as exc:
        raise OSError(f"无法读取文件：{file_path}") from exc


def decode_bytes(data, encoding="auto", path=""):
    if not encoding or encoding == "auto":
        names = (
            ("utf-32",)
            if data.startswith((codecs.BOM_UTF32_LE, codecs.BOM_UTF32_BE))
            else (
                ("utf-16",)
                if data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE))
                else ("utf-8-sig", "gb18030", "gbk")
            )
        )
    else:
        names = (encoding,)
    for name in names:
        try:
            text = data.decode(name)
            if not isinstance(text, str):
                raise ValueError("无效文本编码")
            return text, "utf-8" if name == "utf-8-sig" and not data.startswith(codecs.BOM_UTF8) else name
        except (UnicodeError, LookupError, ValueError):
            continue
    raise ValueError(f"无法按 {encoding} 解码，请检查文件编码：{path}")


def decode_content(file_path, encoding):
    from pathlib import Path

    return decode_bytes(Path(file_path).read_bytes(), encoding, file_path)[0]


# ==================== 语言和注释处理 ====================


def get_language_by_extension(file_path):
    """根据文件后缀推断语言标识"""
    ext = os.path.splitext(file_path)[1].lower().lstrip(".")
    return LANGUAGE_BY_EXT.get(ext, "")


def source_lines(text):
    """Use physical lines. XML control characters and Unicode separators are data."""
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if lines and not lines[-1]:
        lines.pop()
    return lines


def strip_comments(content, language, protected=None):
    """按语言规则移除注释内容（尽量保留字符串字面量）"""
    if language == "vue":

        def section(match):
            if match.group(1) is None:
                return "\n" * match.group().count("\n") or " "
            lang = "css" if match.group(2).lower() == "style" else "javascript"
            return match.group(1) + strip_comments(match.group(3), lang) + match.group(4)

        return re.sub(
            r"(<(script|style)\b[^>]*>)(.*?)(</\2\s*>)|<!--.*?-->", section, content, flags=re.I | re.S
        )
    if language == "python":
        try:
            tokens = list(tokenize.generate_tokens(io.StringIO(content).readline))
        except (SyntaxError, tokenize.TokenError):
            logger.warning("Python 词法分析失败，保留原文")
            return content

        if protected is not None:
            for token in tokens:
                if token.type == tokenize.STRING:
                    protected.update(range(token.start[0], token.end[0]))
        spans = [(token.start, token.end) for token in tokens if token.type == tokenize.COMMENT]
        try:
            tree = ast.parse(content)
        except SyntaxError:
            logger.warning("Python 语法分析失败，只过滤井号注释")
            tree = None
        if tree is not None:
            originals = source_lines(content)
            docs = {
                node.body[0]
                for node in ast.walk(tree)
                if isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef))
                and node.body
            }
            for first in ast.walk(tree):
                if (
                    isinstance(first, ast.Expr)
                    and isinstance(first.value, ast.Constant)
                    and isinstance(first.value.value, str)
                ):
                    if first not in docs:
                        literal = ast.get_source_segment(content, first.value) or ""
                        if not literal.lstrip("rRuU").startswith(('"' * 3, "'" * 3)):
                            continue
                    start_line = originals[first.lineno - 1]
                    end_line = originals[first.end_lineno - 1]
                    start_col = len(start_line.encode("utf-8")[: first.col_offset].decode("utf-8"))
                    end_col = len(end_line.encode("utf-8")[: first.end_col_offset].decode("utf-8"))
                    separator = re.match(r"[ \t]*;[ \t]*", end_line[end_col:])
                    if separator:
                        end_col += separator.end()
                    if protected is not None:
                        protected.difference_update(range(first.lineno, first.end_lineno))
                    spans.append(((first.lineno, start_col), (first.end_lineno, end_col)))

        lines = io.StringIO(content).readlines()
        for (start_line, start_col), (end_line, end_col) in sorted(spans, reverse=True):
            start_index = start_line - 1
            end_index = end_line - 1
            if start_index == end_index:
                lines[start_index] = lines[start_index][:start_col] + lines[start_index][end_col:]
            else:
                first_line = lines[start_index]
                ending = (
                    "\r\n"
                    if first_line.endswith("\r\n")
                    else first_line[-1:]
                    if first_line.endswith(("\n", "\r"))
                    else ""
                )
                lines[start_index] = first_line[:start_col] + ending
                for index in range(start_index + 1, end_index):
                    line = lines[index]
                    lines[index] = (
                        "\r\n" if line.endswith("\r\n") else line[-1:] if line.endswith(("\n", "\r")) else ""
                    )
                lines[end_index] = lines[end_index][end_col:]
        return "".join(lines)

    if language in (
        "javascript",
        "typescript",
        "tsx",
        "go",
        "java",
        "c",
        "cpp",
        "shellscript",
        "yaml",
        "rust",
    ):
        try:
            from .syntax import remove

            return remove(content, language, protected)
        except (ImportError, ValueError, RuntimeError):
            if language in ("shellscript", "yaml", "rust"):
                logger.warning("解析器不可用，保留原文")
                return content
            logger.warning("Tree-sitter 不可用，使用兼容模式")
    pattern = COMMENT_REGEX_BY_LANG.get(language)
    if not pattern:
        return content
    if language == "go":
        pattern = COMMENT_REGEX_BY_LANG["javascript"]
    elif language == "css":
        pattern = re.compile(r"""("(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*')|/\*[\s\S]*?\*/""")
    elif language == "cpp":
        pattern = re.compile(
            r'(R"(?P<delim>[^ ()\\]{0,16})\([\s\S]*?\)(?P=delim)")|' + COMMENT_REGEX_BY_LANG["cpp"].pattern,
            re.MULTILINE,
        )

    def replacement(match):
        if match.lastindex:
            return match.group()
        return "\n" * match.group().count("\n") or " "

    return pattern.sub(replacement, content)


def filter_lines(content, language, skip_blank_lines, skip_comment_lines, comment_chars):
    return process_mapped(content, language, skip_blank_lines, skip_comment_lines, comment_chars)[0]


# ==================== 文本处理工具 ====================


def path_lines(text):
    """One path per line. Commas and semicolons are valid filename characters."""
    return [line.strip() for line in text.splitlines() if line.strip()]


def normalize_items(text):
    """将多行/逗号/分号分隔的文本整理为字符串列表"""
    items = []
    for line in text.splitlines():
        items.extend(part.strip() for part in line.replace(";", ",").split(",") if part.strip())
    return items


def normalize_exts(exts):
    """规范化后缀列表（去空白、去掉前导 '.'）"""
    return [ext.strip().lstrip(".") for ext in exts if ext.strip()]


def process_mapped(content, language, blank, comments, prefixes, restore=()):
    """Filter once and retain one-based original source locations."""
    content = content.replace("\r\n", "\n").replace("\r", "\n")
    raw = source_lines(content)
    protected = set()
    if language:
        clean = source_lines(strip_comments(content, language, protected))
    else:
        prefixes = tuple(prefixes or DEFAULT_COMMENT_CHARS)
        clean = ["" if row.lstrip().startswith(prefixes) else row for row in raw]
    clean.extend([""] * (len(raw) - len(clean)))
    restored = set(restore)
    lines, origins = [], []
    empty = code = 0
    for i, original in enumerate(raw):
        stripped = clean[i] if i < len(clean) else original
        if i + 1 in restored:
            stripped = original
        code += bool(stripped.strip())
        empty += not original.strip()
        line = stripped if comments else original
        if i + 1 not in restored and not line.strip():
            if (comments and original.strip()) or (blank and i not in protected):
                continue
        lines.append(
            re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", lambda m: ascii(m.group())[1:-1], line)
        )
        origins.append(i + 1)
    return (
        lines,
        dict(
            raw_lines=len(raw),
            blank_lines=empty,
            code_lines=code,
            comment_lines=max(0, len(raw) - empty - code),
            total_lines=len(lines),
        ),
        origins,
    )


def process_source(content, language, blank, comments, prefixes):
    return process_mapped(content, language, blank, comments, prefixes)[:2]
