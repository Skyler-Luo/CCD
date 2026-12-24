"""Shared model and validation for GUI, saved projects and CLI."""

import codecs
import math
import os
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import get_type_hints

from src.core.studio import Options
from src.core.code_processor import normalize_exts, normalize_paths


def norm(path):
    return os.path.normcase(os.path.abspath(path))


def validate_options(values):
    if values is not None and not isinstance(values, dict):
        raise ValueError("排版选项必须是对象")
    try:
        opts = Options(**(values or {}))
    except TypeError as e:
        raise ValueError("排版选项不受支持，请检查项目版本") from e
    types = get_type_hints(Options)
    for name, value in vars(opts).items():
        if type(value) is not types[name]:
            raise ValueError("排版选项类型无效：" + name)
    if not 10 <= opts.timeout <= 1800 or not 0 <= opts.tabs <= 32:
        raise ValueError("Word 超时或制表符宽度超出范围")
    if opts.ranges:
        for part in opts.ranges.replace("，", ",").split(","):
            import re

            if not re.fullmatch(r"(?:[+-]?[1-9]\d{0,5}|[1-9]\d{0,5}-[1-9]\d{0,5})", part.strip()):
                raise ValueError("页码格式无效，请使用 1-5,8 或 +30,-30")
            if "-" in part.strip()[1:] and int(part.split("-")[0]) > int(part.split("-")[1]):
                raise ValueError("结束页不能小于起始页")
    for value, choices in [
        (opts.numbering, ("无", "按文件", "连续")),
        (opts.labels, ("无", "文件名", "相对路径")),
        (opts.separator, ("无", "空行", "分隔线", "分页")),
    ]:
        if value not in choices:
            raise ValueError("不支持的代码排版选项：" + str(value))
    if not all(isinstance(path, str) and path for path in opts.locked):
        raise ValueError("锁定文件列表无效")
    for path, rule in opts.file_rules.items():
        if not isinstance(path, str) or not path or not isinstance(rule, dict):
            raise ValueError("单文件规则无效")
        for key, value in rule.items():
            if key in ("skip_blank_lines", "skip_comment_lines"):
                valid = type(value) is bool
            elif key == "restore":
                valid = isinstance(value, list) and all(type(n) is int and n > 0 for n in value)
            elif key in ("encoding", "restore_digest"):
                valid = isinstance(value, str)
            else:
                valid = False
            if not valid:
                raise ValueError("单文件规则无效：" + str(key))
    return opts


@dataclass(frozen=True)
class Project:
    config: dict
    options: Options

    @classmethod
    def parse(cls, config, mode="generate", check_paths=True):
        c = dict(config)
        o = validate_options(c.get("options"))
        c["options"] = asdict(o)
        if not c.get("indirs"):
            raise ValueError("请至少选择一个源码目录或文件")
        c["indirs"] = normalize_paths(c["indirs"])
        c["exts"] = list(dict.fromkeys(x.lower() for x in normalize_exts(c.get("exts") or [])))
        if not c["exts"]:
            raise ValueError("请至少选择一个文件后缀")
        c["excludes"] = normalize_paths(c.get("excludes"))
        if check_paths:
            for path in c["indirs"]:
                if not os.path.isdir(path) and not os.path.isfile(path):
                    raise ValueError("源码路径不存在：" + path)
        chosen = c.get("selected_files")
        if chosen is not None and mode not in ("scan", "tree"):
            if not isinstance(chosen, (list, tuple)) or not all(
                isinstance(f, (str, os.PathLike)) and f for f in chosen
            ):
                raise ValueError("源码选择列表无效")
            if len({norm(f) for f in chosen}) != len(chosen):
                raise ValueError("源码选择中存在重复文件，请重新选择")
        if c.get("selected_files") == [] and mode not in ("scan", "tree", "edit", "preflight"):
            raise ValueError("当前没有选中的源码文件，请重新选择文件")
        try:
            if c.get("encoding", "auto") != "auto":
                codecs.lookup(c["encoding"])
        except LookupError as e:
            raise ValueError("未知文件编码：" + c["encoding"]) from e
        for rule in o.file_rules.values():
            enc = rule.get("encoding")
            if enc and enc != "auto":
                try:
                    codecs.lookup(enc)
                except LookupError as e:
                    raise ValueError("未知文件编码：" + enc) from e
        if mode in ("tree", "scan", "materials"):
            return cls(c, o)
        if not c.get("outfile") or not isinstance(c["outfile"], (str, os.PathLike)):
            raise ValueError("请设置 DOCX 输出路径")
        target = Path(c["outfile"])
        if (
            target.is_reserved()
            or any(ch in target.name for ch in '<>:"/\\|?*')
            or any(ord(ch) < 32 for ch in target.name)
        ):
            raise ValueError("输出文件名含有无效字符或保留名称")
        if target.suffix.lower() != ".docx":
            raise ValueError("输出文件必须使用 .docx 后缀")
        if check_paths and mode not in ("preview", "count") and target.exists() and not target.is_file():
            raise ValueError("输出文件名已被目录占用")
        if check_paths and mode not in ("preview", "count") and not target.absolute().parent.is_dir():
            raise ValueError("输出目录不存在：" + str(target.parent))
        template = c.get("template_path") if mode != "count" else None
        if template:
            if not isinstance(template, str) or (check_paths and not os.path.isfile(template)):
                raise ValueError("模板文件不存在或路径无效")
            if Path(template).resolve() == target.resolve():
                raise ValueError("输出路径不能覆盖模板")
        for name in (
            "font_size",
            "header_font_size",
            "line_spacing",
            "space_before",
            "space_after",
            "top_margin",
            "bottom_margin",
            "left_margin",
            "right_margin",
            "header_distance",
            "footer_distance",
        ):
            value = c.get(name, 1)
            if type(value) not in (float, int) or not math.isfinite(value) or value < 0 or value > 1500:
                raise ValueError("排版数值超出范围：" + name)
        if min(c.get(x, 1) for x in ("font_size", "header_font_size", "line_spacing")) <= 0:
            raise ValueError("字号和行距必须大于零")
        if not template and (
            c.get("left_margin", 2.5) + c.get("right_margin", 2.5) >= 21
            or c.get("top_margin", 2.5) + c.get("bottom_margin", 2.5) >= 29.7
        ):
            raise ValueError("页边距过大，没有可用的正文区域")
        if c.get("page_number_position", "页眉") not in ("页眉", "页脚"):
            raise ValueError("页码位置无效")
        for name in ("header_title_align", "page_number_align"):
            if name in c and c[name] not in ("左对齐", "居中", "右对齐"):
                raise ValueError("对齐方式无效")
        if (
            mode != "count"
            and c.get("page_number_position", "页眉") == "页眉"
            and c.get("header_title_align", "左对齐") == c.get("page_number_align", "右对齐")
        ):
            raise ValueError("页眉标题和页码不能在同一位置")
        return cls(c, o)
