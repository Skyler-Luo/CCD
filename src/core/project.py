"""Portable project files and local source review."""

import json
import os
import tempfile
from collections import Counter
from pathlib import Path


LISTS = ("indirs", "excludes", "exts", "comment_chars")
FLAGS = ("pages_60_mode", "export_pdf", "skip_blank_lines", "skip_comment_lines")
NUMBERS = (
    "font_size",
    "header_font_size",
    "space_before",
    "space_after",
    "line_spacing",
    "top_margin",
    "bottom_margin",
    "left_margin",
    "right_margin",
    "header_distance",
    "footer_distance",
)
TEXT = (
    "title",
    "outfile",
    "font_name",
    "header_font",
    "encoding",
    "page_number_format",
    "header_title_align",
    "page_number_position",
    "page_number_align",
)


def paths(config, transform):
    data = config.copy()
    for name in ("indirs", "excludes", "selected_files"):
        if data[name] is not None:
            data[name] = [transform(p) for p in data[name]]
    for name in ("outfile", "template_path"):
        if data[name]:
            data[name] = transform(data[name])
    if "options" in data:
        opts = data["options"] = dict(data["options"])
        opts["file_rules"] = {
            os.path.normcase(transform(k)): v for k, v in opts.get("file_rules", {}).items()
        }
        opts["locked"] = [transform(k) for k in opts.get("locked", [])]
    return data


def save_project(filename, config):
    target = Path(filename).absolute()

    def relative(path):
        try:
            return os.path.relpath(path, target.parent)
        except ValueError:
            return os.path.abspath(path)

    data = dict(version=2, config=paths(config, relative))
    with tempfile.TemporaryDirectory(dir=target.parent) as folder:
        tmp = Path(folder) / "project.json"
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf8")
        os.replace(tmp, target)


def load_project(filename):
    target = Path(filename).absolute()
    data = json.loads(target.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict) or not isinstance(data.get("config"), dict):
        raise ValueError("无效的 CCD 项目文件")
    config = data["config"]
    from dataclasses import asdict
    from .validation.config import validate_options, Project

    options = validate_options(config.pop("options", {}))
    if (
        type(data.get("version")) is not int
        or data.get("version") not in (1, 2)
        or set(config) != set(LISTS + FLAGS + NUMBERS + TEXT + ("template_path", "selected_files"))
    ):
        raise ValueError("项目格式或版本不支持")
    if config["template_path"] is not None and not isinstance(config["template_path"], str):
        raise ValueError("模板路径无效")
    for key in LISTS + ("selected_files",):
        if key == "selected_files" and config[key] is None:
            continue
        if not isinstance(config[key], list) or not all(isinstance(p, str) and p for p in config[key]):
            raise ValueError(f"项目列表无效：{key}")
    for key in FLAGS + NUMBERS + TEXT:
        expected = bool if key in FLAGS else (float, int) if key in NUMBERS else str
        if not isinstance(config[key], expected):
            raise ValueError(f"项目参数无效：{key}")
    if not config["indirs"] or not config["exts"] or not config["outfile"].lower().endswith(".docx"):
        raise ValueError("请设置源码目录、文件后缀和 DOCX 输出路径")
    config["options"] = asdict(options)
    config = paths(config, lambda p: os.path.abspath(target.parent / p))
    Project.parse(config, "edit", check_paths=False)
    return config


from .parser.redaction import sensitive_lines


def review(files, config, progress):
    totals, rows, hashes = Counter(), [], {}
    width = max(
        1,
        int(
            (21 - config.get("left_margin", 2.5) - config.get("right_margin", 2.5))
            * 72
            / 2.54
            / max(0.5, config.get("font_size", 10.5))
            * 1.7
        ),
    )
    for i, path in enumerate(files):
        progress(i * 100 // len(files), f"检查 {i + 1}/{len(files)} · {Path(path).name}")
        from src.services.cache import read_source

        source = read_source(path, config)
        text, lines, stats = source.text, source.lines, source.stats
        totals.update(stats)
        digest = source.digest
        notes = []
        if digest in hashes:
            notes.append("内容重复：" + hashes[digest])
        hashes.setdefault(digest, path)
        if not lines:
            notes.append("过滤后为空")
        for label, numbers in (
            ("疑似敏感信息，原行", sensitive_lines(text)),
            (
                "可能换行，输出行",
                [
                    i
                    for i, x in enumerate(lines, 1)
                    if sum(
                        2 if ord(c) > 255 else 1
                        for c in x.expandtabs((config.get("options") or {}).get("tabs") or 4)
                    )
                    > width
                ],
            ),
        ):
            if numbers:
                notes.append(f"{label} {numbers[:8]}（共 {len(numbers)} 处）")
        rows.append(
            [
                path,
                stats["raw_lines"],
                stats["code_lines"],
                stats["comment_lines"],
                stats["blank_lines"],
                len(lines),
                " / ".join(notes),
            ]
        )
    return dict(stats=dict(totals), rows=rows, file_count=len(files), mode="count")
