"""Shared background operations. No GUI objects here."""

from collections import Counter
from pathlib import Path
from src.services.sources import collect
from src.services.cache import read_source
from src.core.project import review
from src.core.studio import detect
from src.core.code_processor import get_language_by_extension


def scan(config, mode, progress, cancelled):
    files = collect(config, cancelled, all_files=mode in ("scan", "tree"))
    progress(5, "扫描完成")
    if mode == "scan":
        return dict(mode=mode, files=files, file_count=len(files))
    if mode == "count":
        return review(files, config, progress)
    from .recommend import SimilarFiles

    similar, index = {}, SimilarFiles()
    entries, errors, counts, tree = {}, {}, Counter(), []
    for i, path in enumerate(files):
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        progress(5 + i * 90 // len(files), Path(path).name)
        try:
            record = read_source(path, config)
            n = len(record.lines)
            entries[path] = n, record.digest
            if mode == "tree":
                other = index.add(path, record.lines)
                if other and entries[other][1] != record.digest:
                    similar[path] = other
        except (OSError, ValueError) as exc:
            if mode != "tree":
                raise
            entries[path] = (0, "")
            errors[path] = str(exc)
            continue
        if mode == "materials":
            counts[get_language_by_extension(path) or Path(path).suffix] += n
            file = Path(path)
            rel = next(
                (
                    file.relative_to(Path(d).absolute())
                    for d in config["indirs"]
                    if file != Path(d).absolute() and file.is_relative_to(Path(d).absolute())
                ),
                file.name,
            )
            tree.append(f"{rel}  ·  {n} 行")
    if mode == "materials":
        total = sum(counts.values())
        opts = config["options"]
        summary = [
            config["title"],
            opts["kind"],
            opts["owner"],
            "技术栈  " + " / ".join(detect(config["indirs"])[0]),
            f"{len(files)} 个文件 · {total} 行（按当前过滤设置）",
        ]
        summary.extend(f"{lang}   {n} 行   {n / max(total, 1):.1%}" for lang, n in counts.most_common())
        return dict(mode=mode, report="\n".join(summary + [""] + tree))
    return dict(mode=mode, entries=entries, errors=errors, similar=similar)


def execute(mode, c, progress, cancelled, store=None, extra=None):
    from src.core.doc_generator import generate_code_doc

    extra = extra or {}
    progress(0, "正在读取项目")
    if mode in ("scan", "count", "tree", "materials"):
        return scan(c, mode, progress, cancelled)
    if mode == "inspect":
        from .checks import inspect_existing

        return dict(
            inspect_existing(c["outfile"], c["options"]["timeout"], cancelled, extra.get("minimum", 0)),
            mode=mode,
        )
    if mode == "preflight":
        from .checks import preflight

        return preflight(c, progress, cancelled, **extra)
    if mode == "fit":
        from .layout import measure

        return dict(measure(c, extra, progress, cancelled), mode=mode, params=extra)
    if mode == "batch":
        messages = []
        for i, item in enumerate(c):

            def update(pct, msg, i=i):
                progress((100 * i + pct) // len(c), f"项目 {i + 1}/{len(c)} · {msg}")

            update(0, "正在准备")
            try:
                r = generate_code_doc(**item, progress=update, cancelled=cancelled)
                state = f"完成 · {r['file_count']} 个文件"
            except InterruptedError:
                raise
            except Exception as exc:
                state = "失败 · " + str(exc)
            messages.append(item["outfile"] + " · " + state)
        return dict(mode=mode, messages=messages)
    if mode == "preview":
        return store.get(c, cancelled, progress)
    if mode == "generate":
        return dict(generate_code_doc(**c, progress=progress, cancelled=cancelled, **extra), mode=mode)
    raise ValueError("未知任务：" + mode)
