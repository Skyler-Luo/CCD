"""Use exactly the same selection rules in all operations."""

from pathlib import Path
from src.core.code_scanner import collect_code_files, select_files
from src.core.code_processor import (
    normalize_paths,
    read_gitignore_excludes,
    DEFAULT_SKIP_DIRS,
    DEFAULT_SKIP_FILES,
)
from src.core.validation.config import norm


def collect(c, cancelled=None, all_files=False):
    opts = c.get("options") or {}
    exclusions = list(c.get("excludes") or [])
    if opts.get("gitignore"):
        exclusions.extend(read_gitignore_excludes(c["indirs"], cancelled))
    if c.get("outfile"):
        exclusions.extend([c["outfile"], str(Path(c["outfile"]).with_suffix(".pdf"))])
    if c.get("template_path"):
        exclusions.append(c["template_path"])
    files = collect_code_files(
        c["indirs"],
        c["exts"],
        normalize_paths(exclusions),
        c.get("skip_dir_names") or DEFAULT_SKIP_DIRS,
        c.get("skip_file_names") or DEFAULT_SKIP_FILES,
        cancelled,
    )
    if all_files:
        return files
    selected = select_files(files, c.get("selected_files"))
    missing = set(map(norm, opts.get("locked", []))) - set(map(norm, selected))
    if missing:
        raise ValueError("锁定文件缺失或被排除：" + sorted(missing)[0])
    if not selected:
        raise ValueError("没有匹配的源码文件，请检查目录、后缀和选择范围")
    return selected
