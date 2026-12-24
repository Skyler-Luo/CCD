"""Keep a small recovery history of configurations, never source files."""

from datetime import datetime
import hashlib
from pathlib import Path
from src.core.project import load_project, save_project
from src.utils.paths import data_root


def directory(path):
    key = hashlib.sha256(str(Path(path).resolve()).casefold().encode()).hexdigest()
    return data_root() / "versions" / key


def versions(path):
    return sorted(directory(path).glob("*.json"), reverse=True)


def backup(path):
    if not Path(path).is_file():
        return
    config = load_project(path)
    dest = directory(path)
    dest.mkdir(parents=True, exist_ok=True)
    save_project(dest / (datetime.now().strftime("%Y-%m-%d %H-%M-%S-%f") + ".json"), config)
    for old in versions(path)[10:]:
        old.unlink(missing_ok=True)


def recent_status(filename, opened=0):
    """Summarize saved configuration/output dates without rescanning source trees."""
    path = Path(filename)
    if not path.is_file():
        return "路径失效", ""
    try:
        modified = path.stat().st_mtime
        cfg = load_project(path)
        output = Path(cfg["outfile"])
        files = [output] + ([output.with_suffix(".pdf")] if cfg["export_pdf"] else [])
        if any(not f.is_file() for f in files):
            state = "待生成"
        elif any(f.stat().st_mtime < modified for f in files):
            state = "配置已更新"
        else:
            state = "已有输出"
        date = datetime.fromtimestamp(opened or modified)
        when = date.strftime("%H:%M") if date.date() == datetime.now().date() else date.strftime("%Y-%m-%d")
        return state, ("上次打开 " if opened else "上次保存 ") + when
    except (OSError, ValueError, TypeError, OverflowError):
        return "无法读取", ""
