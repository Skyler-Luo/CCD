"""Rank complete files and refine an ordered selection using real pagination."""

from pathlib import Path
import re
from collections import defaultdict
import heapq
from src.core.studio import SKIP


class SimilarFiles:
    """Candidate matching on bounded samples of distinct code lines; no source retained."""

    def __init__(self):
        self.buckets = defaultdict(list)
        self.samples = {}

    def add(self, path, rows):
        if len(rows) < 20:
            return None
        # Hash in-process only. Comparing normalized lines ignores indentation and blank lines.
        signatures = {hash(value) for row in rows if len(value := row.strip()) >= 6}
        if len(signatures) < 16:
            return None
        sample = frozenset(heapq.nsmallest(128, signatures))
        keys = heapq.nsmallest(6, sample)
        candidates = {p for k in keys for p in self.buckets[k]}
        for other in sorted(candidates):
            previous, size = self.samples[other]
            if abs(size - len(rows)) > max(size, len(rows)) * 0.12:
                continue
            if len(previous & sample) >= 0.9 * max(len(previous), len(sample)):
                return other
        self.samples[path] = sample, len(rows)
        for key in keys:
            if len(self.buckets[key]) < 8:
                self.buckets[key].append(path)
        return None


def classify(path, roots, digest, lines, seen, similar=False):
    item = Path(path)
    base = next(
        (
            Path(d).absolute()
            for d in roots
            if item != Path(d).absolute() and item.is_relative_to(Path(d).absolute())
        ),
        item.parent,
    )
    parts = {s.casefold() for s in item.relative_to(base).parts}
    stem = item.stem.casefold()
    reason = ""
    if not lines:
        reason = "过滤后为空"
    elif parts & SKIP or re.search(r"\.(min|generated|bundle|g)\.", item.name, re.I):
        reason = "依赖或生成文件"
    elif parts & {"tests", "test", "examples", "demo", "spec"} or re.search(
        r"^test_|_test$|\.(spec|test)$", stem
    ):
        reason = "测试或示例"
    elif digest in seen:
        reason = "内容重复"
    elif similar:
        reason = "高度相似"
    elif item.suffix.lower() in (".yaml", ".yml", ".ini", ".json", ".toml", ".cfg"):
        reason = "配置文件"
    else:
        seen.add(digest)
    if stem in ("main", "index", "app", "manage", "program", "__main__", "bootstrap"):
        rank, label = 0, "项目入口"
    elif parts & {
        "core",
        "services",
        "service",
        "business",
        "domain",
        "algorithm",
        "algorithms",
        "model",
        "models",
        "engine",
        "data",
    }:
        rank, label = 1, "核心逻辑"
    elif parts & {"ui", "components", "views", "widgets"}:
        rank, label = 2, "界面组件"
    else:
        rank, label = 3, "其他源码"
    return base, reason or label, (bool(reason), rank, -lines)


def select_whole(paths, entries, locked, budget):
    chosen = set(locked)
    total = sum(entries[p][0] for p in chosen)
    if not budget:
        chosen.update(paths)
    elif total < budget:
        for p in paths:
            if p in chosen:
                continue
            n = entries[p][0]
            if total + n <= budget:
                chosen.add(p)
                total += n
        remaining = [p for p in paths if p not in chosen]
        if total < budget and remaining:
            closest = min(remaining, key=lambda p: entries[p][0])
            if not chosen or abs(total + entries[closest][0] - budget) <= budget - total:
                chosen.add(closest)
    return [p for p in paths if p in chosen]


def refine(config, paths, locked, target, progress, cancelled):
    """Find a nearby complete-file prefix, retaining manual order and pinned members."""
    from .layout import measure

    if target <= 0 or not paths:
        raise ValueError("请设置目标页数并选择文件")
    order = list(dict.fromkeys(paths))
    optional = [p for p in order if p not in locked]
    lo, hi = (0 if locked else 1), len(optional)
    best = None
    # Re-measure the actual candidate after removing surplus whole files.
    for trial in range(8):
        if lo > hi:
            break
        mid = hi if trial == 0 else (lo + hi) // 2
        active = set(optional[:mid]) | set(locked)
        selection = [p for p in order if p in active]
        cfg = dict(config, selected_files=selection)
        msg = f"第 {trial + 1} 次试排 · {len(selection)} 个文件"
        data = measure(cfg, {"recommend": True}, lambda pct, s, label=msg: progress(pct, label), cancelled)
        pages = data["current"]
        score = (abs(pages - target), pages < target, -mid)
        if best is None or score < best[0]:
            best = score, selection, pages
        if pages == target:
            break
        if pages > target:
            hi = mid - 1
        else:
            lo = mid + 1
    return best[1], best[2]
