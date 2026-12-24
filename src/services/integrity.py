"""Check files against an adjacent SHA-256 manifest."""

import hashlib
from pathlib import Path
import re


def verify_downloads(filename, cancelled=None):
    manifest = Path(filename).resolve()
    seen = set()
    matched = False
    for line in manifest.read_text(encoding="utf-8-sig").splitlines():
        if not line.strip():
            continue
        m = re.fullmatch(r'([0-9a-fA-F]{64})\s+\*?([^\\/:*?"<>|]+)', line)
        if not m:
            raise ValueError("校验清单格式无效")
        expected, name = m.groups()
        file = manifest.parent / name
        if file.resolve().parent != manifest.parent or name.casefold() in seen:
            raise ValueError("校验清单含重复或无效文件名")
        seen.add(name.casefold())
        if not file.is_file():
            yield name, None
            continue
        matched = True
        h = hashlib.sha256()
        with file.open("rb") as stream:
            for chunk in iter(lambda: stream.read(1024 * 1024), b""):
                if cancelled and cancelled():
                    raise InterruptedError("任务已取消")
                h.update(chunk)
        yield name, h.hexdigest() == expected.lower()
    if not matched:
        raise ValueError("请把下载文件与 SHA256 清单放在同一个目录")
