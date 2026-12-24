"""Bounded process-local cache. No source code is persisted to disk."""

from collections import OrderedDict
from dataclasses import dataclass
from threading import RLock
from pathlib import Path
import hashlib
import os
from src.core.code_processor import get_language_by_extension, process_mapped, decode_bytes
from src.core.parser.redaction import mask


@dataclass(frozen=True)
class Source:
    text: str
    lines: tuple
    numbers: tuple
    stats: dict
    digest: str
    encoding: str
    size: int


class MemoryCache:
    def __init__(self, mb=64):
        self.data = OrderedDict()
        self.lock = RLock()
        self.size = 0
        self.resize(mb)

    def resize(self, mb):
        with self.lock:
            self.limit = max(0, min(512, int(mb))) * 1024**2
            while self.size > self.limit or len(self.data) > 4096:
                self.size -= self.data.popitem(last=False)[1][1]

    def clear(self):
        with self.lock:
            self.size = 0
            self.data.clear()

    def get(self, key):
        with self.lock:
            if key in self.data:
                self.data.move_to_end(key)
                return self.data[key][0]

    def put(self, key, value, cost):
        with self.lock:
            if key in self.data:
                self.size -= self.data.pop(key)[1]
            if cost <= self.limit:
                self.data[key] = value, cost
                self.size += cost
                self.resize(self.limit // 1024**2)
        return value


cache = MemoryCache()


def stamp(path):
    st = os.stat(path)
    return st.st_mtime_ns, st.st_size, st.st_ino


def read_source(path, c, verify=False):
    path = os.path.abspath(path)
    key = os.path.normcase(path)
    options = c.get("options") or {}
    rule = options.get("file_rules", {}).get(key, {})
    enc = rule.get("encoding") or c.get("encoding", "auto")
    blank = rule.get("skip_blank_lines", c.get("skip_blank_lines", True))
    comments = rule.get("skip_comment_lines", c.get("skip_comment_lines", True))
    prefixes = tuple(c.get("comment_chars") or ())
    redact = options.get("redact", False)
    restore = tuple(rule.get("restore", ()))
    sig = stamp(path)
    rawkey = ("raw", key, sig, enc)
    raw = cache.get(rawkey)
    if not raw or verify:
        data = Path(path).read_bytes()
        if stamp(path) != sig:
            raise ValueError("文件在读取期间发生变化，请重试：" + path)
        digest = hashlib.sha256(data).hexdigest()
        if not raw or raw[1] != digest:
            text, encoding = decode_bytes(data, enc, path)
            raw = cache.put(rawkey, (text, digest, encoding), len(text) * 4 + 512)
    text, digest, encoding = raw
    if restore and rule.get("restore_digest") != digest:
        raise ValueError("文件已修改，请在源码管理中重新确认恢复的行：" + path)
    k = ("parsed", key, digest, enc, blank, comments, prefixes, redact, restore)
    hit = cache.get(k)
    if hit:
        return hit
    language = get_language_by_extension(path)
    lines, stats, numbers = process_mapped(
        mask(text, language) if redact else text, language, blank, comments, prefixes, restore
    )
    record = Source(text, tuple(lines), tuple(numbers), stats, digest, encoding, sig[1])
    return cache.put(k, record, 8 * len(text) + 140 * len(lines) + 1024)
