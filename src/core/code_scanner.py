# -*- coding: utf-8 -*-
"""
代码文件扫描模块
负责扫描目录并查找符合条件的代码文件
"""

import logging
from functools import lru_cache
import os
from os.path import abspath

from src.core.code_processor import is_binary_file, decode_content, get_language_by_extension, process_source

logger = logging.getLogger(__name__)


@lru_cache(maxsize=8192)
def _binary(path, mtime, size):
    return is_binary_file(path)


def binary(path):
    st = os.stat(path)
    return _binary(path, st.st_mtime_ns, st.st_size)


class CodeFinder:
    """
    递归扫描目录，收集指定后缀的代码文件

    会跳过：
        - 隐藏文件/目录（以 . 开头）
        - 指定的目录名/文件名
        - excludes 命中的文件或目录
        - 疑似二进制文件
    """

    def __init__(self, exts=None, skip_dir_names=None, skip_file_names=None):
        """初始化代码查找器"""
        self.exts = exts or ["py"]
        self.skip_dir_names = skip_dir_names or []
        self.skip_file_names = skip_file_names or []

    def is_code(self, file):
        """判断文件是否为代码文件"""
        lowered = file.lower()
        return any(lowered.endswith("." + ext.lower().lstrip(".")) for ext in self.exts)

    @staticmethod
    def is_hidden_file(file):
        """是否是隐藏文件（以 '.' 开头）"""
        return file.startswith(".")

    @staticmethod
    def exclusion_set(paths):
        if isinstance(paths, frozenset):
            return paths
        if isinstance(paths, (str, os.PathLike)):
            paths = [paths]
        return frozenset(os.path.normcase(abspath(p)) for p in (paths or ()) if p)

    @staticmethod
    def should_be_excluded(file, excludes=None):
        """Only probe actual ancestors. Cost is independent of ignored file count."""
        if not excludes:
            return False
        paths = CodeFinder.exclusion_set(excludes)
        name = os.path.normcase(abspath(file))
        while name not in paths:
            parent = os.path.dirname(name)
            if parent == name:
                return False
            name = parent
        return True

    def find(self, indir, excludes=None, cancelled=None):
        """
        查找目录下所有符合后缀的代码文件

        Args:
            indir: 需要扫描的目录
            excludes: 排除文件或目录（绝对路径）

        Returns:
            代码文件列表（绝对路径）
        """
        files = []
        excludes = self.exclusion_set(excludes)
        if cancelled and cancelled():
            raise InterruptedError("任务已取消")
        if os.path.isfile(indir):
            path = abspath(indir)
            if (
                self.is_code(path)
                and not self.should_be_excluded(path, excludes)
                and not _linked(path)
                and not binary(path)
            ):
                return [path]
            return []
        for root, dirs, names in os.walk(indir, onerror=_raise_error):
            if cancelled and cancelled():
                raise InterruptedError("任务已取消")
            if self.should_be_excluded(root, excludes):
                dirs.clear()
                continue
            dirs[:] = sorted(
                d
                for d in dirs
                if not d.startswith(".")
                and d not in self.skip_dir_names
                and not self.should_be_excluded(os.path.join(root, d), excludes)
                and not _linked(os.path.join(root, d))
            )
            for name in sorted(names):
                if cancelled and cancelled():
                    raise InterruptedError("任务已取消")
                if name.startswith(".") or name in self.skip_file_names or not self.is_code(name):
                    continue
                path = abspath(os.path.join(root, name))
                if not self.should_be_excluded(path, excludes) and not _linked(path) and not binary(path):
                    files.append(path)
        return files


def _raise_error(error):
    raise error


def _linked(path):
    return os.path.islink(path) or bool(getattr(os.lstat(path), "st_file_attributes", 0) & 1024)


def collect_code_files(indirs, exts, excludes, skip_dir_names=None, skip_file_names=None, cancelled=None):
    finder = CodeFinder(exts, skip_dir_names, skip_file_names)
    excludes = finder.exclusion_set(excludes)
    unique = {}
    for folder in indirs:
        for path in finder.find(abspath(folder), excludes, cancelled):
            unique.setdefault(os.path.normcase(os.path.realpath(path)), path)
    return list(unique.values())


def select_files(files, selected):
    if selected is None:
        return files
    available = {os.path.normcase(abspath(f)): f for f in files}
    result = []
    for path in selected:
        key = os.path.normcase(abspath(path))
        if key not in available:
            raise ValueError(f"文件失效、重复或被排除，请重新扫描并确认选择：{path}")
        result.append(available.pop(key))
    return result


def collect_all_file_extensions(indirs, excludes, skip_dir_names=None, skip_file_names=None, cancelled=None):
    """
    扫描目录并收集出现过的文件后缀（用于 GUI 的"自动识别后缀"）

    Args:
        indirs: 源码目录列表
        excludes: 排除路径列表（绝对路径）
        skip_dir_names: 跳过目录名列表
        skip_file_names: 跳过文件名列表

    Returns:
        排序后的后缀列表
    """
    excludes = CodeFinder.exclusion_set(excludes)
    extensions = set()
    skip_dir_names = set(skip_dir_names or [])
    skip_file_names = set(skip_file_names or [])
    for indir in indirs:
        if os.path.isfile(indir):
            ext = os.path.splitext(indir)[1].lower().lstrip(".")
            if (
                ext
                and not CodeFinder.should_be_excluded(indir, excludes)
                and not _linked(indir)
                and not binary(indir)
            ):
                extensions.add(ext)
            continue
        for root, dirs, files in os.walk(indir, onerror=_raise_error):
            if cancelled and cancelled():
                raise InterruptedError("任务已取消")
            root_path = abspath(root)
            if CodeFinder.should_be_excluded(root_path, excludes):
                dirs[:] = []
                continue
            dirs[:] = [
                d
                for d in dirs
                if not d.startswith(".")
                and d not in skip_dir_names
                and not CodeFinder.should_be_excluded(os.path.join(root, d), excludes)
                and not _linked(os.path.join(root, d))
            ]
            for name in files:
                if cancelled and cancelled():
                    raise InterruptedError("任务已取消")
                if name.startswith("."):
                    continue
                if name in skip_file_names:
                    continue
                file_path = abspath(os.path.join(root, name))
                if CodeFinder.should_be_excluded(file_path, excludes):
                    continue
                if _linked(file_path) or binary(file_path):
                    continue
                ext = os.path.splitext(name)[1].lower().lstrip(".")
                if ext:
                    extensions.add(ext)
    return sorted(extensions)


def count_total_lines(files, skip_blank_lines, skip_comment_lines, comment_chars, encoding):
    """
    统计文件的总行数，并分别统计代码行数和注释行数

    Args:
        files: 文件路径列表
        skip_blank_lines: 是否过滤空行
        skip_comment_lines: 是否过滤注释
        comment_chars: 注释前缀列表
        encoding: 文件编码

    Returns:
        dict: 包含以下键值：
            - total_lines: 总行数（过滤后）
            - code_lines: 代码行数（非注释、非空行）
            - comment_lines: 注释行数
            - blank_lines: 空行数
            - raw_lines: 原始总行数（未过滤）
    """
    from collections import Counter

    totals = Counter()
    for file in files:
        _, stats = process_source(
            decode_content(file, encoding),
            get_language_by_extension(file),
            skip_blank_lines,
            skip_comment_lines,
            comment_chars,
        )
        totals.update(stats)
    return dict(totals)
