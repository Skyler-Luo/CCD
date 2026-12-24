# -*- coding: utf-8 -*-
"""
弹出对话框组件包，对外统一接口
"""

from .extension_select import ExtensionSelectDialog
from .comment_prefix import CommentPrefixDialog, COMMENT_PREFIX_BY_LANG
from .log_view import LogViewDialog

__all__ = ["ExtensionSelectDialog", "CommentPrefixDialog", "COMMENT_PREFIX_BY_LANG", "LogViewDialog"]
