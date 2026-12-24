"""Compatibility import: both entry points share the source manager."""

from ..explorer import Explorer as FileSelectDialog

__all__ = ["FileSelectDialog"]
