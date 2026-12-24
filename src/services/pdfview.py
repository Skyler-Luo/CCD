"""PDFium is serialized in a dedicated render queue. Qt pixmaps stay on the UI thread."""

import re
from threading import RLock
from contextlib import closing
import pypdfium2 as pdf
import pypdfium2.raw as raw
from PyQt5.QtGui import QImage

guard = RLock()


def render(path, index, width):
    with guard, pdf.PdfDocument(path) as doc, closing(doc[index]) as page:
        scale = max(0.05, width / page.get_width())
        with closing(
            page.render(scale=scale, force_bitmap_format=raw.FPDFBitmap_BGR, rev_byteorder=True)
        ) as bitmap:
            return QImage(
                bytes(bitmap.buffer), bitmap.width, bitmap.height, bitmap.stride, QImage.Format_RGB888
            ).copy()


def search(path, query, cancelled):
    needle = query.casefold()
    results = []
    with guard:
        document = pdf.PdfDocument(path)
        pages = len(document)
    try:
        for i in range(pages):
            if cancelled():
                raise InterruptedError()
            with guard, closing(document[i]) as page, closing(page.get_textpage()) as text:
                for line in text.get_text_range().splitlines():
                    if needle in line.casefold():
                        results.append((i + 1, line.strip()[:200]))
    finally:
        with guard:
            document.close()
    return results


def locate(path, index, ratio, source_lines):
    """Only return a verified match. Never guess on a header, a blank or an unmatched wrap."""
    with (
        guard,
        pdf.PdfDocument(path) as doc,
        closing(doc[index]) as page,
        closing(page.get_textpage()) as text,
    ):
        rows = text.get_text_range()
        height = page.get_height()
        pos = max(0, min(height, (1 - ratio) * height))
        candidates = []
        for match in re.finditer(r"[^\r\n]+", rows):
            if not match[0].strip():
                continue
            try:
                _, bottom, _, top = text.get_charbox(match.start() + len(match[0]) - len(match[0].lstrip()))
            except Exception:
                continue
            candidates.append((abs((bottom + top) / 2 - pos), match[0]))
    if not candidates:
        return None
    distance, value = min(candidates)
    if distance > 12:
        return None
    clean = lambda s: re.sub(r"\s+", "", s)
    fragment = clean(value)
    exact, partial = [], []
    for file, line, content in source_lines:
        candidate = clean(content)
        if candidate and (fragment == candidate or re.sub(r"^\d+", "", fragment) == candidate):
            exact.append((file, line))
        elif len(fragment) >= 6 and fragment in candidate:
            partial.append((file, line))
    matches = exact or partial
    return matches[0] if len(matches) == 1 else None
