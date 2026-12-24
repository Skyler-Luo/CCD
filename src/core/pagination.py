"""Word page coordinates before cropping. Offsets are UTF-16 positions in Word."""

from bisect import bisect_right
from .office import checkpoint


def page_map(doc, count):
    # Read the main story once. Avoid one COM roundtrip for each source line.
    text = doc.Content.Text
    paragraphs = [0]
    pos = 0
    for ch in text:
        pos += 2 if ord(ch) > 65535 else 1
        if ch == "\r":
            paragraphs.append(pos)
    starts = []
    for i in range(1, count + 1):
        checkpoint()
        starts.append(doc.GoTo(What=1, Which=1, Count=i).Start)
    ends = starts[1:] + [doc.Content.End]
    ranges = {}
    for mark in doc.Bookmarks:
        checkpoint()
        name = mark.Name
        if not name.startswith("CCDFile"):
            continue
        region = mark.Range
        a, b = region.Start, region.End
        base = bisect_right(paragraphs, a) - 1
        first, last = max(0, bisect_right(starts, a) - 1), max(0, bisect_right(starts, max(a, b - 1)) - 1)
        ranges[name] = [
            (
                i + 1,
                bisect_right(paragraphs, max(starts[i], a)) - 1 - base,
                bisect_right(paragraphs, max(a, min(ends[i], b) - 1)) - 1 - base,
            )
            for i in range(first, last + 1)
        ]
    return ranges


def bind_locations(result):
    key = result.get("original_map") or result.get("page_map", {})
    keep = result.get("kept_pages")
    pages = {}
    for number, source in enumerate(result.get("locations", []), 10000):
        bookmark = f"CCDFile{number}"
        numbers = source["numbers"]
        original = key.get(bookmark, [])
        source["original"] = [part[0] for part in original]
        source["pages"] = []
        retained = set()
        for page, first, last in original:
            if keep is not None and page not in keep:
                continue
            mapped = keep[page] if keep is not None else page
            lines = numbers[first : last + 1]
            if not lines:
                continue
            retained.update(lines)
            source["pages"].append(mapped)
            pages.setdefault(mapped, []).append((number - 10000, lines))
        if original and keep is not None:
            source["omitted"] = [line for line in numbers if line not in retained]
        if not original and not result.get("original_map") and bookmark in result.get("mapping", {}):
            a, b = result["mapping"][bookmark]
            source["pages"] = list(range(a, b + 1))
    result["page_sources"] = pages
