"""Conservative local detection. Match and replace the same spans, without logging values."""

import re
from dataclasses import dataclass

_KEYS = r"(?:password|passwd|pwd|api[_-]?key|secret(?:[_-]?key)?|client[_-]?secret|access[_-]?token|auth[_-]?token|refresh[_-]?token|private[_-]?key|token)"
_ASSIGN = re.compile(rf"""(?ix)
    (?<![\w])(?:[a-z0-9]+_)*{_KEYS}\b['"]?[ \t]*[:=](?!=)[ \t]*
    (?P<value>(?:[rfub]{{0,2}})?(?P<quote>['"]{{3}}|['"\x60])|[^\s,;}}\]]+)
""")
_PEM = re.compile(r"-----BEGIN ([\w ]*PRIVATE KEY)-----.*?(?:-----END \1-----|\Z)", re.S)
_URI = re.compile(r"(?<=://)[^/\s:@]+:[^/\s]*@")
_AUTH = re.compile(r"(?i)\bBearer[ \t]+([A-Za-z0-9._~+/\-=]{5,})")
_LINE = re.compile(r"\r\n?|\n")


@dataclass(frozen=True)
class Finding:
    start: int
    end: int
    reason: str


def _block(text, m):
    """Identify the body of an indented YAML block scalar."""
    line_start = text.rfind("\n", 0, m.start()) + 1
    parent = len(text[line_start : m.start()]) - len(text[line_start : m.start()].lstrip())
    offset = text.find("\n", m.end())
    if offset < 0:
        return None
    start = None
    end = offset + 1
    for line in re.finditer(r"[^\r\n]+", text[end:]):
        row = line[0]
        if not row.strip():
            continue
        indent = len(row) - len(row.lstrip())
        if indent <= parent:
            break
        if start is None:
            start = offset + 1 + line.start() + indent
        end = offset + 1 + line.end()
    if start is not None:
        return Finding(start, end, "多行凭据")


def findings(text):
    matches = [Finding(m.start(), m.end(), "私钥") for m in _PEM.finditer(text)]
    matches.extend(Finding(m.start(), m.end() - 1, "连接凭据") for m in _URI.finditer(text))
    matches.extend(Finding(*m.span(1), "访问令牌") for m in _AUTH.finditer(text))
    for m in _ASSIGN.finditer(text):
        quote = m["quote"]
        if not quote:
            value = m["value"]
            if value.lower() in ("none", "null", "true", "false", "******"):
                continue
            if re.fullmatch(r"[|>][1-9+\-]{0,2}", value):
                hit = _block(text, m)
                if hit:
                    matches.append(hit)
                continue
            if re.match(
                r"(?i)(?:os\.(?:getenv|environ)\b|process\.env\.|System\.getenv\(|\$\{[a-z_]\w*\}$)", value
            ):
                continue
            start, end = m.span("value")
        else:
            start = end = m.end()
            while end < len(text):
                if text.startswith(quote, end) or (
                    len(quote) == 1 and quote != "\x60" and text[end] in "\r\n"
                ):
                    break
                end += 2 if text[end] == "\\" else 1
            end = min(end, len(text))
        if start < end and text[start:end] != "******":
            matches.append(Finding(start, end, "疑似密钥或密码"))
    merged = []
    for f in sorted(matches, key=lambda f: (f.start, -f.end)):
        if merged and f.start < merged[-1].end:
            prev = merged[-1]
            merged[-1] = Finding(prev.start, max(prev.end, f.end), prev.reason)
        else:
            merged.append(f)
    return merged


def mask(text, language=None):
    chunks = []
    cursor = 0
    for hit in findings(text):
        chunks.append(text[cursor : hit.start])
        # Keep the original line offsets for side-by-side inspection.
        value = text[hit.start : hit.end]
        substitute = "******"
        if (
            language == "python"
            and hit.reason == "疑似密钥或密码"
            and hit.start
            and text[hit.start - 1] not in ('"', "'")
        ):
            substitute = "'******'"
        chunks.append(substitute + "".join(_LINE.findall(value)))
        cursor = hit.end
    return "".join(chunks) + text[cursor:]


def sensitive_lines(text):
    from bisect import bisect_right

    breaks = [m.end() for m in _LINE.finditer(text)]
    return sorted({1 + bisect_right(breaks, hit.start) for hit in findings(text)})
