"""Measure a temporary full document in one isolated Word instance."""

from pathlib import Path
import tempfile
from src.core.doc_generator import generate_code_doc
from src.core.office import checkpoint, run


def measure(c, params, progress, cancelled):
    with tempfile.TemporaryDirectory(prefix="ccd-fit-", ignore_cleanup_errors=True) as folder:
        cfg = dict(
            c,
            export_pdf=False,
            pages_60_mode=False,
            outfile=str(Path(folder) / "measure.docx"),
            options=dict(c.get("options", {}), ranges=""),
        )
        result = generate_code_doc(
            **cfg, preview=True, progress=lambda p, msg: progress(p // 3, msg), cancelled=cancelled
        )
        progress(36, "Word 正在比较排版方案")
        info = run(
            "fit",
            cfg["outfile"],
            result["style_name"],
            params,
            timeout=cfg["options"].get("timeout", 180),
            cancelled=cancelled,
        )
        info["total"] = result["total_lines"]["total_lines"]
        if params.get("recommend"):
            info["sources"] = result["locations"]
            return info
        proposal = dict(info["best"])
        if proposal:
            progress(76, "重新生成并核对建议版式")
            cfg.update(proposal)
            generate_code_doc(**cfg, cancelled=cancelled)
            checked = run(
                "fit",
                cfg["outfile"],
                result["style_name"],
                dict(params, verify=True),
                timeout=cfg["options"].get("timeout", 180),
                cancelled=cancelled,
            )
            info["pages"] = checked["current"]
            info["short"] = checked["short"]
        return info


def fit_document(filename, style_name, params):
    """Runs in the dedicated Word worker. The original document is never edited."""
    import win32com.client
    from src.core.pagination import page_map

    word = doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        word.AutomationSecurity = 3
        checkpoint()
        doc = word.Documents.Open(str(Path(filename).resolve()), ReadOnly=True, AddToRecentFiles=False)

        def count():
            checkpoint()
            doc.Repaginate()
            return doc.ComputeStatistics(2)

        current = count()
        if params.get("recommend"):
            return dict(current=current, spans=page_map(doc, current))
        minimum = params.get("minimum", 0)

        def short(n):
            if not minimum:
                return []
            starts = [doc.GoTo(What=1, Which=1, Count=i).Start for i in range(1, n + 1)]
            return [
                i + 1
                for i, (a, b) in enumerate(zip(starts, starts[1:]))
                if doc.Range(a, b).ComputeStatistics(1) < minimum
            ]

        if params.get("verify"):
            return dict(current=current, short=short(current))
        target = params["target"]
        baseline = short(current)
        if current == target and not baseline:
            return dict(current=current, pages=current, short=[], best={}, trials=1)
        style = doc.Styles(style_name)
        fmt = style.ParagraphFormat
        fmt.SpaceBefore = fmt.SpaceAfter = 0
        fmt.LineSpacingRule = 4
        cfg = params["base"]
        base_size = cfg["font_size"]
        sizes = [base_size]
        low_size = min(base_size, params.get("min_font", base_size))
        if low_size < base_size:
            middle = round(base_size + low_size) * 0.5
            if low_size < middle < base_size:
                sizes.append(middle)
            sizes.append(low_size)
        limit = params.get("margin_delta", 0)
        best = (abs(current - target), len(baseline), 0)
        result = dict(current=current, pages=current, short=baseline, best={}, trials=1)
        for reduction in [0, limit] if limit else [0]:
            margins = {}
            if reduction:
                for section in doc.Sections:
                    for side in ("Top", "Bottom", "Left", "Right"):
                        key = side.lower() + "_margin"
                        value = max(cfg[key] - reduction, min(cfg[key], 1.0))
                        if side in ("Top", "Bottom"):
                            distance = cfg["header_distance" if side == "Top" else "footer_distance"]
                            value = max(value, min(cfg[key], distance + 0.3))
                        margins[key] = round(value, 2)
                        setattr(section.PageSetup, side + "Margin", word.CentimetersToPoints(margins[key]))
            height = (
                doc.Sections(1).PageSetup.PageHeight
                - doc.Sections(1).PageSetup.TopMargin
                - doc.Sections(1).PageSetup.BottomMargin
            )
            for size in dict.fromkeys(sizes):
                style.Font.Size = size
                lo = int(size * 20 + 0.999)
                hi = min(1440, int(height * 20 / max(1, minimum)))
                pages = current
                for _ in range(12):
                    if hi < lo:
                        break
                    if _ == 0:
                        mid = min(hi, max(lo, round(cfg["line_spacing"] * 20)))
                    elif _ == 1:
                        mid = lo if pages > target else hi
                    else:
                        mid = (lo + hi) // 2
                    fmt.LineSpacing = mid / 20
                    pages = count()
                    result["trials"] += 1
                    if abs(pages - target) <= best[0]:
                        bad = short(pages)
                        score = (
                            abs(pages - target),
                            len(bad),
                            reduction * 10
                            + abs(size - base_size)
                            + abs(cfg["line_spacing"] - mid / 20) / 100,
                        )
                        if score < best:
                            best = score
                            result.update(
                                pages=pages,
                                short=bad,
                                best=dict(
                                    margins,
                                    font_size=size,
                                    space_before=0,
                                    space_after=0,
                                    line_spacing=mid / 20,
                                ),
                            )
                        if pages == target and not bad:
                            return result
                    if pages >= target:
                        hi = mid - 1
                    else:
                        lo = mid + 1
                if pages < target and not minimum:
                    break
        return result
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        finally:
            if word is not None:
                word.Quit()
