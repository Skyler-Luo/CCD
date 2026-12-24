"""Opt-in real Word checks. All documents are generated in a fresh temporary folder."""

from contextlib import closing
import os
from pathlib import Path
import re
import tempfile
import time
import unittest

from src.core.doc_generator import generate_code_doc
from src.services.checks import inspect_existing
from src.services.layout import measure
from test_workflows import noop, running, sample_config


@unittest.skipUnless(os.environ.get("CCD_TEST_WORD") == "1", "requires desktop Word")
class OfficeTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.src = self.folder / "src"
        self.src.mkdir()
        self.cfg = sample_config(self.folder)
        self.cfg["options"]["timeout"] = 90

    def write(self, files, lines):
        for n in range(files):
            (self.src / f"file{n:02}.py").write_text(
                '"""doc"""\n# 注释\n' + "".join(f"demo_{n:02}_{i:03} = {i}\n" for i in range(lines)),
                encoding="utf8",
            )

    def pages(self, result):
        import pypdfium2 as pdf

        pages = []
        with pdf.PdfDocument(result["pdf_path"]) as doc:
            for i in range(len(doc)):
                with closing(doc[i]) as page, closing(page.get_textpage()) as text:
                    pages.append(re.findall(r"demo_\d+_\d+", text.get_text_range()))
        self.assertTrue(all(pages))
        self.assertEqual(len(pages), result["pdf_pages"])
        self.assertEqual(len(pages), len(result["page_sources"]))
        return pages

    def test_crop_pdf_content_source_map_and_counts(self):
        self.write(39, 100)
        c = dict(self.cfg, preview=True, export_pdf=True)
        full = generate_code_doc(**c)
        original = self.pages(full)
        self.assertGreater(len(original), 60)
        self.assertEqual(len(full["locations"]), 39)
        self.assertEqual(full["word_pages"], len(original))
        self.assertEqual(full["page_sources"][1][0][1][0], 3)
        self.assertEqual(sum(map(len, original)), 3900)
        cut = generate_code_doc(**dict(c, pages_60_mode=True, outfile=str(self.folder / "摘取.docx")))
        kept = self.pages(cut)
        self.assertEqual(kept, original[:30] + original[-30:])
        self.assertEqual(sum(len(x["omitted"]) for x in cut["locations"]), 3900 - sum(map(len, kept)))
        self.assertEqual(cut["page_sources"][31], full["page_sources"][len(original) - 29])
        info = inspect_existing(cut["outfile"], 90, running)
        self.assertEqual((info["pages"], info["pdf_pages"]), (60, 60))
        self.assertEqual(len(info["page_rows"]), 60)
        self.assertEqual(info["page_gaps"], [])
        print(
            f"Word and PDF verified {len(original)} -> {len(kept)} pages and {sum(map(len, kept))} retained lines"
        )

    def test_page_range_original_and_short_document(self):
        self.write(3, 100)
        cfg = dict(self.cfg, preview=True, export_pdf=True, pages_60_mode=True)
        first = generate_code_doc(**cfg)
        reference = self.pages(first)
        self.assertEqual(first["original_pages"], first["output_pages"])
        custom = dict(
            cfg,
            options=dict(cfg["options"], ranges="1,3-4", original=True),
            outfile=str(self.folder / "指定页.docx"),
        )
        result = generate_code_doc(**custom)
        self.assertEqual(self.pages(result), reference[:1] + reference[2:4])
        self.assertEqual(inspect_existing(result["outfile"], 90, running)["page_gaps"], [2])
        self.assertEqual(result["kept_pages"], {1: 1, 3: 2, 4: 3})
        before = Path(result["outfile"]).read_bytes()
        custom["options"]["ranges"] = "999"
        with self.assertRaises(RuntimeError):
            generate_code_doc(**custom)
        self.assertEqual(before, Path(result["outfile"]).read_bytes())

    def test_numbered_highlighted_range_with_trailing_spaces(self):
        for i in range(4):
            (self.src / f"code_{i}.py").write_text(
                '"""注释"""\n' + "\n".join(f"line_{i}_{j:03} = {j} #ignore" for j in range(75)),
                encoding="utf8",
            )
        self.cfg["options"].update(colors=True, numbering="连续", ranges="1,3-4")
        result = generate_code_doc(**dict(self.cfg, export_pdf=True, preview=True))
        self.assertEqual(result["pdf_pages"], 3)
        from docx import Document

        rows = [p.text for p in Document(result["outfile"]).paragraphs]
        kept = sum(len(lines) for parts in result["page_sources"].values() for _, lines in parts)
        self.assertEqual(kept, len(rows))
        self.assertTrue(all("line_" in row and row.endswith(" ") for row in rows))

    def test_real_layout_assistant(self):
        self.write(3, 100)
        trial = measure(
            self.cfg, dict(base=self.cfg, target=5, minimum=50, min_font=10.5, margin_delta=0), noop, running
        )
        self.assertEqual(trial["pages"], 5)
        self.assertFalse(trial["short"])
        self.assertGreater(trial["current"], trial["pages"])
        self.assertFalse(Path(self.cfg["outfile"]).exists())
        self.assertEqual(trial["best"]["font_size"], 10.5)
        self.assertNotIn("top_margin", trial["best"])

    def test_cancel_word_job(self):
        self.write(1, 120)
        target = Path(self.cfg["outfile"])
        target.write_bytes(b"existing")
        start = [None]

        def progress(n, _):
            if n == 91:
                start[0] = time.monotonic()

        with self.assertRaises(InterruptedError):
            generate_code_doc(
                **dict(self.cfg, export_pdf=True),
                progress=progress,
                cancelled=lambda: start[0] is not None and time.monotonic() - start[0] > 0.45,
            )
        self.assertEqual(target.read_bytes(), b"existing")
        self.assertFalse(target.with_suffix(".pdf").exists())
        self.assertFalse(list(self.folder.glob(".ccd-*")))
