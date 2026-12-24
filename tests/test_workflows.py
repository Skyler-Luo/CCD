"""Cross-feature regressions without requiring an interactive Word installation."""

import hashlib
import json
import os
import tempfile
import unittest
import zipfile
from dataclasses import asdict
from pathlib import Path
from unittest.mock import patch

from click.testing import CliRunner
from docx import Document

from cli import main
from src.core.code_processor import process_mapped, read_gitignore_excludes
from src.core.code_scanner import CodeFinder, select_files
from src.core.doc_generator import generate_code_doc
from src.core.parser.redaction import mask, sensitive_lines
from src.core.project import save_project, load_project
from src.core.studio import Options
from src.core.validation.config import norm, validate_options
from src.services.cache import cache, MemoryCache, read_source
from src.services.checks import preflight
from src.services.export import publish
from src.services.integrity import verify_downloads
from src.services.materials import check_items, compare, bundle, write_manual, material_text
from src.services.preview import PreviewStore
from src.services.projects import backup, versions
from src.services.recommend import classify, select_whole, refine
from src.services.sources import collect
from src.services.tasks import execute
from src.utils.paths import data_root


def sample_config(folder):
    return dict(
        title="样本 V1",
        indirs=[str(folder / "src")],
        exts=["py"],
        comment_chars=[],
        font_name="Consolas",
        font_size=10.5,
        space_before=0.0,
        space_after=2.3,
        line_spacing=10.5,
        excludes=[],
        outfile=str(folder / "样本 V1.docx"),
        template_path=None,
        skip_blank_lines=True,
        skip_comment_lines=True,
        encoding="auto",
        header_font="宋体",
        header_font_size=10.5,
        top_margin=2.5,
        bottom_margin=2.5,
        left_margin=2.5,
        right_margin=2.5,
        header_distance=1.5,
        footer_distance=1.75,
        page_number_format="{page}",
        selected_files=None,
        pages_60_mode=False,
        export_pdf=False,
        header_title_align="左对齐",
        page_number_position="页眉",
        page_number_align="右对齐",
        options=asdict(Options(name="样本", version="V1")),
    )


def noop(*args):
    pass


def running():
    return False


class Parsing(unittest.TestCase):
    def test_rust_shell_yaml(self):
        tests = [
            ("rust", 'fn main(){/*a /* xx */ b*/ let s=r#"//keep"#; }', "//keep", "xx"),
            ("shellscript", 'echo "$' + '{arg#keep}" # xx', "#keep", "xx"),
            ("yaml", "body: |\n  text\n\n  #keep\n#xx", "#keep", "xx"),
            ("typescript", 'const a = "https://keep"; // xx', "//keep", "xx"),
            ("go", "x := " + chr(96) + "//keep" + chr(96) + " //xx", "//keep", "xx"),
        ]
        for lang, text, keep, drop in tests:
            with self.subTest(lang=lang):
                lines, stats, nos = process_mapped(text, lang, True, True, [])
                self.assertIn(keep, "\n".join(lines))
                self.assertNotIn(drop, "\n".join(lines))
                self.assertEqual(len(nos), stats["total_lines"])
                if lang == "yaml":
                    self.assertEqual(nos, [1, 2, 3, 4])

    def test_multiline_strings_and_blank_lines(self):
        text = '"""文档\n\n结束"""\nvalue="""#真实数据\n\n末尾"""\n# 注释\n\na=1\n'
        a, stats, nos = process_mapped(text, "python", True, True, [])
        self.assertEqual(a, ['value="""#真实数据', "", '末尾"""', "a=1"])
        self.assertEqual(nos, [4, 5, 6, 9])
        self.assertEqual(stats["raw_lines"], 9)
        self.assertEqual(process_mapped("a\n#removed\n\nb", "python", False, True, [])[2], [1, 3, 4])

    def test_control_char_does_not_shift_line_numbers(self):
        lines, _, mapped = process_mapped("a=1\x0b #foo\nb=2 #bar", "python", True, True, [])
        self.assertEqual(mapped, [1, 2])
        self.assertEqual([s.strip() for s in lines], [r"a=1\x0b", "b=2"])

    def test_redaction_and_line_alignment(self):
        text = (
            'API_KEY=demo#tail\npassword: "abc\\"def"\n'
            "token: |-\n  sample-one\n  sample-two\nurl=https://user:demo@example.org/\n"
            "Authorization: Bearer demo123\n-----BEGIN RSA PRIVATE KEY-----\nFAKE\n-----END RSA PRIVATE KEY-----"
        )
        result = mask(text)
        self.assertEqual(sensitive_lines(text), [1, 2, 4, 6, 7, 8])
        for s in ["demo", "tail", "abc", "def", "sample", "FAKE", "user:"]:
            self.assertNotIn(s, result)
        self.assertIn("example.org/", result)
        self.assertEqual(result.count("\n"), text.count("\n"))
        self.assertEqual(mask('password = os.environ["X"]'), 'password = os.environ["X"]')

    def test_redaction_keeps_docstring_filter(self):
        text = 'token=123\n"""删掉"""\nprint("保留")'
        a = process_mapped(mask(text, "python"), "python", True, True, [])[0]
        self.assertEqual(a, ["token='******'", 'print("保留")'])

    def test_option_rejection(self):
        for options in [
            {"unknown": 0},
            {"timeout": 1},
            {"tabs": True},
            {"locked": [3]},
            {"file_rules": {"x": {"restore": [0]}}},
            {"ranges": "9-3"},
            {"ranges": "0"},
            [],
        ]:
            with self.subTest(options=options), self.assertRaises(ValueError):
                validate_options(options)

    def test_memory_cache_eviction(self):
        c = MemoryCache(1)
        c.put("a", 1, 740000)
        c.put("b", 2, 740000)
        self.assertIsNone(c.get("a"))
        self.assertEqual(c.get("b"), 2)
        c.resize(0)
        self.assertEqual(c.size, 0)
        self.assertIsNone(c.get("b"))


class Workspace(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.addCleanup(cache.clear)
        self.root = Path(tmp.name) / "中文, 目录; 项目"
        self.src = self.root / "src"
        self.src.mkdir(parents=True)
        self.cfg = sample_config(self.root)
        self.out = Path(self.cfg["outfile"])
        self.file = self.src / "main.py"
        self.file.write_text("# test\nx=1\n", encoding="utf8")
        self.other = self.src / "other.py"
        self.other.write_text("y=2", encoding="utf8")
        self.project = self.root / "sample.ccd.json"

    def test_config_project_roundtrip(self):
        a = str(self.file)
        self.cfg["selected_files"] = [a]
        self.cfg["options"].update(locked=[a], file_rules={norm(a): {"skip_comment_lines": False}})
        save_project(self.project, self.cfg)
        self.assertNotIn(str(self.root).replace("\\", "\\\\"), self.project.read_text(encoding="utf8"))
        self.assertEqual(load_project(self.project), self.cfg)
        moved = self.root.with_name("新位置")
        self.root.rename(moved)
        c = load_project(moved / self.project.name)
        self.assertEqual(collect(c), [str(moved / "src/main.py")])
        self.assertEqual(len(read_source(collect(c)[0], c).lines), 2)

    def test_version_one_and_invalid_data(self):
        save_project(self.project, self.cfg)
        data = json.loads(self.project.read_text(encoding="utf8"))
        data["version"] = 1
        del data["config"]["options"]
        self.project.write_text(json.dumps(data), encoding="utf8")
        self.assertEqual(load_project(self.project)["options"], asdict(Options()))
        for key, value in [
            ("template_path", 12),
            ("line_spacing", 0),
            ("left_margin", 48),
            ("top_margin", float("nan")),
        ]:
            broken = dict(data, config=dict(data["config"], **{key: value}))
            self.project.write_text(json.dumps(broken), encoding="utf8")
            with self.assertRaises(ValueError):
                load_project(self.project)

    def test_project_history(self):
        with patch("src.services.projects.data_root", return_value=self.root / "data"):
            for i in range(12):
                self.cfg["title"] = str(i)
                save_project(self.project, self.cfg)
                backup(self.project)
            files = versions(self.project)
            self.assertEqual(len(files), 10)
            self.assertEqual(load_project(files[0])["title"], "11")

    def test_portable_path(self):
        import sys

        (self.root / "portable.flag").write_bytes(b"")
        with (
            patch.object(sys, "frozen", True, create=True),
            patch.object(sys, "executable", str(self.root / "CCD.exe")),
        ):
            self.assertEqual(data_root(), self.root / "Data")

    def test_mixed_encoding_and_output_order(self):
        self.file.write_bytes('x="汉字"'.encode("gb18030"))
        self.other.write_text('"""delete"""\ny = "汉字"', encoding="utf-8-sig")
        self.cfg.update(selected_files=[str(self.other), str(self.file)], encoding="utf-8-sig")
        self.cfg["options"]["file_rules"][norm(self.file)] = {"encoding": "gb18030"}
        self.cfg["options"].update(numbering="连续", labels="文件名", colors=True, digits="Arial")
        generate_code_doc(**self.cfg)
        rows = [p.text.strip() for p in Document(self.out).paragraphs]
        self.assertEqual(rows, ["other.py", '1  y = "汉字"', "main.py", '2  x="汉字"'])

    def test_selection_guards(self):
        a, b = str(self.file), str(self.other)
        self.assertEqual(select_files([a, b], [b, a]), [b, a])
        with self.assertRaises(ValueError):
            select_files([a, b], [a, a])
        self.cfg.update(selected_files=[a])
        self.cfg["options"].update(locked=[b])
        with self.assertRaisesRegex(ValueError, "锁定"):
            collect(self.cfg)
        self.assertFalse(CodeFinder.should_be_excluded(self.src / "test-two/a.py", [self.src / "test"]))
        self.assertTrue(CodeFinder.should_be_excluded(self.src / "test/sub/a.py", [self.src / "test"]))

    def test_nested_ignore_and_cancellation(self):
        sub = self.src / "app"
        sub.mkdir()
        (self.src / ".gitignore").write_text("*.py\n!main.py\n", encoding="utf8")
        (sub / ".gitignore").write_text("!keep.py\n", encoding="utf8")
        for name in ("a", "keep"):
            (sub / (name + ".py")).write_text("x=0")
        self.cfg["options"]["gitignore"] = True
        self.assertEqual(set(collect(self.cfg)), {str(self.file), str(sub / "keep.py")})
        with self.assertRaises(InterruptedError):
            read_gitignore_excludes([self.src], lambda: True)
        with self.assertRaises(InterruptedError):
            preflight(self.cfg, cancelled=lambda: True)

    def test_file_rules_and_stale_restore(self):
        r = read_source(self.file, self.cfg)
        self.assertEqual(r.numbers, (2,))
        self.cfg["options"]["file_rules"][norm(self.file)] = {"restore": [1], "restore_digest": r.digest}
        self.assertEqual(read_source(self.file, self.cfg).numbers, (1, 2))
        st = self.file.stat()
        self.file.write_text("# test\nx=9\n", encoding="utf8")
        os.utime(self.file, ns=(st.st_atime_ns, st.st_mtime_ns))
        with self.assertRaisesRegex(ValueError, "重新确认"):
            read_source(self.file, self.cfg, verify=True)

    def test_count_tree_check_and_output_agree(self):
        self.other.write_text("# Nothing")
        result = execute("generate", self.cfg, noop, running)
        self.assertEqual((result["file_count"], result["skipped_empty"]), (1, 1))
        stats = execute("count", self.cfg, noop, running)
        self.assertEqual(result["total_lines"], stats["stats"])
        tree = execute("tree", self.cfg, noop, running)
        self.assertEqual(tree["entries"][str(self.other)][0], 0)
        report = preflight(self.cfg, fonts=["Consolas"])
        self.assertEqual(len(report["digests"]), 2)
        self.assertEqual(stats["stats"], report["stats"])
        self.assertIn("宋体", str(report["issues"]))
        self.assertIn("1 行", execute("materials", self.cfg, noop, running)["report"])

    def test_guard_after_preflight(self):
        digests = preflight(self.cfg)["digests"]
        self.file.write_text("x=23")
        with self.assertRaisesRegex(ValueError, "已变化"):
            generate_code_doc(**self.cfg, expected_sources=digests)
        self.assertFalse(self.out.exists())
        self.assertIn("增删或修改", str(preflight(self.cfg, previous=digests)["issues"]))

    def test_unavailable_word_preserves_old_files(self):
        pdf = self.out.with_suffix(".pdf")
        pdf.write_bytes(b"old pdf")
        self.out.write_bytes(b"old")
        with patch("src.core.word_com_helper.check_word_available", return_value=(False, "测试 Word 不可用")):
            for update in (dict(pages_60_mode=True), dict(export_pdf=True), dict(options={"ranges": "1,3"})):
                with self.subTest(update=update), self.assertRaises(RuntimeError):
                    generate_code_doc(**dict(self.cfg, **update))
                self.assertEqual(self.out.read_bytes(), b"old")
                self.assertEqual(pdf.read_bytes(), b"old pdf")

    def test_rollback_on_second_rename_failure(self):
        a, b = self.root / "stage-a", self.root / "stage-b"
        a.write_bytes(b"new a")
        b.write_bytes(b"new b")
        self.out.write_bytes(b"old a")
        pdf = self.out.with_suffix(".pdf")
        pdf.write_bytes(b"old b")
        replace = os.replace

        def simulate(src, dst):
            if src == b:
                raise PermissionError("busy")
            return replace(src, dst)

        with (
            patch("src.services.export.os.replace", side_effect=simulate),
            self.assertRaises(PermissionError),
        ):
            publish([(a, self.out), (b, pdf)])
        self.assertEqual(self.out.read_bytes(), b"old a")
        self.assertEqual(pdf.read_bytes(), b"old b")
        self.assertFalse(list(self.root.glob(".ccd-backup-*")))

    def test_preview_cache_and_cleanup(self):
        def fake(**cfg):
            path = Path(cfg["outfile"]).with_suffix(".pdf")
            path.write_bytes(b"%PDF")
            return {"pdf_path": str(path)}

        store = PreviewStore()
        self.addCleanup(store.close)
        with patch("src.services.preview.generate_code_doc", side_effect=fake) as mock:
            r = store.get(self.cfg, running, noop)
            self.assertFalse(r["cached"])
            self.assertTrue(store.get(dict(self.cfg, export_pdf=True), running, noop)["cached"])
            self.assertEqual(mock.call_count, 1)
            self.assertEqual(store.pdf_source(r["pdf_path"]), b"%PDF")
            store.release(r["pdf_path"])
            self.assertFalse(Path(r["pdf_path"]).exists())
            restored = store.get(self.cfg, running, noop)
            self.assertTrue(restored["cached"])
            self.assertEqual(Path(restored["pdf_path"]).read_bytes(), b"%PDF")
            self.assertEqual(mock.call_count, 1)
            self.file.write_text("x=2")
            self.assertFalse(store.get(self.cfg, running, noop)["cached"])
            self.assertFalse(Path(r["pdf_path"]).exists())
            self.assertEqual(mock.call_count, 2)

    def test_materials_template_and_archive(self):
        doc = Document()
        p = doc.add_paragraph("标题 ")
        p.add_run("{软件").bold = True
        p.add_run("名称} {版本号}")
        doc.sections[0].header.paragraphs[0].text = "{著作权人}"
        doc.add_table(rows=1, cols=1).cell(0, 0).text = "{软件名称}"
        template = self.root / "template.docx"
        doc.save(template)
        manual = self.root / "手册.docx"
        opts = Options(name="示例", version="V2", owner="甲")
        write_manual(template, manual, opts, "说明", self.out)
        contents = material_text(manual)
        self.assertIn("标题 示例 V2", contents)
        self.assertIn("甲", contents)
        self.assertIn("示例", contents)
        self.assertIn("示例", compare([template, manual]))
        items = [("说明书", str(manual))]
        self.assertIn("占位文字", check_items(items, opts, "示例", running)[0])
        zip_path = self.root / "包.zip"
        bundle(items, zip_path, "{材料名}-{软件名称}", opts, running)
        with zipfile.ZipFile(zip_path) as z:
            self.assertEqual(z.namelist(), ["说明书-示例.docx"])
            self.assertIsNone(z.testzip())
            self.assertEqual(z.read(z.namelist()[0]), manual.read_bytes())
        before = zip_path.read_bytes()
        with self.assertRaises(ValueError):
            bundle(items * 2, zip_path, "same", opts, running)
        self.assertEqual(zip_path.read_bytes(), before)

    def test_cli_project_overrides(self):
        self.cfg.update(export_pdf=False, selected_files=[str(self.file)])
        self.cfg["options"]["ranges"] = "5-10"
        save_project(self.project, self.cfg)
        dest = str(self.root / "new.docx")
        with patch(
            "cli.generate_code_doc",
            return_value=dict(outfile=dest, file_count=1, total_lines={"total_lines": 1}),
        ) as gen:
            res = CliRunner().invoke(
                main,
                [
                    "--project",
                    str(self.project),
                    "-o",
                    dest,
                    "--pdf",
                    "--redact",
                    "--gitignore",
                    "--no-pages-60-mode",
                    "--keep-blank-lines",
                    "--font-size",
                    "12",
                ],
            )
            self.assertEqual(res.exit_code, 0, res.output)
            params = gen.call_args.kwargs
            self.assertTrue(params["export_pdf"])
            self.assertTrue(params["options"]["redact"] and params["options"]["gitignore"])
            self.assertEqual(params["options"]["ranges"], "")
            self.assertEqual(params["selected_files"], [str(self.file)])
            self.assertEqual(params["outfile"], dest)
            self.assertEqual(params["font_size"], 12.0)
            self.assertFalse(params["skip_blank_lines"])

    def test_cli_check_and_generate(self):
        args = ["-i", str(self.src), "-e", "py", "-o", str(self.out), "--redact"]
        self.file.write_text('password="FAKE_VALUE"\n')
        runner = CliRunner()
        result = runner.invoke(main, args + ["--check"])
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertIn("疑似敏感", result.output)
        self.assertNotIn("FAKE_VALUE", result.output)
        self.assertFalse(self.out.exists())
        result = runner.invoke(main, args)
        self.assertEqual(result.exit_code, 0, result.output)
        self.assertNotIn("FAKE_VALUE", Document(self.out).paragraphs[0].text)
        self.assertIn("FAKE_VALUE", self.file.read_text())
        result = runner.invoke(main, args + ["--check", "--font-size", "0"])
        self.assertEqual(result.exit_code, 2)
        self.assertIn("--font-size", result.output)
        result = runner.invoke(main, args + ["--check", "--left-margin", "13", "--right-margin", "11"])
        self.assertEqual(result.exit_code, 2)
        self.assertIn("错误", result.output)

    def test_integrity_and_invalid_manifest(self):
        manifest = self.root / "SHA256.txt"
        file = self.root / "file.zip"
        file.write_bytes(b"x")
        expected = hashlib.sha256(b"x").hexdigest()
        manifest.write_text(expected + "  file.zip\n", encoding="ascii")
        self.assertEqual(list(verify_downloads(manifest)), [("file.zip", True)])
        file.write_bytes(b"y")
        self.assertEqual(CliRunner().invoke(main, ["--verify", str(manifest)]).exit_code, 1)
        for name in ["../data", "a\\b", "file.zip\n" + expected + "  file.zip"]:
            manifest.write_text(expected + "  " + name)
            with self.assertRaises(ValueError):
                list(verify_downloads(manifest))

    def test_missing_artifacts_are_distinguished(self):
        manifest = self.root / "SHA256.txt"
        f = self.root / "test.zip"
        f.write_bytes(b"x")
        expected = hashlib.sha256(b"x").hexdigest()
        manifest.write_text(expected + "  file.exe\n" + expected + "  test.zip\n", encoding="ascii")
        self.assertEqual(list(verify_downloads(manifest)), [("file.exe", None), ("test.zip", True)])
        with self.assertRaises(InterruptedError):
            list(verify_downloads(manifest, lambda: True))

    def test_near_duplicate_advice(self):
        from src.services.recommend import SimilarFiles

        index = SimilarFiles()
        lines = [f"val_{i}={i}" for i in range(70)]
        self.assertIsNone(index.add("a", lines))
        self.assertEqual(index.add("b", lines[:-2] + ["two", "more"]), "a")
        self.assertIsNone(index.add("c", [f"unrelated_{i}=x" for i in range(70)]))
        self.assertIsNone(index.add("d", lines + ["more"] * 50))
        self.file.write_text("\n".join(lines))
        self.other.write_text("\n".join(lines[:-2] + ["two", "more"]))
        result = execute("tree", self.cfg, noop, running)
        self.assertEqual(len(result["similar"]), 1)
        self.assertEqual({*result["similar"], *result["similar"].values()}, {str(self.file), str(self.other)})

    def test_recent_state_after_edit_and_deleted_output(self):
        from src.services.projects import recent_status

        project = self.root / "test.ccd"
        self.assertEqual(recent_status(project)[0], "路径失效")
        save_project(project, self.cfg)
        self.assertEqual(recent_status(project)[0], "待生成")
        self.out.write_bytes(b"content")
        status, date = recent_status(project, project.stat().st_mtime)
        self.assertEqual(status, "已有输出")
        self.assertTrue(date.startswith("上次打开 "))
        os.utime(self.out, (3000000, 3000000))
        self.assertEqual(recent_status(project)[0], "配置已更新")
        project.write_bytes(b"bad")
        self.assertEqual(recent_status(project)[0], "无法读取")

    def test_mismatch_before_publish_keeps_old_outputs(self):
        import pypdfium2 as pdf

        self.out.write_bytes(b"old-doc")
        self.out.with_suffix(".pdf").write_bytes(b"old-pdf")

        def wrong_pages(filename, *_, **kwargs):
            dest = Path(filename).with_suffix(".pdf")
            with pdf.PdfDocument.new() as doc:
                doc.new_page(600, 800).close()
                doc.save(dest)
            return dict(success=True, word_pages=2, pdf_path=str(dest))

        def fake(operation, *args, **kwargs):
            self.assertEqual(operation, "pdf")
            return wrong_pages(*args, **kwargs)

        with (
            patch("src.core.office.run", side_effect=fake),
            patch("src.core.word_com_helper.check_word_available", return_value=(True, "")),
        ):
            with self.assertRaisesRegex(ValueError, "PDF 页数"):
                generate_code_doc(**dict(self.cfg, export_pdf=True))
        self.assertEqual(self.out.read_bytes(), b"old-doc")
        self.assertEqual(self.out.with_suffix(".pdf").read_bytes(), b"old-pdf")

    def test_preflight_custom_target_and_unreadable_pdf(self):
        from src.services.checks import inspect_existing

        self.out.write_bytes(b"old")
        self.out.with_suffix(".pdf").write_bytes(b"broken")
        with patch("src.core.office.run", return_value={"page_rows": [[1, 1, 8, ""]]}):
            info = inspect_existing(self.out, 20, running)
        self.assertIn("pdf_error", info)
        report = preflight(self.cfg, target=42, minimum=100)
        self.assertTrue(any("目标 42 页" in row[2] for row in report["issues"]))
        self.assertTrue(any("低于设定" in row[2] for row in report["issues"]))

    def test_omitted_source_lines(self):
        from src.core.pagination import bind_locations

        result = dict(
            original_map={"CCDFile10000": [(1, 0, 1), (2, 2, 3), (3, 3, 5)]},
            kept_pages={1: 1, 3: 2},
            locations=[dict(numbers=[2, 4, 5, 7, 9, 10])],
        )
        bind_locations(result)
        self.assertEqual(result["locations"][0]["omitted"], [5])
        self.assertEqual(result["page_sources"][2], [(0, [7, 9, 10])])

    def test_recommendation_and_lock(self):
        seen = set()
        a, b = str(self.file), str(self.other)
        self.assertEqual(classify(a, [self.src], "a", 5, seen)[1], "项目入口")
        self.assertEqual(classify(b, [self.src], "a", 5, seen)[1], "内容重复")
        self.assertEqual(select_whole([a, b], {a: (50, ""), b: (5, "")}, {b}, 5), [b])
        with patch(
            "src.services.layout.measure", side_effect=lambda c, *_: dict(current=len(c["selected_files"]))
        ):
            self.assertEqual(refine(self.cfg, [a, b], {b}, 1, noop, running), ([b], 1))

    def test_batch_keeps_going(self):
        c = dict(self.cfg, selected_files=[])
        result = execute("batch", [c, self.cfg], noop, running)
        self.assertIn("失败", result["messages"][0])
        self.assertIn("完成", result["messages"][1])
        self.assertTrue(self.out.exists())
