"""Regression tests without a desktop Word dependency."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from docx import Document

from src.core.code_processor import filter_lines, path_lines, strip_comments
from src.core.doc_generator import generate_code_doc
from src.core.project import review
from src.core.studio import page_groups
from src.core.word_com_helper import convert_docx_to_pdf


class SourceTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)/'中文,目录; 示例'
        self.root.mkdir()
        self.file = self.root/'a.xyz'
        self.out = self.root/'doc.docx'
        self.c = dict(title='CCD',indirs=[str(self.root)],exts=['xyz'],comment_chars=[],
                      font_name='Consolas',font_size=10.5,space_before=0,space_after=2,
                      line_spacing=12,excludes=[],outfile=str(self.out),skip_blank_lines=True,
                      skip_comment_lines=True,encoding='auto',left_margin=2,right_margin=2)

    def write(self,text,**kwargs):
        self.file.write_text(text,encoding='utf8')
        return generate_code_doc(**dict(self.c,**kwargs))

    def test_paths(self):
        self.assertEqual(path_lines(str(self.root)),[str(self.root)])

    def test_docstring(self):
        self.assertEqual(strip_comments('"""doc"""; x=1','python'),'x=1')

    def test_string(self):
        self.assertEqual(filter_lines('a="""#x"""\n"""comment"""','python',True,True,[]),['a="""#x"""'])

    def test_go(self):
        self.assertIn('https://a',strip_comments('s := ' + chr(96)+'https://a'+chr(96),'go'))

    def test_cpp(self):
        self.assertEqual(strip_comments('int/**/x;','cpp'),'int x;')

    def test_prefix_and_controls(self):
        res=self.write('# note\n// hi\nabc\x01def')
        self.assertEqual(Document(self.out).paragraphs[0].text,r'abc\x01def')
        self.assertEqual(res['total_lines'],review([str(self.file)],self.c,lambda *_:None)['stats'])

    def test_empty_output(self):
        self.out.write_bytes(b'old')
        with self.assertRaises(ValueError):
            self.write('# empty')
        self.assertEqual(self.out.read_bytes(),b'old')

    def test_legacy_pdf(self):
        self.write('x=1')
        old=self.out.with_suffix('.pdf')
        old.write_bytes(b'old')
        with patch('src.core.word_com_helper._export_pdf',return_value={'success':False}):
            self.assertFalse(convert_docx_to_pdf(str(self.out))['success'])
        self.assertEqual(old.read_bytes(),b'old')

    def test_selection(self):
        with self.assertRaises(ValueError):
            self.write('x=1',selected_files=[])

    def test_cancel(self):
        with self.assertRaises(InterruptedError):
            self.write('a',cancelled=lambda:True)
        self.assertFalse(self.out.exists())

    def test_encoding_and_duplicates(self):
        self.file.write_text('中文',encoding='utf-16')
        self.assertEqual(generate_code_doc(**dict(self.c,indirs=self.c['indirs']*2))['file_count'],1)
        self.assertEqual(Document(self.out).paragraphs[0].text,'中文')

    def test_redaction(self):
        self.write("password='abcdef'",options={'redact':True})
        self.assertNotIn('abcdef',Document(self.out).paragraphs[0].text)
        self.assertIn('abcdef',self.file.read_text())

    def test_page_bounds(self):
        for n in (1,59,60,61,73,120):
            self.assertEqual(sum(b-a+1 for a,b in page_groups('+30,-30',n)),min(n,60))
        with self.assertRaises(ValueError):
            page_groups('1-10',5)
