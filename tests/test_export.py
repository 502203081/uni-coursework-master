"""离线构造样稿，检查可交付文件和失败时的写入行为。"""
import base64
import json
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]


class ExportTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.out = self.folder / 'out.docx'

    def run_cli(self, script, *args, success=True):
        result = subprocess.run([sys.executable, '-X', 'utf8', ROOT / 'scripts' / script, *args],
                                capture_output=True, encoding='utf8', timeout=30)
        self.assertEqual(result.returncode, 0 if success else 2, result.stderr)
        return result.stderr

    def export(self, data, *args, success=True):
        md = isinstance(data, str)
        src = self.folder / ('draft.md' if md else 'draft.json')
        src.write_text(data if md else json.dumps(data), encoding='utf8')
        msg = self.run_cli('render_docx.py', src, self.out, *args, success=success)
        self.assertEqual(self.out.exists(), success)
        return msg

    def test_markdown(self):
        md = (ROOT / 'examples/report-input.md').read_text(encoding='utf8')
        self.export(md + '\n判据为 x < 1 或 y > 5。', '--mode', 'course')
        doc = Document(self.out)
        self.assertIn('x < 1 或 y > 5', doc.paragraphs[-1].text)
        self.assertEqual(len(doc.tables), 1)
        self.assertIn('待填占位符', self.run_cli('validate_docx.py', self.out, '--final', success=False))

    def test_reject_false_figures_and_html(self):
        for line in ['图1 A → B → C。', '图2.1 A --> B', '<b>强调</b>']:
            with self.subTest(line=line):
                self.export('# 测试\n## 第一章\n' + line, '--mode', 'course', success=False)

    def test_contest(self):
        data = dict(mode='contest', title='系统', abstract='摘要。',
                    blocks=[dict(type='table', number='1', caption='工况', rows=[['项目'],['空载']])])
        for bad in [dict(data, abstract='甲'*301), dict(data, cover_lines=['测试大学']),
                    dict(data, title='姓名：测试甲'), dict(data, abstract='[实测填入]')]:
            self.export(bad, '--final', success=False)
        data['blocks'][0]['rows'][1][0] = '学号：123456'
        self.assertIn('实名', self.export(data, '--final', success=False))
        self.assertIn('实名', self.export(data))

    def test_real_picture(self):
        png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
        (self.folder / 'fig.png').write_bytes(base64.b64decode(png))
        data = dict(mode='contest', title='系统', abstract='摘要。', blocks=[
            dict(type='figure', number='1', caption='系统结构', path='fig.png', width_mm=10)])
        self.assertEqual(self.export(data, '--final'), '')
        self.assertEqual(len(Document(self.out).inline_shapes), 1)
        self.assertEqual(self.run_cli('validate_docx.py', self.out, '--final', '--contest'), '')

    def test_school_form(self):
        doc = Document()
        table = doc.add_table(rows=2, cols=1)
        for i, marker in enumerate(['地点：{{ 实践地点 }}，{{时间}}。','[日志正文]']):
            r = table.cell(i,0).paragraphs[0].add_run(marker)
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(255,0,0)
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            r.font.hidden = True
        src = self.folder / 'form.docx'
        doc.save(src)
        entry = dict(fields={'实践地点':['甲地','乙地'],'时间':'今天'}, insertions=[
            dict(row=1, column=0, marker='[日志正文]', blocks=[dict(type='paragraph', text='正文。')])])
        self.export(dict(series=dict(prototype_table=0, entries=[entry,entry])), '--template', src)
        doc = Document(self.out)
        self.assertEqual(len(doc.tables), 2)
        for table in doc.tables:
            self.assertEqual(table.cell(0,0).text, '地点：甲地、乙地，今天。')
            self.assertEqual(table.cell(1,0).text, '正文。')
            for i in [0,1]:
                for r in table.cell(i,0).paragraphs[0].runs:
                    if r.text in ('正文。','甲地、乙地','今天'):
                        self.assertFalse(r.font.hidden)
                        self.assertIsNone(r.font.highlight_color)
                        self.assertIsNone(r.font.color.rgb)
                        self.assertEqual(r.font.size, Pt(12))

    def test_headers_and_metadata(self):
        doc = Document()
        doc.core_properties.author = '示例'
        p = doc.sections[0].header.paragraphs[0]
        p.add_run('姓')
        p.add_run('名：测试')
        doc.sections[0].footer.paragraphs[0].text = '{{ 院系 }}'
        doc.save(self.out)
        msg = self.run_cli('validate_docx.py', self.out, '--contest', '--final', success=False)
        for location in ('header1','footer1','author'):
            self.assertIn(location, msg)

    def test_patch_keeps_other_chapters_and_fields(self):
        doc = Document()
        doc.sections[0].header.paragraphs[0].text = '保留页眉'
        for name in ('设计','测试'):
            doc.add_heading(name, level=1)
            doc.add_paragraph().add_run('本轮为初测。').bold = True
        doc.add_table(rows=1, cols=1).cell(0,0).text = '结果待核'
        src = self.folder / 'source.docx'
        doc.save(src)
        original = src.read_bytes()
        edits = self.folder / 'edits.json'
        change = dict(old='初测', new='复测')
        edits.write_text(json.dumps([change]), encoding='utf8')
        self.assertIn('不唯一', self.run_cli('patch_docx.py', src, edits, self.out, success=False))
        self.assertFalse(self.out.exists())
        edits.write_text(json.dumps([dict(change, heading='测试'),dict(old='结果待核',new='已复核')]), encoding='utf8')
        self.run_cli('patch_docx.py', src, edits, self.out, '--final')
        result = Document(self.out)
        self.assertEqual(result.paragraphs[1].text, '本轮为初测。')
        self.assertEqual(result.paragraphs[3].text, '本轮为复测。')
        self.assertTrue(result.paragraphs[3].runs[0].bold)
        self.assertEqual(result.tables[0].cell(0,0).text, '已复核')
        self.assertEqual(result.sections[0].header.paragraphs[0].text, '保留页眉')
        self.assertEqual(src.read_bytes(), original)

    def test_final_warnings(self):
        doc = Document()
        doc.add_paragraph('据文献[2]，x＝1，项目会话。')
        doc.add_paragraph('图1 缺图示例')
        doc.add_paragraph('参考文献')
        doc.add_paragraph('[1] 示例')
        doc.save(self.out)
        msg = self.run_cli('validate_docx.py', self.out, '--final')
        for word in ('参考文献','全角','路径','没有嵌入图片'):
            self.assertIn(word, msg)
