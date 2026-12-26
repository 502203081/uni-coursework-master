"""验证报告册、竞赛匿名和跨节点修订。"""
from io import BytesIO
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from patch_docx import patch
from validate_docx import audit


def form(rows):
    doc = Document()
    doc.core_properties.author = ''
    doc.core_properties.last_modified_by = ''
    table = doc.add_table(rows=len(rows), cols=len(rows[0]))
    for row, fields in zip(table.rows, rows):
        for cell, value in zip(row.cells, fields):
            cell.text = value
    return doc


class CourseChecks(unittest.TestCase):
    def test_unmapped_and_extra_references(self):
        doc = form([['栏目','学生答案']])
        self.assertIn('未定位', str(audit(doc, profile='workbook')[0]))
        doc.tables[0].cell(0,0).text = '第1题'
        doc.add_paragraph('参考资料')
        self.assertIn('列表标题', str(audit(doc, profile='workbook')[0]))

    def test_identity(self):
        for rows in [[['姓 名：', '示例甲']], [['姓名','学号'],['示例甲','20261234']]]:
            doc = form(rows)
            self.assertFalse(audit(doc)[0])
            errors, _ = audit(doc, contest=True)
            self.assertTrue(errors)
            self.assertNotIn('示例甲', str(errors))
        self.assertFalse(audit(form([['姓名','____']]), contest=True)[0])

    def test_prelab(self):
        doc = form([['实测值', '［实测填入］']])
        self.assertTrue(audit(doc)[0])
        self.assertFalse(audit(doc, profile='prelab')[0])
        doc.add_paragraph('[实测填入] ［待补充：理论依据］')
        self.assertTrue(audit(doc, profile='prelab')[0])
        with self.assertRaises(ValueError):
            audit(doc, contest=True, profile='prelab')

    def test_answer_only(self):
        doc = form([['第1题（不少于100字）','过短。'],['第2题',''],['第3题','引文[1][2]'],
                    ['第4题 2–4字','太长的回答了'],['教师评语',''],['第5题 资料[1]','实际答案']])
        errors, _ = audit(doc, profile='workbook')
        self.assertEqual(len(errors), 4, errors)
        self.assertFalse(audit(doc)[0])

    def test_task_map(self):
        doc = form([['评分','问题','____'],['备注','教师','']])
        with TemporaryDirectory() as folder:
            path = Path(folder) / 'tasks.json'
            item = dict(id='第三章第2题', table=0, row=0, column=2, min=2, max=3)
            path.write_text(json.dumps([item]), encoding='utf8')
            errors, _ = audit(doc, profile='workbook', tasks=path)
            self.assertIn(item['id'], errors[0])
            doc.tables[0].cell(0,2).text = '甲 乙'
            self.assertEqual(audit(doc, profile='workbook', tasks=path), ([], []))
            for bad in [[item, item], [dict(item, column=-1)], [dict(item, row=8)], []]:
                path.write_text(json.dumps(bad), encoding='utf8')
                with self.assertRaises(ValueError):
                    audit(doc, profile='workbook', tasks=path)

    def test_runs_and_word_markers(self):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        doc = Document()
        style = doc.styles.add_style('标题 1', 1)
        doc.add_paragraph('第一章 测试', style=style)
        para = doc.add_paragraph()
        for value in ['时间约3','5',' ms，空载。']:
            para.add_run(value)
        proof = OxmlElement('w:proofErr')
        proof.set(qn('w:type'), 'gramStart')
        para._p.insert(1, proof)
        bm_s = OxmlElement('w:bookmarkStart')
        bm_s.set(qn('w:id'), '0')
        bm_s.set(qn('w:name'), '_GoBack')
        bm_e = OxmlElement('w:bookmarkEnd')
        bm_e.set(qn('w:id'), '0')
        para._p.append(bm_s)
        para._p.append(bm_e)
        para.runs[0]._r.insert(0, OxmlElement('w:lastRenderedPageBreak'))
        edits = [dict(heading='第一章 测试', old='35 ms', new='36 ms')]
        stream = BytesIO()
        doc.save(stream)
        _, revised = patch(stream.getvalue(), edits)
        self.assertEqual(revised.paragraphs[1].text, '时间约36 ms，空载。')
        para.runs[1].bold = True
        stream = BytesIO()
        doc.save(stream)
        with self.assertRaisesRegex(ValueError, '不同字符格式'):
            patch(stream.getvalue(), edits)

    def test_workbook_allows_zero_interval(self):
        doc = form([['第1题', '归一化权重取值范围为 [0, 1]，兼顾效率与秩序。']])
        self.assertEqual(audit(doc, profile='workbook')[0], [])

    def test_repeat(self):
        doc = Document()
        for ending in ('仪表', '电机'):
            doc.add_paragraph('本次实践活动让我进一步认识到理论和实践相结合的重要性，首先参观的是'+ending+'。')
        errors, notes = audit(doc, profile='practice')
        self.assertFalse(errors)
        self.assertIn('开头重复', str(notes))
