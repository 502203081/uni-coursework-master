"""从实际交稿场景检查漏报、误报和报告输出。"""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from validate_docx import audit
from document_review import template_errors, word_counts


def sample(rows=()):
    doc = Document()
    doc.core_properties.author = doc.core_properties.last_modified_by = ''
    if rows:
        table = doc.add_table(rows=len(rows), cols=len(rows[0]))
        for row, values in zip(table.rows, rows):
            for cell, value in zip(row.cells, values):
                cell.text = value
    return doc


class FinalReview(unittest.TestCase):
    def test_anonymous_submission(self):
        for rows in [[['姓名', ''], ['示例甲', '']], [['姓　名：示例甲', '']]]:
            self.assertTrue(audit(sample(rows), contest=True)[0])
        doc = sample()
        doc.add_comment(doc.add_paragraph('测量结果。').runs, text='复查', author='示例甲')
        errors, _ = audit(doc, contest=True)
        self.assertTrue(errors)
        self.assertNotIn('示例甲', str(errors))
        self.assertFalse(audit(sample([['姓 名：', '____'], ['学号', '']]), contest=True)[0])
        self.assertFalse(audit(sample([['姓名', '____'], ['实验日期', '周五']]), contest=True)[0])

    def test_workbook(self):
        rows = [['第1题', '已答'], ['二、辨析题', ''], ['（三）300 字以上', '只有三个字'],
                ['4. 简答题', '答：___'], ['问题5 3字以内', '内容太多了'], ['教师签字', '']]
        self.assertEqual(len(audit(sample(rows), profile='workbook')[0]), 4)

    def test_measurements_only(self):
        doc = sample([['理论值', '实测值/mV'], ['1', '［实测填入］']])
        self.assertFalse(audit(doc, profile='prelab')[0])
        doc.tables[0].cell(1, 0).text = '[实测填入]'
        doc.add_paragraph('实验题目：[实测填入]')
        self.assertEqual(len(audit(doc, profile='prelab')[0]), 2)

    def test_measurement_axes(self):
        slot = '[实测填入]'
        for rows in ([['实测值', slot], ['理论值', slot]],
                     [['实测值', '理论值'], [slot, slot]],
                     [['测量原理', slot]], [['测量仪器', slot]],
                     [['项目', '实测电压（V）'], ['理论值', slot]]):
            with self.subTest(rows=rows):
                self.assertEqual(len(audit(sample(rows), profile='prelab')[0]), 1)
        self.assertFalse(audit(sample([['项目', '实测电压（V）'], ['第一组', slot]]), profile='prelab')[0])

    def test_grouped_citations(self):
        doc = sample([['第1题', '参考［1, 2］。']])
        self.assertTrue(audit(doc, profile='workbook')[0])
        doc = sample()
        doc.add_paragraph('参见[1–3, 4]及[2]。')
        self.assertTrue(audit(doc, profile='paper')[1])
        doc.add_paragraph('参考文献')
        for n in range(1, 5):
            doc.add_paragraph(f'[{n}] 示例')
        self.assertFalse(audit(doc, profile='paper')[1])

    def test_two_paragraph_figure(self):
        for reverse in (False, True):
            doc = sample()
            parts = ['图1 信号示意', '设定 → 控制 → 输出']
            for part in reversed(parts) if reverse else parts:
                doc.add_paragraph(part)
            self.assertTrue(audit(doc)[0])
        doc = sample()
        doc.add_paragraph('图1 所示的输入经过滤波。')
        doc.add_paragraph('程序按输入 → 运算 → 输出的次序运行。')
        self.assertFalse(audit(doc)[0])

    def test_internal_codes(self):
        doc = sample()
        doc.add_paragraph('系统切换到STATE_IDLE状态。')
        doc.add_paragraph('主循环调用pid_step完成控制。')
        doc.add_paragraph('模块通过 AT 指令连接，采用 MATLAB 与 ATmega。')
        self.assertEqual(len(audit(doc, profile='engineering')[1]), 2)

    def test_table_caption_punctuation(self):
        doc = sample()
        doc.add_paragraph('表3.1 误差分析（实测）')
        table = doc.add_table(rows=2, cols=2)
        table.cell(0, 0).text, table.cell(0, 1).text = '工况', '结果'
        table.cell(1, 0).text, table.cell(1, 1).text = '空载', '正常'
        _, notes = audit(doc, profile='engineering')
        self.assertTrue(any('表题' in item for item in notes), notes)

    def test_fixed_template(self):
        original = sample([['第1题', ''], ['教师签名', '']])
        filled = sample([['第1题', '回答'], ['教师签名', '']])
        self.assertFalse(list(template_errors(original, filled, None)))
        filled.tables[0].cell(0, 0).text = '第1题改动'
        filled.tables[0].cell(1, 1).text = '错误填入'
        filled.sections[0].header.paragraphs[0].text = '已改校名'
        self.assertEqual(len(list(template_errors(original, filled, None))), 3)
        filled.tables[0].cell(1, 0).merge(filled.tables[0].cell(1, 1))
        self.assertIn('合并', str(list(template_errors(original, filled, None))))

    def test_units_and_conditions(self):
        doc = sample([['响应时间/ms'], ['35']])
        doc.add_paragraph('响应时间为 0.035 s。')
        doc.add_paragraph('带载响应时间为 40 ms。')
        doc.add_paragraph('平均响应时间是 30 ms。')
        self.assertFalse(audit(doc, profile='engineering')[1])
        doc.add_paragraph('响应时间为3.5 ms。')
        errors, notes = audit(doc, profile='engineering')
        self.assertFalse(errors)
        self.assertEqual(len(notes), 1)
        self.assertIn('3.5 ms', notes[0])
        self.assertIn('0.035 s', notes[0])
        deg = sample()
        deg.add_paragraph('实测稳态最大绝对误差为 0.4 °C。')
        deg.add_paragraph('实测稳态最大绝对误差为 0.8 ℃。')
        self.assertEqual(len(audit(deg, profile='engineering')[1]), 1)

    def test_counts_chinese_headings(self):
        doc = sample()
        doc.add_paragraph('摘要')
        doc.add_paragraph('概述。')
        style = doc.styles.add_style('标题 1', 1)
        doc.add_paragraph('一、研究问题', style=style)
        doc.add_paragraph('甲乙丙。')
        counts = word_counts(doc)
        self.assertEqual(counts['groups']['abstract'], 3)
        self.assertEqual(counts['groups']['body'], 4)
        self.assertEqual([c['characters'] for c in counts['chapters']], [4])

    def test_counts(self):
        doc = sample([['数据'], ['35']])
        for title, text in [('摘要','概述。'), ('第一章 方案','甲 乙。'), ('第二章 测试','测试。'),
                            ('参考文献','[1] 文献')]:
            doc.add_heading(title, level=1)
            doc.add_paragraph(text)
        doc.add_paragraph('图1 方案图')
        counts = word_counts(doc)
        self.assertEqual(counts['groups']['body'], 6)
        self.assertEqual(counts['groups']['abstract'], 3)
        self.assertEqual(counts['groups']['tables'], 4)
        self.assertEqual([c['characters'] for c in counts['chapters']], [3, 3])

    def test_report_written_on_failure(self):
        with TemporaryDirectory() as folder:
            root = Path(folder)
            original, filled, report = root/'base.docx', root/'filled.docx', root/'review.json'
            sample([['第1题', ''], ['第2题', '']]).save(original)
            sample([['第1题改动', '答：甲 乙'], ['第2题', '答：']]).save(filled)
            args = [sys.executable, '-X', 'utf8', ROOT/'scripts/validate_docx.py', filled,
                    '--profile', 'workbook', '--original', original, '--report', report, '--final']
            result = subprocess.run(args, capture_output=True, timeout=20)
            self.assertEqual(result.returncode, 2, result.stderr)
            data = json.loads(report.read_text(encoding='utf8'))
            self.assertTrue(data['blocked'])
            self.assertEqual(len(data['issues']), 2)
            self.assertEqual([x['characters'] for x in data['answers']], [2, 0])
            report.write_text('已有报告', encoding='utf8')
            self.assertNotEqual(subprocess.run(args[:-1], capture_output=True, timeout=20).returncode, 0)
            self.assertEqual(report.read_text(encoding='utf8'), '已有报告')
