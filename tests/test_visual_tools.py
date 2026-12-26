"""验证框图绘制、照片拼版与 PDF 逐页预览。"""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

from PIL import Image
import pypdfium2 as pdfium

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from render_preview import preview


class VisualToolsTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)

    def run_cli(self, script, *args, success=True):
        result = subprocess.run([sys.executable, '-X', 'utf8', ROOT / 'scripts' / script, *args],
                                capture_output=True, encoding='utf8', timeout=45)
        self.assertEqual(result.returncode, 0 if success else 2, result.stderr)
        return result.stderr

    def test_diagrams(self):
        for name in ('temperature-loop.json', 'experiment-flowchart.json', 'system-architecture.json'):
            out = self.folder / (name + '.png')
            self.run_cli('draw_diagram.py', ROOT / 'examples' / name, out)
            with Image.open(out) as image:
                self.assertGreater(image.width, 300)
                self.assertEqual(round(image.info.get('dpi', (0, 0))[0]), 300)
        bad = self.folder / 'bad-flow.json'
        bad.write_text(json.dumps({
            'type': 'flowchart',
            'nodes': [{'id': 'a', 'label': '判断', 'at': [0, 0], 'kind': 'decision'},
                      {'id': 'b', 'label': '结束', 'at': [1, 0], 'kind': 'end'}],
            'edges': [{'from': 'a', 'to': 'b', 'label': 'Y'}],
        }), encoding='utf8')
        self.run_cli('draw_diagram.py', bad, self.folder / 'bad.png', success=False)

    def test_compose_photos_and_embed(self):
        for name, color in (('a.jpg', (220, 40, 40)), ('b.jpg', (40, 90, 220))):
            Image.new('RGB', (600, 400), color).save(self.folder / name)
        spec = self.folder / 'collage.json'
        spec.write_text(json.dumps({
            'number': '5-1',
            'caption': '现场记录',
            'width_mm': 120,
            'photos': [{'path': 'a.jpg', 'label': '展板', 'fit': 'contain'},
                       {'path': 'b.jpg', 'label': '设备', 'focus': [0.5, 0.5]}],
        }), encoding='utf8')
        out_png = self.folder / 'row.png'
        self.run_cli('compose_photos.py', spec, out_png)
        manifest = self.folder / 'row.figure.json'
        self.assertTrue(manifest.is_file())
        data = json.loads(manifest.read_text(encoding='utf8'))
        self.assertEqual(data['caption'], '现场记录（左：展板；右：设备）')
        report = self.folder / 'report.json'
        report.write_text(json.dumps({
            'mode': 'course', 'title': '拼图嵌入测试',
            'blocks': [{'type': 'photo_collage', 'manifest': 'row.figure.json'}],
        }), encoding='utf8')
        self.run_cli('render_docx.py', report, self.folder / 'out.docx', '--final')

    def test_pdf_preview(self):
        pdf_path = self.folder / 'blank.pdf'
        doc = pdfium.PdfDocument.new()
        page = doc.new_page(595.28, 841.89)
        page.close()
        doc.save(str(pdf_path))
        doc.close()
        out_dir = self.folder / 'preview'
        report = preview(pdf_path, out_dir, contest=True)
        self.assertIn('疑似空白页', report)
        self.assertTrue((out_dir / 'page-001.png').is_file())
        self.assertTrue((out_dir / 'layout.txt').is_file())
