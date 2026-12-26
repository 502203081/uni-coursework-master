"""从 Word 或 PDF 生成逐页预览和版面复核提示，输出到新目录。"""
import argparse
import os
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory

import pdfplumber
import pypdfium2 as pdfium
from PIL import ImageChops


WORD_EXPORT = r'''
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$updateLinks = $word.Options.UpdateLinksAtOpen
$discard = 0
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $word.Options.UpdateLinksAtOpen = $false
    $document = $word.Documents.Open($env:COURSEWORK_INPUT, $false, $true, $false)
    try { $document.ExportAsFixedFormat($env:COURSEWORK_PDF, 17) }
    finally { $document.Close([ref]$discard) }
} finally {
    try { $word.Options.UpdateLinksAtOpen = $updateLinks }
    finally { $word.Quit([ref]$discard) }
}
'''


def convert(source, folder, engine):
    if source.suffix.lower() == '.pdf':
        return source, 'PDF'
    if engine == 'auto':
        engine = 'word' if os.name == 'nt' else 'libreoffice'
    target = folder / (source.stem + '.pdf')
    if engine == 'word':
        env = dict(os.environ, COURSEWORK_INPUT=str(source), COURSEWORK_PDF=str(target))
        subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', WORD_EXPORT],
                       env=env, check=True, timeout=90)
    else:
        binary = shutil.which('soffice') or shutil.which('libreoffice')
        if not binary:
            raise ValueError('未找到 LibreOffice，可直接提供已导出的 PDF')
        with TemporaryDirectory() as profile:
            subprocess.run([binary, '-env:UserInstallation=' + Path(profile).resolve().as_uri(),
                            '--headless', '--convert-to', 'pdf', '--outdir', str(folder), str(source)],
                           check=True, timeout=90)
    if not target.is_file():
        raise ValueError('未生成 PDF，请从 Word 手动导出后复核')
    return target, engine


def inspect_page(page, image, contest):
    messages = []
    gray = image.convert('L')
    bounds = ImageChops.invert(gray).point(lambda value: 255 if value > 28 else 0).getbbox()
    if bounds is None:
        return ['疑似空白页']
    top = bounds[1] / image.height * page.height * 25.4 / 72
    if contest and top < 29.8:
        messages.append(f'顶部首个可见标记距纸边约 {top:.1f} mm，复核 30 mm 留白')
    if contest and (abs(page.width - 595.3) > 3 or abs(page.height - 841.9) > 3):
        messages.append('纸张尺寸或方向不符合 A4 纵向')
    lines = [line.strip() for line in (page.extract_text() or '').splitlines() if line.strip()]
    if lines and re.fullmatch(r'[-— ]*\d+[-— ]*', lines[-1]):
        lines.pop()
    if len(lines) <= 3 and not page.images:
        messages.append('正文不足四行或无法提取文字，检查空页、续页或扫描件')
    if lines and re.match(r'^(?:第.{1,6}[章节]|\d+(?:\.\d+)+\s+|表\s*\d+\s+)', lines[-1]):
        messages.append('页尾疑似孤立标题或表题')
    if lines and re.match(r'^图\s*\d+', lines[0]) and not page.images:
        messages.append('页首疑似图题，核对图片是否在上页')
    return messages


def preview(source, folder, engine='auto', contest=False):
    if not source.is_file() or source.suffix.lower() not in ('.pdf', '.docx'):
        raise ValueError('请提供存在的 .docx 或 .pdf')
    folder.mkdir(parents=True, exist_ok=False)
    pdf, renderer = convert(source.resolve(), folder.resolve(), engine)
    with pdfplumber.open(pdf) as pages, pdfium.PdfDocument(str(pdf)) as document:
        results = [f'来源：{renderer}，共 {len(document)} 页。需目视检查字体、图表、题注和裁切。']
        for index, page in enumerate(pages.pages):
            rendered = document[index]
            try:
                bitmap = rendered.render(scale=2)
                try:
                    image = bitmap.to_pil().convert('RGB')
                finally:
                    bitmap.close()
            finally:
                rendered.close()
            image.save(folder / f'page-{index+1:03}.png', dpi=(144, 144))
            flags = inspect_page(page, image, contest)
            results.append(f'第{index+1}页：' + ('；'.join(flags) or '未触发自动提示'))
    report = '\n'.join(results)
    (folder / 'layout.txt').write_text(report, encoding='utf-8')
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('output', type=Path, help='尚不存在的目录')
    parser.add_argument('--engine', choices=('auto','word','libreoffice'), default='auto')
    parser.add_argument('--contest', action='store_true')
    args = parser.parse_args()
    try:
        print(preview(args.source, args.output, args.engine, args.contest))
    except subprocess.SubprocessError:
        parser.exit(2, '转换失败或超时，请直接提供 PDF 复核。\n')
    except (OSError, ValueError, pdfium.PdfiumError) as exc:
        parser.exit(2, f'版面未验证：{exc}\n')
