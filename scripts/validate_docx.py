"""检查 DOCX 的可定位交稿问题，不代替分页、图片和事实复核。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import nsmap, qn
from lxml import etree

ARROWS = re.compile(r"→|➔|➜|⇒|⟶|←|↔|<--?>|--?>|<--?")
LABEL = re.compile(r"^([图表])\s*(\d+(?:[.-]\d+)?)\s+\S")
PLACEHOLDER = re.compile(r"[\[【](?:待补充|待填|实测填入|待核实|日志正文|请填写|待确认)[^\]】]*[\]】]|\{\{[^{}]+\}\}")
IDENTITY = re.compile(r"(?:学校|学院|院校|姓名|学号|队名|队伍?代码|参赛队号|指导教师|指导老师|作者)\s*[:：]\s*\S|(?:学号|队伍代码)\s*\d{4,}")
INTERNAL = re.compile(r"项目会话|[A-Za-z]:[\\/]|(?:\d{8}|\d{4}[-_]\d\d[-_]\d\d)[^\s，。]*\.csv\b", re.I)
PARTS = re.compile(r"/word/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")


def fake_figure(text):
    """图号加箭头链即使带句号也是伪图；允许正文讨论真实图中的方向。"""
    return text.startswith('图') and LABEL.match(text) and ARROWS.search(text) and not re.search(
        r'所示|中的|中，|表示|见图|如图', text)


def has_picture(p):
    return p is not None and p.tag == qn('w:p') and any(
        True for node in p.iter(qn('a:blip'), '{urn:schemas-microsoft-com:vml}imagedata')
        if node.get(qn('r:embed')) or node.get(qn('r:id')))


def audit(doc, contest=False):
    errors, notes = [], []
    numbers, citations, bibliography = {}, [], []
    if contest:
        for field in ('author', 'last_modified_by'):
            if getattr(doc.core_properties, field, '').strip():
                errors.append(f'文档属性：{field} 非空，请核对匿名要求')
    for part in doc.part.package.parts:
        name = str(part.partname)
        if not PARTS.fullmatch(name):
            continue
        root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
        in_refs = False
        for i, p in enumerate(root.iter(qn('w:p')), 1):
            loc = f'{Path(name).stem} 第{i}段：'
            text = ''.join(n.text or '' for n in p.iter(qn('w:t'), qn('m:t'))).strip()
            if not text:
                continue
            if PLACEHOLDER.search(text):
                errors.append(loc + '仍有待填占位符')
            if contest:
                if IDENTITY.search(text):
                    errors.append(loc + '发现实名或队伍字段')
                elif re.search(r'大学|学院|学校|参赛队', text):
                    notes.append(loc + '核对是否透露学校或队伍身份')
            if INTERNAL.search(text):
                notes.append(loc + '复核本地路径、时间戳文件名或内部用语')
            if re.search(r'[A-Za-z0-9)）]\s*[＝＋]|[＝＋]\s*[A-Za-z0-9(（]', text):
                notes.append(loc + '核对数学式的全角运算符')
            for run in p.iter(qn('w:r')):
                hidden = run.find('w:rPr/w:vanish', namespaces=nsmap)
                if hidden is not None and hidden.get(qn('w:val')) not in ('0','false','off') and any(
                        (n.text or '').strip() for n in run.iter(qn('w:t'))):
                    notes.append(loc + '含隐藏文字，请核对打印结果')
                    break
            label = LABEL.match(text)
            if label:
                kind, number = label.groups()
                if kind == '图' and not has_picture(p.getprevious()):
                    if fake_figure(text):
                        errors.append(loc + '箭头文字不能代替图片')
                    elif not text.endswith(('。','！','？','.','!','?')):
                        notes.append(loc + '疑似图题上方没有嵌入图片')
                    continue
                if kind == '表' and (p.getnext() is None or p.getnext().tag != qn('w:tbl')):
                    continue
                prefix, seq, _ = re.split(r'(\d+)$', number)
                key = (kind, prefix)
                if int(seq) != numbers.get(key, 0) + 1:
                    notes.append(loc + f'核对{kind}{number}是否跳号、重复或分篇重编')
                numbers[key] = int(seq)
            if name == '/word/document.xml':
                if re.fullmatch(r'参考文献\s*[:：]?', text):
                    in_refs = True
                elif in_refs:
                    entry = re.match(r'\[(\d+)\]', text)
                    if entry:
                        bibliography.append(int(entry[1]))
                else:
                    for match in re.finditer(r'\[(\d+)\]', text):
                        n = int(match[1])
                        if n not in citations:
                            citations.append(n)
    if bibliography:
        if bibliography != list(range(1, len(bibliography)+1)):
            notes.append('参考文献：检查编号是否连续、有无重复')
        if citations != bibliography:
            notes.append('参考文献：请对照正文单项引用的首次出现顺序，区间和组合引用需人工核对')
    return errors, notes


def check(doc, contest=False, final=False):
    errors, notes = audit(doc, contest)
    for item in errors:
        print(('阻止交稿：' if final else '草稿待补：') + item, file=sys.stderr)
    for item in notes:
        print('人工复核：' + item, file=sys.stderr)
    if final and errors:
        raise ValueError(f'终稿检查发现 {len(errors)} 项阻断问题')
    print(f'结构检查：待补 {len(errors)} 项，人工复核 {len(notes)} 项。仍须检查分页、原图与证据。')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('--contest', action='store_true', help='检查常见身份标记及作者属性')
    parser.add_argument('--final', action='store_true', help='发现阻断项时以非零状态退出')
    args = parser.parse_args()
    try:
        check(Document(args.input), args.contest, args.final)
    except (OSError, KeyError, ValueError, BadZipFile, PackageNotFoundError, etree.XMLSyntaxError) as exc:
        parser.exit(2, f'检查失败：{exc}\n')


if __name__ == '__main__':
    main()
