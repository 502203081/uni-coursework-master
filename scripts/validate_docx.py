"""检查 DOCX 的可定位交稿问题，不代替分页、图片和事实复核。"""
from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import nsmap, qn
from lxml import etree
from course_checks import (IDENTITY, add_options, citation_numbers, measurement_cells,
                           repeated_openings, split_identity, workbook)
from document_review import metric_warnings, template_errors, word_counts

ARROWS = re.compile(r"→|➔|➜|⇒|⟶|←|↔|<--?>|--?>|<--?")
LABEL = re.compile(r"^([图表])\s*(\d+(?:[.-]\d+)?)\s+\S")
PLACEHOLDER = re.compile(r"[\[【](?:待补充|待填|实测填入|待核实|日志正文|请填写|待确认)[^\]】]*[\]】]|\{\{[^{}]+\}\}")
INTERNAL = re.compile(r"项目会话|[A-Za-z]:[\\/]|(?:\d{8}|\d{4}[-_]\d\d[-_]\d\d)[^\s，。]*\.csv\b", re.I)
CODE_TOKEN = re.compile(r"(?<![A-Za-z0-9_/.:-])[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9_]+(?![A-Za-z0-9_/.])")
PARTS = re.compile(r"/word/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")


def fake_figure(text):
    """图号加箭头链即使带句号也是伪图；允许正文讨论真实图中的方向。"""
    return text.startswith('图') and LABEL.match(text) and ARROWS.search(text) and not re.search(
        r'所示|中的|中，|表示|见图|如图', text)


def has_picture(p):
    return p is not None and p.tag == qn('w:p') and any(
        True for node in p.iter(qn('a:blip'), '{urn:schemas-microsoft-com:vml}imagedata')
        if node.get(qn('r:embed')) or node.get(qn('r:id')))


def adjacent_chain(p, text):
    if text.endswith(('。','！','？','.','!','?')) or re.search('所示|中的|中，|表示|见图|如图', text):
        return False
    for other in (p.getprevious(), p.getnext()):
        if other is None or other.tag != qn('w:p') or has_picture(other):
            continue
        value = ''.join(n.text or '' for n in other.iter(qn('w:t'))).strip()
        if ARROWS.search(value) and len(value) <= 100 and not re.search(r'[，。！？；;：:]', value.rstrip('。.')):
            return True
    return False


def audit(doc, contest=False, profile='general', tasks=None, *, counts=None):
    errors, notes = [], []
    if tasks is not None and profile != 'workbook':
        raise ValueError('--tasks 仅适用于 --profile workbook')
    if contest and profile == 'prelab':
        raise ValueError('竞赛提交不能使用预习留白模式')
    if profile == 'workbook':
        workbook(doc, tasks, errors, notes, counts)
    if profile in ('practice', 'workbook'):
        notes.extend(repeated_openings(doc))
    if profile == 'engineering' or contest:
        notes.extend(metric_warnings(doc))
    numbers, citations, bibliography = {}, {}, []
    if contest:
        for field in ('author', 'last_modified_by'):
            if getattr(doc.core_properties, field, '').strip():
                errors.append(f'文档属性：{field} 非空，请核对匿名要求')
    for part in doc.part.package.parts:
        name = str(part.partname)
        if not PARTS.fullmatch(name):
            continue
        root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
        if contest:
            errors.extend(split_identity(root, Path(name).stem))
        allowed = set(measurement_cells(root)) if profile == 'prelab' and name == '/word/document.xml' else set()
        in_refs = in_appendix = False
        for i, p in enumerate(root.iter(qn('w:p')), 1):
            loc = f'{Path(name).stem} 第{i}段：'
            text = ''.join(n.text or '' for n in p.iter(qn('w:t'), qn('m:t'))).strip()
            if not text:
                continue
            if name == '/word/document.xml' and text.startswith('附录') and len(text) < 25:
                in_appendix = True
            normalized = text.translate(str.maketrans('［］｛｝', '[]{}'))
            if normalized == '[实测填入]' and next(p.iterancestors(qn('w:tc')), None) in allowed:
                continue
            if PLACEHOLDER.search(normalized):
                errors.append(loc + '仍有待填占位符')
            if (profile == 'engineering' and not in_refs and not in_appendix
                    and not INTERNAL.search(text)
                    and CODE_TOKEN.search(re.sub(r'https?://\S+', '', text))):
                notes.append(loc + '确认下划线工程代号或变量名已定义，清除私有工程名')
            if contest:
                if IDENTITY.search(re.sub(r'[\s\u200b\ufeff]+', '', text)):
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
                    if fake_figure(text) or adjacent_chain(p, text):
                        errors.append(loc + '箭头文字不能代替图片')
                    elif not text.endswith(('。','！','？','.','!','?')):
                        notes.append(loc + '疑似图题上方没有嵌入图片')
                    continue
                if kind == '表':
                    if p.getnext() is None or p.getnext().tag != qn('w:tbl'):
                        continue
                    caption_body = text[label.end() - 1:].strip()
                    if any(unicodedata.category(ch).startswith('P') for ch in caption_body):
                        notes.append(loc + '核对表题正文是否含标点符号')
                prefix, seq, _ = re.split(r'(\d+)$', number)
                key = (kind, prefix)
                if int(seq) != numbers.get(key, 0) + 1:
                    notes.append(loc + f'核对{kind}{number}是否跳号、重复或分篇重编')
                numbers[key] = int(seq)
            if name == '/word/document.xml':
                if re.fullmatch(r'参考文献\s*[:：]?', text):
                    in_refs = True
                elif in_refs:
                    entry = re.match(r'[\[［]\s*(\d{1,6})\s*[\]］]', text)
                    if entry:
                        bibliography.append(int(entry[1]))
                else:
                    for n in citation_numbers(text):
                        if n is None:
                            notes.append(loc + '引用区间异常，请按原文复核')
                        else:
                            citations[n] = None
    if profile == 'paper' and citations and not bibliography:
        notes.append('正文有数字引用，未能识别对应的顺序编码文献列表')
    if bibliography:
        if bibliography != list(range(1, len(bibliography)+1)):
            notes.append('参考文献：检查编号是否连续、有无重复')
        if list(citations) != bibliography:
            notes.append('参考文献：正文首次引用顺序或编号集合与文末不符，核对组合引文和漏引项')
    return errors, notes


def check(doc, contest=False, final=False, profile='general', tasks=None, *, original=None, report=None):
    if original is not None and profile != 'workbook':
        raise ValueError('--original 仅用于固定表格的 --profile workbook')
    if report is not None and report.suffix.lower() != '.json':
        raise ValueError('--report 请指定新的 .json 文件')
    answers = []
    errors, notes = audit(doc, contest, profile, tasks, counts=answers)
    if original is not None:
        errors.extend(template_errors(Document(original), doc, tasks))
    if report is not None:
        data = dict(profile=profile, contest=contest, final=final, template_compared=original is not None,
                    blocked=bool(errors and final), issues=errors, review=notes,
                    counts=word_counts(doc), answers=answers,
                    scope='仅结构检查；事实、图片、分页、模板版面和匿名仍须人工复核。')
        with report.open('x', encoding='utf-8') as stream:
            json.dump(data, stream, ensure_ascii=False, indent=2)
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
    parser.add_argument('--original', type=Path, help='固定报告册的原始 DOCX；检查答题格之外是否被改动')
    parser.add_argument('--report', type=Path, help='新建独立 JSON，记录问题、复核项与字数')
    add_options(parser)
    args = parser.parse_args()
    try:
        check(Document(args.input), args.contest, args.final, args.profile, args.tasks,
              original=args.original, report=args.report)
    except (OSError, KeyError, ValueError, BadZipFile, PackageNotFoundError, etree.XMLSyntaxError) as exc:
        parser.exit(2, f'检查失败：{exc}\n')


if __name__ == '__main__':
    main()
