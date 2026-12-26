"""按唯一原文局部修订 DOCX；保留未编辑的包部件，拒绝复杂或歧义替换。"""
from __future__ import annotations

import argparse
from io import BytesIO
import json
from pathlib import Path
import re
from zipfile import BadZipFile, ZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from lxml import etree

from validate_docx import check, fake_figure
from course_checks import add_options, heading_level


def plain_paragraph(p):
    goback = {
        c.get(qn('w:id')) for c in p.findall(qn('w:bookmarkStart'))
        if c.get(qn('w:name')) == '_GoBack' and c.get(qn('w:id')) is not None
    }
    for c in p:
        if c.tag in (qn('w:pPr'), qn('w:r'), qn('w:proofErr')):
            continue
        if c.tag in (qn('w:bookmarkStart'), qn('w:bookmarkEnd')) and c.get(qn('w:id')) in goback:
            continue
        return False
    return all(
        c.tag in (qn('w:rPr'), qn('w:t'), qn('w:lastRenderedPageBreak'))
        for r in p.findall(qn('w:r')) for c in r
    )


def scope(doc, heading):
    body = doc.element.body
    if heading is None:
        return list(body.iter(qn('w:p')))
    headers = [(p, heading_level(p)) for p in doc.paragraphs if heading_level(p)]
    matches = [(p, level) for p, level in headers if p.text.strip() == heading]
    if len(matches) != 1:
        raise ValueError('标题须唯一且使用内置标题样式或报告章节样式')
    start, level = matches[0]
    stops = {p._p for p, depth in headers if depth <= level}
    result = []
    for node in start._p.itersiblings():
        if node in stops:
            break
        result.extend(node.iter(qn('w:p')))
    return result


def plan(doc, edits):
    if not isinstance(edits, list) or not edits:
        raise ValueError('修订输入须为非空 JSON 数组')
    changes = {}
    for i, edit in enumerate(edits, 1):
        if (not isinstance(edit, dict) or set(edit) not in ({'old','new'}, {'old','new','heading'})
                or any(not isinstance(s, str) or not s.strip() or re.search(r'[\x00-\x1f]', s)
                       for s in edit.values())):
            raise ValueError(f'第{i}项需要单行 old、new 和可选 heading')
        old, new = edit['old'], edit['new']
        hits = []
        for p in scope(doc, edit.get('heading')):
            text = ''.join(t.text or '' for t in p.iter(qn('w:t')))
            if old in text:
                hits.append((p, text))
        if len(hits) != 1 or hits[0][1].find(old) != hits[0][1].rfind(old):
            raise ValueError(f'第{i}项原文不唯一或不存在，请指定标题或扩大原文范围')
        p, text = hits[0]
        if not plain_paragraph(p):
            raise ValueError(f'第{i}项目标段含字段、公式、书签等复杂对象，请在 Word 中处理')
        if fake_figure(text.replace(old, new)):
            raise ValueError('不能用文字箭头冒充插图')
        start = text.index(old)
        stop = start + len(old)
        offset = 0
        styles = set()
        for node in p.iter(qn('w:t')):
            value = node.text or ''
            end = offset + len(value)
            if value and offset < stop and end > start:
                if node in changes:
                    raise ValueError(f'第{i}项重复修改同一文字节点，请合并修订')
                props = node.getparent().find(qn('w:rPr'))
                styles.add(etree.tostring(props, method='c14n', exclusive=True) if props is not None else b'')
                if len(styles) > 1:
                    raise ValueError(f'第{i}项跨不同字符格式，请缩小替换范围')
                changes[node] = (value[:max(0, start - offset)] +
                                 (new if offset <= start else '') + value[stop - offset:])
            offset = end
    return changes


def counts(doc):
    return tuple(sum(1 for _ in doc.element.body.iter(qn(tag))) for tag in
                 ('w:p', 'w:tbl', 'w:drawing', 'm:oMath', 'w:sectPr'))


def patch(source, edits):
    doc = Document(BytesIO(source))
    before = counts(doc)
    for node, replacement in plan(doc, edits).items():
        node.text = replacement
        if replacement != replacement.strip():
            node.set(qn('xml:space'), 'preserve')
    out = BytesIO()
    with ZipFile(BytesIO(source)) as original, ZipFile(out, 'w') as target:
        for part in original.infolist():
            payload = doc.part.blob if part.filename == 'word/document.xml' else original.read(part)
            target.writestr(part, payload)
    out.seek(0)
    revised = Document(out)
    if counts(revised) != before:
        raise ValueError('修订后文档结构发生变化，请人工复核')
    return out.getvalue(), revised


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('input', type=Path)
    parser.add_argument('edits', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--contest', action='store_true')
    parser.add_argument('--final', action='store_true')
    add_options(parser)
    args = parser.parse_args()
    try:
        if any(p.suffix.lower() != '.docx' for p in (args.input, args.output)):
            raise ValueError('输入和输出文档须为 .docx')
        edits = json.loads(args.edits.read_text(encoding='utf-8-sig'))
        data, doc = patch(args.input.read_bytes(), edits)
        check(doc, args.contest, args.final, args.profile, args.tasks)
        with args.output.open('xb') as stream:
            stream.write(data)
    except (OSError, KeyError, ValueError, BadZipFile, PackageNotFoundError, etree.XMLSyntaxError) as exc:
        parser.exit(2, f'修订失败：{exc}\n')
    print(f'已另存 {len(edits)} 处修订；段落、表格、绘图、公式、分节数量一致。请复核分页。')


if __name__ == '__main__':
    main()
