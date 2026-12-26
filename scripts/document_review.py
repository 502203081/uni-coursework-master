"""按 DOCX 结构统计篇幅、保护原表，并提示需要人工比对的工程读数。"""
from collections import defaultdict
from decimal import Decimal
import re

from docx.oxml.ns import qn

from course_checks import answer_cells, cell_text, heading_level


def table_shape(table):
    def value(node, element):
        item = node.find(qn(element)) if node is not None else None
        return None if item is None else item.get(qn('w:val'), 'continue')

    return (len(table.columns), [
        (value(row._tr.trPr, 'w:gridBefore'), value(row._tr.trPr, 'w:gridAfter'),
         [(value(tc.tcPr, 'w:gridSpan'), value(tc.tcPr, 'w:vMerge')) for tc in row._tr.tc_lst])
        for row in table.rows
    ])


def fixed_content(node):
    # 不依赖 Word 如何把同一句拆成多个 run，保留段落顺序和图形计数。
    return [(cell_text(p), sum(1 for _ in p.iter(qn('w:drawing'), qn('w:pict'))))
            for p in node.iter(qn('w:p'))]


def template_errors(original, doc, tasks):
    """只适用于固定答题格；不能用于增减表格的系列日志。"""
    if len(original.tables) != len(doc.tables):
        yield '原模板：顶层表格数量改变'
        return
    allowed = {cell._tc for _, cell, _, _ in answer_cells(original, tasks)}
    if not allowed:
        yield '原模板：未定位可填写区，请提供原册的 --tasks'
        return
    for idx, (before, after) in enumerate(zip(original.tables, doc.tables), 1):
        if table_shape(before) != table_shape(after):
            yield f'原模板表{idx}：行列或合并关系改变'
            continue
        for r, (old, new) in enumerate(zip(before.rows, after.rows), 1):
            for c, (a, b) in enumerate(zip(old._tr.tc_lst, new._tr.tc_lst), 1):
                if a not in allowed and fixed_content(a) != fixed_content(b):
                    yield f'原模板表{idx}第{r}行第{c}个物理格：非答题栏内容改变'
    def body(d):
        return [fixed_content(p) if p.tag == qn('w:p') else '表'
                for p in d.element.body if p.tag in (qn('w:p'), qn('w:tbl'))]

    def margins(d):
        return {str(p.partname): fixed_content(p.element) for p in d.part.package.parts
                if re.fullmatch(r'/word/(?:header|footer)\d*\.xml', str(p.partname))}

    if body(original) != body(doc):
        yield '原模板：表格外的正文或顺序改变'
    if margins(original) != margins(doc):
        yield '原模板：页眉页脚内容改变'


def word_counts(doc):
    """仅统计可识别的顶层段落，表格另计，不将表格和答题格重复相加。"""
    groups = dict(body=0, abstract=0, captions=0, references=0, appendix=0, front=0)
    chapters = []
    group = 'body'
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        style = p.style.name if p.style else ''
        level = heading_level(p)
        length = len(re.sub(r'\s+', '', text))
        if style in ('报告报告题目', '报告封面', 'Title', 'Subtitle'):
            groups['front'] += length
        elif style in ('报告题注', 'Caption') or (re.match(r'^[图表]\s*\d+(?:[.-]\d+)?\s+\S', text)
                                             and text[-1] not in '。！？.!?'):
            groups['captions'] += length
        elif re.fullmatch(r'摘\s*要[:：]?', text):
            group = 'abstract'
        elif re.fullmatch(r'参考(?:文献|资料)[:：]?', text):
            group = 'references'
        elif text.startswith('附录') and (style == '报告摘要附录' or level == 1 or len(text) < 20):
            group = 'appendix'
        elif level == 1 or (len(text) <= 40 and text[-1] not in '。！？.!?'
                            and re.match(r'^(?:第[一二三四五六七八九十百\d]+[章节篇](?:\s|$)|[一二三四五六七八九十]+、)', text)):
            group = 'body'
            chapters.append(dict(heading=text, characters=0))
        elif level is not None or style in ('报告小标题', '报告公式'):
            if group == 'abstract':
                group = 'body'
        else:
            groups[group] += length
            if group == 'body' and chapters:
                chapters[-1]['characters'] += length
    groups['tables'] = sum(len(re.sub(r'\s+', '', cell_text(t._tbl))) for t in doc.tables)
    return dict(groups=groups, chapters=chapters)


UNITS = {
    's': ('s', 0), 'ms': ('s', -3), 'μs': ('s', -6), 'us': ('s', -6),
    'Hz': ('Hz', 0), 'kHz': ('Hz', 3), 'MHz': ('Hz', 6),
    'V': ('V', 0), 'mV': ('V', -3), 'A': ('A', 0), 'mA': ('A', -3),
    'm': ('m', 0), 'cm': ('m', -2), 'mm': ('m', -3), '%': ('%', 0), '°C': ('℃', 0), '℃': ('℃', 0),
}
METRIC = r'(?:最大|平均|最小)?(?:响应时间|调节时间|稳定时间|延迟|采样周期|控制周期|采样率|采样频率|截止频率|稳态误差|绝对误差|相对误差|超调量|输出电压|输出电流|温度偏差)'
UNIT = '(?:' + '|'.join(UNITS) + ')'
VALUE = r'([+-]?\d{1,12}(?:\.\d{1,12})?)'
READING = re.compile(rf'({METRIC})\s*(?:约为|为|是|约|[:：=＝])?\s*{VALUE}\s*({UNIT})(?![A-Za-z/])')
COLUMN = re.compile(rf'({METRIC})\s*[/（(]\s*({UNIT})[）)]?')


def metric_warnings(doc):
    """比较常见的带单位读数；条件可能不同，不做自动改值或达标判定。"""
    readings = defaultdict(dict)

    def record(key, number, unit, context, location):
        dimension, scale = UNITS[unit]
        condition = tuple(name for name in ('空载', '带载', '满载', '理论', '仿真', '目标', '要求', '额定')
                          if name in context)
        values = readings[key, dimension, condition]
        values.setdefault(Decimal(number).scaleb(scale), f'{location} {number} {unit}')

    for i, p in enumerate(doc.paragraphs, 1):
        if p.text.strip() in ('参考文献', '参考资料'):
            break
        for clause in re.split(r'[。！？；\n]', p.text):
            for match in READING.finditer(clause):
                record(*match.groups(), clause, f'正文第{i}段')
    for i, table in enumerate(doc.tables, 1):
        if not table.rows:
            continue
        headers = [c.text.strip() for c in table.rows[0].cells]
        for j, row in enumerate(table.rows[1:], 2):
            fields = [c.text.strip() for c in row.cells]
            for header, value in zip(headers, fields):
                column = COLUMN.fullmatch(header)
                if column and re.fullmatch(VALUE, value):
                    record(column[1], value, column[2], ' '.join(fields), f'表{i}第{j}行')
    for (key, _, condition), values in readings.items():
        if len(values) > 1:
            sample = '；'.join(list(values.values())[:4])
            yield f'{"、".join(condition)}{key}有不同读数（{sample}），核对工况、版本与原始记录'
