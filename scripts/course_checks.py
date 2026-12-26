"""按作业类型检查答题区、预习留白和分栏身份信息。"""
import json
import re
from pathlib import Path

from docx.oxml.ns import qn

FIELDS = r'(?:学校|学院|院校|姓名|学号|队名|队伍?代码|参赛队号|指导教师|指导老师|作者)'
FIELD = re.compile(FIELDS + r'[:：]?')
IDENTITY = re.compile(FIELDS + r'[:：](?![_＿—-]+$).+|(?:学号|队伍代码)\d{4,}')
CITATION = re.compile(r'[\[［]\s*([1-9]\d{0,5}(?:\s*[,，、;；–—−-]\s*[1-9]\d{0,5})*)\s*[\]］]')
INTERVAL_PREFIX = re.compile(r'(?:区间|范围(?:为|是|在)?|取值(?:为|是|在|范围(?:为|是)?)?|[∈=＝])\s*$')
ORDINAL = r'[一二三四五六七八九十百〇零两\d]+'
QUESTION = re.compile(rf'^(?:第\s*{ORDINAL}\s*题|{ORDINAL}\s*[、.．]|[（(]\s*{ORDINAL}\s*[）)]|问题\s*{ORDINAL})')
ANSWER_PREFIX = re.compile(r'^\s*(?:答(?:案)?|作答|回答)\s*[:：]\s*')


def heading_level(p):
    style = p.style
    checked = set()
    while style is not None and getattr(style, 'style_id', None) not in checked:
        checked.add(style.style_id)
        name = style.name or ''
        match = re.fullmatch(r'(?:Heading\s*|标题\s*)([1-9])', name, flags=re.I)
        if match:
            return int(match[1])
        mapped = {'报告章标题': 1, '报告摘要附录': 1, '报告一级节': 2, '报告二级节': 3}.get(name)
        if mapped:
            return mapped
        p_pr = style.element.find(qn('w:pPr')) if style.element is not None else None
        lvl = p_pr.find(qn('w:outlineLvl')) if p_pr is not None else None
        if lvl is not None and lvl.get(qn('w:val'), '').isdigit():
            val = int(lvl.get(qn('w:val')))
            if 0 <= val <= 8:
                return val + 1
        style = getattr(style, 'base_style', None)
    p_pr = p._p.find(qn('w:pPr'))
    lvl = p_pr.find(qn('w:outlineLvl')) if p_pr is not None else None
    if lvl is not None and lvl.get(qn('w:val'), '').isdigit():
        val = int(lvl.get(qn('w:val')))
        if 0 <= val <= 8:
            return val + 1
    return None


def citation_matches(text):
    for match in CITATION.finditer(text):
        if not INTERVAL_PREFIX.search(text[:match.start()]):
            yield match


def citation_numbers(text):
    """展开常规组合引文；反向或超长区间交给人工核对。"""
    for match in citation_matches(text):
        for item in re.split(r'[,，、;；]', match[1]):
            nums = [int(n) for n in re.findall(r'\d+', item)]
            if len(nums) == 1:
                yield nums[0]
            elif len(nums) == 2 and 0 <= nums[1] - nums[0] <= 500:
                yield from range(nums[0], nums[1] + 1)
            else:
                yield None


def grid_rows(table):
    """水平合并按网格列展开，保留缺省的行首列。"""
    for row in table.findall(qn('w:tr')):
        offset = row.find(f"{qn('w:trPr')}/{qn('w:gridBefore')}")
        cells = [None] * min(1024, int(offset.get(qn('w:val'), '0'))) if offset is not None else []
        for cell in row.findall(qn('w:tc')):
            span = cell.find(f"{qn('w:tcPr')}/{qn('w:gridSpan')}")
            width = int(span.get(qn('w:val'), '1')) if span is not None else 1
            cells.extend([cell] * min(1024, max(1, width)))
        yield cells


def measurement_cells(root):
    """仅放行有实测行名、列名或独立测量标签的表格位置。"""
    label = re.compile(r'(?:(?:实测|测量)(?:值|数据|结果|读数|电压|电流|电阻|功率|频率|温度|时间|周期|幅值)?'
                       r'|(?:仪表)?读数)(?:[/（(][a-zA-ZμΩ℃°%0-9²³·/]+[）)]?)?[:：]?')
    excluded = re.compile(r'^(?:理论|预估|仿真|误差|题目|实验题目|测量原理|测量仪器)')
    for table in root.iter(qn('w:tbl')):
        headers = set()
        blocked = set()
        for cells in grid_rows(table):
            values = [re.sub(r'\s+', '', cell_text(c)) if c is not None else '' for c in cells]
            if not values:
                continue
            left = label.fullmatch(values[0])
            for i, (cell, value) in enumerate(zip(cells, values)):
                if '[' in value or '［' in value:
                    if (left or i in headers) and i not in blocked and not excluded.match(values[0]):
                        yield cell
                    continue
                if not value or len(value) > 30:
                    continue
                if excluded.match(value):
                    headers.discard(i)
                    blocked.add(i)
                elif label.fullmatch(value):
                    headers.add(i)
                    blocked.discard(i)


def add_options(parser):
    parser.add_argument('--profile', choices=('general', 'workbook', 'prelab', 'practice', 'paper', 'engineering'),
                        default='general', help='专项检查，电赛另用原有竞赛选项')
    parser.add_argument('--tasks', type=Path, help='报告册答题格清单 JSON；表、行、列从 0 开始')


def cell_text(cell):
    return ''.join(node.text or '' for node in cell.iter(qn('w:t'))).strip()


def split_identity(root, part):
    for node in root.iter():
        if any(node.get(qn(attr), '').strip() for attr in ('w:author', 'w:initials')):
            yield f'{part}：批注或修订中含作者信息，请在提交副本清理'
            break
    for number, table in enumerate(root.iter(qn('w:tbl')), 1):
        rows = list(grid_rows(table))
        for index, cells in enumerate(rows):
            for column, cell in enumerate(cells):
                if cell is None or (column and cells[column - 1] is cell):
                    continue
                label = re.sub(r'\s+', '', cell_text(cell))
                if not FIELD.fullmatch(label):
                    continue
                right = next((other for other in cells[column+1:] if other is not cell), None)
                candidates = [right]
                if index + 1 < len(rows):
                    candidates.extend(rows[index+1][column:column+1])
                for direction, adjacent in enumerate(candidates):
                    if adjacent is None:
                        continue
                    value = re.sub(r'\s+', '', cell_text(adjacent))
                    if direction and re.fullmatch(r'(?:实验日期|日期|时间|题目|项目名称|报告名称|组别)[:：]?', value):
                        continue
                    if value and not FIELD.fullmatch(value) and not re.fullmatch(r'[_＿—-]+', value):
                        yield f'{part} 表{number}第{index+1}行第{column+1}列：{label}相邻格有值，请核对匿名要求'
                        break


def limits_for(prompt):
    # “问题5 3字以内”中，题号与上限之间的空格不能删除。
    prompt = ' '.join(prompt.split())
    prompt = re.sub(r'(?<!\d) | (?!\d)', '', prompt)
    span = re.search(r'(\d+)[-–—~～至到](\d+)字', prompt)
    if span:
        return int(span[1]), int(span[2])
    low = re.search(r'(?:不少于|至少|不低于|最少)(\d+)字|(\d+)字(?:及)?以上', prompt)
    high = re.search(r'(?:不超过|至多|最多|限)(\d+)字|(\d+)字(?:及以下|以下|以内|内)', prompt)
    return (int(low[1] or low[2]) if low else 0, int(high[1] or high[2]) if high else None)


def answer_cells(doc, tasks):
    if tasks is None:
        for table_index, table in enumerate(doc.tables):
            for row_index, row in enumerate(table.rows):
                cells = row.cells
                if len(cells) != 2 or cells[0]._tc is cells[1]._tc:
                    continue
                prompt = cells[0].text.strip()
                if not QUESTION.match(prompt):
                    continue
                yield f'表{table_index+1}第{row_index+1}行', cells[1], *limits_for(prompt)
        return
    entries = json.loads(tasks.read_text(encoding='utf-8-sig'))
    if not isinstance(entries, list) or not entries:
        raise ValueError('答题格清单须为非空数组')
    seen = set()
    for index, item in enumerate(entries, 1):
        if (not isinstance(item, dict) or not isinstance(item.get('id'), str) or not item['id'].strip()
                or set(item) - {'id','table','row','column','min','max'}
                or any(type(item.get(key)) is not int or item[key] < 0
                       for key in ('table','row','column','min','max') if key not in ('min','max') or key in item)):
            raise ValueError(f'第{index}项需题号 id、非负整数 table/row/column 和可选 min/max')
        try:
            cell = doc.tables[item['table']].rows[item['row']].cells[item['column']]
        except IndexError as exc:
            raise ValueError(f'第{index}项答题格不存在') from exc
        if cell._tc in seen or item.get('max', float('inf')) < item.get('min', 0):
            raise ValueError(f'第{index}项答题格重复或字数区间无效')
        seen.add(cell._tc)
        yield item['id'], cell, item.get('min', 0), item.get('max')


def workbook(doc, tasks, errors, notes, counts=None):
    answers = list(answer_cells(doc, tasks))
    if not answers:
        errors.append('未定位答题格，无法判定漏答；请提供 --tasks，纯段落文档改用通用检查并按原题逐项核对')
    elif tasks is None:
        notes.append(f'自动识别 {len(answers)} 个双列答题格，按原册核对题数；复杂模板请提供 --tasks')
    for label, cell, minimum, maximum in answers:
        text = ANSWER_PREFIX.sub('', cell_text(cell._tc))
        count = len(re.sub(r'\s+', '', text))
        empty = not text or re.fullmatch(r'[\s_＿—.。…]+', text)
        if counts is not None:
            counts.append(dict(id=label, characters=0 if empty else count, min=minimum, max=maximum))
        if empty:
            errors.append(f'{label}：答题格为空')
        elif count < minimum or (maximum is not None and count > maximum):
            limit = f'{minimum}–{maximum} 字' if maximum is not None else f'至少 {minimum} 字'
            errors.append(f'{label}：答案 {count} 字，要求 {limit}')
        if (any(True for _ in citation_matches(text))
                or any(re.match(r'^(?:参考文献|参考资料)\s*(?:[：:]|$)', paragraph.text.strip())
                       for paragraph in cell.paragraphs)
                or any(True for _ in cell._tc.iter(qn('w:footnoteReference'), qn('w:endnoteReference')))):
            errors.append(f'{label}：答题区含论文引注、脚注或参考列表')
    for paragraph in doc.paragraphs:
        if re.fullmatch(r'(?:参考文献|参考资料)\s*[:：]?', paragraph.text.strip()):
            errors.append('答题格外发现参考列表标题，请核对是否属于原模板')


def repeated_openings(doc):
    seen = {}
    for index, paragraph in enumerate(doc.element.body.iter(qn('w:p')), 1):
        text = re.sub(r'\s+', '', cell_text(paragraph))
        if len(text) < 35 or re.match(r'^(?:图|表|第.{1,5}章|\[\d+\])', text):
            continue
        opening = text[:16]
        if opening in seen:
            yield f'正文第{seen[opening]}、{index}段开头重复，核对是否为模板或必要术语'
        else:
            seen[opening] = index
