"""在同一个 Word 正文里，从一张学校日志样表生成系列日志页。"""

from __future__ import annotations

import re
import unicodedata
from copy import deepcopy

from docx.oxml.ns import qn
from docx.shared import Pt
from docx.table import Table

from docx_visuals import clean_marker_style, element

TOKEN = re.compile(r"\{\{[ \t　]*([^{}\s]+)[ \t　]*\}\}")
LOCATIONS = {"实践地点", "参观地点", "实习地点", "活动地点"}
LOCATION_SEPARATOR = re.compile(r"[、，,；;\r\n]+|[ \t\u3000]{2,}")
HAN_SPACE = re.compile(r"(?<=[\u3400-\u9fff])[ \t\u3000](?=[\u3400-\u9fff])")
UNSAFE_REPEAT = {
    qn(name) for name in (
        "w:drawing", "w:pict", "w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart",
        "w:commentRangeEnd", "w:commentReference", "w:sdt", "w:footnoteReference",
        "w:endnoteReference", "w:ins", "w:del", "w:object", "w:fldChar", "w:fldSimple",
        "w:moveFrom", "w:moveTo",
    )
}
SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def normalized_field(name, value):
    if name in LOCATIONS:
        source = LOCATION_SEPARATOR.split(HAN_SPACE.sub("、", value)) if isinstance(value, str) else value
        if not isinstance(source, list) or any(not isinstance(item, str) for item in source):
            raise ValueError(f"{name}须为文字或地点字符串数组")
        parts = [" ".join(item.split()).strip("、，,；;").strip() for item in source]
        parts = [item for item in parts if item]
        value = "、".join(parts)
    if not isinstance(value, str) or not value.strip() or any(
        unicodedata.category(ch) in {"Cc", "Cs", "Zl", "Zp"} for ch in value
    ):
        raise ValueError(f"{name}须为非空单行文字")
    return value.strip()


def styled_run(source):
    clone = element('w:r')
    if source.rPr is not None:
        clone.append(deepcopy(source.rPr))
    return clone


def patch_range(ranges, start, stop, value):
    for node, a, b in ranges:
        if b <= start or a >= stop:
            continue
        current = node.text or ""
        prefix = current[:max(0, start - a)]
        suffix = current[stop - a:] if stop < b else ""
        if a <= start < b:
            # 只清理新值的格式，不改变同一 run 内的标签或后缀。
            run = node.getparent()
            inserted = styled_run(run)
            clean_marker_style(inserted.rPr)
            inserted.get_or_add_rPr().append(element('w:vanish', val=0))
            inserted.add_t(value)
            tail = styled_run(run)
            if suffix:
                tail.add_t(suffix).set(SPACE, 'preserve')
            for child in list(node.itersiblings()):
                tail.append(child)
            run.addnext(inserted)
            if any(child.tag != qn('w:rPr') for child in tail):
                inserted.addnext(tail)
            node.text = prefix
        else:
            node.text = suffix
        if node.text != node.text.strip():
            node.set(SPACE, "preserve")


def fill_fields(table_xml, fields):
    if not isinstance(fields, dict):
        raise ValueError("fields 需要一个对象")
    values = {name: normalized_field(name, value) for name, value in fields.items()}
    counts = dict.fromkeys(values, 0)
    for p in table_xml.iter(qn("w:p")):
        # 只处理普通文字；不跨过书签、换行、图片或其他非文字节点。
        ranges, chunks = [], []
        offset = 0
        for run in p:
            if run.tag == qn("w:pPr"):
                continue
            if run.tag != qn("w:r"):
                chunks.append("\0")
                offset += 1
                continue
            for node in run:
                if node.tag == qn("w:rPr"):
                    continue
                if node.tag == qn("w:t"):
                    raw = node.text or ""
                    ranges.append((node, offset, offset + len(raw)))
                    chunks.append(raw)
                    offset += len(raw)
                else:
                    chunks.append("\0")
                    offset += 1
        for match in reversed(list(TOKEN.finditer("".join(chunks)))):
            name = match[1]
            if name not in values:
                raise ValueError(f"模板字段 {{{{{name}}}}} 缺值或占位符跨过非文字节点")
            patch_range(ranges, *match.span(), values[name])
            counts[name] += 1
    bad = [name for name, count in counts.items() if count != 1]
    if bad:
        raise ValueError(f"这些字段需要各有一个匹配的独立标记：{', '.join(bad)}")


def already_starts_page(table):
    previous = table._tbl.getprevious()
    section_tag = qn("w:sectPr")
    section_path = f"{qn('w:pPr')}/{section_tag}"
    while previous is not None and previous.tag == qn("w:p"):
        pr = previous.find(qn("w:pPr"))
        if pr is not None and pr.find(section_tag) is not None:
            # sectPr 位于该节末尾，紧跟样表的那一节由后面的 sectPr 定义。
            for sibling in table._tbl.itersiblings():
                following = sibling if sibling.tag == section_tag else sibling.find(section_path)
                if following is not None:
                    kind = following.find(qn("w:type"))
                    return kind is None or kind.get(qn("w:val")) in ("nextPage", "evenPage", "oddPage")
            return False
        for node in reversed(list(previous.iter())):
            if node.tag == qn("w:br") and node.get(qn("w:type")) == "page":
                return True
            if node.tag in UNSAFE_REPEAT or node.tag == qn("m:oMath") or (
                node.tag == qn("w:t") and (node.text or "").strip()
            ):
                return False
        flag = pr.find(qn("w:pageBreakBefore")) if pr is not None else None
        if flag is not None and flag.get(qn("w:val")) not in ("0", "false", "off"):
            return True
        # 学校模板常在现有分页符和样表之间留一个空段。
        previous = previous.getprevious()
    return previous is None


def start_table_page(doc, table):
    p = doc.add_paragraph(style="报告留白")
    fmt = p.paragraph_format
    fmt.page_break_before = True
    fmt.space_before = fmt.space_after = Pt(0)
    fmt.line_spacing = Pt(4)
    p._p.get_or_add_pPr().insert_element_before(element("w:snapToGrid", val=0), "w:spacing")
    table._tbl.addprevious(p._p)


def add_series(doc, spec, base, apply_insertions, object_fields):
    object_fields(spec, ("prototype_table", "entries"), ("break_before_first",))
    entries = spec["entries"]
    if not isinstance(entries, list) or not 1 <= len(entries) <= 60:
        raise ValueError("entries 须包含 1 至 60 篇日志")
    index, break_first = spec["prototype_table"], spec.get("break_before_first", True)
    if type(index) is not int or not 0 <= index < len(doc.tables) or type(break_first) is not bool:
        raise ValueError("prototype_table 须为有效的顶层表索引，break_before_first 须为布尔值")
    table = doc.tables[index]
    prototype = deepcopy(table._tbl)
    if len(entries) > 1 and any(node.tag in UNSAFE_REPEAT for node in prototype.iter()):
        raise ValueError("日志样表含图片、书签、批注、自动字段或修订等不宜复制的对象；请先清理样表副本，照片用插图块加入")
    if break_first and not already_starts_page(table):
        start_table_page(doc, table)
    for entry_index, entry in enumerate(entries, 1):
        try:
            object_fields(entry, ("fields", "insertions"))
            if entry_index > 1:
                clone = deepcopy(prototype)
                for paragraph in clone.iter(qn("w:p")):
                    for key in ("paraId", "textId"):
                        paragraph.attrib.pop(qn(f"w14:{key}"), None)
                table._tbl.addnext(clone)
                table = Table(clone, table._parent)
                start_table_page(doc, table)
            fill_fields(table._tbl, entry["fields"])
            apply_insertions(doc, entry["insertions"], base, forced_table=table)
        except ValueError as exc:
            raise ValueError(f"第 {entry_index} 篇日志：{exc}") from exc
