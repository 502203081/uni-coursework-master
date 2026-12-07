"""将报告 JSON 或约定格式的 Markdown 导出为可编辑的 DOCX。"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
import unicodedata
from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.image.exceptions import (
    InvalidImageStreamError,
    UnexpectedEndOfFileError,
    UnrecognizedImageError,
)
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Mm, Pt
from lxml import etree

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NUMBER = re.compile(r"[1-9][0-9]*(?:\.[1-9][0-9]*)?")
STYLES = {
    "正文": ("宋体", 12, 22, 0, False),
    "封面": ("宋体", 12, None, 0, False),
    "报告题目": ("黑体", 18, 22, 0, True),
    "摘要附录": ("黑体", 18, 22, 0, True),
    "章标题": ("黑体", 18, 22, 100, True),
    "一级节": ("黑体", 15, 22, 50, True),
    "二级节": ("黑体", 12, 22, 0, True),
    "小标题": ("宋体", 12, 22, 0, True),
    "插图": ("宋体", 10.5, None, 0, False),
    "题注": ("宋体", 10.5, None, 0, False),
    "表格": ("宋体", 10.5, None, 0, False),
    "公式": ("宋体", 12, None, 0, False),
    "页码": ("宋体", 10.5, None, 0, False),
}


def element(name, **attributes):
    node = OxmlElement(name)
    for key, value in attributes.items():
        node.set(qn(f"w:{key}"), str(value))
    return node


def add_styles(doc):
    for name, (font, size, spacing, gap, bold) in STYLES.items():
        style = doc.styles.add_style(f"报告{name}", WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles["Normal"]
        style.font.name = "Times New Roman"
        style.font.size = Pt(size)
        style.font.bold = bold
        style.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        fmt = style.paragraph_format
        fmt.line_spacing = Pt(spacing) if spacing is not None else 1.0
        fmt.space_before = fmt.space_after = Pt(0)
        fmt.left_indent = fmt.right_indent = Pt(0)
        fmt.first_line_indent = Pt(0)
        if name in {"小标题", "正文"}:
            style.element.pPr.ind.set(qn("w:firstLineChars"), "200")
            del style.element.pPr.ind.attrib[qn("w:firstLine")]
        if gap:
            for attr in ("before", "after"):
                fmt_space = style.element.pPr.spacing
                del fmt_space.attrib[qn(f"w:{attr}")]
                fmt_space.set(qn(f"w:{attr}Lines"), str(gap))
        if name in {"报告题目", "摘要附录", "章标题", "一级节", "二级节", "小标题"}:
            fmt.keep_together = fmt.keep_with_next = True
        if name in {"章标题", "一级节", "二级节"}:
            level = ("章标题", "一级节", "二级节").index(name)
            style.element.pPr.append(element("w:outlineLvl", val=level))


def text(value, where):
    if not isinstance(value, str) or not value.strip() or any(
        unicodedata.category(ch) in {"Cc", "Cs"} for ch in value
    ):
        raise ValueError(f"{where}应为非空单行文字，不含控制字符")
    return value.strip()


def object_fields(value, required, optional=()):
    if not isinstance(value, dict):
        raise ValueError("应为 JSON 对象")
    missing = set(required) - value.keys()
    extra = value.keys() - set(required) - set(optional)
    if missing or extra:
        raise ValueError(f"字段缺失：{sorted(missing)}；未知字段：{sorted(extra)}")


def paragraphs(value, name):
    if not isinstance(value, list):
        raise ValueError(f"{name}应为字符串数组")
    return [text(item, name) for item in value]


def abstract_text(report, mode):
    value = report.get("abstract", [])
    if isinstance(value, list):
        # 兼容旧输入的四项数组，导出时仍只写一个自然段。
        if not value and mode == "course":
            return ""
        if len(value) != 4:
            raise ValueError("abstract 应为单段文字；旧格式只接受四项数组")
        value = "".join(paragraphs(value, "abstract"))
    value = text(value, "abstract")
    if any(unicodedata.category(ch) in {"Zl", "Zp"} for ch in value):
        raise ValueError("abstract 不得包含行或段落分隔符")
    if mode == "contest" and sum(not ch.isspace() for ch in value) > 300:
        raise ValueError("电赛摘要超过 300 个非空白字符")
    return value


def formula_xml(value):
    if not isinstance(value, str) or len(value) > 100_000 or "<!" in value:
        raise ValueError("公式须为不含 DTD 或注释、且长度不超过 100000 的 OMML 字符串")
    parser = etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    root = etree.fromstring(value.encode("utf-8"), parser=parser)
    math = f"{{{MATH_NS}}}"
    if root.tag != f"{math}oMath":
        raise ValueError("公式根结点须为 m:oMath，不能输入 LaTeX 或截图")
    for node in root.iter():
        if not isinstance(node.tag, str) or not node.tag.startswith(math):
            raise ValueError("公式只接受纯 OMML 数学节点")
        if any(not attr.startswith(math) for attr in node.attrib):
            raise ValueError("公式只接受数学命名空间的属性")
    if not any(node.text and node.text.strip() for node in root.iter(f"{math}t")):
        raise ValueError("原生公式没有可见内容")
    return root


def add_figure(doc, block, caption, base, section, start_page):
    image = Path(text(block["path"], "图片路径"))
    path = (base / image).resolve(strict=True)
    if image.is_absolute() or not path.is_relative_to(base):
        raise ValueError("图片必须使用输入文件目录内的相对路径")
    if path.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
        raise ValueError("图片须为 PNG 或 JPEG；其他格式先转换")
    width_mm = block.get("width_mm", 145)
    if isinstance(width_mm, bool) or not isinstance(width_mm, (int, float)):
        raise ValueError("width_mm 须为正数")
    if not math.isfinite(width_mm) or not 0 < width_mm <= 155:
        raise ValueError("width_mm 须大于 0 且不超过 155")

    p = doc.add_paragraph(style="报告插图")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = p.paragraph_format.keep_together = True
    p.paragraph_format.page_break_before = start_page
    picture = p.add_run().add_picture(str(path), width=Mm(width_mm))
    maximum = section.page_height - section.top_margin - section.bottom_margin - Mm(18)
    if picture.height > maximum:
        picture.width = Emu(round(picture.width * maximum / picture.height))
        picture.height = Emu(maximum)
    p = doc.add_paragraph(caption, style="报告题注")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_together = True


def add_table(doc, block, caption, start_page):
    rows = block["rows"]
    if not isinstance(rows, list) or not rows or not isinstance(rows[0], list) or not rows[0]:
        raise ValueError("rows 须为非空二维数组，第一行为表头")
    cols = len(rows[0])
    if any(not isinstance(row, list) or len(row) != cols for row in rows):
        raise ValueError("各行列数须与表头一致")
    p = doc.add_paragraph(caption, style="报告题注")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = p.paragraph_format.keep_together = True
    p.paragraph_format.page_break_before = start_page
    table = doc.add_table(rows=len(rows), cols=cols)
    table.style = "Table Grid"
    for index, (row, values) in enumerate(zip(table.rows, rows)):
        props = row._tr.get_or_add_trPr()
        props.append(element("w:cantSplit"))
        if index == 0:
            props.append(element("w:tblHeader"))
        for cell, value in zip(row.cells, values):
            p = cell.paragraphs[0]
            p.style = "报告表格"
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.keep_with_next = index < len(rows) - 1
            p.add_run(text(value, "表格单元格；缺测请明确写出")).bold = index == 0


def add_formula(doc, block, number, section, start_page):
    math = formula_xml(block["omml"])
    width = section.page_width - section.left_margin - section.right_margin
    p = doc.add_paragraph(style="报告公式")
    fmt = p.paragraph_format
    fmt.keep_together = True
    fmt.page_break_before = start_page
    fmt.tab_stops.add_tab_stop(Emu(width // 2), WD_TAB_ALIGNMENT.CENTER, WD_TAB_LEADER.SPACES)
    fmt.tab_stops.add_tab_stop(Emu(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)
    p.add_run("\t")
    p._p.append(math)
    p.add_run(f"\t（{number}）")


def render(report, base):
    object_fields(report, ("mode", "title", "blocks"), ("cover_lines", "abstract"))
    mode = report["mode"]
    if mode not in ("course", "contest"):
        raise ValueError("mode 只接受 course 或 contest")
    if not isinstance(report["blocks"], list) or not report["blocks"]:
        raise ValueError("blocks 须为非空数组")
    abstract = abstract_text(report, mode)
    if mode == "contest" and "cover_lines" in report:
        raise ValueError("电赛模式不接受实名封面字段 cover_lines")

    doc = Document()
    add_styles(doc)
    for attr in ("author", "last_modified_by", "comments"):
        setattr(doc.core_properties, attr, "")
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.top_margin, section.bottom_margin = Mm(30), Mm(25)
    section.left_margin = section.right_margin = Mm(25)
    section.footer_distance = Mm(12)
    footer = section.footer.paragraphs[0]
    footer.style = "报告页码"
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    page = element("w:fldSimple", instr="PAGE")
    page.append(element("w:r"))
    footer._p.append(page)
    doc.add_paragraph(text(report["title"], "title"), style="报告报告题目").alignment = WD_ALIGN_PARAGRAPH.CENTER
    if mode == "course":
        for line in paragraphs(report.get("cover_lines", []), "cover_lines"):
            doc.add_paragraph(line, style="报告封面").alignment = WD_ALIGN_PARAGRAPH.CENTER
    if abstract:
        doc.add_paragraph("摘要", style="报告摘要附录")
        doc.add_paragraph(abstract, style="报告正文")

    standard = {"paragraph": "正文", "chapter": "章标题", "section": "一级节",
                "subsection": "二级节", "subheading": "小标题", "appendix": "摘要附录"}
    specialized = {"figure": ("图", ("caption", "path"), ("width_mm",)),
                   "table": ("表", ("caption", "rows"), ()),
                   "equation": ("式", ("omml",), ())}
    seen = set()
    numbering_kind = set()
    for index, block in enumerate(report["blocks"], 1):
        try:
            if not isinstance(block, dict):
                raise ValueError("应为 JSON 对象")
            kind = text(block.get("type"), "type")
            start_page = block.get("page_break_before", False)
            if not isinstance(start_page, bool):
                raise ValueError("page_break_before 须为布尔值")
            if kind in standard:
                object_fields(block, ("type", "text"), ("page_break_before",))
                p = doc.add_paragraph(text(block["text"], "text"), style=f"报告{standard[kind]}")
                p.paragraph_format.page_break_before = start_page
                continue
            if kind not in specialized:
                raise ValueError(f"不支持的类型：{kind}")
            prefix, needed, extra = specialized[kind]
            object_fields(block, ("type", "number", *needed), ("page_break_before", *extra))
            number = text(block["number"], "number")
            if not NUMBER.fullmatch(number) or (kind, number) in seen:
                raise ValueError("编号无效或重复（使用字符串，如 \"3.1\" 或 \"1\"）")
            seen.add((kind, number))
            numbering_kind.add("." in number)
            if len(numbering_kind) > 1:
                raise ValueError("请选择统一的按章编号或连续编号")
            if kind == "equation":
                add_formula(doc, block, number, section, start_page)
                continue
            caption = text(block["caption"], "caption")
            if kind == "table" and any(unicodedata.category(ch).startswith("P") for ch in caption):
                raise ValueError("表题正文不能含标点，单位和符号请放表头")
            label = f"{prefix}{number} {caption}"
            if kind == "figure":
                add_figure(doc, block, label, base, section, start_page)
            else:
                add_table(doc, block, label, start_page)
        except (ValueError, OSError, etree.XMLSyntaxError, UnrecognizedImageError,
                InvalidImageStreamError, UnexpectedEndOfFileError) as exc:
            raise ValueError(f"blocks 第 {index} 项：{exc or type(exc).__name__}") from exc
    return doc


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="UTF-8 格式的报告 JSON 或 Markdown")
    parser.add_argument("output", type=Path, help="新建的 .docx 路径，不覆盖已有文件")
    parser.add_argument("--mode", choices=("course", "contest"), help="Markdown 输入的内置版式")
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".docx":
            raise ValueError("输出文件扩展名须为 .docx")
        suffix = args.input.suffix.lower()
        if suffix not in {".md", ".json"}:
            raise ValueError("输入文件扩展名须为 .md 或 .json")
        source = args.input.read_text(encoding="utf-8-sig")
        if suffix == ".md":
            from markdown_input import parse_markdown

            report = parse_markdown(source, args.mode)
        else:
            if args.mode is not None:
                raise ValueError("JSON 直接使用文件中的 mode，无需传入 --mode")
            report = json.loads(source)
        doc = render(report, args.input.resolve().parent)
        with args.output.open("xb") as output:
            doc.save(output)
    except (OSError, ValueError, BadZipFile) as exc:
        parser.exit(2, f"导出失败：{exc}\n")
    print(f"已生成 {args.output}；请在最终 Word 或 PDF 中核验分页、字体和盲审。")


if __name__ == "__main__":
    main()
