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
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from docx.section import Section
from docx.shared import Emu, Mm, Pt, Twips
from lxml import etree

from docx_visuals import (
    add_table, caption as add_caption, cell_available, display_width, element, move_new_content,
    template_paragraph, visual_paragraph,
)
from template_series import add_series
from validate_docx import ARROWS, check, fake_figure
from course_checks import add_options

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NUMBER = re.compile(r"[1-9][0-9]*(?:[.-][1-9][0-9]*)?")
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
    "留白": ("宋体", 4, None, 0, False),
    "公式": ("宋体", 12, None, 0, False),
    "页码": ("宋体", 10.5, None, 0, False),
}


def add_styles(doc):
    for name, (font, size, spacing, gap, bold) in STYLES.items():
        style_name = f"报告{name}"
        if style_name in doc.styles:
            if doc.styles[style_name].type != WD_STYLE_TYPE.PARAGRAPH:
                raise ValueError(f"模板已有同名非段落样式：{style_name}")
            continue
        style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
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


def add_figure(owner, block, caption, base, section, start_page, available, nested):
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
    single = block.get("single_line_caption", False)
    if type(single) is not bool:
        raise ValueError("single_line_caption 须为布尔值")
    if single and display_width(caption) * 115 + 180 > available:
        raise ValueError("拼图图题可能换行；请缩短总图题及各面板简称")

    p = owner.add_paragraph(style="报告插图")
    visual_paragraph(p, keep_next=True)
    p.paragraph_format.page_break_before = start_page
    width = min(Mm(width_mm), Twips(round(available * 0.92) if nested else available))
    picture = p.add_run().add_picture(str(path), width=width)
    maximum = (section.page_height or Mm(297)) - (section.top_margin or 0) - (section.bottom_margin or 0) - Mm(22)
    if maximum <= 0:
        raise ValueError("页面可用高度不足")
    if picture.height > maximum:
        picture.width = Emu(round(picture.width * maximum / picture.height))
        picture.height = Emu(maximum)
    add_caption(owner, caption, above=False)


def add_formula(owner, block, number, available, start_page):
    math = formula_xml(block["omml"])
    width = Twips(available)
    p = owner.add_paragraph(style="报告公式")
    fmt = p.paragraph_format
    fmt.keep_together = True
    fmt.page_break_before = start_page
    fmt.tab_stops.add_tab_stop(Emu(width // 2), WD_TAB_ALIGNMENT.CENTER, WD_TAB_LEADER.SPACES)
    fmt.tab_stops.add_tab_stop(Emu(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES)
    p.add_run("\t")
    p._p.append(math)
    p.add_run(f"\t（{number}）")


def body_width(section):
    width = ((section.page_width or Mm(210)) - (section.left_margin or 0)
             - (section.right_margin or 0) - (section.gutter or 0))
    if width <= 0:
        raise ValueError("页面可用宽度不足")
    return Emu(width).twips


def prose(value):
    value = text(value, "text")
    if fake_figure(value) or (re.match(r"^图\s*[1-9]\d*(?:[.-]\d+)?\s+\S", value)
                              and value[-1] not in "。！？.!?"):
        raise ValueError("不要用正文模拟图题；请使用带真实图片的 figure")
    if ARROWS.search(value) and value[-1] not in "。！？.!?" and not re.search(r"[。！？；;]", value):
        raise ValueError("不可用独立箭头文字链代替插图；请调用 draw_diagram.py 或改写为自然段")
    return value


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
    render_blocks(doc, report["blocks"], base, section, body_width(section), set(), set())
    return doc


def render_blocks(owner, blocks, base, section, available, seen, numbering_kind, anchor=None):
    nested = anchor is not None
    standard = {"paragraph": "正文", "chapter": "章标题", "section": "一级节",
                "subsection": "二级节", "subheading": "小标题", "appendix": "摘要附录"}
    specialized = {"figure": ("图", ("caption", "path"), ("width_mm", "single_line_caption")),
                   "table": ("表", ("caption", "rows"), ("style", "caption_bold")),
                   "equation": ("式", ("omml",), ())}
    if not isinstance(blocks, list) or not blocks:
        raise ValueError("blocks 须为非空数组")
    for index, block in enumerate(blocks, 1):
        try:
            if not isinstance(block, dict):
                raise ValueError("应为 JSON 对象")
            kind = text(block.get("type"), "type")
            if kind == "photo_collage":
                block = collage_figure(block, base)
                kind = "figure"
            start_page = block.get("page_break_before", False)
            if not isinstance(start_page, bool):
                raise ValueError("page_break_before 须为布尔值")
            if nested and start_page:
                raise ValueError("单元格内不支持强制分页；请在学校模板中调整")
            if kind in standard:
                object_fields(block, ("type", "text"), ("page_break_before",))
                if nested and kind != "paragraph":
                    raise ValueError("模板单元格只接收正文、图片、表格和公式块")
                value = prose(block["text"])
                if nested:
                    template_paragraph(owner, anchor, value)
                else:
                    p = owner.add_paragraph(value, style=f"报告{standard[kind]}")
                    p.paragraph_format.page_break_before = start_page
                continue
            if kind not in specialized:
                raise ValueError(f"不支持的类型：{kind}")
            prefix, needed, extra = specialized[kind]
            object_fields(block, ("type", "number", *needed), ("page_break_before", *extra))
            number = text(block["number"], "number")
            if not NUMBER.fullmatch(number) or (kind, number) in seen:
                raise ValueError("编号无效或重复（如 \"3.1\"、\"5-1\" 或 \"1\"）")
            seen.add((kind, number))
            numbering_kind.add("." if "." in number else "-" if "-" in number else "")
            if len(numbering_kind) > 1:
                raise ValueError("请选择统一的按章编号或连续编号")
            if kind == "equation":
                add_formula(owner, block, number, available, start_page)
                continue
            caption = text(block["caption"], "caption")
            if kind == "table" and any(unicodedata.category(ch).startswith("P") for ch in caption):
                raise ValueError("表题正文不能含标点，单位和符号请放表头")
            label = f"{prefix}{number} {caption}"
            if kind == "figure":
                add_figure(owner, block, label, base, section, start_page, available, nested)
            else:
                rows = block["rows"]
                if not isinstance(rows, list) or len(rows) < 2 or not isinstance(rows[0], list) or not rows[0]:
                    raise ValueError("rows 须包含表头和至少一行数据")
                if any(not isinstance(row, list) or len(row) != len(rows[0]) for row in rows):
                    raise ValueError("各行列数须与表头一致")
                rows = [[text(value, "表格内容；缺测请明确写出") for value in row] for row in rows]
                style, bold = block.get("style", "three_line"), block.get("caption_bold", True)
                if style not in ("three_line", "grid") or type(bold) is not bool:
                    raise ValueError("style 只接受 three_line 或 grid，caption_bold 须为布尔值")
                add_table(owner, rows, label, available, nested=nested, style=style,
                          bold=bold, start_page=start_page)
        except (ValueError, OSError, etree.XMLSyntaxError, UnrecognizedImageError,
                InvalidImageStreamError, UnexpectedEndOfFileError) as exc:
            raise ValueError(f"blocks 第 {index} 项：{exc or type(exc).__name__}") from exc


def collage_figure(block, base):
    object_fields(block, ("type", "manifest"), ("page_break_before",))
    relative = Path(text(block["manifest"], "拼图清单路径"))
    manifest = (base / relative).resolve(strict=True)
    if relative.is_absolute() or not manifest.is_relative_to(base) or not manifest.name.endswith(".figure.json"):
        raise ValueError("拼图清单必须是输入目录内的 .figure.json")
    data = json.loads(manifest.read_text(encoding="utf-8-sig"))
    object_fields(data, ("type", "number", "caption", "path", "width_mm", "single_line_caption"))
    if data["type"] != "figure" or data["single_line_caption"] is not True:
        raise ValueError("拼图清单须为单行图题的 figure")
    image = Path(text(data["path"], "拼图路径"))
    target = (manifest.parent / image).resolve(strict=True)
    if image.is_absolute() or not target.is_relative_to(manifest.parent) or target.suffix.lower() != ".png":
        raise ValueError("拼图必须是清单目录内的 PNG")
    return {**data, "path": target.relative_to(base).as_posix(),
            "page_break_before": block.get("page_break_before", False)}


def apply_insertions(doc, insertions, base, forced_table=None):
    if not isinstance(insertions, list) or not insertions:
        raise ValueError("insertions 须为非空数组")
    seen, numbering_kind = set(), set()
    for index, job in enumerate(insertions, 1):
        try:
            coordinates = ("table", "row", "column") if forced_table is None else ("row", "column")
            object_fields(job, (*coordinates, "marker", "blocks"),
                          ("allow_row_growth", "available_width_mm"))
            if any(type(job[name]) is not int or job[name] < 0 for name in coordinates):
                raise ValueError("table、row 和 column 须为从 0 开始的整数")
            r, c = job["row"], job["column"]
            table = doc.tables[job["table"]] if forced_table is None else forced_table
            cell = table.rows[r].cells[c]
            # 垂直合并的延续格会映射到合并起点，要求用户显式选择起点。
            if cell._tc.getparent() != table.rows[r]._tr:
                raise ValueError("请使用垂直合并单元格的起始行定位占位段")
            marker = text(job["marker"], "marker")
            matches = [p for p in cell.paragraphs if p.text.strip() == marker]
            if len(matches) != 1:
                raise ValueError("目标单元格中须恰有一个与 marker 完全一致的独立占位段")
            anchor = matches[0]
            section = doc.sections[-1]
            for sibling in table._tbl.itersiblings():
                section_pr = sibling.find(f"{qn('w:pPr')}/{qn('w:sectPr')}")
                if section_pr is not None:
                    section = Section(section_pr, doc.part)
                    break
            allow = job.get("allow_row_growth", False)
            if type(allow) is not bool:
                raise ValueError("allow_row_growth 须为布尔值")
            affected = [table.rows[r]]
            for row in list(table.rows)[r + 1:]:
                if c >= len(row.cells) or row.cells[c]._tc != cell._tc:
                    break
                affected.append(row)
            exact_heights = [
                height for row in affected for height in row._tr.findall(f"{qn('w:trPr')}/{qn('w:trHeight')}")
                if height.get(qn("w:hRule")) == "exact"
            ]
            if exact_heights and not allow:
                raise ValueError("目标区域有固定行高，可能裁切内容；学校允许增高时显式设置 allow_row_growth")
            for height in exact_heights:
                height.set(qn("w:hRule"), "atLeast")
            available = cell_available(table, r, cell, body_width(section))
            if "available_width_mm" in job:
                cap = job["available_width_mm"]
                if type(cap) not in (float, int) or not math.isfinite(cap) or not 0 < cap <= 350:
                    raise ValueError("available_width_mm 须在 0 至 350 之间（不含 0）")
                available = min(available, Mm(cap).twips)
            if available < Mm(15).twips:
                raise ValueError("目标单元格可用宽度不足，请核对模板")
            existing = list(cell._tc)
            render_blocks(cell, job["blocks"], base, section, available, seen, numbering_kind, anchor)
            move_new_content(cell, existing, anchor)
        except (IndexError, ValueError) as exc:
            raise ValueError(f"insertions 第 {index} 项：{exc}") from exc


def render_in_template(spec, base, path):
    doc = Document(path)
    add_styles(doc)
    if isinstance(spec, dict) and "series" in spec:
        object_fields(spec, ("series",))
        add_series(doc, spec["series"], base, apply_insertions, object_fields)
    else:
        object_fields(spec, ("insertions",))
        apply_insertions(doc, spec["insertions"], base)
    return doc


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="UTF-8 格式的报告 JSON 或 Markdown")
    parser.add_argument("output", type=Path, help="新建的 .docx 路径，不覆盖已有文件")
    parser.add_argument("--mode", choices=("course", "contest"), help="Markdown 输入的内置版式")
    parser.add_argument("--template", type=Path, help="原学校 DOCX；输入须为模板注入 JSON")
    parser.add_argument("--final", action="store_true", help="发现占位符或电赛实名字段时停止写入")
    parser.add_argument("--contest", action="store_true", help="学校模板额外执行电赛匿名检查")
    add_options(parser)
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".docx":
            raise ValueError("输出文件扩展名须为 .docx")
        suffix = args.input.suffix.lower()
        if suffix not in {".md", ".json"}:
            raise ValueError("输入文件扩展名须为 .md 或 .json")
        source = args.input.read_text(encoding="utf-8-sig")
        if args.template is not None and (
            suffix != ".json" or args.mode is not None or args.template.suffix.lower() != ".docx"
        ):
            raise ValueError("--template 只用于 JSON 注入已有的 .docx，不能与 --mode 合用")
        if suffix == ".md":
            from markdown_input import parse_markdown

            report = parse_markdown(source, args.mode)
        else:
            if args.mode is not None:
                raise ValueError("JSON 直接使用文件中的 mode，无需传入 --mode")
            report = json.loads(source)
        base = args.input.resolve().parent
        doc = render_in_template(report, base, args.template) if args.template else render(report, base)
        if args.contest and not args.template:
            raise ValueError("--contest 仅用于模板；新稿使用 mode=contest")
        check(doc, args.contest or report.get('mode') == 'contest', args.final, args.profile, args.tasks)
        with args.output.open("xb") as output:
            doc.save(output)
    except (OSError, ValueError, BadZipFile, PackageNotFoundError) as exc:
        parser.exit(2, f"导出失败：{exc}\n")
    print(f"已生成 {args.output}；请在最终 Word 或 PDF 中核验分页、字体和盲审。")


if __name__ == "__main__":
    main()
