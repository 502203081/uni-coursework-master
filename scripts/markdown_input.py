"""将约定格式的 Markdown 转成报告块。"""

from __future__ import annotations

import re
from collections.abc import Iterable

from lxml import etree

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
SYMBOLS = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "Delta": "Δ",
    "theta": "θ", "lambda": "λ", "mu": "μ", "pi": "π", "sigma": "σ",
    "tau": "τ", "phi": "φ", "omega": "ω", "Omega": "Ω", "infty": "∞",
    "times": "×", "cdot": "⋅", "div": "÷", "pm": "±", "le": "≤",
    "leq": "≤", "ge": "≥", "geq": "≥", "neq": "≠", "approx": "≈",
}
HEADINGS = {2: "chapter", 3: "section", 4: "subsection", 5: "subheading"}
HEADING = re.compile(r"(#{1,5})[ \t]+(.+)")
FIGURE = re.compile(r"!\[图\s*([\d.-]+)\s+([^\]]+)\]\(([^()]+)\)")
TABLE_TITLE = re.compile(r"表\s*([\d.-]+)\s+(.+)")
TAG = re.compile(r"\\tag\{([\d.-]+)\}\s*$")


def math_node(name: str, children: Iterable[etree._Element] = ()) -> etree._Element:
    node = etree.Element(f"{{{MATH_NS}}}{name}")
    node.extend(children)
    return node


class Formula:
    """只转换文档所列的短公式语法。"""

    def __init__(self, source: str):
        if len(source) > 500 or source.count("{") > 40:
            raise ValueError("公式过长或嵌套过多，请改用 OMML")
        cleaned = re.sub(r"\s+", " ", source.strip())
        self.tokens = iter(re.findall(r"\\[A-Za-z]+|\\.|[^\s]", cleaned))
        self.current = next(self.tokens, "")

    def take(self) -> str:
        token = self.current
        self.current = next(self.tokens, "")
        return token

    def group(self, name: str) -> etree._Element:
        if self.take() != "{":
            raise ValueError("分式和平方根的参数须用花括号包住")
        return math_node(name, self.sequence(group=True))

    def atom(self) -> list[etree._Element]:
        token = self.take()
        if token == "{":
            return self.sequence(group=True)
        if token == r"\frac":
            return [math_node("f", [self.group("num"), self.group("den")])]
        if token == r"\sqrt":
            props = math_node("radPr", [math_node("degHide")])
            props[0].set(f"{{{MATH_NS}}}val", "1")
            return [math_node("rad", [props, math_node("deg"), self.group("e")])]
        if token.startswith("\\"):
            symbol = SYMBOLS.get(token[1:])
            if symbol is None:
                raise ValueError(f"暂不支持公式命令 {token}，请改用 OMML")
            token = symbol
        if not token or token in {"_", "^", "}", "$", "&", "#", "%"}:
            raise ValueError("公式缺少操作数或包含未支持的符号")
        text = math_node("t")
        text.text = token
        return [math_node("r", [text])]

    def sequence(self, group: bool = False) -> list[etree._Element]:
        nodes = []
        while self.current and self.current != "}":
            base = self.atom()
            scripts = {}
            while self.current in {"_", "^"}:
                marker = self.take()
                if marker in scripts:
                    raise ValueError("同一公式项不能有两个上标或两个下标")
                scripts[marker] = self.atom()
            if scripts:
                kind = {(True, True): "sSubSup", (True, False): "sSub", (False, True): "sSup"}
                children = [math_node("e", base)]
                for marker, name in (("_", "sub"), ("^", "sup")):
                    if marker in scripts:
                        children.append(math_node(name, scripts[marker]))
                base = [math_node(kind["_" in scripts, "^" in scripts], children)]
            nodes.extend(base)
        if group and self.take() != "}":
            raise ValueError("公式缺少右花括号")
        if not group and self.current:
            raise ValueError("公式有多余的右花括号")
        if not nodes:
            raise ValueError("公式或公式参数不能为空")
        return nodes


def equation_block(source: str) -> dict:
    tag = TAG.search(source)
    if not tag:
        raise ValueError(r"独立公式末尾必须注明 \tag{2.1} 或 \tag{1}")
    formula = Formula(source[:tag.start()])
    root = math_node("oMath", formula.sequence())
    return {"type": "equation", "number": tag[1], "omml": etree.tostring(root, encoding="unicode")}


def plain(text: str) -> str:
    if re.search(r"[`*$]|\[.+?\]\(|</?[A-Za-z][\w:-]*(?:\s+[A-Za-z_:][^<>]*)?/?>|<!--|"
                 r"(?<!\w)_.+?_(?!\w)|\\[\(\[]", text):
        raise ValueError("正文、题注和表格使用纯文本，独立公式使用 $$ 块")
    return text.strip()


def prose_line(text: str) -> str:
    if re.match(r"(?:#{1,}|>|!|~~~|[-+]\s|\d+[.)]\s|\||(?:-{3,}|={3,})$)", text):
        raise ValueError("发现未支持或不完整的 Markdown 块")
    return plain(text)


def cells(line: str) -> list[str]:
    if not line.startswith("|") or not line.endswith("|"):
        raise ValueError("表格各行需要用竖线围住")
    return [part.strip() for part in line[1:-1].split("|")]


def parse_markdown(source: str, mode: str) -> dict:
    if mode not in {"course", "contest"}:
        raise ValueError("Markdown 导出须指定课程或电赛模式")
    lines = source.splitlines()
    report = {"mode": mode, "blocks": []}
    paragraph: list[str] = []
    scope = "front"

    def flush() -> None:
        if paragraph:
            report["blocks"].append({"type": "paragraph", "text": " ".join(paragraph)})
            paragraph.clear()

    i = 0
    while i < len(lines):
        line = lines[i].strip()
        i += 1
        start = i
        if not line:
            flush()
            continue
        try:
            heading = HEADING.fullmatch(line)
            if "title" not in report:
                if not heading or heading[1] != "#":
                    raise ValueError("首个非空行须为 # 文档标题")
                report["title"] = plain(heading[2])
            elif heading:
                flush()
                level, text = len(heading[1]), plain(heading[2])
                if level == 1:
                    raise ValueError("全文只允许一个 # 文档标题")
                if level == 2 and text in {"封面", "摘要"}:
                    key = "cover_lines" if text == "封面" else "abstract"
                    if key in report or scope == "body" or (text == "封面" and "abstract" in report):
                        raise ValueError("封面与摘要各最多出现一次，且应依序置于正文之前")
                    if text == "封面" and mode == "contest":
                        raise ValueError("电赛内置版式不接受封面块")
                    report[key] = [] if text == "封面" else ""
                    scope = key
                else:
                    scope = "body"
                    kind = "appendix" if level == 2 and text.startswith("附录") else HEADINGS[level]
                    report["blocks"].append({"type": kind, "text": text})
            elif scope == "cover_lines":
                report["cover_lines"].append(prose_line(line))
            elif scope == "abstract":
                if report["abstract"] and i >= 2 and not lines[i - 2].strip():
                    raise ValueError("摘要只能有一个自然段")
                text = prose_line(line)
                report["abstract"] = " ".join(filter(None, (report["abstract"], text)))
            else:
                scope = "body"
                figure = FIGURE.fullmatch(line)
                table = TABLE_TITLE.fullmatch(line)
                if line == "$$":
                    flush()
                    end = i
                    while end < len(lines) and lines[end].strip() != "$$":
                        end += 1
                    if end == len(lines):
                        raise ValueError("独立公式缺少结束行 $$")
                    report["blocks"].append(equation_block("\n".join(lines[i:end])))
                    i = end + 1
                elif figure:
                    flush()
                    report["blocks"].append({
                        "type": "figure", "number": figure[1],
                        "caption": plain(figure[2]), "path": figure[3].strip(),
                    })
                elif table and i < len(lines) and lines[i].lstrip().startswith("|"):
                    flush()
                    rows = []
                    while i < len(lines) and lines[i].lstrip().startswith("|"):
                        rows.append(cells(lines[i].strip()))
                        i += 1
                    if len(rows) < 3 or len(rows[0]) != len(rows[1]) or not all(
                        re.fullmatch(r":?-{3,}:?", cell) for cell in rows[1]
                    ):
                        raise ValueError("表格需包含标题行、Markdown 分隔行和至少一行数据")
                    report["blocks"].append({
                        "type": "table", "number": table[1], "caption": plain(table[2]),
                        "rows": [[plain(cell) for cell in row] for row in [rows[0], *rows[2:]]],
                    })
                else:
                    paragraph.append(prose_line(line))
        except ValueError as exc:
            raise ValueError(f"Markdown 第 {start} 行：{exc}") from exc
    flush()
    return report
