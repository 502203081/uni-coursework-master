"""使用 Matplotlib 将工程框图 JSON 绘制为 300 DPI PNG。"""

from __future__ import annotations

import argparse
import json
import os
from pathlib import Path

from matplotlib import font_manager
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure
from matplotlib.ft2font import FT2Font
from matplotlib.patches import Circle, FancyArrowPatch, FancyBboxPatch, Polygon, Rectangle
from matplotlib.path import Path as DrawingPath

FONT_NAMES = (
    "SimHei", "Microsoft YaHei", "SimSun", "Noto Sans CJK SC",
    "Source Han Sans SC", "PingFang SC", "WenQuanYi Micro Hei",
)
NODE_WIDTH, NODE_HEIGHT = 1.34, 0.60
DX, DY = 1.77, 0.96


def label(value):
    if not isinstance(value, str) or not value.strip() or len(value) > 100:
        raise ValueError("图中文字须为非空字符串，最多 100 字符")
    return value.strip()


def font_for(strings, explicit=None):
    required = {ord(ch) for value in strings for ch in value if not ch.isspace()}
    if explicit:
        candidates = [str(explicit)]
    else:
        entries = font_manager.fontManager.ttflist
        names = [*FONT_NAMES, "DejaVu Sans"]
        candidates = [
            entry.fname for name in names
            for entry in sorted(entries, key=lambda item: (item.weight != 400, item.fname))
            if entry.name.casefold().startswith(name.casefold())
        ]
        if os.name == "nt":
            windir = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
            candidates.extend(str(windir / name) for name in ("simhei.ttf", "msyh.ttc", "simsun.ttc"))
        candidates.extend(sorted(font_manager.findSystemFonts()))
    for path in dict.fromkeys(candidates):
        try:
            if required.issubset(FT2Font(path).get_charmap()):
                return font_manager.FontProperties(fname=path)
        except (OSError, RuntimeError):
            continue
    raise ValueError("找不到覆盖图中文字的字体；请安装 Noto Sans CJK SC 或用 --font 指定字体文件")


class Diagram:
    def __init__(self, width, height, top=0):
        self.fig = Figure(figsize=(width, height - top), dpi=300, facecolor="white")
        FigureCanvasAgg(self.fig)
        self.ax = self.fig.add_axes((0, 0, 1, 1))
        self.ax.set(xlim=(0, width), ylim=(height, top))
        self.ax.set_axis_off()
        self.texts = []

    def text(self, x, y, value, *, size=12, room=None, ha="center"):
        artist = self.ax.text(
            x, y, label(value), ha=ha, va="center", fontsize=size,
            multialignment="center", color="black", zorder=5, usetex=False, parse_math=False,
        )
        self.texts.append((artist, room))

    def node(self, x, y, value, kind="process"):
        w, h = NODE_WIDTH, NODE_HEIGHT
        look = dict(edgecolor="black", facecolor="white", linewidth=1.0, zorder=3)
        if kind == "decision":
            shape = Polygon(
                [(x, y - h / 2), (x + w / 2, y), (x, y + h / 2), (x - w / 2, y)],
                **look,
            )
            room = (w * 0.62, h * 0.48)
        elif kind in {"start", "end"}:
            shape = FancyBboxPatch(
                (x - w / 2, y - h / 2), w, h, boxstyle="round,pad=0,rounding_size=0.20",
                **look,
            )
            room = (w - 0.27, h - 0.12)
        else:
            shape = Rectangle((x - w / 2, y - h / 2), w, h, **look)
            room = (w - 0.15, h - 0.12)
        self.ax.add_patch(shape)
        self.text(x, y, value, room=room)

    def arrow(self, points, *, both=False):
        if len(points) < 2 or any(a == b for a, b in zip(points, points[1:])):
            raise ValueError("箭头路径至少需要两个不同的相邻点")
        route = DrawingPath(points, [DrawingPath.MOVETO] + [DrawingPath.LINETO] * (len(points) - 1))
        self.ax.add_patch(FancyArrowPatch(
            path=route, arrowstyle="<|-|>" if both else "-|>",
            color="black", linewidth=1.0, mutation_scale=9, zorder=2,
        ))

    def save(self, output, explicit_font):
        family = font_for((artist.get_text() for artist, _ in self.texts), explicit_font)
        for artist, _ in self.texts:
            size = artist.get_fontsize()
            artist.set_fontproperties(family.copy())
            artist.set_fontsize(size)
        # 先实测字形尺寸，长标签应人工换行或缩短，禁止裁切。
        renderer = self.fig.canvas.get_renderer()
        for artist, room in self.texts:
            extent = artist.get_window_extent(renderer)
            if room and (extent.width > room[0] * 300 or extent.height > room[1] * 300):
                raise ValueError(f"标签放不进框：{artist.get_text()}；请缩短或使用 JSON 换行")
            bounds = self.fig.bbox
            if not (bounds.contains(extent.x0, extent.y0) and bounds.contains(extent.x1, extent.y1)):
                raise ValueError(f"标签超出图幅：{artist.get_text()}")
        with output.open("xb") as stream:
            self.fig.savefig(stream, format="png", dpi=300, facecolor="white")


def closed_loop(data):
    forward = data["forward"]
    if not isinstance(forward, list) or not 1 <= len(forward) <= 5:
        raise ValueError("forward 须是含 1 至 5 个前向模块的数组")
    inputs, compare, y, feedback_y = 0.82, 1.94, 1.6, 2.69
    centers = [3.20 + index * DX for index in range(len(forward))]
    tap = centers[-1] + 0.95
    measured_branch = "branch" in data and data.get("branch_from", "feedback") == "feedback"
    diagram = Diagram(tap + 0.80, 4.02 if measured_branch else 3.22,
                      top=1.13 if measured_branch or "branch" not in data else 0)
    diagram.node(inputs, y, data["setpoint"])
    radius = 0.15
    diagram.ax.add_patch(Circle((compare, y), radius, facecolor="white", edgecolor="black", zorder=3))
    diagram.text(compare, y, "Σ", size=9)
    diagram.text(compare - 0.24, y - 0.17, "+", size=8)
    diagram.text(compare - 0.17, y + 0.27, "−", size=8)
    half = NODE_WIDTH / 2
    diagram.arrow([(inputs + half, y), (compare - radius, y)])
    previous = compare + radius
    for x, value in zip(centers, forward):
        diagram.node(x, y, value)
        diagram.arrow([(previous, y), (x - half, y)])
        previous = x + half
    diagram.arrow([(previous, y), (tap + 0.29, y)])
    diagram.text(tap + 0.19, y - 0.23, data.get("output", "输出"), size=10)
    instrument = (compare + tap) / 2
    diagram.node(instrument, feedback_y, data["feedback"])
    diagram.arrow([(tap, y), (tap, feedback_y), (instrument + half, feedback_y)])
    diagram.arrow([(instrument - half, feedback_y), (compare, feedback_y), (compare, y + radius)])
    diagram.ax.add_patch(Circle((tap, y), 0.022, color="black", zorder=4))
    if "branch" in data:
        if measured_branch:
            # 从仪表输出分流，避免把监视支路画成直接读取物理温度。
            branch_x = (compare + instrument - half) / 2
            monitor_x, monitor_y = instrument, 3.57
            diagram.node(monitor_x, monitor_y, data["branch"])
            diagram.ax.add_patch(Circle((branch_x, feedback_y), 0.022, color="black", zorder=4))
            diagram.arrow([
                (branch_x, feedback_y), (branch_x, monitor_y), (monitor_x - half, monitor_y),
            ])
        elif data["branch_from"] == "output":
            monitor_x, monitor_y = tap - 0.20, 0.52
            diagram.node(monitor_x, monitor_y, data["branch"])
            diagram.arrow([(tap, y), (tap, monitor_y + NODE_HEIGHT / 2)])
        else:
            raise ValueError("branch_from 只接受 feedback 或 output")
    return diagram


def grid_pos(point):
    if not isinstance(point, list) or len(point) != 2 or any(
        type(value) is not int or not 0 <= value <= 6 for value in point
    ):
        raise ValueError("网格坐标使用 [列, 行]，范围均为 0 至 6")
    return 1.20 + point[0] * DX, 0.86 + point[1] * DY


def port(center, target, diamond=False):
    x, y = center
    dx, dy = target[0] - x, target[1] - y
    units = (abs(dx) * 2 / NODE_WIDTH, abs(dy) * 2 / NODE_HEIGHT)
    divisor = sum(units) if diamond else max(units)
    if not divisor:
        raise ValueError("箭头转折点不能与起止节点中心重合")
    return x + dx / divisor, y + dy / divisor


def direction(a, b):
    dx, dy = b[0] - a[0], b[1] - a[1]
    if bool(dx) == bool(dy):
        raise ValueError("连线须为水平或垂直且折点不重复；请调整 via")
    return (int(dx > 0) - int(dx < 0), int(dy > 0) - int(dy < 0))


def passes_box(a, b, center):
    x, y = center
    return (min(a[0], b[0]) <= x + NODE_WIDTH / 2 and max(a[0], b[0]) >= x - NODE_WIDTH / 2
            and min(a[1], b[1]) <= y + NODE_HEIGHT / 2 and max(a[1], b[1]) >= y - NODE_HEIGHT / 2)


def grid_diagram(data, flow):
    node_specs = data["nodes"]
    if not isinstance(node_specs, list) or not 2 <= len(node_specs) <= 25:
        raise ValueError("nodes 须为含 2 至 25 个节点的数组")
    nodes, occupied = {}, set()
    types = {"start", "end", "process", "decision"} if flow else {"process"}
    for item in node_specs:
        node_id = label(item["id"])
        point = grid_pos(item["at"])
        kind = item.get("kind", "process")
        if node_id in nodes or point in occupied or kind not in types:
            raise ValueError("节点 ID 和网格位置必须唯一，且 kind 须符合图类型")
        nodes[node_id] = (point, kind, item["label"])
        occupied.add(point)
    right, bottom = max(x for x, _ in occupied) + 1.20, max(y for _, y in occupied) + 0.67
    diagram = Diagram(right, bottom)
    for (x, y), kind, value in nodes.values():
        diagram.node(x, y, value, kind)
    for group in data.get("groups", []):
        if flow or not group["members"]:
            raise ValueError("虚线分组仅用于 architecture，且应包含节点")
        coords = [nodes[name][0] for name in group["members"]]
        left, right = min(x for x, _ in coords) - 0.82, max(x for x, _ in coords) + 0.82
        top, bottom = min(y for _, y in coords) - 0.52, max(y for _, y in coords) + 0.40
        diagram.ax.add_patch(Rectangle(
            (left, top), right - left, bottom - top, fill=False,
            edgecolor="black", linewidth=0.8, linestyle=(0, (4, 3)), zorder=1,
        ))
        diagram.text((left + right) / 2, top + 0.095, group["label"], size=8,
                     room=(right - left - 0.08, 0.19))
    decisions = {name: [] for name, (_, kind, _) in nodes.items() if kind == "decision"}
    seen_routes = set()
    edges = data["edges"]
    if not isinstance(edges, list) or not 1 <= len(edges) <= 48:
        raise ValueError("edges 须为含 1 至 48 条连线的数组")
    for edge in edges:
        source, target = edge["from"], edge["to"]
        start, start_kind, _ = nodes[source]
        end, end_kind, _ = nodes[target]
        if source == target:
            raise ValueError("同一节点的自环请用独立节点表达")
        via = [grid_pos(point) for point in edge.get("via", [])]
        if any(not (0 < x < diagram.fig.get_figwidth() and 0 < y < diagram.fig.get_figheight())
               for x, y in via):
            raise ValueError("箭头折点须位于图幅内")
        if not via and start[0] != end[0] and start[1] != end[1]:
            elbow = (end[0], start[1])
            if elbow in occupied:
                elbow = (start[0], end[1])
            if elbow in occupied:
                raise ValueError("斜向连接遇到节点，请显式给出 via 折点")
            via = [elbow]
        route = [
            port(start, via[0] if via else end, start_kind == "decision"),
            *via,
            port(end, via[-1] if via else start, end_kind == "decision"),
        ]
        segments = list(zip(route, route[1:]))
        outgoing = direction(start, via[0] if via else end)
        for a, b in segments:
            direction(a, b)
            if any(passes_box(a, b, center) for name, (center, _, _) in nodes.items()
                   if name not in {source, target}):
                raise ValueError(f"连线 {source} 至 {target} 穿过其他节点；请修改 via")
        route_key = tuple(route)
        if route_key in seen_routes or route_key[::-1] in seen_routes:
            raise ValueError("两条连线路径完全重叠；双向通信请用 bidirectional")
        seen_routes.add(route_key)
        both = edge.get("bidirectional", False)
        if type(both) is not bool or (flow and both):
            raise ValueError("bidirectional 仅用于 architecture，须为布尔值")
        diagram.arrow(route, both=both)
        if source in decisions:
            decisions[source].append((edge.get("label"), outgoing))
        if "label" in edge:
            a, b = route[0:2]
            diagram.text((a[0] + b[0]) / 2 + (0.14 if a[0] == b[0] else 0),
                         (a[1] + b[1]) / 2 - (0 if a[0] == b[0] else 0.10),
                         edge["label"], size=8)
    if any(len(values) != 2 or {name for name, _ in values} != {"Y", "N"}
           or values[0][1] == values[1][1] for values in decisions.values()):
        raise ValueError("每个判断框须有从不同方向出框的一条 Y 边和一条 N 边")
    return diagram


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="定义图形的 UTF-8 JSON")
    parser.add_argument("output", type=Path, help="新的 PNG 文件")
    parser.add_argument("--font", type=Path, help="可选字体文件，须覆盖图中所有字符")
    args = parser.parse_args()
    try:
        if args.output.suffix.lower() != ".png":
            raise ValueError("输出扩展名须为 .png")
        data = json.loads(args.input.read_text(encoding="utf-8-sig"))
        kind = data["type"]
        if kind == "closed_loop":
            diagram = closed_loop(data)
        elif kind in {"flowchart", "architecture"}:
            diagram = grid_diagram(data, flow=kind == "flowchart")
        else:
            raise ValueError("type 只接受 closed_loop、flowchart 或 architecture")
        diagram.save(args.output, args.font)
    except (KeyError, TypeError, ValueError, OSError) as exc:
        parser.exit(2, f"绘图失败：{exc}\n")
    print(f"已生成 300 DPI PNG：{args.output}")


if __name__ == "__main__":
    main()
