"""把 2–3 张实拍图拼成 300 DPI PNG，并生成 Word 插图清单。"""

from __future__ import annotations

import argparse
import json
import math
import re
from pathlib import Path

from PIL import Image, ImageOps

DPI = 300
MAX_PIXELS = 45_000_000


def pixels(mm):
    return round(mm / 25.4 * DPI)


def bounded_number(value, lower, upper, name):
    if type(value) not in (int, float) or not math.isfinite(value) or not lower <= value <= upper:
        raise ValueError(f"{name} 须在 {lower} 至 {upper} 之间")
    return value


def label(value, name):
    if not isinstance(value, str) or not value.strip() or any(ch in value for ch in "\r\n\t"):
        raise ValueError(f"{name} 须为非空单行文字")
    return value.strip()


def open_panel(spec, base, size):
    relative = Path(label(spec["path"], "照片路径"))
    path = (base / relative).resolve(strict=True)
    if relative.is_absolute() or not path.is_relative_to(base):
        raise ValueError("照片必须位于配置文件所在目录或子目录")
    with Image.open(path) as raw:
        if raw.width * raw.height > MAX_PIXELS:
            raise ValueError(f"{relative} 超过 4500 万像素，请先导出较小副本")
        oriented = ImageOps.exif_transpose(raw).convert("RGBA")
    fit = spec.get("fit", "crop")
    if fit == "crop":
        focus = spec.get("focus", [0.5, 0.5])
        if not isinstance(focus, list) or len(focus) != 2:
            raise ValueError("focus 需要两个 0 至 1 的数值")
        center = tuple(bounded_number(item, 0, 1, "focus") for item in focus)
        panel = ImageOps.fit(oriented, size, Image.Resampling.LANCZOS, centering=center)
    elif fit == "contain":
        if "focus" in spec:
            raise ValueError("focus 只在 fit=crop 时生效")
        panel = ImageOps.contain(oriented, size, Image.Resampling.LANCZOS)
    else:
        raise ValueError("fit 只接受 crop 或 contain")
    # 用新白底画布输出，不携带原照片 EXIF、GPS 或透明背景。
    tile = Image.new("RGB", size, "white")
    tile.paste(panel, ((size[0] - panel.width) // 2, (size[1] - panel.height) // 2), panel)
    return tile


def compose(data, base):
    photos = data["photos"]
    if not isinstance(photos, list) or len(photos) not in (2, 3):
        raise ValueError("photos 必须有 2 或 3 项，按最终从左到右排序")
    width_mm = bounded_number(data.get("width_mm", 125), 50, 155, "width_mm")
    gap = pixels(bounded_number(data.get("gap_mm", 2), 1, 5, "gap_mm"))
    margin = pixels(bounded_number(data.get("margin_mm", 1.5), 1, 5, "margin_mm"))
    ratio = bounded_number(data.get("panel_ratio", 1.35), 0.8, 2.3, "panel_ratio")
    width = pixels(width_mm)
    panel_total = width - 2 * margin - gap * (len(photos) - 1)
    if panel_total < 40 * len(photos):
        raise ValueError("版心过窄或白边过宽")
    common, extra = divmod(panel_total, len(photos))
    widths = [common + (i < extra) for i in range(len(photos))]
    height = round(common / ratio)
    canvas = Image.new("RGB", (width, height + 2 * margin), "white")
    labels = [label(entry["label"], "面板简称") for entry in photos]
    summary = label(data["caption"], "总图题")
    number = label(data["number"], "图号")
    if not re.fullmatch(r"[1-9][0-9]*(?:[.-][1-9][0-9]*)?", number):
        raise ValueError("图号应为 1、3.1 或 5-1 等形式")
    x = margin
    for spec, panel_width in zip(photos, widths):
        canvas.paste(open_panel(spec, base, (panel_width, height)), (x, margin))
        x += panel_width + gap
    if len(photos) == 2:
        detail = f"左：{labels[0]}；右：{labels[1]}"
    else:
        detail = "从左到右：" + "、".join(labels)
    return canvas, {"type": "figure", "number": number, "caption": f"{summary}（{detail}）",
                    "width_mm": width_mm, "single_line_caption": True}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="照片拼版 JSON")
    parser.add_argument("output", type=Path, help="新的 PNG；旁边同时生成 .figure.json")
    args = parser.parse_args()
    try:
        output = args.output.resolve()
        manifest = output.with_suffix(".figure.json")
        if output.suffix.lower() != ".png":
            raise ValueError("输出扩展名须为 .png")
        if output.exists() or manifest.exists():
            raise ValueError("拼图或配套清单已存在，请使用新的输出名")
        data = json.loads(args.input.read_text(encoding="utf-8-sig"))
        canvas, block = compose(data, args.input.resolve().parent)
        with output.open("xb") as stream:
            canvas.save(stream, format="PNG", dpi=(DPI, DPI), optimize=True)
        with manifest.open("x", encoding="utf-8") as stream:
            block["path"] = output.name
            json.dump(block, stream, ensure_ascii=False, indent=2)
            stream.write("\n")
    except (KeyError, TypeError, ValueError, OSError, Image.DecompressionBombError) as exc:
        parser.exit(2, f"拼图失败：{exc}\n")
    print(f"已生成 300 DPI 拼图 {output}；Word 插图清单 {manifest}")


if __name__ == "__main__":
    main()
