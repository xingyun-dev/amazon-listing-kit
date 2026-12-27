#!/usr/bin/env python3
"""把多格细节图重新拼成规整的 A+ 模块（自定边距 / 间隙 / 标题区 / 图注）。

用途：模型生成的"N 格拼图"往往格间距离不均、图注贴边、字号偏小。本脚本
从原图里裁出每一格照片（不含模型写的字），再按版式重新排布，图注用脚本
统一排字，字号 / 字距 / 基线全组一致。

用法：
    python compose_grid.py spec.json

spec.json：
{
  "source": "raw/02b.jpg",          # 多格原图
  "out": "成品_v3/02.jpg",
  "size": [970, 600],               # 输出尺寸
  "bg": "#1B1816",
  "cells": [[47,86,328,548], [344,86,625,548], [640,86,921,548]],  # 原图里每格照片的 x0,y0,x1,y1
  "margin": [30, 26, 30, 26],       # 左 上 右 下
  "gap": 12,
  "cells_y": [120, 500],            # 照片区上下边界（输出图坐标）
  "header": {"eyebrow": "WAS SIE KANN", "title": "Drei Dinge, die zählen.",
             "ink": "#F2E8D9", "muted": "#B7A78E", "rule": true},
  "captions": [{"no": "01", "label": "ELASTISCHER BUND", "note": "Weich, ohne zu drücken."}],
  "caption_mode": "under"           # under | over | none
}

caption_mode="over" 时图注压在照片左下角，并垫一层很淡的暗色渐变；
"under" 时在照片下方单独排图注（更适合浅底模块）。
"""
from __future__ import annotations

import json
import os
import sys

from PIL import Image, ImageDraw

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from render_type import draw_tracked, hex_rgb, load_font, tracked_width

NR = 3  # 超采样倍数


def cover(im: Image.Image, w: int, h: int) -> Image.Image:
    sw, sh = im.size
    k = max(w / sw, h / sh)
    nw, nh = max(w, round(sw * k)), max(h, round(sh * k))
    im = im.resize((nw, nh), Image.LANCZOS)
    x = (nw - w) // 2
    y = (nh - h) // 2
    return im.crop((x, y, x + w, y + h))


def text(draw, x, y, s, font, size, tracking, color, alpha=255):
    f = load_font(font, size)
    draw_tracked(draw, (x, y), s, f, tracking, size, color + (alpha,))


def blend(a, b, k):
    """在 RGB 画布上模拟半透明填充：a 为底色，b 为叠加色，k 为不透明度。"""
    return tuple(round(a[i] + (b[i] - a[i]) * k) for i in range(3))


def fit_size(s, font, max_w, size, tracking):
    """按可用宽度收敛字号，长单词（如 WAFFELSTRUKTUR）不会顶到格边。"""
    while size > 8 and tracked_width(s, load_font(font, size), tracking, size) > max_w:
        size -= 1
    return size


def main() -> int:
    import argparse

    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    args = ap.parse_args()
    with open(args.spec, encoding="utf-8-sig") as fh:
        sp = json.load(fh)

    W, H = sp["size"]
    with Image.open(sp["source"]) as raw:
        src = raw.convert("RGB")
    bg = hex_rgb(sp.get("bg", "#1B1816"))
    sx, sy = src.size[0] / W, src.size[1] / H  # 原图大于输出时按比例裁

    canvas = Image.new("RGB", (W * NR, H * NR), bg)
    ml, mt, mr, mb = (v * NR for v in sp.get("margin", [30, 26, 30, 26]))
    gap = sp.get("gap", 12) * NR
    n = len(sp["cells"])
    cells_y = [v * NR for v in sp["cells_y"]]
    cw = (W * NR - ml - mr - gap * (n - 1)) // n
    ch = cells_y[1] - cells_y[0]

    TS = float(sp.get("type_scale", 1.0))  # 整体字号倍率：想要更「大气」就把字一起放大
    ink = hex_rgb(sp.get("header", {}).get("ink", "#F2E8D9"))
    muted = hex_rgb(sp.get("header", {}).get("muted", "#B7A78E"))

    head = sp.get("header", {})
    if head:
        x = int(ml)
        if head.get("eyebrow"):
            text(ImageDraw.Draw(canvas), x, int(mt), head["eyebrow"], "sans_bold",
                 max(6, int(11 * TS) * NR), 0.30, muted)
        if head.get("rule"):
            y = int(mt + 26 * TS * NR)
            ImageDraw.Draw(canvas).rectangle((x, y, x + 30 * NR, y + NR), fill=muted + (255,))
        if head.get("title"):
            ty = int(mt + (46 if head.get("eyebrow") else 6) * TS * NR)
            text(ImageDraw.Draw(canvas), x, ty, head["title"], "serif", int(26 * TS) * NR, 0.0, ink)
        if head.get("kicker"):  # 右对齐小字，例如 "04" / "MATERIAL"
            f = load_font("sans_bold", 10 * NR)
            tw = tracked_width(head["kicker"], f, 0.24, 10 * NR)
            text(ImageDraw.Draw(canvas), int(W * NR - mr - tw), int(mt + 4 * NR),
                 head["kicker"], "sans_bold", 10 * NR, 0.24, muted)

    caps = sp.get("captions") or []
    mode = sp.get("caption_mode", "under")

    for i, box in enumerate(sp["cells"]):
        x0, y0, x1, y1 = box
        ins = max(0, int(sp.get("inset", 2)))  # 削掉源图每一格边缘 2px，避免带上原来的亮边 / 阴影
        cx0, cy0, cx1, cy1 = int(x0 * sx), int(y0 * sy), int(x1 * sx), int(y1 * sy)
        if cx1 - cx0 > 2 * ins and cy1 - cy0 > 2 * ins:
            cx0, cy0, cx1, cy1 = cx0 + ins, cy0 + ins, cx1 - ins, cy1 - ins
        if cx1 <= cx0 or cy1 <= cy0:
            raise ValueError(f"第 {i} 格裁剪框无效: {box}")
        crop = src.crop((cx0, cy0, cx1, cy1))
        cell = cover(crop, int(cw), int(ch))
        px = int(ml + i * (cw + gap))
        canvas.paste(cell, (px, int(cells_y[0])))

        if mode == "over" and i < len(caps):
            cap = caps[i]
            ov = Image.new("RGBA", cell.size, (0, 0, 0, 0))
            d = ImageDraw.Draw(ov)
            gh = int(ch * 0.55)
            for k in range(gh):
                a = int(200 * (k / gh) ** 1.5)
                d.rectangle((0, ch - gh + k, cw, ch - gh + k + 1), fill=(0, 0, 0, a))
            canvas.paste(Image.alpha_composite(cell.convert("RGBA"), ov).convert("RGB"), (px, int(cells_y[0])))
            dd = ImageDraw.Draw(canvas)
            py = int(cells_y[0] + ch - 56 * TS * NR)
            if cap.get("no"):
                text(dd, px + 12 * NR, py, cap["no"], "sans_bold", 9 * NR, 0.22, (235, 226, 210), 200)
            text(dd, px + 12 * NR, py + 16 * NR, cap.get("label", ""), "sans_bold",
                 fit_size(cap.get("label", ""), "sans_bold", cw - 22 * NR, int(12 * TS) * NR, 0.14), 0.14,
                 (245, 238, 226))

    if mode == "under":
        for i, cap in enumerate(caps[:n]):
            px = int(ml + i * (cw + gap))
            by = int(cells_y[1] + 14 * TS * NR)
            d = ImageDraw.Draw(canvas)
            d.rectangle((px, by, px + cw, by + NR), fill=blend(bg, ink, 0.22))
            if cap.get("no"):
                text(d, px, by + 12 * NR, cap["no"], "sans_bold", int(9 * TS) * NR, 0.22, muted)
            text(d, px + (26 if cap.get("no") else 0) * NR, by + 10 * NR, cap.get("label", ""),
                 "sans_bold", fit_size(cap.get("label", ""), "sans_bold", cw - 18 * NR, int(12 * TS) * NR, 0.14),
                 0.14, ink)
            if cap.get("note"):
                text(d, px, by + int(30 * TS) * NR, cap["note"], "serif_italic", 11 * NR, 0.01, muted)

    out = canvas.resize((W, H), Image.LANCZOS)
    path = sp["out"]
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    out.save(path, "JPEG", quality=94, optimize=True, progressive=True)
    print(f"{path}  {W}x{H}  {os.path.getsize(path)/1024:.0f}KB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())