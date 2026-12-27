#!/usr/bin/env python3
"""在无字底图上排精确字距的文字层（A+ 图内排版用）。

模型写字只能"差不多对"，字距/层级/基线不可控。做法：先生成不出现任何文字的底图，
再用本脚本排字。改文案只重排，不用重生成。

用法：
    python render_type.py base.jpg layout.json -o out.jpg --size 970x600

layout.json：
{
  "layers": [
    {"type":"rule",  "x":0.07, "y":0.500, "w":46, "h":1, "color":"#7A6A55"},
    {"type":"text",  "text":"WAFFELSTRICK", "font":"sans_bold", "size":13,
     "tracking":0.34, "color":"#7A6A55", "x":0.07, "y":0.520, "align":"left"},
    {"type":"text",  "text":"Weich. Weit. Waffel.", "font":"serif", "size":58,
     "tracking":0.0, "color":"#2B2521", "x":0.07, "y":0.560}
  ]
}

坐标 x/y 都是 0~1 的比例（按底图宽高），y 指该行文字的顶边；align: left / center / right。
tracking 单位为 em（0.34 表示每个字后面加 0.34×字号 的空隙）。
可选 "shadow": 0.5 给白底上的深色字加一层极淡投影，避免糊在亮区。
"""
from __future__ import annotations

import argparse
import json
import os
import sys

from PIL import Image, ImageDraw, ImageFilter, ImageFont

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

FONTS = {
    "sans_bold": [r"C:\Windows\Fonts\seguisb.ttf", r"C:\Windows\Fonts\segoeuib.ttf",
                  r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\msyhbd.ttc",
                  "/System/Library/Fonts/PingFang.ttc",
                  "/System/Library/Fonts/Hiragino Sans GB.ttc",
                  "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
                  "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
                  "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
                  "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
                  "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                  "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"],
    "sans": [r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\arial.ttf",
             r"C:\Windows\Fonts\msyh.ttc",
             "/System/Library/Fonts/PingFang.ttc",
             "/System/Library/Fonts/Hiragino Sans GB.ttc",
             "/System/Library/Fonts/Supplemental/Arial.ttf",
             "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
             "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
             "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
             "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
             "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"],
    "serif": [r"C:\Windows\Fonts\georgia.ttf", r"C:\Windows\Fonts\times.ttf",
              r"C:\Windows\Fonts\msyh.ttc",
              "/System/Library/Fonts/PingFang.ttc",
              "/System/Library/Fonts/Hiragino Sans GB.ttc",
              "/System/Library/Fonts/Supplemental/Georgia.ttf",
              "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
              "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
              "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
              "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
              "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"],
    "serif_italic": [r"C:\Windows\Fonts\georgiai.ttf", r"C:\Windows\Fonts\timesi.ttf",
                     r"C:\Windows\Fonts\ariali.ttf",
                     "/System/Library/Fonts/Supplemental/Georgia Italic.ttf",
                     "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf",
                     "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf"],
    "display": [r"C:\Windows\Fonts\bahnschrift.ttf", r"C:\Windows\Fonts\arialbd.ttf",
                r"C:\Windows\Fonts\georgia.ttf", r"C:\Windows\Fonts\msyhbd.ttc",
                "/System/Library/Fonts/PingFang.ttc",
                "/System/Library/Fonts/Hiragino Sans GB.ttc",
                "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
                "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
                "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
                "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
                "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"],
}


def load_font(name: str, size: int):
    sz = max(6, int(round(size)))
    for p in FONTS.get(name, FONTS["sans"]):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, sz)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=sz)
    except TypeError:
        return ImageFont.load_default()


def tracked_width(text: str, f, tracking: float, size: int) -> float:
    return sum(f.getlength(ch) for ch in text) + tracking * size * max(len(text) - 1, 0)


def draw_tracked(draw, xy, text: str, f, tracking: float, size: int, fill):
    x, y = xy
    for ch in text:
        draw.text((x, y), ch, font=f, fill=fill)
        x += f.getlength(ch) + tracking * size


def hex_rgb(s: str):
    s = str(s).strip().lstrip("#")
    if len(s) == 3:
        s = "".join(ch * 2 for ch in s)
    if len(s) != 6:
        raise ValueError(f"非法颜色值: {s!r}（需为 #RGB 或 #RRGGBB）")
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def render(base: str, layout: dict, out: str, size: tuple[int, int] | None) -> None:
    with Image.open(base) as raw:
        im = raw.convert("RGB")
    if size:
        im = im.resize(size, Image.LANCZOS)
    W, H = im.size

    # 文字层 3 倍超采样后缩回，避免小字号逐字符绘制时笔画发虚、发灰
    S = 3
    layer = Image.new("RGBA", (W * S, H * S), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)

    for item in layout.get("layers", []):
        color = hex_rgb(item.get("color", "#2B2521"))
        if item.get("type") == "rule":
            x = round(item["x"] * W * S)
            y = round(item["y"] * H * S)
            d.rectangle((x, y, x + int(item.get("w", 46)) * S, y + max(1, int(item.get("h", 1)) * S)),
                        fill=color + (255,))
            continue

        size_px = item.get("size", 40) * W / 970 * S
        size_px = max(1, round(size_px))
        f = load_font(item.get("font", "serif"), size_px)
        text = item["text"]
        tr = float(item.get("tracking", 0.0))
        tw = tracked_width(text, f, tr, size_px) / S
        x = item["x"] * W
        if item.get("align") == "center":
            x -= tw / 2
        elif item.get("align") == "right":
            x -= tw
        y = item["y"] * H
        xy = (round(x * S), round(y * S))

        if item.get("shadow"):
            sh = Image.new("RGBA", (W * S, H * S), (0, 0, 0, 0))
            ds = ImageDraw.Draw(sh)
            draw_tracked(ds, (xy[0] + 2 * S, xy[1] + 3 * S), text, f, tr, size_px,
                         (0, 0, 0, int(70 * item["shadow"])))
            layer = Image.alpha_composite(layer, sh.filter(ImageFilter.GaussianBlur(size_px * 0.12)))
            d = ImageDraw.Draw(layer)

        draw_tracked(d, xy, text, f, tr, size_px, color + (255,))

    layer = layer.resize((W, H), Image.LANCZOS)
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    Image.alpha_composite(im.convert("RGBA"), layer).convert("RGB").save(
        out, "JPEG", quality=94, optimize=True, progressive=True)
    print(f"{out}  {W}x{H}  {os.path.getsize(out)/1024:.0f}KB")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("base")
    ap.add_argument("layout")
    ap.add_argument("-o", "--out")
    ap.add_argument("--size", help="WxH，等比缩放底图后排版")
    args = ap.parse_args()
    with open(args.layout, encoding="utf-8-sig") as f:
        layout = json.load(f)
    size = None
    if args.size:
        w, h = (int(v) for v in args.size.lower().split("x"))
        if w <= 0 or h <= 0:
            ap.error(f"--size 宽高必须为正整数，收到：{args.size}")
        size = (w, h)
    out = args.out or os.path.splitext(args.base)[0] + "_type.jpg"
    render(args.base, layout, out, size)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())