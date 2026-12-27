#!/usr/bin/env python3
"""海报化排字：在无字底图上排「展示体大字 + 圆形图标徽章 + 叶枝装饰 + 细线」。

普通 A+ 图只有一行标题会显得单薄。本脚本提供四类可叠加元件：
  text      展示体 / 衬线 / 无衬线文字，支持字距、投影
  badge     圆形实底徽章 + 白色线描图标（格纹 / 蝴蝶结 / 口袋 / 波浪 / 叶子 / 裤子 / 双向箭头）
  leafspray 叶枝（主枝 + 左右交替叶片），放角落做呼吸
  rule      细线 / 双线

用法：
    python poster.py spec.json

坐标全部用 0~1 比例；字号以 970 宽为基准自动缩放。
"""
from __future__ import annotations

import argparse
import json
import math
import os
import sys

from PIL import Image, ImageDraw, ImageFilter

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

NR = 3
FONT_MAP = {
    "display": [
        r"C:\Windows\Fonts\impact.ttf",
        r"C:\Windows\Fonts\bahnschrift.ttf",
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\segoeuib.ttf",
        r"C:\Windows\Fonts\msyhbd.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/Supplemental/Impact.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ],
    "display2": [
        r"C:\Windows\Fonts\bahnschrift.ttf",
        r"C:\Windows\Fonts\impact.ttf",
        r"C:\Windows\Fonts\arialbd.ttf",
        r"C:\Windows\Fonts\segoeuib.ttf",
        r"C:\Windows\Fonts\msyhbd.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ],
    "serif_bold": [
        r"C:\Windows\Fonts\georgiab.ttf",
        r"C:\Windows\Fonts\georgia.ttf",
        r"C:\Windows\Fonts\timesbd.ttf",
        r"C:\Windows\Fonts\msyhbd.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/Hiragino Sans GB.ttc",
        "/System/Library/Fonts/Supplemental/Georgia Bold.ttf",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
    ],
}


def get_font(name: str, size: int):
    from PIL import ImageFont

    sz = max(6, int(round(size)))
    for p in FONT_MAP.get(name, []):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, sz)
            except OSError:
                continue
    return load_font(name, sz)


def leaf_polygon(cx, cy, length, width, angle):
    """一片叶子：两条二次曲线围成的尖椭圆，已按 angle 旋转。"""
    pts_u, pts_l = [], []
    n = 14
    for i in range(n + 1):
        t = i / n
        x = t * length
        y = -width * math.sin(math.pi * t) * (1 - 0.25 * t)
        pts_u.append((x, y))
        pts_l.append((x, -y * 0.75))
    pts = pts_u + pts_l[::-1]
    ca, sa = math.cos(angle), math.sin(angle)
    return [(cx + x * ca - y * sa, cy + x * sa + y * ca) for x, y in pts]


def draw_leafspray(d, x, y, length, angle, color, alpha, weight=2):
    fill = color + (alpha,)
    # 主枝
    ex = x + math.cos(angle) * length
    ey = y + math.sin(angle) * length
    d.line((x, y, ex, ey), fill=fill, width=weight)
    # 交替叶片
    for i, k in enumerate((0.28, 0.44, 0.60, 0.76, 0.90)):
        px = x + math.cos(angle) * length * k
        py = y + math.sin(angle) * length * k
        side = 1 if i % 2 == 0 else -1
        ln = length * (0.30 - 0.02 * i)
        wd = ln * 0.32
        a = angle + side * math.radians(52)
        d.polygon(leaf_polygon(px, py, ln, wd, a), fill=fill)


def draw_badge(d, cx, cy, r, bg, fg, w, glyph):
    d.ellipse((cx - r, cy - r, cx + r, cy + r), fill=bg + (255,))
    k = r * 0.56  # 图标半径
    if glyph == "grid":
        step = k * 0.62
        for i in (-1, 0, 1):
            for j in (-1, 0, 1):
                x0 = cx + i * step - step * 0.30
                y0 = cy + j * step - step * 0.30
                d.rectangle((x0, y0, x0 + step * 0.60, y0 + step * 0.60), outline=fg + (255,), width=w)
    elif glyph == "bow":
        d.arc((cx - k, cy - k * 0.85, cx - k * 0.05, cy + k * 0.15), 150, 390, fill=fg + (255,), width=w)
        d.arc((cx + k * 0.05, cy - k * 0.85, cx + k, cy + k * 0.15), 150, 390, fill=fg + (255,), width=w)
        d.line((cx - k * 0.1, cy + k * 0.05, cx - k * 0.55, cy + k * 0.95), fill=fg + (255,), width=w)
        d.line((cx + k * 0.1, cy + k * 0.05, cx + k * 0.55, cy + k * 0.95), fill=fg + (255,), width=w)
    elif glyph == "pocket":
        d.line((cx - k * 0.80, cy - k * 0.62, cx + k * 0.80, cy - k * 0.62), fill=fg + (255,), width=w)
        d.line((cx - k * 0.80, cy - k * 0.62, cx - k * 0.72, cy + k * 0.70), fill=fg + (255,), width=w)
        d.line((cx + k * 0.80, cy - k * 0.62, cx + k * 0.72, cy + k * 0.70), fill=fg + (255,), width=w)
        d.arc((cx - k * 0.72, cy - k * 0.30, cx + k * 0.72, cy + k * 1.10), 0, 180, fill=fg + (255,), width=w)
    elif glyph == "wave":
        for i, yy in enumerate((-0.55, 0.0, 0.55)):
            pts = []
            for t in range(0, 21):
                tt = t / 20
                pts.append((cx - k + 2 * k * tt, cy + yy * k * 0.75 + math.sin(tt * math.pi * 2.2) * k * 0.22))
            d.line(pts, fill=fg + (255,), width=w, joint="curve")
    elif glyph == "leaf":
        d.polygon(leaf_polygon(cx - k * 0.80, cy + k * 0.80, k * 1.75, k * 0.58, math.radians(-45)),
                  fill=fg + (255,))
        d.line((cx - k * 0.60, cy + k * 0.60, cx + k * 0.62, cy - k * 0.62), fill=bg + (255,), width=max(1, w - 1))
    elif glyph == "pants":
        d.line((cx - k * 0.62, cy - k * 0.85, cx + k * 0.62, cy - k * 0.85), fill=fg + (255,), width=w)
        d.line((cx - k * 0.62, cy - k * 0.85, cx - k * 0.75, cy + k * 0.9), fill=fg + (255,), width=w)
        d.line((cx + k * 0.62, cy - k * 0.85, cx + k * 0.75, cy + k * 0.9), fill=fg + (255,), width=w)
        d.line((cx, cy - k * 0.4, cx, cy + k * 0.35), fill=fg + (255,), width=w)
    elif glyph == "stretch":
        d.line((cx - k, cy, cx + k, cy), fill=fg + (255,), width=w)
        d.line((cx - k, cy, cx - k * 0.55, cy - k * 0.42), fill=fg + (255,), width=w)
        d.line((cx - k, cy, cx - k * 0.55, cy + k * 0.42), fill=fg + (255,), width=w)
        d.line((cx + k, cy, cx + k * 0.55, cy - k * 0.42), fill=fg + (255,), width=w)
        d.line((cx + k, cy, cx + k * 0.55, cy + k * 0.42), fill=fg + (255,), width=w)


def render(spec: dict) -> None:
    W, H = spec["size"]
    with Image.open(spec["base"]) as raw:
        base = raw.convert("RGB")
    if base.size != (W, H):
        base = base.resize((W, H), Image.LANCZOS)
    canvas = base.resize((W * NR, H * NR), Image.LANCZOS)
    layer = Image.new("RGBA", (W * NR, H * NR), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    s = W / 970  # 字号缩放基准

    for it in spec.get("layers", []):
        t = it["type"]
        if t == "rule":
            x, y = it["x"] * W * NR, it["y"] * H * NR
            d.rectangle((x, y, x + it.get("w", 34) * s * NR, y + max(1, it.get("h", 1) * s * NR)),
                        fill=hex_rgb(it.get("color", "#F2E8D9")) + (255,))

        elif t == "scrim":                       # 单侧渐变压暗，给浅色照片腾出文字对比
            bx = [v * (W if i % 2 == 0 else H) * NR for i, v in enumerate(it["box"])]
            col = hex_rgb(it.get("color", "#14120F"))
            a0, a1 = it.get("alpha", [180, 0])
            horiz = it.get("dir", "right") in ("right", "left")
            n = int((bx[2] - bx[0]) if horiz else (bx[3] - bx[1]))
            for i in range(max(1, n)):
                k = i / max(1, n - 1)
                if it.get("dir", "right") == "left":
                    k = 1 - k
                a = int(a0 + (a1 - a0) * k)
                if horiz:
                    d.rectangle((bx[0] + i, bx[1], bx[0] + i + 1, bx[3]), fill=col + (a,))
                else:
                    d.rectangle((bx[0], bx[1] + i, bx[2], bx[1] + i + 1), fill=col + (a,))

        elif t == "leafspray":
            draw_leafspray(d, it["x"] * W * NR, it["y"] * H * NR,
                           it.get("len", 140) * s * NR, math.radians(it.get("angle", 20)),
                           hex_rgb(it.get("color", "#6B7A52")), it.get("alpha", 255),
                           max(1, int(it.get("weight", 2) * NR * 0.7)))

        elif t == "badge":
            cx, cy, r = it["x"] * W * NR, it["y"] * H * NR, it["r"] * s * NR
            draw_badge(d, cx, cy, r, hex_rgb(it.get("bg", "#6B7A52")), hex_rgb(it.get("fg", "#F7F0E3")),
                       max(2, int(r * 0.10)), it.get("glyph", "grid"))
            if it.get("cap"):
                f = get_font("sans_bold", int(it.get("cap_size", 8) * s * NR))
                tw = tracked_width(it["cap"], f, 0.22, int(it.get("cap_size", 8) * s * NR))
                draw_tracked(d, (cx - tw / 2, cy + r + 8 * s * NR), it["cap"], f, 0.22,
                             int(it.get("cap_size", 8) * s * NR), hex_rgb(it.get("cap_color", "#F2E8D9")) + (255,))

        elif t == "text":
            size = max(1, round(it.get("size", 40) * s * NR))
            f = get_font(it.get("font", "serif"), size)
            txt = it["text"]
            tr = float(it.get("tracking", 0.0))
            tw = tracked_width(txt, f, tr, size) / NR
            x = it["x"] * W
            if it.get("align") == "center":
                x -= tw / 2
            elif it.get("align") == "right":
                x -= tw
            xy = (round(x * NR), round(it["y"] * H * NR))
            if it.get("shadow"):
                sh = Image.new("RGBA", layer.size, (0, 0, 0, 0))
                draw_tracked(ImageDraw.Draw(sh), (xy[0] + 2 * NR, xy[1] + 3 * NR), txt, f, tr, size,
                             (0, 0, 0, int(80 * it["shadow"])))
                layer = Image.alpha_composite(layer, sh.filter(ImageFilter.GaussianBlur(size * 0.10)))
                d = ImageDraw.Draw(layer)
            draw_tracked(d, xy, txt, f, tr, size, hex_rgb(it.get("color", "#F2E8D9")) + (255,))

    out = Image.alpha_composite(canvas.convert("RGBA"), layer).convert("RGB").resize((W, H), Image.LANCZOS)
    path = spec["out"]
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    out.save(path, "JPEG", quality=94, optimize=True, progressive=True)
    print(f"{path}  {W}x{H}  {os.path.getsize(path)/1024:.0f}KB")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    args = ap.parse_args()
    with open(args.spec, encoding="utf-8-sig") as fh:
        render(json.load(fh))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())