#!/usr/bin/env python3
"""aplus_studio.py — 产品信息驱动的 A+ 模块渲染器（通用版）

渲染器本身不认识"裤子"或"围裙"：它只吃 campaign.json 里的模块清单
（hero / trio / banner / colors / table），每个模块都可以换文案、换底图、
换列数、换颜色数量、换表头与行。产品怎么选模块、怎么写文案、用什么场景，
由 Agent 读 profile.json 后按 references/product-playbooks.md 决定。

用法：
    python aplus_studio.py campaign.json
    python aplus_studio.py campaign.json --out "D:\\...\\成品_v14"

campaign.json 结构（新版）：
{
  "out": "...", "plates": "...", "accent": [240,160,60],
  "modules": [
    {"type": "hero",   "bg": "hero_run.jpg", "eyebrow": "...", "title": "...", "subtitle": "...", "body": ["...","..."], "meta": "..."},
    {"type": "trio",   "bg": "sport_blur.jpg", "title": "...", "title_tail": "...", "cols": [{"img": "...", "head": "...", "body": ["...","..."]}, ...]},
    {"type": "banner", "bg": "band_run2.jpg", "line1": "...", "line2": "...", "body": ["...","..."]},
    {"type": "colors", "bg": "sport_blur.jpg", "title": "...", "title_tail": "...", "subtitle": "...", "footnote": "...", "items": [{"name": "...", "file": "..."}]},
    {"type": "table",  "title": "...", "subtitle": "...", "cols": [["Etiketten-","größe"], ...], "rows": [[...]], "widths": [...], "footnote": "...",
                       "image": "hero_cut.png", "image_h": 508, "image_cx": 208, "image_feet": 566, "bg": "warm"}
  ]
}
旧版 v12/v13 的 m01..m05 结构仍可直接传入（自动转成上面的 modules）。
"""
from __future__ import annotations

import argparse
import json
import math
import os
import sys
from pathlib import Path

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

W = 970
NR = 3
INK = (22, 22, 22)
ORANGE = (240, 160, 60)

_FONT_CANDIDATES = {
    "black": [r"C:\Windows\Fonts\ariblk.ttf",
              r"C:\Windows\Fonts\impact.ttf",
              r"C:\Windows\Fonts\arialbd.ttf",
              r"C:\Windows\Fonts\segoeuib.ttf",
              r"C:\Windows\Fonts\msyhbd.ttc",
              "/System/Library/Fonts/PingFang.ttc",
              "/System/Library/Fonts/Hiragino Sans GB.ttc",
              "/System/Library/Fonts/Supplemental/Arial Black.ttf",
              "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
              "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
              "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
              "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
              "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"],
    "bold": [r"C:\Windows\Fonts\segoeuib.ttf",
             r"C:\Windows\Fonts\arialbd.ttf",
             r"C:\Windows\Fonts\msyhbd.ttc",
             "/System/Library/Fonts/PingFang.ttc",
             "/System/Library/Fonts/Hiragino Sans GB.ttc",
             "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
             "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
             "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
             "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
             "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
             "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"],
    "regular": [r"C:\Windows\Fonts\segoeui.ttf",
                r"C:\Windows\Fonts\arial.ttf",
                r"C:\Windows\Fonts\msyh.ttc",
                "/System/Library/Fonts/PingFang.ttc",
                "/System/Library/Fonts/Hiragino Sans GB.ttc",
                "/System/Library/Fonts/Supplemental/Arial.ttf",
                "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
                "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
                "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
                "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"],
    "semibold": [r"C:\Windows\Fonts\seguisb.ttf",
                 r"C:\Windows\Fonts\segoeuib.ttf",
                 r"C:\Windows\Fonts\arialbd.ttf",
                 r"C:\Windows\Fonts\msyhbd.ttc",
                 "/System/Library/Fonts/PingFang.ttc",
                 "/System/Library/Fonts/Hiragino Sans GB.ttc",
                 "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
                 "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
                 "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
                 "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
                 "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
                 "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"],
}
# 按「Windows Arial Black/Segoe UI/Arial/微软雅黑 → macOS Arial → Linux DejaVu/Liberation」自动挑本机存在的字体；
# 也可用环境变量 APLUS_FONT_BLACK / _BOLD / _REGULAR / _SEMIBOLD 指定字体文件。
FONTS = {}
for _k, _cands in _FONT_CANDIDATES.items():
    _env = os.environ.get("APLUS_FONT_" + _k.upper())
    _pick = _env if _env and Path(_env).exists() else next((p for p in _cands if Path(p).exists()), None)
    FONTS[_k] = _pick

GERMAN_NUM = {1: "Ein", 2: "Zwei", 3: "Drei", 4: "Vier", 5: "Fünf", 6: "Sechs",
              7: "Sieben", 8: "Acht", 9: "Neun", 10: "Zehn", 11: "Elf", 12: "Zwölf"}


# ---------------------------------------------------------------- primitives
def font(key: str, size: float) -> ImageFont.FreeTypeFont:
    sz = max(6, int(round(size)))
    fp = FONTS.get(key)
    if fp:
        try:
            return ImageFont.truetype(fp, sz)
        except OSError:
            pass
    for p in _FONT_CANDIDATES.get(key, _FONT_CANDIDATES["regular"]):
        if Path(p).exists():
            try:
                return ImageFont.truetype(p, sz)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=sz)
    except TypeError:
        return ImageFont.load_default()


def draw_tr(d, xy, txt, f, tr, size, fill):
    x, y = xy
    for ch in txt:
        d.text((x, y), ch, font=f, fill=fill)
        x += f.getlength(ch) + tr * size


def text_w(txt, f, tr, size):
    return f.getlength(txt) + tr * size * max(0, len(txt) - 1)


def block(canvas, x, y, lines, f, size, color, tr=0.0, lead=1.28, shadow=None):
    """多行正文；shadow=(dy, alpha, blur)。坐标/字号均为 970 空间，内部已乘 NR 的传参由调用方处理。"""
    if shadow:
        dy, sal, sbl = shadow
        sl = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
        sd = ImageDraw.Draw(sl)
        yy = y
        for ln in lines:
            draw_tr(sd, (x, yy + dy * NR), ln, f, tr, size, (22, 18, 12, sal))
            yy += size * lead
        if sbl:
            sl = sl.filter(ImageFilter.GaussianBlur(sbl * NR))
        canvas.alpha_composite(sl)
    lay = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    yy = y
    for ln in lines:
        draw_tr(d, (x, yy), ln, f, tr, size, tuple(color) + (255,))
        yy += size * lead
    canvas.alpha_composite(lay)
    return yy


def plate(path: Path, w=W, h=600, zoom=1.0, flip=False):
    if not Path(path).exists():
        raise FileNotFoundError(f"找不到底图文件：{path}")
    with Image.open(path) as raw:
        im = raw.convert("RGB")
    if flip:
        im = im.transpose(Image.FLIP_LEFT_RIGHT)
    tgt = (w * NR, h * NR)
    r = max(tgt[0] / im.width, tgt[1] / im.height)
    im = im.resize((int(im.width * r + 0.5), int(im.height * r + 0.5)), Image.LANCZOS)
    if zoom != 1.0:
        zw, zh = int(im.width / zoom), int(im.height / zoom)
        l0, t0 = (im.width - zw) // 2, (im.height - zh) // 2
        return im.crop((l0, t0, l0 + zw, t0 + zh)).resize(tgt, Image.LANCZOS).convert("RGBA")
    l, t = (im.width - tgt[0]) // 2, (im.height - tgt[1]) // 2
    return im.crop((l, t, l + tgt[0], t + tgt[1])).convert("RGBA")


def wash(c, strength=0.25):
    c.alpha_composite(Image.new("RGBA", c.size, (255, 255, 255, int(255 * strength))))


def tint(c, rgb, a):
    c.alpha_composite(Image.new("RGBA", c.size, tuple(rgb) + (int(255 * a),)))


def ramp(c, axis, a0, a1):
    pw, ph = c.size
    t = np.linspace(0, 1, pw if axis == "x" else ph).astype("float32")
    al = np.clip(((a0 + (a1 - a0) * t) * 255), 0, 255).astype("uint8")
    row = al[None, :].repeat(ph, 0) if axis == "x" else al[:, None].repeat(pw, 1)
    c.paste(Image.new("RGBA", c.size, (255, 255, 255, 255)), (0, 0), Image.fromarray(row).convert("L"))


def soft_shadow(c, cx, cy, rw, rh, alpha=80, blur=10):
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    ImageDraw.Draw(lay).ellipse((((cx - rw) * NR, (cy - rh) * NR, (cx + rw) * NR, (cy + rh) * NR)),
                                fill=(58, 52, 44, alpha))
    c.alpha_composite(lay.filter(ImageFilter.GaussianBlur(blur * NR)))


def put_product(c, cut_path: Path, h_px, feet, cx):
    if not Path(cut_path).exists():
        raise FileNotFoundError(f"找不到透明产品图：{cut_path}")
    with Image.open(cut_path) as raw:
        im = raw.convert("RGBA")
    bbox = im.getchannel("A").getbbox()
    if bbox:
        im = im.crop(bbox)
    s = (h_px * NR) / max(1, im.height)
    im = im.resize((max(1, int(im.width * s)), max(1, int(h_px * NR))), Image.LANCZOS)
    c.alpha_composite(im, (int(cx * NR - im.width / 2), int(feet * NR - im.height)))
    return im


def rounded(c, box, r, fill):
    x, y, w, h = box
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    ImageDraw.Draw(lay).rounded_rectangle((x * NR, y * NR, (x + w) * NR, (y + h) * NR), r * NR, fill=fill)
    c.alpha_composite(lay)


def cover(im, w, h):
    r = max(w / im.width, h / im.height)
    im = im.resize((int(im.width * r + 0.5), int(im.height * r + 0.5)), Image.LANCZOS)
    l, t = (im.width - w) // 2, (im.height - h) // 2
    return im.crop((l, t, l + w, t + h))


def xscrim(c, reach=600, strength=0.94, power=0.66):
    pw, ph = c.size
    t = np.arange(pw, dtype="float32") / (reach * NR)
    al = np.clip(strength * np.clip(1 - t, 0, 1) ** power, 0, 1)
    row = (al * 255).astype("uint8")[None, :].repeat(ph, 0)
    c.paste(Image.new("RGBA", c.size, (255, 255, 255, 255)), (0, 0), Image.fromarray(row).convert("L"))


def warm_bg(w=970, h=600, top=(252, 250, 244), bot=(234, 229, 217)):
    t = np.array(top, dtype=np.float32)
    b = np.array(bot, dtype=np.float32)
    g = np.linspace(0, 1, h * NR)[:, None, None]
    arr = np.repeat(np.repeat(t[None, None, :] * (1 - g) + b[None, None, :] * g, w * NR, axis=1), 1, axis=0)
    return Image.fromarray(np.clip(arr, 0, 255).astype("uint8")).convert("RGBA")


def fit_black(txt, size, maxw, tr=0.0):
    while size > 12:
        f = font("black", size * NR)
        if text_w(txt, f, tr, size * NR) <= maxw * NR:
            return f, size
        size -= 1
    return font("black", size * NR), size


def fit_font(key, txt, size, maxw, min_size=8):
    """按列宽缩字号（用于表格/窄列），返回 (font, size)。maxw 为 970 空间。"""
    while size > min_size:
        f = font(key, size * NR)
        if f.getlength(txt) <= maxw * NR:
            return f, size
        size -= 0.5
    return font(key, size * NR), size


def head_black(c, x, y, word, size, maxw, color, punct="", punct_color=None, tr=-0.02,
               shadow=(6.0, 128, 3.6), sh_col=(20, 16, 10)):
    """超粗黑体标题 + 柔和落影，返回 (实际字号, 主词宽度[970空间])。"""
    punct_color = punct_color or ORANGE
    f, size = fit_black(word + punct, size, maxw, tr)

    def _draw(d, dx, dy, col_w, col_p):
        draw_tr(d, (x * NR + dx, y * NR + dy), word, f, tr, size * NR, col_w)
        if punct:
            x2 = x * NR + dx + text_w(word, f, tr, size * NR)
            draw_tr(d, (x2, y * NR + dy), punct, f, tr, size * NR, col_p)

    if shadow:
        dy, sal, sbl = shadow
        sl = Image.new("RGBA", c.size, (0, 0, 0, 0))
        sd = ImageDraw.Draw(sl)
        _draw(sd, 0, dy * NR, tuple(sh_col) + (sal,), tuple(sh_col) + (sal,))
        if sbl:
            sl = sl.filter(ImageFilter.GaussianBlur(sbl * NR))
        c.alpha_composite(sl)
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    _draw(ImageDraw.Draw(lay), 0, 0, tuple(color) + (255,), tuple(punct_color) + (255,))
    c.alpha_composite(lay)
    return size, text_w(word, f, tr, size * NR) / NR


def save(c, out_dir: Path, name, w, h, q=95):
    c.convert("RGB").resize((w, h), Image.LANCZOS).save(
        out_dir / f"{name}.jpg", "JPEG", quality=q, optimize=True, progressive=True)
    return name


# ---------------------------------------------------------------- modules
def mod_hero(cfg, ctx, out_dir, pl, name):
    """970×600 首屏：场景底图 + 左侧白雾 + 大标题组。"""
    accent = ctx["accent"]
    c = plate(pl / cfg.get("bg", "hero_run.jpg"))
    wash(c, cfg.get("wash", 0.04))
    if cfg.get("scrim", 0.94) > 0:
        xscrim(c, reach=cfg.get("scrim_reach", 600), strength=cfg.get("scrim", 0.94), power=0.66)

    if cfg.get("eyebrow"):
        block(c, 62 * NR, 78 * NR, [cfg["eyebrow"]], font("semibold", 15 * NR), 15 * NR,
              (78, 74, 66), 0.18, shadow=(1.5, 55, 2.0))
        ty = 108
    else:
        ty = 88

    s1, _ = head_black(c, 58, ty, cfg["title"], 76, 470, (16, 16, 14), tr=-0.025)
    y2 = ty + s1 * 1.18
    if cfg.get("subtitle"):
        head_black(c, 62, y2, cfg["subtitle"], 38, 474, (26, 26, 24), tr=-0.015, shadow=(4.0, 105, 2.6))
        y3 = y2 + 66
    else:
        y3 = y2 + 28

    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    ImageDraw.Draw(lay).rectangle((62 * NR, y3 * NR, 140 * NR, (y3 + 6) * NR), fill=accent + (255,))
    c.alpha_composite(lay)
    if cfg.get("body"):
        block(c, 62 * NR, (y3 + 28) * NR, cfg["body"], font("regular", 17 * NR), 17 * NR,
              (40, 38, 34), 0.0, 1.5, shadow=(1.5, 48, 2.0))
    if cfg.get("meta"):
        block(c, 62 * NR, (y3 + 96) * NR, [cfg["meta"]], font("semibold", 13 * NR), 13 * NR,
              (74, 70, 62), 0.14, shadow=(1.2, 40, 1.5))
    return save(c, out_dir, name, W, 600)


def mod_trio(cfg, ctx, out_dir, pl, name):
    """970×600 多列卖点：2–4 列白卡 + 列标题 + 两行说明。"""
    accent = ctx["accent"]
    c = plate(pl / cfg.get("bg", "sport_blur.jpg"))
    if cfg.get("flip"):
        c = plate(pl / cfg.get("bg", "sport_blur.jpg"), flip=True)
    wash(c, cfg.get("wash", 0.20))
    tint(c, (252, 238, 216), 0.16)
    ramp(c, "y", 0.0, 0.22)

    rounded(c, (62, 56, 46, 6), 0, accent + (255,))
    sb, w_title = head_black(c, 62, 72, cfg["title"], 52, 380, INK, tr=-0.02, shadow=(4.5, 95, 3.5))
    if cfg.get("title_tail"):
        fr2 = font("bold", 36 * NR)
        tx = (62 + w_title) * NR
        sl = Image.new("RGBA", c.size, (0, 0, 0, 0))
        ImageDraw.Draw(sl).text((tx, 84 * NR), cfg["title_tail"], font=fr2, fill=(20, 16, 10, 90))
        c.alpha_composite(sl.filter(ImageFilter.GaussianBlur(3.5 * NR)))
        ImageDraw.Draw(c).text((tx, 80 * NR), cfg["title_tail"], font=fr2, fill=(40, 40, 38, 255))

    cols = cfg["cols"]
    n = len(cols)
    avail = 970 - 2 * 62
    gap = 48 if n <= 3 else 28
    tile = min(250, int((avail - gap * (n - 1)) / n)) if n > 3 else 250
    if n >= 4:
        gap = (avail - n * tile) / (n - 1)
    for i, col in enumerate(cols):
        x = 62 + i * (tile + gap)
        lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
        ImageDraw.Draw(lay).rounded_rectangle(((x - 7) * NR, (157 + 6) * NR, (x + tile + 7) * NR, (157 + tile + 13) * NR),
                                             4 * NR, fill=(50, 46, 40, 46))
        c.alpha_composite(lay.filter(ImageFilter.GaussianBlur(7 * NR)))
        rounded(c, (x - 7, 157, tile + 14, tile + 14), 4, (255, 255, 255, 252))
        with Image.open(pl / col["img"]) as _cim:
            c.paste(cover(_cim.convert("RGB"), tile * NR, tile * NR), (int(x * NR), 164 * NR))
        hy = 164 + tile + 22
        hs, bs = (23, 16) if n <= 3 else (20, 14.5)
        block(c, x * NR, hy * NR, [col["head"]], font("bold", hs * NR), hs * NR, INK, shadow=(3.0, 88, 2.2))
        if col.get("body"):
            block(c, x * NR, (hy + (38 if n <= 3 else 34)) * NR, col["body"], font("regular", bs * NR), bs * NR,
                  (42, 40, 36), 0.0, 1.45, shadow=(1.5, 42, 2.0))
    return save(c, out_dir, name, W, 600)


def mod_banner(cfg, ctx, out_dir, pl, name):
    """970×300 横幅：左侧压暗 + 两行白字大标题 + 说明。"""
    accent = ctx["accent"]
    w, h = 970, 300
    c = plate(pl / cfg.get("bg", "band_run2.jpg"), w=w, h=h)
    wash(c, cfg.get("wash", 0.06))
    hh, ww = c.size[1], c.size[0]
    al = np.clip(np.linspace(cfg.get("shade", 132), 0, ww), 0, 255).astype("uint8")[None, :].repeat(hh, 0)
    dark = Image.new("RGBA", c.size, (26, 30, 24, 255))
    dark.putalpha(Image.fromarray(al))
    c.alpha_composite(dark)

    rounded(c, (62, 64, 46, 6), 0, accent + (255,))
    s1, _ = head_black(c, 62, 82, cfg["line1"], 54, 560, (255, 255, 255), tr=-0.025,
                       shadow=(4.0, 165, 4.0), sh_col=(10, 12, 8))
    y_after = 82 + 54 * 1.17
    if cfg.get("line2"):
        s2, _ = head_black(c, 62, y_after, cfg["line2"], 54, 560, (255, 255, 255), tr=-0.025,
                           shadow=(4.0, 165, 4.0), sh_col=(10, 12, 8))
        y_after = y_after + s2 * 1.17
    if cfg.get("body"):
        block(c, 62 * NR, (y_after + 16) * NR, cfg["body"], font("regular", 15 * NR), 15 * NR,
              (245, 243, 236), 0.0, 1.45, shadow=(2.0, 140, 2.5))
    return save(c, out_dir, name, w, h)


COLOR_GRID = {
    2: (300, 186, 346, 204, 152, 186),
    3: (250, 186, 298, 204, 152, 186),
    4: (200, 186, 218, 204, 152, 186),
    5: (160, 150, 172, 168, 154, 150),
    6: (132, 132, 142, 148, 154, 132),
}


def mod_colors(cfg, ctx, out_dir, pl, name):
    """970×600 颜色/款式阵列：自动按数量拍 2–6 列，白卡 + 正片叠底 + 居中名称。"""
    accent = ctx["accent"]
    items = cfg.get("items") or cfg.get("colors") or []
    n = len(items)
    if n == 0:
        raise ValueError("colors 模块没有 items/colors")
    c = plate(pl / cfg.get("bg", "sport_blur.jpg"), flip=cfg.get("flip", True))
    wash(c, cfg.get("wash", 0.18))
    tint(c, (255, 232, 202), cfg.get("tint", 0.38))
    ramp(c, "y", 0.0, 0.14)
    rounded(c, (62, 44, 46, 6), 0, accent + (255,))

    ncol = cfg.get("cols") or (n if n <= 4 else (4 if n <= 8 else (5 if n <= 10 else 6)))
    ncol = max(2, min(6, ncol))
    cw, chh, step, rowstep, y0, _ = COLOR_GRID[ncol]
    title = cfg.get("title") or (GERMAN_NUM.get(n, str(n)) + " Farben" if n > 1 else "")
    tail = cfg.get("title_tail", "")
    tmax = 680
    head_black(c, 62, 58, title, 48, tmax, INK, punct=tail, punct_color=INK, tr=-0.02,
               shadow=(4.5, 95, 3.5))
    if cfg.get("subtitle"):
        block(c, 62 * NR, 118 * NR, [cfg["subtitle"]], font("regular", 15.5 * NR), 15.5 * NR,
              (44, 42, 38), shadow=(1.5, 45, 2.0))

    inset = 7 if ncol <= 4 else 5
    name_fs = 14 if ncol <= 4 else 12.5
    for i, it in enumerate(items):
        row, ci = divmod(i, ncol)
        x, y = 62 + ci * step, y0 + row * rowstep
        rounded(c, (x, y, cw, chh), 3, (255, 255, 255, 252))
        iw, ih = cw - 2 * inset, chh - (40 if ncol <= 4 else 32)
        inner = c.crop(((x + inset) * NR, (y + inset) * NR, (x + inset + iw) * NR, (y + inset + ih) * NR))
        with Image.open(pl / it["file"]) as _pim:
            p = _pim.convert("RGB")
        g = p.convert("L").point(lambda v: 0 if v >= 250 else 255)
        p = p.crop(g.getbbox() or (0, 0, p.width, p.height))
        sc = min(iw * NR / p.width, ih * NR / p.height)
        p = p.resize((max(1, int(p.width * sc)), max(1, int(p.height * sc))), Image.LANCZOS)
        px, py = (inner.width - p.width) // 2, (inner.height - p.height) // 2
        patch = inner.crop((px, py, px + p.width, py + p.height)).convert("RGB")
        inner.paste(ImageChops.multiply(p, patch).convert("RGBA"), (px, py))
        c.paste(inner, ((x + inset) * NR, (y + inset) * NR))
        fs, _ = fit_font("semibold", it["name"], name_fs, cw - 12, 9)
        ImageDraw.Draw(c).text(((x + cw / 2) * NR, (y + chh - (28 if ncol <= 4 else 24)) * NR),
                               it["name"], font=fs, fill=(48, 44, 38, 255), anchor="mm")
    if cfg.get("footnote"):
        block(c, 62 * NR, 576 * NR, [cfg["footnote"]], font("regular", 12.5 * NR), 12.5 * NR,
              (50, 48, 44), shadow=(1.2, 38, 1.5))
    return save(c, out_dir, name, W, 600)


def mod_table(cfg, ctx, out_dir, pl, name):
    """970×600 表格模块：可选左侧透明产品图；表头/列/行/列宽全由配置决定。
    用于 Größentabelle、Produktdetails、Spezifikationen、Lieferumfang 等。"""
    bg_image = cfg.get("bg_image")
    if bg_image:
        c = plate(pl / bg_image, flip=cfg.get("flip", False))
        wash(c, 0.18)
        tint(c, (255, 232, 202), 0.38)
        ramp(c, "y", 0.0, 0.14)
    else:
        c = warm_bg(970, 600)

    image = cfg.get("image")
    if image:
        ip = Path(image) if Path(image).is_absolute() else pl / image
        soft_shadow(c, cfg.get("image_cx", 208), cfg.get("image_feet", 566), 120, 16, 60, 10)
        put_product(c, ip, cfg.get("image_h", 508), cfg.get("image_feet", 566), cfg.get("image_cx", 208))
        x0, title_x, foot_x, tmax = 348, 348, 348, 570
    else:
        x0, title_x, foot_x, tmax = 62, 62, 62, 760

    head_black(c, title_x, 38, cfg["title"], 54, tmax, INK, tr=-0.025, shadow=(4.5, 88, 3.5))
    if cfg.get("subtitle"):
        block(c, (title_x + 2) * NR, 106 * NR, [cfg["subtitle"]], font("semibold", 14.5 * NR), 14.5 * NR,
              (80, 80, 76), shadow=(1.2, 40, 1.5))

    cols = [[x, ""] if isinstance(x, str) else (list(x) + [""])[:2] for x in cfg["cols"]]
    rows = cfg["rows"]
    nc = len(cols)
    y0, head_h = 148, 62
    if cfg.get("widths"):
        widths = list(cfg["widths"])
    else:
        total = 570 if image else 846
        wts = []
        for i in range(nc):
            cells = [cols[i][0], cols[i][1]] + [str(r[i]) for r in rows]
            wts.append(max((len(s) for s in cells), default=1) + 2.5)
        min_w = min(48, max(8, total // max(1, nc)))
        raw_w = [max(min_w, int(total * w / sum(wts))) for w in wts]
        raw_sum = sum(raw_w)
        if raw_sum > total and raw_sum > 0:
            widths = [max(1, int(w * total / raw_sum)) for w in raw_w]
        else:
            widths = raw_w
        diff = total - sum(widths)
        widths[-1] = max(1, widths[-1] + diff)
    total_w = sum(widths)
    nr = len(rows)
    row_h = min(57, (552 - (y0 + head_h)) // max(1, nr))
    big_row = row_h >= 52

    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    ImageDraw.Draw(lay).rounded_rectangle((x0 * NR, (y0 + 5) * NR, (x0 + total_w) * NR, (y0 + head_h + row_h * nr + 5) * NR),
                                          12 * NR, fill=(20, 24, 20, 40))
    c.alpha_composite(lay.filter(ImageFilter.GaussianBlur(6 * NR)))
    rounded(c, (x0, y0, total_w, head_h + row_h * nr), 12, (255, 255, 255, 255))

    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    d.rounded_rectangle((x0 * NR, y0 * NR, (x0 + total_w) * NR, (y0 + head_h + 14) * NR), 12 * NR,
                        fill=(45, 58, 44, 255))
    d.rectangle((x0 * NR, (y0 + 20) * NR, (x0 + total_w) * NR, (y0 + head_h) * NR), fill=(45, 58, 44, 255))
    c.alpha_composite(lay)

    x = x0
    for i, ((l1, l2), cwd) in enumerate(zip(cols, widths)):
        d = ImageDraw.Draw(c)
        if l2:
            f1, s1 = fit_font("semibold", l1, 15, cwd - 8, 10)
            f2, s2 = fit_font("semibold", l2, 12, cwd - 8, 9)
            d.text(((x + cwd / 2) * NR, (y0 + 21) * NR), l1, font=f1, fill=(255, 255, 255, 255), anchor="mm")
            d.text(((x + cwd / 2) * NR, (y0 + 43) * NR), l2, font=f2, fill=(220, 222, 212, 255), anchor="mm")
        else:
            f1, s1 = fit_font("semibold", l1, 15, cwd - 8, 10)
            d.text(((x + cwd / 2) * NR, (y0 + head_h / 2) * NR), l1, font=f1, fill=(255, 255, 255, 255), anchor="mm")
        x += cwd

    fs_big, fs_small = (19.5, 16.5) if big_row else (16, 14)
    for ri, row in enumerate(rows):
        yy = y0 + head_h + ri * row_h
        if ri % 2 == 1:
            lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
            ImageDraw.Draw(lay).rectangle((x0 * NR, yy * NR, (x0 + total_w) * NR, (yy + row_h) * NR),
                                          fill=(244, 245, 240, 255))
            c.alpha_composite(lay)
        d = ImageDraw.Draw(c)
        x = x0
        for j, (val, cwd) in enumerate(zip(row, widths)):
            s = str(val)
            if j == 0:
                f, _ = fit_font("semibold", s, fs_big, cwd - 8, 10)
                col = INK
            else:
                f, _ = fit_font("regular", s, fs_small, cwd - 8, 9)
                col = (34, 34, 32)
            d.text(((x + cwd / 2) * NR, (yy + row_h / 2) * NR), s, font=f, fill=col + (255,), anchor="mm")
            x += cwd
        d.line((x0 * NR, (yy + row_h) * NR, (x0 + total_w) * NR, (yy + row_h) * NR), fill=(226, 228, 222, 255), width=NR)

    if cfg.get("footnote"):
        block(c, foot_x * NR, 560 * NR, [cfg["footnote"]], font("regular", 12.5 * NR), 12.5 * NR, (86, 86, 80))
    return save(c, out_dir, name, W, 600)


MODS = {"hero": mod_hero, "trio": mod_trio, "banner": mod_banner,
        "colors": mod_colors, "table": mod_table}


def legacy_to_modules(cfg):
    """把 v12/v13 的 m01..m05 结构转成通用 modules 清单。"""
    mods = [
        {"type": "hero", **cfg["m01"], "bg": cfg.get("hero", "hero_run.jpg")},
        {"type": "trio", **cfg["m02"], "bg": cfg.get("blur", "sport_blur.jpg")},
        {"type": "banner", **cfg["m03"], "bg": cfg.get("band", "band_run2.jpg")},
        {"type": "colors", **cfg["m04"], "bg": cfg.get("blur", "sport_blur.jpg")},
        {"type": "table", **cfg["m05"], "image": cfg.get("cutout", "hero_cut.png")},
    ]
    return mods


def preview(out_dir: Path, n: int):
    names = [f"{i:02d}.jpg" for i in range(1, n + 1)]
    ims = []
    for nm in names:
        p = out_dir / nm
        if p.exists():
            with Image.open(p) as raw:
                ims.append(raw.convert("RGB"))
    if not ims:
        return (0, 0)
    gap = 20
    sheet = Image.new("RGB", (W, sum(i.height for i in ims) + gap * (len(ims) - 1)), (232, 232, 228))
    yy = 0
    for im in ims:
        sheet.paste(im, (0, yy))
        yy += im.height + gap
    sheet.save(out_dir / "_preview.jpg", "JPEG", quality=92, optimize=True, progressive=True)
    return sheet.size


_SITE_TO_LANG = {
    "DE": "de", "US": "en", "UK": "en", "GB": "en", "CA": "en", "AU": "en",
    "FR": "fr", "IT": "it", "ES": "es", "JP": "ja",
}


def _run_copy_lint(cfg, out_dir: Path):
    """渲染前扫一遍图内文案（禁用词/绝对化/促销/中文/emoji），写入 _copy_lint.txt。"""
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from lint_copy import report
        raw_lang = cfg.get("lang") or cfg.get("language")
        if raw_lang:
            eff_lang = str(raw_lang).strip().lower()
        elif cfg.get("site"):
            eff_lang = _SITE_TO_LANG.get(str(cfg["site"]).strip().upper(), "de")
        else:
            eff_lang = "de"
        text, n = report(cfg, lang=eff_lang)
        (out_dir / "_copy_lint.txt").write_text(text, encoding="utf-8")
        print(text.splitlines()[0])
        if n:
            print("  ⚠ 文案机检有命中，详见 _copy_lint.txt；不改写就交付属违规")
    except Exception as e:  # lint 异常不阻塞出图，但要出声
        print("  ! copy lint 未执行：", e)


def render(campaign_path: str | Path, out_override: str | None = None):
    cfg_path = Path(campaign_path).resolve()
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    out_raw = Path(out_override) if out_override else Path(cfg["out"])
    out_dir = out_raw if out_override or out_raw.is_absolute() else (cfg_path.parent / out_raw)
    pl_raw = Path(cfg["plates"])
    pl = pl_raw if pl_raw.is_absolute() else (cfg_path.parent / pl_raw)
    out_dir.mkdir(parents=True, exist_ok=True)
    _run_copy_lint(cfg, out_dir)
    mods = cfg.get("modules") or legacy_to_modules(cfg)
    ctx = {"accent": tuple(cfg.get("accent", ORANGE))}
    for i, m in enumerate(mods, 1):
        name = f"{i:02d}"
        MODS[m["type"]](m, ctx, out_dir, pl, name)
        print(f"{name} [{m['type']}] done")
    print(preview(out_dir, len(mods)))
    return out_dir


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("campaign")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    render(a.campaign, a.out)