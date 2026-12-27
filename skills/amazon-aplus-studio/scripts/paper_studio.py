"""v6：参考 NATUST 竞品 A+ 的结构重建一套（纸面 + 巨型幽灵字 + 抠底产品 + 微观细节三列 + 色板）。

参考要点（来自 amazon.de B09PJGS4CW 的 A+）：
1. 干净的浅底 + 超大字号的浅色「幽灵词」压在大字后面
2. 产品主体从背景里脱出、浮在背景上（而非整张照片框住）
3. 标题用句子大小写粗体（不是全大写），下方一条短色线
4. 微观细节特写铺满整条，不带任何文字，说明放在照片外
5. 一条颜色展示模块
"""
from __future__ import annotations

import math
import os
import sys
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

W = 970
NR = 3
PAPER = (244, 238, 228)
INK = (40, 36, 32)
MUTED = (111, 100, 85)
OLIVE = (95, 108, 72)
BRASS = (185, 138, 85)
GHOST = (228, 217, 199)
HAIR = (206, 194, 177)

_SEMI_CANDIDATES = (
    r"C:\Windows\Fonts\bahnschrift.ttf",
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
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
)
_UI_CANDIDATES = (
    r"C:\Windows\Fonts\segoeui.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\msyh.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
)
_UIB_CANDIDATES = (
    r"C:\Windows\Fonts\seguisb.ttf",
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
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
)


def _pick_font(candidates):
    for p in candidates:
        if os.path.exists(p):
            return p
    return candidates[0]


F_SEMI = _pick_font(_SEMI_CANDIDATES)
F_UI = _pick_font(_UI_CANDIDATES)
F_UIB = _pick_font(_UIB_CANDIDATES)

ROOT = Path(os.environ.get("APLUS_PAPER_ROOT", str(Path(__file__).resolve().parent / "paper_work")))  # 素材目录用环境变量 APLUS_PAPER_ROOT 指定（原硬编码路径已移除 2026-12-24）
OUT = ROOT / "成品_v6"


def font(path, size):
    sz = max(6, int(round(size)))
    if path and os.path.exists(path):
        try:
            return ImageFont.truetype(path, sz)
        except OSError:
            pass
    for p in _UI_CANDIDATES:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, sz)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=sz)
    except TypeError:
        return ImageFont.load_default()


def tracked_w(txt, f, tr, size):
    return sum(f.getlength(ch) for ch in txt) + tr * size * max(0, len(txt) - 1)


def draw_tracked(d, xy, txt, f, tr, size, fill):
    x, y = xy
    for ch in txt:
        d.text((x, y), ch, font=f, fill=fill)
        x += f.getlength(ch) + tr * size


def text_block(canvas, x, y, lines, f, size, color, tr=0.0, lead=1.28, align="left"):
    lay = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    yy = y
    for ln in lines:
        xx = x
        if align == "right":
            xx = x - tracked_w(ln, f, tr, size)
        draw_tracked(d, (xx, yy), ln, f, tr, size, color + (255,))
        yy += size * lead
    canvas.alpha_composite(lay)
    return yy


def paper_canvas(w, h, color=PAPER):
    return Image.new("RGBA", (w * NR, h * NR), color + (255,))


def multiply_subject(base, photo, box):
    """把白底照片以「正片叠底」贴到纸面上：白背景自动变成纸色，没有硬边。"""
    x, y, w, h = box
    cand = photo.convert("RGB")
    # 裁到非白内容的外接框
    g = cand.convert("L").point(lambda v: 0 if v >= 247 else 255)
    bbox = g.getbbox() or (0, 0, cand.width, cand.height)
    cand = cand.crop(bbox)
    scale = min(w / cand.width, h / cand.height)
    nw, nh = max(1, int(cand.width * scale)), max(1, int(cand.height * scale))
    cand = cand.resize((nw, nh), Image.LANCZOS)
    px = x + (w - nw) // 2
    py = y + (h - nh) // 2
    patch = base.crop((px, py, px + nw, py + nh)).convert("RGB")
    merged = ImageChops.multiply(cand, patch)
    base.paste(merged.convert("RGBA"), (px, py))
    return (px, py, nw, nh)


def cover(im, w, h):
    r = max(w / im.width, h / im.height)
    nw, nh = int(im.width * r + 0.5), int(im.height * r + 0.5)
    im = im.resize((nw, nh), Image.LANCZOS)
    l = (nw - w) // 2
    t = (nh - h) // 2
    return im.crop((l, t, l + w, t + h))


def hairline(canvas, x0, y0, w, h, color=HAIR, alpha=255):
    lay = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    d.rectangle((x0, y0, x0 + w, y0 + h), fill=color + (alpha,))
    canvas.alpha_composite(lay)


# ---------------- 01 Header ----------------
def m01():
    w, h = 970, 600
    c = paper_canvas(w, h)
    # 幽灵词：压在标题后面，右侧被产品遮住
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    f = font(F_SEMI, 246 * NR)
    draw_tracked(d, (-36 * NR, 122 * NR), "WAFFEL", f, -0.01, 246 * NR, GHOST + (255,))
    # 右侧渐隐，让幽灵词溶进产品所在的区域，而不是露出半截笔画
    import numpy as np
    ga = np.asarray(lay)[:, :, 3].astype(np.float32)
    xs = np.arange(ga.shape[1])
    fade = np.clip((640 * NR - xs) / (150 * NR), 0, 1)
    ga = (ga * fade[None, :]).astype(np.uint8)
    lay.putalpha(Image.fromarray(ga))
    c.alpha_composite(lay)

    with Image.open(ROOT / "参考" / "02.jpg") as photo:
        # 右侧产品：正片叠底贴到纸面，白背景自动融进纸色
        multiply_subject(c, photo, (548 * NR, 24 * NR, 396 * NR, 534 * NR))

    # 左侧文字
    text_block(c, 62 * NR, 148 * NR, ["JUNGE · WAFFELSTRICK"], font(F_UIB, 12 * NR), 12 * NR, OLIVE, 0.26)
    text_block(c, 62 * NR, 188 * NR, ["Waffelstrick-Hose", "für Jungen im Alltag"], font(F_SEMI, 54 * NR),
               54 * NR, INK, 0.0, 1.14)
    hairline(c, 62 * NR, 336 * NR, 74 * NR, 5 * NR, BRASS)
    text_block(c, 62 * NR, 362 * NR, ["Weich gestrickt, lässig weit und mit Kordelzug –", "für Schule, Spielplatz und alles dazwischen."],
               font(F_UI, 15 * NR), 15 * NR, MUTED, 0.005, 1.55)
    text_block(c, 62 * NR, 436 * NR, ["WEICH   ·   KORDELZUG   ·   GRÖSSE 120–170   ·   8 FARBEN"],
               font(F_UIB, 10 * NR), 10 * NR, (126, 115, 98), 0.16)
    out = c.convert("RGB").resize((w, h), Image.LANCZOS)
    out.save(OUT / "01.jpg", "JPEG", quality=94, optimize=True, progressive=True)
    return "01"


# ---------------- 02 三细节 ----------------
def m02():
    w, h = 970, 600
    c = paper_canvas(w, h)
    text_block(c, 62 * NR, 58 * NR, ["DREI DETAILS"], font(F_UIB, 12 * NR), 12 * NR, OLIVE, 0.26)
    text_block(c, 62 * NR, 88 * NR, ["Was die Hose ausmacht."], font(F_SEMI, 40 * NR), 40 * NR, INK, 0.0, 1.2)
    hairline(c, 62 * NR, 152 * NR, 64 * NR, 4 * NR, BRASS)

    cols = [
        ("trio_1.jpg", "01", "WAFFELSTRUKTUR", ["Feine Stege, die Luft", "durchlassen und wärmen."]),
        ("trio_2.jpg", "02", "KORDELZUG", ["Gummizug mit Band –", "sitzt, ohne zu drücken."]),
        ("trio_3.jpg", "03", "GERADER SCHNITT", ["Locker bis zum Knöchel,", "nichts engt am Bein."]),
    ]
    tile = 248
    gap = (970 - 2 * 62 - 3 * tile) / 2
    for i, (fn, num, head, body) in enumerate(cols):
        x = 62 + i * (tile + gap)
        with Image.open(OUT / fn) as _raw_im:
            im = _raw_im.convert("RGB")
        c.paste(cover(im, tile * NR, (tile - 26) * NR), (int(x * NR), 200 * NR))
        text_block(c, x * NR, 452 * NR, [num], font(F_UIB, 11 * NR), 11 * NR, BRASS, 0.22)
        text_block(c, x * NR, 476 * NR, [head], font(F_UIB, 15 * NR), 15 * NR, INK, 0.10)
        text_block(c, x * NR, 506 * NR, body, font(F_UI, 13 * NR), 13 * NR, MUTED, 0.0, 1.5)
    hairline(c, 62 * NR, 560 * NR, 846 * NR, 1 * NR, HAIR)
    out = c.convert("RGB").resize((w, h), Image.LANCZOS)
    out.save(OUT / "02.jpg", "JPEG", quality=94, optimize=True, progressive=True)
    return "02"


# ---------------- 03 场景条 ----------------
def m03():
    w, h = 970, 300
    with Image.open(ROOT / "raw" / "v5" / "03.jpg") as _raw_base:
        base = _raw_base.convert("RGB")
    base = cover(base, w * NR, h * NR)
    c = base.convert("RGBA")
    # 单侧压暗
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    x1 = int(0.62 * w * NR)
    for i in range(x1):
        k = i / max(1, x1 - 1)
        a = int(168 * (1 - k) ** 1.5)
        d.rectangle((i, 0, i + 1, c.height), fill=(20, 17, 13, a))
    c.alpha_composite(lay)

    text_block(c, 62 * NR, 74 * NR, ["FÜR JEDEN TAG"], font(F_UIB, 11 * NR), 11 * NR, (238, 229, 213), 0.26)
    text_block(c, 62 * NR, 100 * NR, ["Vom Schulweg bis", "zum Spielplatz."], font(F_SEMI, 42 * NR), 42 * NR,
               (247, 242, 230), 0.0, 1.16)
    hairline(c, 62 * NR, 232 * NR, 60 * NR, 4 * NR, (200, 156, 104))
    out = c.convert("RGB").resize((w, h), Image.LANCZOS)
    out.save(OUT / "03.jpg", "JPEG", quality=93, optimize=True, progressive=True)
    return "03"


# ---------------- 04 颜色 ----------------
def m04():
    w, h = 970, 300
    c = paper_canvas(w, h)
    text_block(c, 62 * NR, 78 * NR, ["FARBEN"], font(F_UIB, 11 * NR), 11 * NR, OLIVE, 0.26)
    text_block(c, 62 * NR, 102 * NR, ["Acht Farben,", "ein Schnitt."], font(F_SEMI, 38 * NR), 38 * NR, INK, 0.0, 1.16)
    hairline(c, 62 * NR, 208 * NR, 58 * NR, 4 * NR, BRASS)
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)

    chips = [("Armeegrün", (92, 107, 76)), ("Khaki", (169, 155, 124)), ("Grau", (142, 142, 138)),
             ("Marine", (44, 53, 80)), ("Blau", (63, 99, 160)), ("Braun", (109, 76, 56)),
             ("Rot", (163, 68, 64)), ("Schwarz", (43, 43, 43))]
    cx0, cy0 = 470, 74
    dx, dy = 118, 100
    for i, (name, rgb) in enumerate(chips):
        r, cc = divmod(i, 4)
        cx = cx0 + cc * dx
        cy = cy0 + r * dy
        d.ellipse((cx * NR, cy * NR, (cx + 46) * NR, (cy + 46) * NR), fill=rgb + (255,))
        d.ellipse((cx * NR + 1, cy * NR + 1, (cx + 46) * NR - 1, (cy + 46) * NR - 1),
                  outline=(255, 255, 255, 60), width=NR)
        f2 = font(F_UI, 10 * NR)
        draw_tracked(d, ((cx) * NR, (cy + 56) * NR), name, f2, 0.02, 10 * NR, (98, 88, 75, 255))
    c.alpha_composite(lay)
    text_block(c, 62 * NR, 246 * NR, ["Alle Farben der Serie, gleicher Schnitt und gleicher Stoff."],
               font(F_UI, 12 * NR), 12 * NR, MUTED, 0.0)
    out = c.convert("RGB").resize((w, h), Image.LANCZOS)
    out.save(OUT / "04.jpg", "JPEG", quality=94, optimize=True, progressive=True)
    return "04"


# ---------------- 05 参数页 ----------------
def m05():
    w, h = 970, 600
    c = paper_canvas(w, h)
    with Image.open(ROOT / "参考" / "02.jpg") as photo:
        multiply_subject(c, photo, (596 * NR, 16 * NR, 366 * NR, 560 * NR))
    hairline(c, 576 * NR, 56 * NR, 2 * NR, 470 * NR, HAIR)

    text_block(c, 62 * NR, 56 * NR, ["MATERIAL & GRÖSSEN"], font(F_UIB, 11 * NR), 11 * NR, OLIVE, 0.26)
    text_block(c, 62 * NR, 86 * NR, ["Weich, gerade, weit."], font(F_SEMI, 38 * NR), 38 * NR, INK, 0.0, 1.2)
    hairline(c, 62 * NR, 146 * NR, 58 * NR, 4 * NR, BRASS)

    # 尺码
    lay = Image.new("RGBA", c.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    fsz = font(F_UIB, 12 * NR)
    x = 62
    for s in ("120", "130", "140", "150", "160", "170"):
        bw = 44
        d.rectangle((x * NR, 178 * NR, (x + bw) * NR, 212 * NR), outline=(196, 184, 166, 255), width=NR)
        tsz = float(fsz.getlength(s))
        d.text(((x + bw / 2) * NR - tsz / 2, 185 * NR), s, font=fsz, fill=INK + (255,))
        x += bw + 8
    c.alpha_composite(lay)

    rows = [
        ("MATERIAL", ["49 % Polyester · 48 % Viskose", "3 % Elasthan"]),
        ("PASSFORM", ["Locker, gerade, bis zum Knöchel"]),
        ("BUND", ["Gummizug mit Kordelzug"]),
        ("TASCHEN", ["Zwei seitliche Eingrifftaschen"]),
    ]
    y = 246
    for label, vals in rows:
        text_block(c, 62 * NR, (y + 2) * NR, [label], font(F_UIB, 10 * NR), 10 * NR, (140, 128, 110), 0.18)
        text_block(c, 196 * NR, y * NR, vals, font(F_UI, 15 * NR), 15 * NR, (52, 47, 42), 0.0, 1.45)
        hairline(c, 62 * NR, (y + 52) * NR, 470 * NR, 1 * NR, HAIR)
        y += 68

    text_block(c, 62 * NR, 552 * NR, ["Alle Angaben laut Hersteller. Farben können leicht abweichen."],
               font(F_UI, 10 * NR), 10 * NR, (146, 134, 116), 0.0)
    out = c.convert("RGB").resize((w, h), Image.LANCZOS)
    out.save(OUT / "05.jpg", "JPEG", quality=94, optimize=True, progressive=True)
    return "05"


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    for fn in (m01, m02, m03, m04, m05):
        print(fn(), "done")
