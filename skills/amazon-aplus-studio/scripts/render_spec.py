#!/usr/bin/env python3
"""参数页（A+ 规格模块）机排：文字与数字不进模型，永远是脚本写。

用法：
    python render_spec.py spec.json                 # 输出 spec.png，默认 970×600
    python render_spec.py spec.json -o out.jpg --size 970x600 --dark

spec.json 字段：
    title      标题（必填）
    subtitle   副标（可选）
    specs      [{"label": "...", "value": "..."}]（必填，2~6 条）
    sizes      ["120", "130", ...]（可选，尺码 chip 行）
    note       页脚小字（可选）
"""
from __future__ import annotations

import argparse
import json
import os
import sys

from PIL import Image, ImageDraw, ImageFont

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

FONT_CANDIDATES = [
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
]
REG_CANDIDATES = [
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
]
SERIF_CANDIDATES = [
    r"C:\Windows\Fonts\georgia.ttf",
    r"C:\Windows\Fonts\times.ttf",
    r"C:\Windows\Fonts\msyh.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/Supplemental/Georgia.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf",
]


def font(size: int, bold: bool = True, serif: bool = False):
    sz = max(6, int(round(size)))
    pool = SERIF_CANDIDATES if serif else (FONT_CANDIDATES if bold else REG_CANDIDATES)
    for p in pool:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, sz)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=sz)
    except TypeError:
        return ImageFont.load_default()


def wrap(draw, text: str, f, max_w: int) -> list[str]:
    if "\n" in text:                                     # 手动换行优先
        out: list[str] = []
        for seg in text.split("\n"):
            out.extend(wrap(draw, seg, f, max_w))
        return out
    words, lines, cur = text.split(), [], ""
    for w in words:
        trial = f"{cur} {w}".strip()
        if draw.textlength(trial, font=f) <= max_w:
            cur = trial
            continue
        if cur:
            lines.append(cur)
            cur = ""
        if draw.textlength(w, font=f) <= max_w:
            cur = w
        else:
            # 无空格长句（如日文/中文）或超长复合词按字符断行，防止溢出
            chunk = ""
            for ch in w:
                if chunk and draw.textlength(chunk + ch, font=f) > max_w:
                    lines.append(chunk)
                    chunk = ch
                else:
                    chunk += ch
            cur = chunk
    if cur:
        lines.append(cur)
    return lines


def draw_tracked(d, xy, text: str, f, tracking: float, size: int, fill):
    x, y = xy
    for ch in text:
        d.text((x, y), ch, font=f, fill=fill)
        x += d.textlength(ch, font=f) + tracking * size


def render_editorial(spec: dict, size: tuple[int, int], out: str) -> None:
    """编辑风参数页：满版米白底、细线分栏、小字距眉标 + 衬线大标题（不要卡片投影）。"""
    W, H = size
    bg, ink, muted, hair = (244, 238, 228), (40, 35, 31), (124, 112, 96), (206, 194, 177)
    im = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(im)

    TS = float(spec.get("type_scale", 1.0))
    m = int(W * 0.064)
    y = int(H * 0.082)

    d.rectangle((m, y, m + 32, y + 1), fill=muted)          # 顶端短线
    y += 20
    draw_tracked(d, (m, y), spec["title"], font(int(W * 0.0115 * TS), True), 0.30,
                 int(W * 0.0115 * TS), muted)                      # 眉标
    y += int(W * 0.040)

    if spec.get("headline"):
        hsz = int(spec.get("headline_size") or W * 0.036 * TS)
        if spec.get("display_headline"):
            from poster import get_font as _gf

            f_head = _gf("display", hsz)
        else:
            f_head = font(hsz, False, True)
        d.text((m, y), spec["headline"], font=f_head, fill=ink)
        y += int(hsz * 1.55)

    if spec.get("sizes"):                                     # 尺码：细线方框，非圆角胶囊
        f_sz = font(int(W * 0.0145 * TS), True)
        cs = float(spec.get("chip_scale", 1.0))
        bw, bh = int(W * 0.048 * TS * cs), int(W * 0.040 * TS * cs)
        cx = m
        for s in spec["sizes"]:
            d.rectangle((cx, y, cx + bw, y + bh), outline=hair, width=1)
            tw = d.textlength(s, font=f_sz)
            d.text((cx + (bw - tw) / 2, y + bh * 0.26), s, font=f_sz, fill=ink)
            cx += bw + int(W * 0.009)
        y += bh + int(W * 0.042)

    # 规格：标签左、值右，行间一条发丝线
    specs = spec.get("specs", [])
    f_label = font(int(W * 0.0110 * TS), True)
    f_value = font(int(W * 0.0150 * TS), False)
    lab_w = int(W * spec.get("lab_w", 0.215))
    right = int(W * spec["specs_right"]) if spec.get("specs_right") else W - m
    row_h_def = max(int(H * 0.094 * TS), int(W * 0.050 * TS))
    avail = H - int(H * (0.115 if spec.get("note") else 0.055)) - y
    row_h = max(int(W * 0.038), min(row_h_def, avail // max(1, len(specs))))  # 行高自适应，永不压到页脚
    for item in specs:
        d.rectangle((m, y, right, y), fill=hair)
        ty = y + int(min(W * 0.0145, row_h * 0.20))
        if item.get("glyph"):
            from poster import draw_badge

            r = int(W * 0.0160)
            draw_badge(d, m + r + 2, ty + int(W * 0.0075), r, (74, 86, 56), (247, 240, 227), 2, item["glyph"])
            lx = m + 2 * r + int(W * 0.014)
        else:
            lx = m
        draw_tracked(d, (lx, ty), item["label"].upper(), f_label, 0.18, int(W * 0.0110 * TS), muted)
        lines = wrap(d, item["value"], f_value, right - lx - int(lab_w * TS))[:2]
        for j, line in enumerate(lines):
            d.text((lx + lab_w, ty - int(W * 0.0025) + j * int(W * 0.024 * TS)), line, font=f_value, fill=ink)
        y += row_h

    if spec.get("note"):
        f_note = font(int(W * 0.0105 * TS), False)
        d.text((m, H - int(H * 0.062)), spec["note"], font=f_note, fill=muted)

    for fg in spec.get("figures", []):                      # 产品图块：裁切 + 铺满 + 发丝边框
        with Image.open(fg["path"]) as raw_fg:
            src = raw_fg.convert("RGB")
        if fg.get("crop"):
            cx0, cy0, cx1, cy1 = fg["crop"]
            src = src.crop((int(src.width * cx0), int(src.height * cy0),
                            int(src.width * cx1), int(src.height * cy1)))
        x0, y0 = int(W * fg["box"][0]), int(H * fg["box"][1])
        x1, y1 = int(W * fg["box"][2]), int(H * fg["box"][3])
        bw, bh = max(1, x1 - x0), max(1, y1 - y0)
        k = max(bw / src.width, bh / src.height)
        src = src.resize((int(src.width * k + 0.5), int(src.height * k + 0.5)), Image.LANCZOS)
        left = (src.width - bw) // 2
        top = int((src.height - bh) * float(fg.get("focus", 0.5)))
        tile = src.crop((left, top, left + bw, top + bh))
        if fg.get("knockout"):
            from PIL import ImageChops

            mn = ImageChops.darker(ImageChops.darker(tile.getchannel("R"), tile.getchannel("G")), tile.getchannel("B"))
            mask = mn.point(lambda v: 255 if v >= 246 else (int((v - 232) / 14 * 255) if v > 232 else 0))
            tile = Image.composite(Image.new("RGB", tile.size, tuple(fg.get("knockout_color", (244, 238, 228)))), tile, mask)
        im.paste(tile, (x0, y0))
        if fg.get("border") == "left":
            d.rectangle((x0, y0, x0, y1), fill=hair)
        elif fg.get("border", True):
            d.rectangle((x0, y0, x1 - 1, y1 - 1), outline=hair, width=1)

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    im.save(out, "JPEG", quality=94, optimize=True, progressive=True)
    print(f"{out}  {W}x{H}  {os.path.getsize(out)/1024:.0f}KB")


def render(spec: dict, size: tuple[int, int], dark: bool, out: str, serif: bool = False) -> None:
    W, H = size
    if dark:
        bg, card, ink, sub, accent = (34, 31, 28), (44, 40, 36), (250, 247, 242), (198, 190, 180), (176, 141, 87)
    else:
        bg, card, ink, sub, accent = (242, 237, 228), (255, 253, 249), (46, 42, 38), (128, 118, 106), (122, 96, 56)

    im = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(im)

    margin = int(W * 0.065)
    pad = int(W * 0.045)
    card_box = (margin, int(H * 0.10), W - margin, H - int(H * 0.10))
    d.rounded_rectangle(card_box, radius=int(W * 0.018), fill=card)

    f_title = font(int(W * 0.042) if serif else int(W * 0.037), not serif, serif)
    f_sub = font(int(W * 0.019), False)
    f_label = font(int(W * 0.0135), True)
    f_value = font(int(W * 0.0175), True)
    f_note = font(int(W * 0.0135), False)

    x = card_box[0] + pad
    y = card_box[1] + pad

    # 标题 + 强调短线
    d.text((x, y), spec["title"], font=f_title, fill=ink)
    rule_y = y + int(W * (0.062 if serif else 0.052))
    d.rectangle((x, rule_y, x + int(W * (0.075 if serif else 0.062)), rule_y + 1), fill=accent)
    y += int(W * (0.086 if serif else 0.072))

    if spec.get("subtitle"):
        for line in wrap(d, spec["subtitle"], f_sub, card_box[2] - x - pad):
            d.text((x, y), line, font=f_sub, fill=sub)
            y += int(W * 0.030)
        y += int(W * 0.012)

    # 尺码 chip 行
    if spec.get("sizes"):
        cy = y
        cx = x
        chip_h = int(W * 0.040)
        for s in spec["sizes"]:
            tw = d.textlength(s, font=f_value)
            cw = int(tw + W * 0.030)
            if cx + cw > card_box[2] - pad:
                cx = x
                cy += chip_h + int(W * 0.012)
            d.rounded_rectangle((cx, cy, cx + cw, cy + chip_h), radius=int(chip_h * 0.28),
                                fill=(bg if not dark else (58, 53, 47)))
            d.text((cx + (cw - tw) / 2, cy + chip_h * 0.24), s, font=f_value, fill=ink)
            cx += cw + int(W * 0.010)
        y = cy + chip_h + int(W * 0.030)

    # 规格两列（行高随行数自适应，余量均分成行间距）
    specs = spec.get("specs", [])
    col_w = (card_box[2] - pad - x) // 2 - int(W * 0.02)
    label_h = int(W * 0.020)
    line_h = int(W * 0.0245)
    rows = [specs[i:i + 2] for i in range(0, len(specs), 2)]
    wrapped = [
        [(item, wrap(d, item["value"], f_value, col_w)[:3]) for item in row] for row in rows
    ]
    heights = [label_h + max(len(v) for _, v in row) * line_h for row in wrapped]
    limit = card_box[3] - pad - (int(W * 0.030) if spec.get("note") else 0)
    gap = int(W * 0.026)
    total = sum(heights) + gap * (len(heights) - 1)
    if limit - y > total:  # 余量把整块略往下压，避免底部空白过大
        y += int((limit - y - total) * 0.32)

    cyy = y
    for ri, row in enumerate(wrapped):
        for i, (item, lines) in enumerate(row):
            cxx = x + i * (col_w + int(W * 0.04))
            d.text((cxx, cyy), item["label"].upper(), font=f_label, fill=sub)
            for j, line in enumerate(lines):
                d.text((cxx, cyy + label_h + j * line_h), line, font=f_value, fill=ink)
        cyy += heights[ri] + gap

    if spec.get("note"):
        d.text((x, card_box[3] - pad - int(W * 0.020)), spec["note"], font=f_note, fill=sub)

    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    im.save(out, "JPEG", quality=92, optimize=True, progressive=True)
    print(f"{out}  {W}×{H}  {os.path.getsize(out)/1024:.0f}KB")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("-o", "--out")
    ap.add_argument("--size", default="970x600")
    ap.add_argument("--dark", action="store_true")
    ap.add_argument("--serif", action="store_true", help="标题改用衬线体，配编辑风")
    ap.add_argument("--editorial", action="store_true", help="编辑风满版参数页（不使用卡片）")
    args = ap.parse_args()

    with open(args.spec, encoding="utf-8-sig") as f:
        spec = json.load(f)
    w, h = (int(v) for v in args.size.lower().split("x"))
    if w <= 0 or h <= 0:
        ap.error(f"--size 宽高必须为正整数，收到：{args.size}")
    out = args.out or os.path.splitext(args.spec)[0] + ".jpg"
    if args.editorial:
        render_editorial(spec, (w, h), out)
        return 0
    render(spec, (w, h), args.dark, out, args.serif)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())