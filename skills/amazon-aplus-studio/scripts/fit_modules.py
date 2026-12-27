#!/usr/bin/env python3
"""把生成图裁切 / 缩放到 A+ 模块精确像素，并出机检报告与预览拼图。

用法：
    python fit_modules.py in/*.png -o 成品 --module header
    python fit_modules.py a.png b.png -o 成品 --module tile300 --max-kb 200
    python fit_modules.py hero.png -o 成品 --size 970x600 --focus 0.4

--focus 0~1 控制竖向裁切重心：0 取顶部、0.5 居中、1 取底部。
"""
from __future__ import annotations

import argparse
import glob
import json
import io
import os
import sys

from PIL import Image, ImageChops, ImageDraw, ImageFont, ImageFilter, ImageStat

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

PRESETS = {
    "header": (970, 600),
    "banner": (970, 300),
    "tile300": (300, 300),
    "tile220": (220, 220),
    "sidebar": (350, 175),
    "leftimg": (300, 400),
    "compare": (150, 300),
    "logo": (600, 180),
    "premium": (1464, 600),
    "premium_m": (600, 450),
    "story": (1464, 625),
}

MAX_BYTES = 2 * 1024 * 1024  # 平台上限


def collect(paths: list[str]) -> list[str]:
    files: list[str] = []
    for p in paths:
        if os.path.isdir(p):
            for ext in ("*.png", "*.jpg", "*.jpeg", "*.webp"):
                files.extend(sorted(glob.glob(os.path.join(p, ext))))
        else:
            files.append(p)
    return files


def to_srgb(im: Image.Image) -> Image.Image:
    orig = im
    if im.mode == "CMYK":
        im = im.convert("RGB")
    elif im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    elif im.mode != "RGB":
        im = im.convert("RGB")
    icc = im.info.get("icc_profile")
    if icc:
        try:
            from PIL import ImageCms

            src = ImageCms.ImageCmsProfile(io.BytesIO(icc))
            im = ImageCms.profileToProfile(
                im, src, ImageCms.createProfile("sRGB"), outputMode="RGB"
            )
        except Exception:
            pass
    return im.copy() if im is orig else im


def cover_crop(im: Image.Image, tw: int, th: int, focus: float) -> tuple[Image.Image, bool]:
    """等比缩放铺满目标，再按重心裁切；源图小于目标时放大。"""
    sw, sh = im.size
    scale = max(tw / sw, th / sh)
    upscaled = scale > 1
    new = (max(tw, round(sw * scale)), max(th, round(sh * scale)))
    im = im.resize(new, Image.LANCZOS)
    left = (new[0] - tw) // 2
    top = int(round((new[1] - th) * min(max(focus, 0.0), 1.0)))
    return im.crop((left, top, left + tw, top + th)), upscaled


def save_capped(im: Image.Image, path: str, max_kb: float) -> tuple[int, int]:
    limit = max_kb * 1024
    lo, hi, best = 45, 95, None
    while lo <= hi:
        q = (lo + hi) // 2
        im.save(path, "JPEG", quality=q, optimize=True, progressive=True, subsampling=1)
        size = os.path.getsize(path)
        if size <= limit:
            best = (q, size)
            lo = q + 1
        else:
            hi = q - 1
    if best is None:
        im.save(path, "JPEG", quality=45, optimize=True, progressive=True)
        best = (45, os.path.getsize(path))
    return best


def edge_energy(im: Image.Image, band: int = 4) -> float:
    """四条边缘带的高频能量（0~255 尺度）。>6 说明主体/文字顶到边，可能被切。"""
    edges = im.convert("L").filter(ImageFilter.FIND_EDGES)
    w, h = edges.size
    # FIND_EDGES 在图像最外圈会残留原像素值，先削掉 2px 再取条带
    edges = edges.crop((2, 2, w - 2, h - 2))
    w, h = edges.size
    strips = [
        edges.crop((0, 0, w, band)),
        edges.crop((0, h - band, w, h)),
        edges.crop((0, 0, band, h)),
        edges.crop((w - band, 0, w, h)),
    ]
    return max(ImageStat.Stat(s).mean[0] for s in strips)


def qa(im: Image.Image, tw: int, th: int, size_bytes: int, upscaled: bool) -> list[str]:
    notes: list[str] = []
    if im.size != (tw, th):
        notes.append(f"✘ 尺寸 {im.size[0]}×{im.size[1]} ≠ 目标 {tw}×{th}")
    if size_bytes > MAX_BYTES:
        notes.append(f"✘ 体积 {size_bytes/1024/1024:.2f}MB 超平台 2MB 上限")
    if upscaled:
        notes.append("! 源图小于目标，已放大，可能偏软")

    px = im.convert("RGB").resize((min(im.width, 400), min(im.height, 400)))
    stat = ImageStat.Stat(px)
    mean = sum(stat.mean) / 3
    r, g, b = px.split()
    darkest = ImageChops.darker(r, ImageChops.darker(g, b))
    total = px.width * px.height
    near_white = sum(darkest.histogram()[240:]) / total
    ee = edge_energy(im)

    if mean > 235:
        notes.append(f"! 平均亮度 {mean:.0f} 偏白，文字容易糊")
    elif mean < 35:
        notes.append(f"! 平均亮度 {mean:.0f} 偏暗，检查是否过曝/死黑")
    if near_white >= 0.30:
        notes.append(f"! 近白像素 {near_white:.0%}，像主图，A+ 建议换场景或暖底")
    if ee > 6:
        notes.append(f"! 边缘能量 {ee:.1f} 偏高，主体或文字顶到边框，核对切边")
    return notes or ["✔ 规格通过"]


def _load_preview_font(size: int = 16):
    for p in (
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
    ):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def preview(out_paths: list[str], titles: list[str], path: str) -> None:
    if not out_paths:
        return
    cols = min(3, len(out_paths))
    rows = (len(out_paths) + cols - 1) // cols
    cell_w, cell_h, pad, cap = 470, 300, 14, 30
    sheet = Image.new("RGB", (cols * (cell_w + pad) + pad, rows * (cell_h + cap + pad) + pad), (28, 28, 30))
    draw = ImageDraw.Draw(sheet)
    font = _load_preview_font(16)
    for i, (p, t) in enumerate(zip(out_paths, titles)):
        with Image.open(p) as raw:
            orig_size = raw.size
            im = raw.convert("RGB")
        im.thumbnail((cell_w, cell_h), Image.LANCZOS)
        x = pad + (i % cols) * (cell_w + pad) + (cell_w - im.width) // 2
        y = pad + (i // cols) * (cell_h + cap + pad)
        sheet.paste(im, (x, y))
        draw.text((pad + (i % cols) * (cell_w + pad), y + im.height + 6),
                  f"{t}   {orig_size[0]}x{orig_size[1]}", font=font, fill=(225, 225, 225))
    sheet.save(path, "JPEG", quality=88)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("inputs", nargs="+")
    ap.add_argument("-o", "--outdir", default="aplus_out")
    ap.add_argument("--module", choices=sorted(PRESETS), default="header")
    ap.add_argument("--size", help="自定义 WxH，优先于 --module")
    ap.add_argument("--max-kb", type=float, default=500, help="单图体积上限，默认 500KB")
    ap.add_argument("--focus", type=float, default=0.5, help="竖向裁切重心 0~1")
    ap.add_argument("--preview", action="store_true", help="另出一张全组预览拼图")
    args = ap.parse_args()

    tw, th = PRESETS[args.module]
    if args.size:
        tw, th = (int(v) for v in args.size.lower().split("x"))
        if tw <= 0 or th <= 0:
            ap.error(f"--size 宽高必须为正整数，收到：{args.size}")

    files = collect(args.inputs)
    if not files:
        print("没有找到输入图片", file=sys.stderr)
        return 1
    os.makedirs(args.outdir, exist_ok=True)

    outs, titles, report = [], [], []
    for src in files:
        stem = os.path.splitext(os.path.basename(src))[0]
        with Image.open(src) as raw:
            im = to_srgb(raw)
        fitted, upscaled = cover_crop(im, tw, th, args.focus)
        dst = os.path.join(args.outdir, f"{stem}.jpg")
        q, size = save_capped(fitted, dst, args.max_kb)
        notes = qa(fitted, tw, th, size, upscaled)
        outs.append(dst)
        titles.append(stem)
        report.append(f"[{stem}] {tw}×{th}  {size/1024:.0f}KB  q={q}")
        report.extend("      " + n for n in notes)

    report_path = os.path.join(args.outdir, "qa_report.txt")
    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(report) + "\n")

    print("\n".join(report))
    print(f"\n共 {len(outs)} 张 → {os.path.abspath(args.outdir)}")
    if args.preview:
        pv = os.path.join(args.outdir, "_preview.jpg")
        preview(outs, titles, pv)
        print(f"预览：{pv}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())