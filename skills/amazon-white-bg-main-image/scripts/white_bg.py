# -*- coding: utf-8 -*-
"""把产品图背景处理成纯白（RGB 255,255,255），裁主体、居中、放大成电商方图。

模式
  flat  ：纯色底渲染图 / 平铺图（背景均匀浅灰或浅色）。按连通域抠背景，边缘残点一并刷白。
  photo ：真实拍摄（背景近白、带自然投影、布料有纹理）。按「距白色的距离」做软 alpha，不看连通域。
  auto  ：默认。看边框采样：近纯白或方差大 → photo，浅灰且平整 → flat。

用法
  python white_bg.py 图1.jpg [图2.jpg ...] [--out 目录] [--mode auto|flat|photo]
                        [--size 1600] [--fill 0.86] [--quality 95] [--suffix _主图白底]
不重绘、不生成新内容：只做背景替换 + 缩放 + 居中，原图案与文字逐像素保留。
"""
import argparse
import os
import sys

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageOps


def _border_stats(arr):
    h, w = arr.shape[:2]
    band = np.concatenate([arr[:8].reshape(-1, 3), arr[-8:].reshape(-1, 3),
                           arr[:, :8].reshape(-1, 3), arr[:, -8:].reshape(-1, 3)])
    lum = band.mean(axis=1)
    return float(np.median(lum)), float(lum.std())


def _flat_alpha(im):
    """连通域抠背景（浅灰/浅色均匀底）。返回 0..1 的「主体」alpha（1=主体）。"""
    img = im.copy()
    w, h = img.size
    seeds = [(0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1),
             (w // 2, 0), (w // 2, h - 1), (0, h // 2), (w - 1, h // 2)]
    for s in seeds:
        ImageDraw.floodfill(img, s, (255, 255, 255), thresh=20)

    o = np.asarray(im).astype(np.float32)
    f = np.asarray(img).astype(np.float32)
    bg = np.all(f > 254, axis=2) & ~np.all(o > 254, axis=2)

    # 轮廓外 2px 内、浅灰低饱和的残点一起判为背景（去 JPEG 毛边）
    hh, ww = bg.shape
    pad = np.zeros((hh + 4, ww + 4), bool)
    pad[2:2 + hh, 2:2 + ww] = bg
    ring = bg.copy()
    for dy in range(-2, 3):
        for dx in range(-2, 3):
            ring |= pad[2 + dy:2 + dy + hh, 2 + dx:2 + dx + ww]
    lum, sat = o.mean(axis=2), o.max(axis=2) - o.min(axis=2)
    bg = bg | (ring & (lum >= 190) & (sat <= 14))

    m = Image.fromarray((bg * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(1.0))
    return 1.0 - np.asarray(m).astype(np.float32) / 255.0


def _photo_alpha(im):
    """照片：按距白色的距离给软 alpha。返回 0..1 的「主体」alpha（1=主体）。"""
    o = np.asarray(im).astype(np.float32)
    lum, sat = o.mean(axis=2), o.max(axis=2) - o.min(axis=2)
    bg = np.maximum(np.clip((232.0 - lum) / 22.0, 0, 1),
                    np.clip((sat - 14.0) / 14.0, 0, 1))
    m = Image.fromarray((bg * 255).astype(np.uint8)).filter(ImageFilter.GaussianBlur(0.6))
    return np.asarray(m).astype(np.float32) / 255.0


def _open_rgb(src):
    with Image.open(src) as raw:
        im = ImageOps.exif_transpose(raw)
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            rgba = im.convert("RGBA")
            bg = Image.new("RGB", rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.split()[-1])
            return bg
        return im.convert("RGB")


def process(src, dst, mode="auto", canvas=1600, fill=0.86, quality=95):
    if canvas < 16:
        raise ValueError(f"canvas 太小：{canvas}")
    if not (0.1 <= fill <= 1.0):
        raise ValueError(f"fill 必须在 0.1..1.0 之间：{fill}")
    im = _open_rgb(src)
    arr = np.asarray(im)
    med, std = _border_stats(arr)

    m = mode
    if m == "auto":
        m = "photo" if (med >= 244 or std > 4.0) else "flat"
    alpha = _photo_alpha(im) if m == "photo" else _flat_alpha(im)

    a3 = alpha[..., None]
    out = arr.astype(np.float32) * a3 + 255.0 * (1 - a3)
    out = Image.fromarray(np.clip(out, 0, 255).astype(np.uint8))

    solid = alpha > 0.45
    ys, xs = np.where(solid)
    if len(xs) == 0:
        raise SystemExit(f"{src}: 没找到主体，检查图片是否整张都是背景色")
    x0, x1, y0, y1 = xs.min(), xs.max() + 1, ys.min(), ys.max() + 1
    crop = out.crop((int(x0), int(y0), int(x1), int(y1)))
    cw, ch = crop.size
    scale = (canvas * fill) / max(cw, ch)
    nw, nh = max(1, round(cw * scale)), max(1, round(ch * scale))
    crop = crop.resize((nw, nh), Image.LANCZOS)

    plate = Image.new("RGB", (canvas, canvas), (255, 255, 255))
    plate.paste(crop, ((canvas - nw) // 2, (canvas - nh) // 2))
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    plate.save(dst, "JPEG", quality=quality, subsampling=0, optimize=True)

    px = np.asarray(plate)
    border_ok = bool(px[0].min() == 255 and px[-1].min() == 255
                     and px[:, 0].min() == 255 and px[:, -1].min() == 255)
    print(f"[{m}] {dst} | 源 {im.size[0]}x{im.size[1]} | 主体 {cw}x{ch} | "
          f"输出 {canvas}x{canvas} | 占比 {max(nw, nh) / canvas:.0%} | "
          f"边框纯白 {border_ok} | 非白 {100 * (px.min(axis=2) < 250).mean():.1f}% | "
          f"底边亮度中位 {med:.0f}")
    return m, border_ok


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("srcs", nargs="+")
    ap.add_argument("--out", default=None, help="输出目录，默认与源图同目录")
    ap.add_argument("--mode", default="auto", choices=["auto", "flat", "photo"])
    ap.add_argument("--size", type=int, default=1600)
    ap.add_argument("--fill", type=float, default=0.86, help="主体占画面比例，亚马逊建议 ≥0.85")
    ap.add_argument("--quality", type=int, default=95)
    ap.add_argument("--suffix", default="_主图白底")
    a = ap.parse_args()

    bad = 0
    for s in a.srcs:
        out_dir = a.out or os.path.dirname(os.path.abspath(s))
        stem = os.path.splitext(os.path.basename(s))[0]
        dst = os.path.join(out_dir, stem + a.suffix + ".jpg")
        _, ok = process(s, dst, a.mode, a.size, a.fill, a.quality)
        bad += 0 if ok else 1
    if bad:
        print(f"有 {bad} 张边框不是纯白，需回查")
        sys.exit(1)


if __name__ == "__main__":
    main()
