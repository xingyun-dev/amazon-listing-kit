#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Finalize an AI-generated A+ image: remove the WorkBuddy watermark, crop to
the exact Amazon module size, and export an upload-ready JPG.

Usage:
  python finalize.py raw.png --module header --out out/01_header_970x600.jpg
  python finalize.py raw.png --module tile300 --out out/02_tile_300.jpg
  python finalize.py raw.png --module header --watermark none --out out/x.jpg
  python finalize.py raw.png --size 1464x600 --out out/premium.jpg

Why this exists (measured on WorkBuddy built-in image tool, 2026-12-15):
  1. The built-in image tool stamps "AI生成 WORKBUDDY" into the bottom-right
     corner. Amazon forbids watermarks -> it MUST be removed before upload.
  2. A 3:2 (1536x1024) generation cropped to 970x600 loses ~74 px of height.
     Cropping from the BOTTOM cuts shoes / product base, and a threshold-mask
     inpaint smears the floor texture. So: repair the watermark FIRST by
     seamless-cloning a clean patch from the left, then crop the excess height
     from the TOP (keep the bottom edge), then resize.
"""
import argparse
import os
import sys

import numpy as np
from PIL import Image

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

MODULES = {
    "header": (970, 600), "overlay": (970, 300), "logo": (600, 180),
    "tile300": (300, 300), "tile220": (220, 220), "sidebar-main": (300, 400),
    "sidebar": (350, 175), "comparison": (150, 300), "brand-story": (1464, 625),
    "premium": (1464, 600), "premium-mobile": (600, 450),
}

# WorkBuddy watermark zone, as fractions of the generated image (measured at
# 1536x1024: bbox x1396-1536, y956-1024, flush with the bottom-right corner).
WM_W_FRAC, WM_H_FRAC = 0.100, 0.075
WM_MIN_W, WM_MIN_H = 140, 70


def _pick_source(arr, x0, y0, x1, y1, bw, bh, gap=4, band=6):
    """Candidate patches (left / above / diagonal) are scored by how well the
    pixels around the patch match the pixels around the watermark box; the
    best match wins (e.g. if the left neighbour is fabric and the box sits on
    pavement, 'above' is chosen instead of cloning fabric onto the floor)."""
    h, w = arr.shape[:2]
    cands = [("left", x0 - bw - gap, y0), ("above", x0, y0 - bh - gap)]
    best = None
    for name, sx0, sy0 in cands:
        if sx0 < 0 or sy0 < 0 or sx0 + bw > w or sy0 + bh > h:
            continue
        scores = []
        if y0 - band >= 0 and sy0 - band >= 0:  # strip above box vs above patch
            a = arr[y0 - band:y0, x0:x1].astype(np.int16)
            b = arr[sy0 - band:sy0, sx0:sx0 + bw].astype(np.int16)
            scores.append(float(np.abs(a - b).mean()))
        if x0 - band >= 0 and sx0 - band >= 0:  # strip left of box vs left of patch
            a = arr[y0:y1, x0 - band:x0].astype(np.int16)
            b = arr[sy0:sy0 + bh, sx0 - band:sx0].astype(np.int16)
            scores.append(float(np.abs(a - b).mean()))
        if not scores:
            continue
        sc = sum(scores) / len(scores)
        if best is None or sc < best[0]:
            best = (sc, name, sx0, sy0)
    if best is None:
        raise ValueError("no valid source patch for watermark repair; pass --watermark-box")
    return best


def repair_watermark(arr, box=None, direction="auto"):
    """Seamless-clone a clean patch over the watermark zone. Returns the
    repaired RGB array. `direction`: auto | left | above | diag."""
    h, w = arr.shape[:2]
    if box:
        x0, y0, x1, y1 = box
    else:
        bw = max(WM_MIN_W, int(round(w * WM_W_FRAC)))
        bh = max(WM_MIN_H, int(round(h * WM_H_FRAC)))
        x1, y1, x0, y0 = w, h, w - bw, h - bh
    bw, bh = x1 - x0, y1 - y0
    gap = 4
    if direction == "auto":
        _, name, sx0, sy0 = _pick_source(arr, x0, y0, x1, y1, bw, bh)
    else:
        name = direction
        sx0 = x0 - bw - gap if direction in ("left", "diag") else x0
        sy0 = y0 - bh - gap if direction in ("above", "diag") else y0
    if sx0 < 0 or sy0 < 0:
        raise ValueError("source patch for watermark repair out of range; pass --watermark-box")
    src = arr[sy0:sy0 + bh, sx0:sx0 + bw].copy()
    mask = np.full((bh, bw), 255, np.uint8)
    center = (x0 + bw // 2, y0 + bh // 2)
    try:
        import cv2
        bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
        src_bgr = cv2.cvtColor(src, cv2.COLOR_RGB2BGR)
        out = cv2.seamlessClone(src_bgr, bgr, mask, center, cv2.NORMAL_CLONE)
        out = cv2.cvtColor(out, cv2.COLOR_BGR2RGB)
    except Exception:
        # Fallback without OpenCV: feathered paste (ramp on the edges that are
        # not flush with the image border).
        out = arr.copy()
        a = np.ones((bh, bw), np.float32)
        ramp = 10
        for i in range(min(ramp, bh)):
            a[i, :] *= i / ramp
        for j in range(min(ramp, bw)):
            a[:, j] *= j / ramp
        a = a[..., None]
        out[y0:y1, x0:x1] = (src * a + arr[y0:y1, x0:x1] * (1 - a)).astype(np.uint8)
    print(f"[watermark] repaired box x{x0}-{x1}, y{y0}-{y1} (source {name} x{sx0},y{sy0})")
    return out


def crop_to_ratio(img, target_w, target_h, anchor="bottom"):
    """Crop excess to match target ratio. When the source is wider than the
    target, excess height is removed from the TOP by default (anchor=bottom)
    so the bottom of the product (shoes, base) is preserved."""
    w, h = img.size
    tr = target_w / target_h
    sr = w / h
    if abs(sr - tr) / tr < 0.005:
        return img
    if sr > tr:  # source wider -> reduce width, centre crop
        cw = int(round(h * tr))
        x0 = (w - cw) // 2
        return img.crop((x0, 0, x0 + cw, h))
    # source narrower (e.g. 3:2 -> 970x600) -> reduce height
    ch = int(round(w / tr))
    if anchor == "top":
        y0 = 0
    elif anchor == "center":
        y0 = (h - ch) // 2
    else:  # bottom: keep the bottom edge so shoes / product base survive
        y0 = h - ch
    return img.crop((0, y0, w, y0 + ch))


def main():
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("image")
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--module", choices=MODULES)
    g.add_argument("--size", help="WxH")
    ap.add_argument("--out", help="output jpg (default <image>-<W>x<H>.jpg)")
    ap.add_argument("--watermark", choices=["workbuddy", "none"], default="none",
                    help="none = skip (default, API route without platform watermark); "
                         "workbuddy = remove the built-in tool's bottom-right stamp")
    ap.add_argument("--watermark-box", help="override zone x0,y0,x1,y1 in source pixels")
    ap.add_argument("--wm-dir", choices=["auto", "left", "above", "diag"], default="auto",
                    help="where the repair patch comes from (default auto: best matching neighbour)")
    ap.add_argument("--anchor", choices=["bottom", "center", "top"], default="bottom",
                    help="where to keep the image when cropping height (default bottom)")
    ap.add_argument("--quality", type=int, default=92)
    a = ap.parse_args()

    tw, th = MODULES[a.module] if a.module else (int(v) for v in a.size.lower().split("x"))
    if tw <= 0 or th <= 0:
        ap.error(f"--size 宽高必须为正整数，收到：{a.size}")
    with Image.open(a.image) as raw:
        img = raw.convert("RGB")
    if a.watermark == "workbuddy":
        box = tuple(int(v) for v in a.watermark_box.split(",")) if a.watermark_box else None
        arr = repair_watermark(np.array(img), box, a.wm_dir)
        img = Image.fromarray(arr)
    img = crop_to_ratio(img, tw, th, a.anchor)
    img = img.resize((tw, th), Image.LANCZOS)
    out = a.out or f"{os.path.splitext(a.image)[0]}-{tw}x{th}.jpg"
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    img.save(out, quality=a.quality, optimize=True)
    kb = os.path.getsize(out) / 1024
    flag = "OK" if kb < 2048 else "OVER 2MB!"
    print(f"{out}  {tw}x{th}  {kb:.0f} KB  [{flag}]  (A+ limit 2 MB)")
    if kb >= 2048:
        sys.exit(2)


if __name__ == "__main__":
    main()
