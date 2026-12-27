#!/usr/bin/env python3
"""按列补值 + 蓝色字体标注 + 全表差异校验，输出变更记录 JSON。

用法:
  python3 patch_and_mark.py in.xlsx out.xlsx --column 尺寸 --value "Free Size" \
      --skus LZL261009007,LZL261008 --match prefix --mode blank \
      --changes changes.json [--sheet Sheet0] [--color FF0000FF] \
      [--reason "原尺寸为空，按统一口径补填"]

规则：
- 只改 --column 指定的那一列，其余单元格必须逐格不变，否则脚本报错不保存。
- --mode blank 只填空白；--mode all 可覆盖原值（需显式指定）。
- 值与原值相同则跳过，不产生记录。
"""

import argparse
from copy import copy
import io
import json
import os
import sys
import tempfile
import warnings
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from openpyxl.styles import Font

warnings.filterwarnings("ignore")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

SKU_CANDS = ("SKU", "sku", "Seller SKU", "MSKU", "商品编码")
PARENT_CANDS = ("父SKU", "父 SKU", "Parent SKU", "父体SKU")
NAME_CANDS = ("产品名称", "商品名称", "中文名称", "名称")


def norm(v):
    return "" if v is None else str(v).strip()


def find_col(header, cands):
    names = [norm(h) for h in header]
    for i, h in enumerate(names):
        if h in cands:
            return i
    for i, h in enumerate(names):
        for c in cands:
            if c and c.lower() in h.lower():
                return i
    return None


def _count_zip_drawings(raw_bytes):
    ns_xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    total = 0
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            for name in zf.namelist():
                if name.startswith("xl/drawings/") and name.endswith(".xml"):
                    root = ET.fromstring(zf.read(name))
                    total += len(root.findall(f"{{{ns_xdr}}}twoCellAnchor"))
                    total += len(root.findall(f"{{{ns_xdr}}}oneCellAnchor"))
    except Exception:
        return None
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("dst")
    ap.add_argument("--column", required=True)
    ap.add_argument("--value", required=True)
    ap.add_argument("--skus", default=None, help="逗号分隔的 SKU；留空表示全表")
    ap.add_argument("--match", choices=["exact", "prefix"], default="prefix")
    ap.add_argument("--mode", choices=["blank", "all"], default="blank")
    ap.add_argument("--changes", required=True)
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--color", default="FF0000FF")
    ap.add_argument("--reason", default="按统一口径补填")
    a = ap.parse_args()

    with open(a.src, "rb") as fh:
        raw = fh.read()
    if raw.startswith(b"\xd0\xcf\x11\xe0"):
        sys.exit("检测到真正的旧版二进制 .xls (OLE2)，当前环境未安装 xlrd，请先另存为 .xlsx")
    wb = openpyxl.load_workbook(io.BytesIO(raw))
    if a.sheet and a.sheet not in wb.sheetnames:
        wb.close()
        sys.exit(f"找不到工作表: {a.sheet}")
    ws = wb[a.sheet] if a.sheet else wb.worksheets[0]
    img_before = _count_zip_drawings(raw)
    if img_before is None:
        img_before = len(getattr(ws, "_images", []))
    header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    col = find_col(header, (a.column,))
    if col is None:
        sys.exit(f"找不到列: {a.column}")
    col += 1  # 转为 1-based
    sku_i = find_col(header, SKU_CANDS)
    parent_i = find_col(header, PARENT_CANDS)
    name_i = find_col(header, NAME_CANDS)
    sku_i = sku_i + 1 if sku_i is not None else None
    parent_i = parent_i + 1 if parent_i is not None else None
    name_i = name_i + 1 if name_i is not None else None
    if sku_i is None:
        sys.exit("找不到 SKU 列")

    sku_filter = None
    if a.skus:
        sku_filter = [s.strip() for s in a.skus.replace("，", ",").split(",") if s.strip()]

    before_all = [[c.value for c in row] for row in ws.iter_rows()]
    records = []
    for r in range(2, ws.max_row + 1):
        sku = norm(ws.cell(r, sku_i).value)
        if not sku:
            continue
        if sku_filter:
            hit = any(sku == s for s in sku_filter) if a.match == "exact" \
                else any(sku == s or sku.startswith(s) for s in sku_filter)
            if not hit:
                continue
        cell = ws.cell(r, col)
        old = norm(cell.value)
        if a.mode == "blank" and old != "":
            continue
        if old == a.value:
            continue
        cell.value = a.value
        f = copy(cell.font) if cell.font else Font()
        f.color = a.color
        cell.font = f
        records.append({
            "row": r,
            "sku": sku,
            "parent_sku": norm(ws.cell(r, parent_i).value) if parent_i else "",
            "name": norm(ws.cell(r, name_i).value) if name_i else "",
            "field": a.column,
            "before": old if old else "（空白）",
            "after": a.value,
            "reason": a.reason,
        })

    dst_dir = os.path.dirname(os.path.abspath(a.dst))
    if dst_dir:
        os.makedirs(dst_dir, exist_ok=True)
    ws_title = ws.title
    img_after_mem = len(getattr(ws, "_images", []))
    fd, tmp_path = tempfile.mkstemp(prefix=".patch_", suffix=".xlsx", dir=dst_dir or None)
    os.close(fd)
    try:
        wb.save(tmp_path)
        wb.close()

        # 差异校验：先写临时文件校验通过后再原子替换目标文件（真正做到「报错不保存」）
        with open(tmp_path, "rb") as fh:
            after_raw = fh.read()
        img_after = _count_zip_drawings(after_raw)
        if img_after is None:
            img_after = img_after_mem
        wb2 = openpyxl.load_workbook(io.BytesIO(after_raw), read_only=True, data_only=True)
        try:
            ws2 = wb2[ws_title]
            after_all = [[c for c in row] for row in ws2.iter_rows(values_only=True)]
        finally:
            wb2.close()
        diffs = []
        max_r = max(len(before_all), len(after_all))
        for i in range(max_r):
            x = before_all[i] if i < len(before_all) else []
            y = after_all[i] if i < len(after_all) else []
            max_c = max(len(x), len(y))
            for j in range(max_c):
                u = x[j] if j < len(x) else None
                v = y[j] if j < len(y) else None
                if norm(u) != norm(v):
                    diffs.append({"row": i + 1, "col": j + 1, "before": norm(u), "after": norm(v)})
        unexpected = [d for d in diffs if d["col"] != col]
        chg_dir = os.path.dirname(os.path.abspath(a.changes))
        if chg_dir:
            os.makedirs(chg_dir, exist_ok=True)
        with open(a.changes, "w", encoding="utf-8") as f:
            json.dump({"file": a.dst, "field": a.column, "value": a.value,
                       "changed": len(records), "images_before": img_before,
                       "images_after": img_after, "records": records, "diffs": diffs}, f,
                      ensure_ascii=False, indent=2)
        print(f"已修改 {len(records)} 个单元格；全表差异 {len(diffs)} 处，其中非目标列 {len(unexpected)} 处；图片 {img_before}->{img_after}")
        if img_before != img_after:
            sys.exit(f"图片数量发生变化（{img_before} -> {img_after}），未覆盖目标文件，请核查")
        if unexpected:
            sys.exit(f"存在目标列以外的改动，未覆盖目标文件，请检查: {unexpected[:5]}")
        os.replace(tmp_path, a.dst)
        tmp_path = None
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


if __name__ == "__main__":
    main()
