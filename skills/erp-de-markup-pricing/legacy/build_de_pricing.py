#!/usr/bin/env python3
"""从「亚马逊建议价」里提取德国报价，按 markup + 尾数定价算出展示售价。

定价模型（用户口径）：
    售价(含运费) = 整数部分(DE价 / 成本占比(或汇率) × 利润档位) + 尾数
    最终展示售价 = 售价(含运费) − 运费

输出 4 列，插在「亚马逊建议价」右侧：
    DE:20%利润价格 | 售价(含运费) | 运费 | 最终展示售价

必须同时做好的保真动作（openpyxl 不会自动做）：
    1) 列宽不会随插入右移 —— 清空 DimensionHolder 后按 "+n" 重建
    2) 图片锚点不会随插入右移 —— TwoCellAnchor 的 _from.col 与 .to.col 都要移
    3) 行高、字体、红字/蓝字/黄底等标注保持不变

用法：
    python3 build_de_pricing.py --input a.xlsx --output b.xlsx \
        --ratio 0.25 --multiplier 0.19 --tail 0.98 --freight 0
    # 运费按 SKU：--freight-table 运费.xlsx（表头含 SKU、运费）
"""
import argparse
import math
import re
import sys
from copy import copy

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension, DimensionHolder

DEFAULT_RE = r"DE:20%利润价格：([\d.]+) EUR"
HEADS = ("DE:20%利润价格", "售价(含运费)", "运费", "最终展示售价")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--ratio", type=float, help="成本占比或汇率（除数），必填")
    ap.add_argument("--multiplier", type=float, help="利润档位或定价系数（乘数），必填")
    ap.add_argument("--tail", type=float, help="尾数，如 0.99/0.9/0.95，必填")
    ap.add_argument("--freight", type=float, default=None, help="统一运费")
    ap.add_argument("--freight-table", default=None, help="按 SKU 的运费表（xlsx，表头 SKU/运费）")
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--price-col", default="亚马逊建议价")
    ap.add_argument("--regex", default=DEFAULT_RE)
    a = ap.parse_args()

    if a.ratio is None or a.multiplier is None or a.tail is None:
        sys.exit("缺少定价参数：必须先向用户确认 成本占比(或汇率)、利润档位(或系数)、尾数、运费 四项。")
    if a.freight is None and not a.freight_table:
        sys.exit("缺少运费：需要统一运费 --freight，或按 SKU 的 --freight-table。")

    # 运费表
    fmap = {}
    if a.freight_table:
        fw = openpyxl.load_workbook(a.freight_table, data_only=True)
        fs = fw.active
        fh = [str(c.value).strip() if c.value else "" for c in fs[1]]
        ski = next((i for i, h in enumerate(fh) if h.upper() == "SKU"), None)
        fri = next((i for i, h in enumerate(fh) if "运费" in h or "freight" in h.lower()), None)
        if ski is None or fri is None:
            sys.exit("运费表需含 SKU 与 运费 两列表头")
        for r in range(2, fs.max_row + 1):
            sku = fs.cell(r, ski + 1).value
            if sku:
                fmap[str(sku).strip()] = float(fs.cell(r, fri + 1).value or 0)

    wb = openpyxl.load_workbook(a.input)
    ws = wb[a.sheet] if a.sheet else ws_default(wb)
    hdr = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    names = [str(h).strip() if h else "" for h in hdr]
    if a.price_col not in names:
        sys.exit(f"找不到价格列：{a.price_col}")
    if any(h in names for h in HEADS):
        sys.exit("表里已存在定价列，避免重复插入（请从原始表重跑）")
    pi = names.index(a.price_col) + 1

    dims = [(column_index_from_string(k), d.width, d.hidden, d.bestFit, d.customWidth)
            for k, d in ws.column_dimensions.items() if d.width or d.hidden]
    heights = {k: v.height for k, v in ws.row_dimensions.items() if v.height}
    anchors = [(i.anchor._from.col, i.anchor._from.colOff, i.anchor.to.col, i.anchor.to.colOff)
               for i in ws._images]
    n_col, n_row = ws.max_column, ws.max_row

    ins = pi + 1
    ws.insert_cols(ins, 4)

    # 1) 重建列宽
    ws.column_dimensions = DimensionHolder(worksheet=ws)
    for idx, w, h, bf, cw in dims:
        i2 = idx + 4 if idx >= ins else idx
        l = get_column_letter(i2)
        ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, hidden=h, bestFit=bf, customWidth=cw)
    for k, w in enumerate((22, 16, 10, 16), start=ins):
        l = get_column_letter(k)
        ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, customWidth=True)

    # 2) 图片锚点 + 行高
    for img in ws._images:
        an = img.anchor
        if an._from.col >= ins - 1:
            an._from.col += 4
        if getattr(an, "to", None) is not None and an.to.col >= ins - 1:
            an.to.col += 4
    for k, h in heights.items():
        ws.row_dimensions[k].height = h

    # 3) 表头
    ref = ws.cell(1, pi)
    for k, name in enumerate(HEADS):
        c = ws.cell(1, ins + k, name)
        c.font, c.fill, c.border, c.alignment = copy(ref.font), copy(ref.fill), copy(ref.border), copy(ref.alignment)

    # 4) 计算
    missing, unmatched, rows = [], [], []
    pat = re.compile(a.regex)
    for r in range(2, n_row + 1):
        sku = ws.cell(r, 1).value
        if sku is None or str(sku).strip() == "":
            continue
        sku = str(sku).strip()
        m = pat.search(str(ws.cell(r, pi).value or ""))
        if not m:
            missing.append(sku)
            continue
        de = float(m.group(1))
        freight = fmap.get(sku, a.freight)
        if fmap and sku not in fmap and a.freight is None:
            unmatched.append(sku)
            continue
        raw = de / a.ratio * a.multiplier
        base = math.floor(raw) if raw >= 0 else math.ceil(raw)
        sale = round(base + a.tail, 2)
        final = round(sale - freight, 2)
        for k, v in enumerate((de, sale, freight, final)):
            cell = ws.cell(r, ins + k, v)
            rf = ws.cell(r, pi)
            cell.font, cell.border, cell.alignment = copy(rf.font), copy(rf.border), copy(rf.alignment)
            cell.number_format = "0.00"
        rows.append((sku, de, round(raw, 4), base, sale, final))

    wb.save(a.output)

    # 5) 自检
    src = openpyxl.load_workbook(a.input)[ws.title]
    new = openpyxl.load_workbook(a.output)[ws.title]
    val_diff = style_diff = 0
    for r in range(1, src.max_row + 1):
        for c in range(1, src.max_column + 1):
            nc = c + 4 if c >= ins else c
            if (src.cell(r, c).value or "") != (new.cell(r, nc).value or ""):
                val_diff += 1
            if _sig(src.cell(r, c)) != _sig(new.cell(r, nc)):
                style_diff += 1
    new_anchors = [(i.anchor._from.col, i.anchor._from.colOff, i.anchor.to.col, i.anchor.to.colOff)
                   for i in new._images]
    anchor_ok = len(new_anchors) == len(anchors) and all(
        (x[0] + 4 if x[0] >= ins - 1 else x[0]) == y[0] and x[1] == y[1]
        and (x[2] + 4 if x[2] >= ins - 1 else x[2]) == y[2] and x[3] == y[3]
        for x, y in zip(anchors, new_anchors))

    print(f"已生成 {a.output}")
    print(f"  定价: DE价/{a.ratio}×{a.multiplier} → 取整 → +{a.tail} → 减运费")
    print(f"  计算行数 {len(rows)}；缺 DE 价 {len(missing)}；运费未匹配 {len(unmatched)}")
    if missing:
        print(f"  缺 DE 价 SKU: {missing}")
    if unmatched:
        print(f"  运费未匹配 SKU: {unmatched}")
    for x in rows[:3]:
        print(f"  {x[0]} | DE {x[1]} → {x[2]} → 取整 {x[3]} | 售价 {x[4]} | 最终 {x[5]}")
    print(f"  内容差异(应0) {val_diff}；样式差异(应0) {style_diff}；图片 {len(new_anchors)} 张锚点{'通过' if anchor_ok else '异常'}")
    if val_diff or style_diff or not anchor_ok or missing or unmatched:
        sys.exit("自检未通过或有未处理项，请先向用户确认，勿直接交付")


def ws_default(wb):
    for ws in wb.worksheets:
        return ws
    sys.exit("工作簿为空")


def _sig(c):
    f, fl, b, al = c.font, c.fill, c.border, c.alignment
    fc = fl.fgColor.value if fl.fgColor.type == "rgb" else (fl.fgColor.type, fl.fgColor.theme, fl.fgColor.tint)
    return (f.name, f.sz, f.bold, f.color.rgb if f.color and f.color.type == "rgb" else None,
            fl.patternType, str(fc), c.number_format, b.left.style, b.top.style)


if __name__ == "__main__":
    main()
