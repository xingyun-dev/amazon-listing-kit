#!/usr/bin/env python3
"""在 ERP 产品表里生成「自定义SKU前缀 / 自定义SKU / 自定义父SKU」三列。

规则：
    自定义SKU前缀 = 用户给的前缀（整列常量）
    自定义SKU     = 前缀 + 前缀字母小写(如 shop) + SKU 去掉开头品牌字母
    自定义父SKU   = 前缀 + 前缀字母小写(如 shop) + 父SKU 去掉开头品牌字母（父体行只写前缀）
    SKU 列有底色的行，自定义SKU 单元格复制同样底色
    注：本脚本已停用；口径与 erp-columns-builder/scripts/build_erp_columns.py 保持一致

位置：插在「父SKU」右侧（C/D/E 三列），其余列整体右移。

必须同时做好的保真动作（openpyxl 不会自动做）：
    1) 列宽不会随插入右移 —— 需清空并重建 column_dimensions，否则右移的列沿用旧字母宽度
    2) 图片锚点不会随插入右移 —— TwoCellAnchor 要同时移 _from.col 和 .to.col，否则图片被拉宽压到新列
    3) 行高、字体、边框、批注色（红字/蓝字）、数据验证需保持不变

用法：
    python3 build_custom_sku_columns.py --input a.xlsx --output b.xlsx --prefix SHOP260101
    python3 build_custom_sku_columns.py --input a.xlsx --output b.xlsx --prefix SHOP260101 --sheet Sheet0
"""
import argparse
import sys
from copy import copy

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension, DimensionHolder

SKU_CANDS = ("SKU", "sku", "Seller SKU", "MSKU", "商品编码")
PARENT_CANDS = ("父SKU", "父 SKU", "Parent SKU", "父体SKU")
NEW_HEADS = ("自定义SKU前缀", "自定义SKU", "自定义父SKU")


def find_col(header, cands):
    names = [("" if v is None else str(v).strip()) for v in header]
    for i, h in enumerate(names):
        if h in cands:
            return i
    for i, h in enumerate(names):
        for c in cands:
            if c.lower() in h.lower():
                return i
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--prefix", default=None, help="必填。缺失时脚本提示先去问用户")
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--sku-col", default=None, help="默认按表头匹配 SKU")
    ap.add_argument("--parent-col", default=None, help="默认按表头匹配 父SKU")
    ap.add_argument("--widths", default="15,30,30", help="新增三列列宽")
    a = ap.parse_args()

    if not a.prefix:
        sys.exit("缺少 --prefix：必须先向用户确认自定义 SKU 前缀，不要沿用样例里的值。")
    prefix = a.prefix.strip()
    if not prefix:
        sys.exit("--prefix 不能为空")

    wb = openpyxl.load_workbook(a.input)
    ws = wb[a.sheet] if a.sheet else wb.worksheets[0]
    header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    if a.sku_col:
        sku_i = column_index_from_string(a.sku_col)
    else:
        idx = find_col(header, SKU_CANDS)
        if idx is None:
            sys.exit("找不到 SKU 列，请用 --sku-col 指定")
        sku_i = idx + 1
    if a.parent_col:
        par_i = column_index_from_string(a.parent_col)
    else:
        idx = find_col(header, PARENT_CANDS)
        if idx is None:
            sys.exit("找不到 父SKU 列，请用 --parent-col 指定")
        par_i = idx + 1

    dup = [h for h in header if h and str(h).strip() in NEW_HEADS]
    if dup:
        sys.exit(f"表里已存在这些列，避免重复插入：{dup}")

    # 记录：列宽 / 行高 / 图片锚点 / 内容与样式快照
    dims = []
    for letter, d in ws.column_dimensions.items():
        if d.width or d.hidden:
            dims.append((column_index_from_string(letter), d.width, d.hidden, d.bestFit, d.customWidth))
    heights = {k: v.height for k, v in ws.row_dimensions.items() if v.height}
    img_anchors = [(i.anchor._from.col, i.anchor._from.colOff, i.anchor.to.col, i.anchor.to.colOff)
                   for i in ws._images]
    n_cols, n_rows = ws.max_column, ws.max_row

    ins = par_i + 1  # 插到父SKU 列后面
    ws.insert_cols(ins, 3)

    # 1) 重建列宽（不重建会留下旧字母的宽度，右移后的列宽度全错）
    ws.column_dimensions = DimensionHolder(worksheet=ws)
    for idx, w, h, bf, cw in dims:
        i2 = idx + 3 if idx >= ins else idx
        letter = get_column_letter(i2)
        ws.column_dimensions[letter] = ColumnDimension(
            ws, index=letter, width=w, hidden=h, bestFit=bf, customWidth=cw)
    for k, w in enumerate([float(x) for x in a.widths.split(",")], start=ins):
        letter = get_column_letter(k)
        ws.column_dimensions[letter] = ColumnDimension(ws, index=letter, width=w, customWidth=True)

    # 2) 图片锚点整体右移（TwoCellAnchor 起止两端都要移）
    for img in ws._images:
        an = img.anchor
        if an._from.col >= ins - 1:
            an._from.col += 3
        if getattr(an, "to", None) is not None and an.to.col >= ins - 1:
            an.to.col += 3
    for k, h in heights.items():
        ws.row_dimensions[k].height = h

    # 3) 写三列
    ref_col = par_i  # 用相邻列样式作参照
    for k, name in enumerate(NEW_HEADS):
        cell = ws.cell(1, ins + k, name)
        ref = ws.cell(1, ref_col)
        cell.font, cell.fill = copy(ref.font), copy(ref.fill)
        cell.border, cell.alignment = copy(ref.border), copy(ref.alignment)

    marked = 0
    for r in range(2, n_rows + 1):
        sku = ws.cell(r, sku_i).value
        if sku is None or str(sku).strip() == "":
            continue
        sku = str(sku).strip()
        par = str(ws.cell(r, par_i).value or "").strip()
        letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
        low = prefix[:len(prefix) - len(prefix.lstrip(letters))].lower()
        vals = [prefix, prefix + low + str(sku).lstrip(letters),
                prefix + low + str(par).lstrip(letters) if par else prefix]
        for k, v in enumerate(vals):
            cell = ws.cell(r, ins + k, v)
            ref = ws.cell(r, ref_col)
            cell.font, cell.border = copy(ref.font), copy(ref.border)
            cell.alignment = copy(ref.alignment)
        src = ws.cell(r, sku_i)
        if src.fill.patternType:  # SKU 有底色 → 自定义SKU 同底色
            ws.cell(r, ins + 1).fill = copy(src.fill)
            marked += 1

    wb.save(a.output)

    # 4) 自检：内容右移后逐格一致、样式一致、图片锚点整体+3、无旧列宽残留
    src = openpyxl.load_workbook(a.input)[ws.title]
    new = openpyxl.load_workbook(a.output)[ws.title]
    val_diff = style_diff = 0
    for r in range(1, src.max_row + 1):
        for c in range(1, src.max_column + 1):
            nc = c + 3 if c >= ins else c
            if (src.cell(r, c).value or "") != (new.cell(r, nc).value or ""):
                val_diff += 1
            if _sig(src.cell(r, c)) != _sig(new.cell(r, nc)):
                style_diff += 1
    new_anchors = [(i.anchor._from.col, i.anchor._from.colOff, i.anchor.to.col, i.anchor.to.colOff)
                   for i in new._images]
    anchor_ok = len(new_anchors) == len(img_anchors) and all(
        x[0] + 3 == y[0] and x[1] == y[1] and x[2] + 3 == y[2] and x[3] == y[3]
        for x, y in zip(img_anchors, new_anchors))
    print(f"已生成 {a.output}")
    print(f"  列数 {src.max_column} → {new.max_column}；新列从第 {ins} 列起 3 列")
    print(f"  内容差异(应为0): {val_diff}；样式差异(应为0): {style_diff}")
    print(f"  图片 {len(img_anchors)} 张，锚点校验: {'通过' if anchor_ok else '异常'}")
    print(f"  复制底色行数: {marked}（原始 SKU 列有底色行）")
    print(f"  行高保持: {'是' if {k: v.height for k, v in new.row_dimensions.items() if v.height} == heights else '否'}")
    if val_diff or style_diff or not anchor_ok:
        sys.exit("自检未通过，请勿交付")


def _sig(c):
    f, fl, b, al = c.font, c.fill, c.border, c.alignment
    fc = fl.fgColor.value if fl.fgColor.type == "rgb" else (fl.fgColor.type, fl.fgColor.theme, fl.fgColor.tint)
    return (f.name, f.sz, f.bold, f.italic, f.underline,
            f.color.rgb if f.color and f.color.type == "rgb" else None,
            fl.patternType, str(fc), c.number_format, al.horizontal, al.vertical, al.wrap_text,
            b.left.style, b.right.style, b.top.style, b.bottom.style)


if __name__ == "__main__":
    main()
