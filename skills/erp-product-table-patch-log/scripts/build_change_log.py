#!/usr/bin/env python3
"""把 changes.json 生成一张规范的「修改记录」Excel 台账。

用法:
  python3 build_change_log.py changes.json --output 修改记录.xlsx \
      --source-file product_xxx.xlsx --date 2026-11-26 [--extra-note "说明"]
"""

import argparse
import datetime as dt
import json
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

PALETTE = {"title": "3370FF", "head": "E1EAFF", "line": "B8C7D9", "blue": "FF0000FF"}
HEADS = ["序号", "源表行号", "SKU", "父SKU", "产品名称", "修改字段", "修改前内容", "修改后内容", "修改说明"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("changes", nargs="+")
    ap.add_argument("--output", required=True)
    ap.add_argument("--source-file", default="")
    ap.add_argument("--date", default=None)
    ap.add_argument("--extra-note", default="")
    ap.add_argument("--title", default=None)
    a = ap.parse_args()

    datas = []
    for x in a.changes:
        with open(x, encoding="utf-8-sig") as fh:
            datas.append(json.load(fh))
    if not datas:
        sys.exit("未提供变更 JSON 文件")
    recs = [r for d in datas for r in d.get("records", [])]
    field = datas[0].get("field", "字段")
    data = datas[0]
    date = a.date or dt.date.today().isoformat()
    blank = sum(1 for r in recs if r["before"] == "（空白）")
    other = len(recs) - blank
    parents = {r["parent_sku"] for r in recs if r["parent_sku"]} | {r["sku"] for r in recs if not r["parent_sku"]}
    kids = sum(1 for r in recs if r["parent_sku"])

    wb = openpyxl.Workbook()
    ws = wb.active
    raw_title = f"{field}修改记录"
    safe_title = re.sub(r'[\\/*?:\[\]]', "_", raw_title).strip()
    ws.title = (safe_title[:31] if safe_title else "修改记录")
    thin = Side(style="thin", color=PALETTE["line"])
    ncol = len(HEADS)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(1, 1, a.title or f"ERP 产品表｜{field}列修改记录")
    c.font = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=PALETTE["title"])
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    meta = [("修改日期", date), ("修改文件", a.source_file or data.get("file", "")),
            ("修改字段", field),
            ("修改处数", f"{len(recs)} 处（补空白 {blank} 处 + 原先有值改写 {other} 处）"),
            ("标注方式", "修改单元格字体已标为蓝色 #0000FF")]
    if a.extra_note:
        meta.append(("备注", a.extra_note))
    for k, (label, val) in enumerate(meta, start=2):
        ws.cell(k, 1, label).font = Font(name="微软雅黑", size=10, bold=True)
        ws.cell(k, 1).alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(start_row=k, start_column=2, end_row=k, end_column=ncol)
        ws.cell(k, 2, val).font = Font(name="微软雅黑", size=10)
        ws.cell(k, 2).alignment = Alignment(horizontal="left", vertical="center")

    hrow = 2 + len(meta) + 1
    for j, h in enumerate(HEADS, start=1):
        cell = ws.cell(hrow, j, h)
        cell.fill = PatternFill("solid", fgColor=PALETTE["head"])
        cell.font = Font(name="微软雅黑", size=11, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(bottom=thin)
    ws.row_dimensions[hrow].height = 26

    for n, r in enumerate(recs, start=1):
        line = hrow + n
        vals = [n, r["row"], r["sku"], r["parent_sku"], r["name"], r["field"], r["before"], r["after"], r["reason"]]
        for j, v in enumerate(vals, start=1):
            cell = ws.cell(line, j, v)
            color = PALETTE["blue"] if j in (7, 8) else None
            cell.font = Font(name="微软雅黑", size=10, color=color)
            cell.alignment = Alignment(vertical="center", wrap_text=j in (5, 9),
                                       horizontal="center" if j in (1, 2, 6) else "left")
            cell.border = Border(bottom=thin)

    srow = hrow + len(recs) + 2
    ws.cell(srow, 1, "小计").font = Font(name="微软雅黑", size=10, bold=True)
    ws.merge_cells(start_row=srow, start_column=2, end_row=srow, end_column=5)
    ws.cell(srow, 2, f"空白补填 {blank} 处，原先有值改写 {other} 处，合计 {len(recs)} 处；"
                     f"涉及 {len(parents)} 个父体、{kids} 个变体").font = Font(name="微软雅黑", size=10)

    for col, w in {"A": 6, "B": 10, "C": 17, "D": 17, "E": 34, "F": 12, "G": 46, "H": 24, "I": 60}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = f"A{hrow + 1}"
    out_dir = os.path.dirname(os.path.abspath(a.output))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(a.output)
    print(f"已生成 {a.output}，共 {len(recs)} 条记录")


if __name__ == "__main__":
    main()
