#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成「文件名修改对照表.xlsx」：原文件名 ↔ 现文件名 ↔ 所属合并表 ↔ 存放位置。

用法（推荐，跨多个文件夹）:
    python make_rename_table.py --root "<根目录>" --locations "已改名文件,未合并文件" \
        --log rename_log.csv --groups groups.json --out "<根目录>\文件名修改对照表.xlsx"

兼容旧用法（单目录、无存放位置列）:
    python make_rename_table.py --folder "<根目录>\已改名文件" --log rename_log.csv \
        --groups groups.json --out "<根目录>\文件名修改对照表.xlsx"

groups.json 形如（键=合并表/系列名，值=现文件名列表）:
    {"毛线收纳架系列": ["product_毛线收纳架_CCX261130002.xls", "..."],
     "车尾投影灯系列": ["product_摩托车天使之翼迎宾灯.xls", "..."]}

台账 rename_log.csv 默认在 --locations 的第一个文件夹里找，也可用 --log-dir 指定。
表格样式沿用 ERP 表习惯：宋体 11、表头加粗浅蓝底、细边框、冻结首行、开筛选。
"""
import argparse
import csv
import io
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')

EXTS = ('.xls', '.xlsx')


def list_tables(path):
    if not os.path.isdir(path):
        return []
    return sorted(f for f in os.listdir(path)
                  if os.path.splitext(f)[1].lower() in EXTS and not f.startswith('~$'))


def load_log(path):
    old2new = {}
    if os.path.exists(path):
        with open(path, 'r', encoding='utf-8-sig', newline='') as fh:
            for row in csv.DictReader(fh):
                old, new, res = row.get('原文件名'), row.get('新文件名'), row.get('结果', '')
                if old and new and not str(res).startswith('跳过'):
                    old2new[new] = old
    return old2new


def load_prev(path):
    """读上一版对照表，继承历史「原文件名 → 现文件名」映射（增量批次用）。"""
    mapping = {}
    if not path or not os.path.exists(path):
        return mapping
    try:
        from openpyxl import load_workbook
        with open(path, 'rb') as fh:
            wb = load_workbook(io.BytesIO(fh.read()), data_only=True)
        ws = wb.active
        hdr = [str(c.value).strip() if c.value is not None else '' for c in ws[1]]
        i_old = hdr.index('原始文件名')
        i_new = hdr.index('修改后文件名')
        for row in ws.iter_rows(min_row=2, values_only=True):
            if i_old >= len(row) or i_new >= len(row):
                continue
            o, n = row[i_old], row[i_new]
            if o and n and not str(o).startswith('（'):
                mapping[str(n)] = str(o)
        wb.close()
    except Exception as e:
        print(f'警告：读上一版对照表失败（{e}），历史原名将显示为「（未在台账中）」')
    return mapping


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--root', default='', help='根目录；配合 --locations 使用')
    ap.add_argument('--locations', default='', help='放源表的子文件夹名，逗号分隔，如 "已改名文件,未合并文件"')
    ap.add_argument('--folder', default='', help='旧用法：单目录路径')
    ap.add_argument('--log', default='rename_log.csv')
    ap.add_argument('--log-dir', default='', help='台账所在目录，默认取第一个 --locations 文件夹')
    ap.add_argument('--prev', default='', help='增量批次用：上一版「文件名修改对照表.xlsx」路径，用于继承历史原名')
    ap.add_argument('--groups', default='')
    ap.add_argument('--out', required=True)
    args = ap.parse_args()

    # 组织 (存放位置标签, 目录绝对路径, 文件名) 三元组
    entries = []
    if args.locations:
        if not args.root:
            print('使用 --locations 时必须同时给 --root')
            return 2
        root = os.path.abspath(args.root)
        labels = [x.strip() for x in args.locations.split(',') if x.strip()]
        if not labels:
            print('--locations 不能为空')
            return 2
        for label in labels:
            for f in list_tables(os.path.join(root, label)):
                entries.append((label, f))
        log_dir = args.log_dir or os.path.join(root, labels[0])
    else:
        if not args.folder:
            print('必须给 --root + --locations，或 --folder')
            return 2
        folder = os.path.abspath(args.folder)
        for f in list_tables(folder):
            entries.append(('', f))
        log_dir = args.log_dir or folder

    old2new = load_prev(args.prev)
    if old2new:
        print(f'继承上一版对照表映射 {len(old2new)} 条')
    old2new.update(load_log(os.path.join(log_dir, args.log)))

    groups = {}
    if args.groups and os.path.exists(args.groups):
        with open(args.groups, 'r', encoding='utf-8-sig') as fh:
            groups = json.load(fh)
    new2group = {f: g for g, files in groups.items() for f in files}

    real = {f for _, f in entries}
    series_order = list(groups.keys())

    fallback_rank = len(series_order) + 1
    rows = [(old2new.get(f, '（未在台账中）'), f, new2group.get(f, '未合并'), label)
            for label, f in entries]
    rows.sort(key=lambda r: (series_order.index(r[2]) if r[2] in series_order else fallback_rank, r[0]))

    wb = Workbook()
    ws = wb.active
    ws.title = '文件名对照'
    has_loc = bool(args.locations)
    headers = ['序号', '原始文件名', '修改后文件名', '所属合并表'] + (['存放位置'] if has_loc else [])
    ws.append(headers)

    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill('solid', fgColor='DDEBF7')

    for idx, r in enumerate(rows, 1):
        ws.append([idx, r[0], r[1], r[2]] + ([r[3]] if has_loc else []))

    ncol = len(headers)
    center_cols = {1, 4, 5}
    for c in range(1, ncol + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(name='宋体', size=11, bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border
    for r in range(2, ws.max_row + 1):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name='宋体', size=11)
            cell.border = border
            cell.alignment = Alignment(horizontal='center' if c in center_cols else 'left',
                                       vertical='center')

    widths = [6, 32, 40, 18, 14][:ncol]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 20
    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 18
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(ncol)}{ws.max_row}'

    out_dir = os.path.dirname(os.path.abspath(args.out))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    wb.save(args.out)
    print(f'已生成: {args.out}  共 {len(rows)} 行')

    missing = [f for g, files in groups.items() for f in files if f not in real]
    if missing:
        print('警告：groups 里列出但磁盘中不存在的文件:')
        for m in missing:
            print('  -', m)
        return 1
    untracked = [f for _, f in entries if f not in old2new]
    if untracked:
        print('提示：这些文件没有原始文件名记录（可能是后来新加的）:')
        for u in untracked:
            print('  -', u)
    return 0


if __name__ == '__main__':
    sys.exit(main())
