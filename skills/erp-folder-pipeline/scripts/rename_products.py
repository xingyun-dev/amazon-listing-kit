#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按内容给 ERP 商品表改名：只改 product_ 后缀部分。

用法:
    python rename_products.py --folder "<目录>" --spec spec.json --dry-run
    python rename_products.py --folder "<目录>" --spec spec.json --apply

spec.json 形如（键=当前文件名，值=简短产品名，不要带 product_ 与扩展名）:
    {"product_20261202053349008.xls": "毛线收纳架",
     "product_20261202061306866.xls": "毛线收纳架"}

规则:
 - 目标名 = product_<短名>.xls（保留原扩展名）
 - 短名冲突时自动追加 _<该文件首数据行SKU>
 - 目标文件已存在时同样追加 SKU，绝不覆盖
 - 文件被 Office 占用（WinError 32）时记失败并继续处理其余文件，不静默重试
 - 生成 CSV 台账（原文件名,新文件名,结果），供回滚与生成对照表
"""
import argparse
import csv
import io
import json
import os
import re
import sys
import warnings

import openpyxl

warnings.filterwarnings('ignore')

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')

PREFIX = 'product_'
SKU_CANDS = ('SKU', 'Seller SKU', 'MSKU', '商品编码')


def first_sku(path):
    try:
        with open(path, 'rb') as fh:
            data = fh.read()
        if data.startswith(b'\xd0\xcf\x11\xe0'):
            return ''
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        it = ws.iter_rows(values_only=True)
        hdr = [str(c or '').strip() for c in next(it, ())]
        sku_idx = 0
        for cand in SKU_CANDS:
            for i, h in enumerate(hdr):
                if h == cand or h.lower() == cand.lower():
                    sku_idx = i
                    break
            else:
                continue
            break
        for row in it:
            if sku_idx < len(row) and row[sku_idx] and str(row[sku_idx]).strip():
                wb.close()
                return str(row[sku_idx]).strip()
        wb.close()
    except Exception:
        pass
    return ''


def _sanitize_filename_part(s):
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(s or "").strip())
    return cleaned.strip(" .") or "unnamed"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--folder', required=True)
    ap.add_argument('--spec', required=True)
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--apply', action='store_true')
    ap.add_argument('--prefix', default=PREFIX)
    ap.add_argument('--log', default='rename_log.csv')
    ap.add_argument('--append', action='store_true',
                    help='台账追加模式（增量批次用）：保留台账里已有的记录，'
                         '同一 原文件名 的旧行被本次结果替换，不会覆盖历史')
    args = ap.parse_args()

    if args.dry_run == args.apply:
        print('必须且只能指定 --dry-run 或 --apply 其中一个')
        return 2

    folder = os.path.abspath(args.folder)
    with open(args.spec, 'r', encoding='utf-8-sig') as fh:
        spec = json.load(fh)

    plan = []
    for old, short in spec.items():
        p = os.path.join(folder, old)
        ext = os.path.splitext(old)[1]
        plan.append({'old': old, 'short': _sanitize_filename_part(short), 'ext': ext,
                     'exists': os.path.exists(p), 'sku': _sanitize_filename_part(first_sku(p)) if os.path.exists(p) else ''})

    # 目标名冲突 → 追加 SKU（再冲突则追加递增序号，保证绝对唯一不覆盖）
    used = {}
    for it in plan:
        base = f'{args.prefix}{it["short"]}'
        used[base] = used.get(base, 0) + 1
    taken = set()
    for it in plan:
        base = f'{args.prefix}{it["short"]}'
        cand = base + it['ext']
        if used[base] > 1 or cand in taken or (cand != it['old'] and os.path.exists(os.path.join(folder, cand))):
            cand = f'{base}_{it["sku"]}{it["ext"]}' if it['sku'] else f'{base}_2{it["ext"]}'
        n = 2
        while cand in taken or (cand != it['old'] and os.path.exists(os.path.join(folder, cand))):
            stem_base = f'{base}_{it["sku"]}' if it['sku'] else base
            cand = f'{stem_base}_{n}{it["ext"]}'
            n += 1
        it['target'] = cand
        taken.add(cand)

    rows = []
    for it in plan:
        if not it['exists']:
            rows.append([it['old'], it['target'], '跳过：源文件不存在'])
            print(f'[跳过] {it["old"]} 不存在')
            continue
        src = os.path.join(folder, it['old'])
        dst = os.path.join(folder, it['target'])
        if it['old'] == it['target']:
            rows.append([it['old'], it['target'], '无需改名'])
            print(f'[已符合] {it["old"]}')
            continue
        if args.dry_run:
            rows.append([it['old'], it['target'], '预览（未执行）'])
            print(f'[预览] {it["old"]}  ->  {it["target"]}')
            continue
        try:
            os.rename(src, dst)
            rows.append([it['old'], it['target'], '成功'])
            print(f'[成功] {it["old"]}  ->  {it["target"]}')
        except PermissionError as e:
            rows.append([it['old'], it['target'], f'失败：文件被占用（请关闭后重跑） {e}'])
            print(f'[失败-被占用] {it["old"]}')
        except Exception as e:
            rows.append([it['old'], it['target'], f'失败：{type(e).__name__} {e}'])
            print(f'[失败] {it["old"]} -> {e}')

    log_path = args.log if os.path.isabs(args.log) else os.path.join(folder, args.log)
    log_dir = os.path.dirname(os.path.abspath(log_path))
    if log_dir:
        os.makedirs(log_dir, exist_ok=True)
    out_rows = []
    if args.append and os.path.exists(log_path):
        this_old = {r[0] for r in rows}
        with open(log_path, 'r', encoding='utf-8-sig', newline='') as fh:
            for r in csv.DictReader(fh):
                o = r.get('原文件名')
                if o and o not in this_old:
                    out_rows.append([o, r.get('新文件名', ''), r.get('结果', '')])
        print(f'台账追加：保留历史 {len(out_rows)} 条 + 本次 {len(rows)} 条')
    out_rows += rows

    with open(log_path, 'w', encoding='utf-8-sig', newline='') as fh:
        w = csv.writer(fh)
        w.writerow(['原文件名', '新文件名', '结果'])
        w.writerows(out_rows)
    print(f'\n台账: {log_path}  共 {len(out_rows)} 条')
    fails = [r for r in rows if r[2].startswith('失败')]
    if fails:
        print(f'有 {len(fails)} 个文件失败，需先解决再继续（不要静默重试）')
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
