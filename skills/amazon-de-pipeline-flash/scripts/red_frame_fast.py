#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""上架模板红框终检（批量公式求值版，替代红框 COM 逐格 15 分钟）。

原理：Amazon flat file 的红框是条件格式渲染结果，规则公式统一为 IF(PTList0,<名称>,0)
（绝对列 + 相对行）。把这些公式一次写到临时副本的辅助列令 Excel 批量求值，
COM 调用从 O(行×列) 降到 O(列 + 候选格)，再对候选格与阴性抽样格用 DisplayFormat 复核，
判据与原 red_frame_check.ps1 完全一致。

用法：
  python red_frame_fast.py --dir <上架模板目录> --out 红框复核日志.txt --positive-control
  python red_frame_fast.py --path a.xlsm --path b.xlsm --workers 4
"""
import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

HERE = os.path.dirname(os.path.abspath(__file__))
VENDOR = os.path.join(HERE, 'vendor')
BATCH_PS1 = os.path.join(VENDOR, 'red_frame_batch.ps1')
ORIG_PS1 = os.path.join(VENDOR, 'red_frame_check.ps1')
RULES_PY = os.path.join(VENDOR, 'red_frame_rules.py')
RED_COLS_PY = os.path.join(VENDOR, 'red_cols.py')
PY = sys.executable

RE_CHECK = re.compile(r'CHECKED_ROWS=(\d+)\s+REDCOUNT=(\d+)\s+ELAPSED=([\d,.]+)s')

TEMPLATE_SHEET_CANDS = (
    'Vorlage', 'Template', 'Modèle', 'Modele', 'Modello', 'Plantilla', 'テンプレート',
)


def detect_template_sheet(xlsm, site=None):
    import openpyxl
    sys.path.insert(0, HERE)
    try:
        from lib.site_profile import resolve_sheet_name
    except Exception:
        resolve_sheet_name = None
    wb = openpyxl.load_workbook(xlsm, read_only=True)
    try:
        names = wb.sheetnames
    finally:
        wb.close()
    if resolve_sheet_name is not None:
        hit = resolve_sheet_name(names, 'template', site=site)
        if hit:
            return hit
    for cand in TEMPLATE_SHEET_CANDS:
        if cand in names:
            return cand
    low = {n.strip().lower(): n for n in names}
    for cand in TEMPLATE_SHEET_CANDS:
        if cand.strip().lower() in low:
            return low[cand.strip().lower()]
    raise SystemExit(f'找不到模板主工作表（{xlsm}），实际表名: {names}')


def extract_rules(xlsm, out_json, sheet=''):
    cmd = [PY, RULES_PY, xlsm, '--out', out_json]
    if sheet:
        cmd += ['--sheet', sheet]
    p = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    if p.returncode != 0:
        raise SystemExit(f'red_frame_rules.py 失败：{xlsm}: {p.stderr.strip()}')
    return json.loads(open(out_json, encoding='utf-8').read())


def make_positive_control(src, tmpdir, sheet=''):
    """复制最大模板，清空 2 个已知必填格（非 A 列），期望恰好报出 2 格。"""
    import openpyxl
    dst = os.path.join(tmpdir, 'POSITIVE_CONTROL_' + os.path.basename(src))
    shutil.copy2(src, dst)
    wb = openpyxl.load_workbook(dst)
    sname = sheet if (sheet and sheet in wb.sheetnames) else detect_template_sheet(dst)
    ws = wb[sname]
    target_col = None
    for c in range(1, ws.max_column + 1):
        v = ws.cell(4, c).value
        if v and any(k in str(v) for k in ('Innenmaterial', 'Lining Material')):
            target_col = c
            break
    if target_col is None:
        cmd = [PY, RED_COLS_PY, src, '--json']
        if sname:
            cmd += ['--sheet', sname]
        cols = json.loads(subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8').stdout.strip().splitlines()[-1])['cols']
        target_col = next((c for c in cols if c > 2), cols[0])
    rows = [r for r in range(7, min(ws.max_row, 60) + 1) if ws.cell(r, 1).value]
    picked = rows[1:3] if len(rows) >= 3 else rows[:2]
    if len(picked) < 2:
        raise SystemExit('阳性对照找不到 2 个数据行')
    for r in picked:
        ws.cell(r, target_col).value = None
    wb.save(dst)
    wb.close()
    return dst, target_col, picked


def run_one(src, tmpdir, tag, is_pc=False, diag=False, site=None):
    """对单份模板跑批量检测（含 unsafe 列的逐格回退）。"""
    work = os.path.join(tmpdir, tag + '.xlsm')
    shutil.copy2(src, work)
    sheet = detect_template_sheet(work, site=site)
    rules_json = os.path.join(tmpdir, tag + '_rules.json')
    rules = extract_rules(work, rules_json, sheet=sheet)
    sheet = rules.get('sheet') or sheet
    ps_exe = shutil.which('powershell') or shutil.which('pwsh') or 'powershell.exe'
    t0 = time.perf_counter()
    cmd = [ps_exe, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', BATCH_PS1,
           '-Path', work, '-RulesJson', rules_json, '-Sheet', sheet]
    if diag:
        cmd.append('-Diag')
    p = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    wall = time.perf_counter() - t0
    out = (p.stdout or '') + ('\n' + p.stderr if p.stderr else '')
    if diag:
        print(out, flush=True)
        return {'name': os.path.basename(src), 'out': 'CHECKED_ROWS=0 REDCOUNT=0 ELAPSED=0s',
                'extra': [], 'wall': wall, 'rules': rules}
    if p.returncode != 0 or not RE_CHECK.search(out):
        raise SystemExit(f'批量检测失败 {os.path.basename(src)} rc={p.returncode}:\n{out[-2500:]}')

    extra = []
    if rules['unsafe_cols']:
        # 极少数公式含直接相对列引用：单列回退逐格 DisplayFormat
        cols_file = os.path.join(tmpdir, tag + '_unsafe.txt')
        with open(cols_file, 'w', encoding='utf-8') as f:
            f.write(','.join(str(c) for c in rules['unsafe_cols']))
        p2 = subprocess.run([ps_exe, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ORIG_PS1,
                             '-Path', work, '-Sheet', sheet, '-ColsFile', cols_file, '-Fast'],
                            capture_output=True, text=True, encoding='utf-8', errors='replace')
        if p2.returncode != 0:
            raise SystemExit(f'unsafe 列回退失败：{p2.stderr[-1000:]}')
        extra.append(p2.stdout)
    return {'name': ('POSITIVE_CONTROL_' if is_pc else '') + os.path.basename(src),
            'out': out, 'extra': extra, 'wall': wall, 'rules': rules}


def merge(name, res):
    m = RE_CHECK.search(res['out'])
    checked, red = int(m.group(1)), int(m.group(2))
    batch = next((l for l in res['out'].splitlines() if l.startswith('BATCH ')), '')
    lines = [f'=== {name}', batch]
    for e in res['extra']:
        m2 = RE_CHECK.search(e)
        if m2:
            checked += int(m2.group(1))
            red += int(m2.group(2))
            lines.append('UNSAFE_FALLBACK ' + m2.group(0))
    cols, cells = {}, []
    for text in [res['out']] + res['extra']:
        for line in text.splitlines():
            if line.startswith('REDCOL|'):
                _, label, cnt = line.split('|', 2)
                cols[label] = cols.get(label, 0) + int(cnt)
            elif line.startswith('CELL|'):
                cells.append(line)
    lines.append(f'CHECKED_ROWS={checked} REDCOUNT={red} WALL={res["wall"]:.1f}s')
    for label, cnt in sorted(cols.items(), key=lambda x: -x[1]):
        lines.append(f'REDCOL|{label}|{cnt}')
    seen = set()
    for line in cells:
        key = line.split('|')[1]
        if key not in seen:
            seen.add(key)
            lines.append(line)
    return '\n'.join(lines), checked, red


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', default='')
    ap.add_argument('--path', action='append', default=[])
    ap.add_argument('--workers', type=int, default=4)
    ap.add_argument('--positive-control', action='store_true')
    ap.add_argument('--out', default='')
    ap.add_argument('--keep-tmp', action='store_true')
    ap.add_argument('--diag', action='store_true')
    ap.add_argument('--site', default='', help='站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认自动探测）')
    a = ap.parse_args()
    site_code = (a.site or '').strip().upper() or None
    if os.name != 'nt':
        raise SystemExit('红框终检依赖 Windows + WPS/Excel COM（PowerShell），当前系统 %s 不支持；'
                         '请在 Windows 机器上跑 full 档，或在非 Windows 上先跑 gate.py --tier standard（会跳过红框并标注 SKIP）。'
                         % sys.platform)
    paths = list(a.path)
    if a.dir:
        paths += sorted(glob.glob(os.path.join(a.dir, '*.xlsm')))
    paths = [os.path.abspath(p) for p in paths
             if not os.path.basename(p).startswith('~$') and 'POSITIVE_CONTROL' not in p]
    if not paths:
        raise SystemExit('没有待检查模板')
    t0 = time.perf_counter()
    tmp = tempfile.mkdtemp(prefix='red_fast_')
    try:
        tasks = []
        for i, p in enumerate(paths):
            tag = re.sub(r'[^A-Za-z0-9_]+', '_', os.path.splitext(os.path.basename(p))[0])[:32]
            tasks.append((p, f'{i:02d}_{tag}', False))
        pc_info = None
        if a.positive_control:
            import openpyxl
            def _max_row(path):
                sname = detect_template_sheet(path, site=site_code)
                _wb = openpyxl.load_workbook(path, read_only=True)
                try:
                    return _wb[sname].max_row
                finally:
                    _wb.close()
            # 取行数最多的一份作阳性对照
            biggest = max(paths, key=_max_row)
            pc, col, rows = make_positive_control(biggest, tmp, sheet=detect_template_sheet(biggest, site=site_code))
            pc_info = (col, rows)
            tasks.append((pc, '99_POSITIVE_CONTROL', True))

        results = {}
        with ThreadPoolExecutor(max_workers=max(1, a.workers)) as ex:
            futs = {ex.submit(run_one, p, tmp, tag, is_pc, a.diag, site_code): (p, tag, is_pc) for p, tag, is_pc in tasks}
            for fut in as_completed(futs):
                p, tag, is_pc = futs[fut]
                r = fut.result()
                results[tag] = r
                print(f'  DONE {r["name"]} {r["wall"]:.1f}s', flush=True)
        if a.diag:
            return

        report, total_red, total_checked = [], 0, 0
        for p, tag, is_pc in tasks:
            if is_pc:
                continue
            block, checked, red = merge(os.path.basename(p), results[tag])
            report.append(block)
            total_red += red
            total_checked += checked
        wall = time.perf_counter() - t0
        pc_ok = True
        if pc_info:
            col, rows = pc_info
            pc_tag = '99_POSITIVE_CONTROL'
            block, _, pc_red = merge(results[pc_tag]['name'], results[pc_tag])
            report += ['', block]
            pc_ok = (pc_red == 2)
            report.append(f'POSITIVE_CONTROL col={col} rows={rows} expect=2 got={pc_red} '
                          f'{"PASS" if pc_ok else "FAIL"}')
        report.append(f'RED_FRAME_SUMMARY files={len(paths)} checked_rows={total_checked} '
                      f'total_red={total_red} wall={wall:.1f}s')
        text = '\n'.join(report) + '\n'
        print(text)
        if a.out:
            with open(a.out, 'w', encoding='utf-8-sig') as f:
                f.write(text)
        if not pc_ok or total_red != 0:
            raise SystemExit(f'红框终检未通过：REDCOUNT={total_red} positive_control={pc_ok}')
    finally:
        if not a.keep_tmp:
            shutil.rmtree(tmp, ignore_errors=True)
        else:
            print('TMP kept:', tmp)


if __name__ == '__main__':
    main()
