#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""校验合并表是否与源表逐行等价（数据、每行图片张数与列锚点、行高），并附带 DE 运营风控摘要。

用法:
    python verify_merge.py --out "<合并.xlsx>" --sources "<s1.xls>" "<s2.xls>" ... [--json report.json] [--strict-risks]

判定项:
 1. 数据行数 = 各源表数据行数之和
 2. 每一行的每个单元格值都等于对应源表的同一行（跨表按顺序拼接，兼容列宽差异补空）
 3. 每一行的浮动图片张数及锚定列（from.col）等于源表该行
 4. 每一行的行高等于源表该行行高
 5. 附带检出重复表头、跨源重复 SKU、孤立子体、同父 (颜色,尺码) 冲突、缺重量/尺寸/DE价/图链等风控提示
"""
import argparse
import importlib.util
import io
import json
import os
import posixpath
import re
import sys
import warnings
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl

warnings.filterwarnings('ignore')

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')

DE_PRICE_RE = re.compile(r'(?:DE:20%利润价格|亚马逊-DE)[：:]\s*([\d.,]+)\s*(?:EUR|€)', re.I)
_FALLBACK_PRICE_RE = {
    'DE': r'(?:DE:20%利润价格|亚马逊-DE|亚马逊德国站?建议价?)[：:]\s*(?:EUR|€)?\s*([\d.,]+)\s*(?:EUR|€)?',
    'US': r'(?:US:20%利润价格|亚马逊-US|亚马逊美国站?建议价?)[：:]\s*(?:USD|US\$|\$)?\s*([\d.,]+)\s*(?:USD|US\$|\$)?',
    'UK': r'(?:UK:20%利润价格|亚马逊-UK|亚马逊英国站?建议价?)[：:]\s*(?:GBP|£)?\s*([\d.,]+)\s*(?:GBP|£)?',
    'FR': r'(?:FR:20%利润价格|亚马逊-FR|亚马逊法国站?建议价?)[：:]\s*(?:EUR|€)?\s*([\d.,]+)\s*(?:EUR|€)?',
    'IT': r'(?:IT:20%利润价格|亚马逊-IT|亚马逊意大利站?建议价?)[：:]\s*(?:EUR|€)?\s*([\d.,]+)\s*(?:EUR|€)?',
    'ES': r'(?:ES:20%利润价格|亚马逊-ES|亚马逊西班牙站?建议价?)[：:]\s*(?:EUR|€)?\s*([\d.,]+)\s*(?:EUR|€)?',
    'JP': r'(?:JP:20%利润价格|亚马逊-JP|亚马逊日本站?建议价?)[：:]\s*(?:JPY|¥|￥)?\s*([\d.,]+)\s*(?:JPY|¥|￥|円)?',
    'CA': r'(?:CA:20%利润价格|亚马逊-CA|亚马逊加拿大站?建议价?)[：:]\s*(?:CAD|CA\$|C\$|\$)?\s*([\d.,]+)\s*(?:CAD|CA\$|C\$|\$)?',
    'AU': r'(?:AU:20%利润价格|亚马逊-AU|亚马逊澳大利亚站?建议价?)[：:]\s*(?:AUD|AU\$|A\$|\$)?\s*([\d.,]+)\s*(?:AUD|AU\$|A\$|\$)?',
}
_FALLBACK_COLOR_CANDS = {
    'DE': ['亚马逊德国站颜色', '德国站颜色', '颜色', 'Color', 'Farbe'],
    'US': ['亚马逊美国站颜色', '美国站颜色', '颜色', 'Color', 'Farbe'],
    'UK': ['亚马逊英国站颜色', '英国站颜色', '颜色', 'Colour', 'Color'],
    'FR': ['亚马逊法国站颜色', '法国站颜色', '颜色', 'Couleur', 'Color'],
    'IT': ['亚马逊意大利站颜色', '意大利站颜色', '颜色', 'Colore', 'Color'],
    'ES': ['亚马逊西班牙站颜色', '西班牙站颜色', '颜色', 'Color'],
    'JP': ['亚马逊日本站颜色', '日本站颜色', '颜色', 'カラー', '色', 'Color'],
    'CA': ['亚马逊加拿大站颜色', '加拿大站颜色', '颜色', 'Color'],
    'AU': ['亚马逊澳大利亚站颜色', '澳大利亚站颜色', '颜色', 'Colour', 'Color'],
}


def _load_site_cfg(site=None):
    code = str(site).strip().upper() if site else None
    if code == 'GB':
        code = 'UK'
    here = Path(__file__).resolve()
    candidates = [here.parent / 'lib' / 'site_profile.py', here.parent.parent / 'lib' / 'site_profile.py']
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / 'amazon-de-pipeline-flash' / 'scripts' / 'lib' / 'site_profile.py')
    for p in candidates:
        if p.is_file():
            try:
                spec = importlib.util.spec_from_file_location('_flash_site_profile', str(p))
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)
                prof = mod.load_site_profile(site=code)
                sc = prof.get('code', code or 'DE')
                return sc, re.compile(prof['price_regex'], re.I), list(prof.get('color_column_cands') or _FALLBACK_COLOR_CANDS.get(sc, _FALLBACK_COLOR_CANDS['DE']))
            except Exception:
                break
    sc = code if code in _FALLBACK_PRICE_RE else 'DE'
    return sc, re.compile(_FALLBACK_PRICE_RE[sc], re.I), list(_FALLBACK_COLOR_CANDS[sc])


def _parse_pos_float(v):
    if isinstance(v, (int, float)):
        return float(v) > 0
    s = norm_cell(v)
    if not s:
        return False
    m = re.search(r'\d[\d.,]*', s)
    if not m:
        return False
    tok = m.group(0)
    if re.fullmatch(r'\d{1,3}(?:\.\d{3})+(?:,\d+)?', tok):
        tok = tok.replace('.', '').replace(',', '.')
    elif re.fullmatch(r'\d{1,3}(?:,\d{3})+(?:\.\d+)?', tok):
        tok = tok.replace(',', '')
    elif ',' in tok and '.' not in tok:
        tok = tok.replace(',', '.')
    try:
        return float(tok) > 0
    except ValueError:
        return False


def norm_cell(v):
    if v is None:
        return ''
    return str(v).strip()


def scan_zip_anchors(raw_bytes, sheet_name):
    """快速从 xlsx zip 的 drawing*.xml 读取 (row1, col1) 图片锚点，兼容 oneCellAnchor / twoCellAnchor。"""
    ns_main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    ns_rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ns_xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
    row_counts = {}
    row_cols = {}
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), 'r') as zf:
            names = set(zf.namelist())
            wb_root = ET.fromstring(zf.read('xl/workbook.xml'))
            wb_rels = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
            rid_map = {el.attrib['Id']: el.attrib['Target'] for el in wb_rels.findall(f'{{{ns_rel}}}Relationship')}
            sheet_target = None
            for sh in wb_root.findall(f'.//{{{ns_main}}}sheet'):
                if sh.attrib.get('name') == sheet_name:
                    rid = sh.attrib.get(f'{{{ns_r}}}id')
                    t = rid_map.get(rid, '')
                    sheet_target = t.lstrip('/') if t.startswith('/xl/') else posixpath.normpath(posixpath.join('xl', t))
                    break
            drawing_paths = []
            if sheet_target:
                rels_path = posixpath.join(posixpath.dirname(sheet_target), '_rels', posixpath.basename(sheet_target) + '.rels')
                if rels_path in names:
                    s_rels = ET.fromstring(zf.read(rels_path))
                    for rel in s_rels.findall(f'{{{ns_rel}}}Relationship'):
                        if 'drawing' in rel.attrib.get('Type', ''):
                            t = rel.attrib['Target']
                            dp = t.lstrip('/') if t.startswith('/xl/') else posixpath.normpath(posixpath.join(os.path.dirname(sheet_target).replace('\\', '/'), t))
                            if dp in names:
                                drawing_paths.append(dp)
            for dp in drawing_paths:
                root = ET.fromstring(zf.read(dp))
                for tag in ('twoCellAnchor', 'oneCellAnchor'):
                    for anc in root.findall(f'{{{ns_xdr}}}{tag}'):
                        fr = anc.find(f'{{{ns_xdr}}}from')
                        if fr is None:
                            continue
                        r_el = fr.find(f'{{{ns_xdr}}}row')
                        c_el = fr.find(f'{{{ns_xdr}}}col')
                        r = int(r_el.text) + 1 if r_el is not None and r_el.text is not None else 0
                        c = int(c_el.text) + 1 if c_el is not None and c_el.text is not None else 0
                        row_counts[r] = row_counts.get(r, 0) + 1
                        row_cols.setdefault(r, []).append(c)
            for r in row_cols:
                row_cols[r].sort()
    except Exception:
        return {}, {}
    return row_counts, row_cols


def load(path):
    with open(path, 'rb') as fh:
        raw = fh.read()
    if raw.startswith(b'\xd0\xcf\x11\xe0'):
        raise ValueError(f'{path} 是旧版二进制 .xls (OLE2)，当前环境未安装 xlrd，请先另存为 .xlsx')
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
    ws = wb[wb.sheetnames[0]]
    sheet_name = ws.title

    header = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    rows = []
    for r in range(2, ws.max_row + 1):
        rows.append([ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)])

    heights = {}
    for r in range(2, ws.max_row + 1):
        h = ws.row_dimensions[r].height
        heights[r] = round(float(h), 2) if h else None
    wb.close()

    imgs, img_cols = scan_zip_anchors(raw, sheet_name)
    return header, rows, imgs, img_cols, heights


def find_col(header, cands):
    norm_hdr = [norm_cell(h).replace('\n', '') for h in header]
    for c in cands:
        for i, h in enumerate(norm_hdr):
            if h == c:
                return i
    return None


def assess_risks(header, rows, site_code='DE', price_re=None, color_cands=None):
    eff_price_re = price_re or DE_PRICE_RE
    eff_color_cands = color_cands or ['亚马逊德国站颜色', '颜色', 'Color', 'Farbe']
    i_sku = find_col(header, ['SKU', 'Seller SKU', 'MSKU'])
    i_par = find_col(header, ['父SKU', '父 SKU', 'Parent SKU'])
    i_col = find_col(header, eff_color_cands)
    i_sz = find_col(header, ['尺寸', 'Size', 'size'])
    i_wt = find_col(header, ['重量(g)', '重量'])
    i_l = find_col(header, ['长', '包装长'])
    i_w = find_col(header, ['宽', '包装宽'])
    i_h = find_col(header, ['高', '包装高'])
    i_pr = find_col(header, ['亚马逊建议价', f'{site_code}建议价', 'DE建议价', '建议价'])
    img_cols = [
        i for i, h in enumerate(header)
        if '缩略图' not in norm_cell(h) and (re.match(r'^代理链接\s*\d+$', norm_cell(h)) or norm_cell(h) in ('主图链接', '图片链接', '子图链接'))
    ]
    if i_sku is None:
        return {'error': '未找到 SKU 列'}

    def g(r, i):
        return norm_cell(r[i]) if (i is not None and i < len(r)) else ''

    def pos(v):
        return _parse_pos_float(v)

    seen, dups, dup_hdr = set(), [], []
    parents, children = set(), {}
    vkeys, vconf = {}, []
    mw = md = mp = mi = mc = ms = 0
    for idx, r in enumerate(rows, start=2):
        sku = g(r, i_sku)
        if not sku:
            continue
        if sku == norm_cell(header[i_sku]):
            dup_hdr.append(idx)
            continue
        if sku in seen:
            dups.append(sku)
        seen.add(sku)
        par, col, sz = g(r, i_par), g(r, i_col), g(r, i_sz)
        shell = (',' in col or '，' in col or ',' in sz or '，' in sz)
        if par:
            children.setdefault(par, []).append(sku)
            if not shell and (col or sz):
                k = (par, col, sz)
                if k in vkeys:
                    vconf.append({'parent': par, 'color': col, 'size': sz, 'skus': [vkeys[k], sku]})
                else:
                    vkeys[k] = sku
        else:
            parents.add(sku)
        if i_wt is not None and not pos(g(r, i_wt)):
            mw += 1
        if None not in (i_l, i_w, i_h) and not (pos(g(r, i_l)) and pos(g(r, i_w)) and pos(g(r, i_h))):
            md += 1
        if i_pr is not None and not eff_price_re.search(g(r, i_pr)):
            mp += 1
        if img_cols and not any(g(r, c).lower().startswith(('http://', 'https://')) for c in img_cols):
            mi += 1
        if i_col is not None and not col and (par or not shell):
            mc += 1
        if i_sz is not None and not sz and (par or not shell):
            ms += 1

    orphans = sorted(p for p in children if p not in parents)
    return {
        'duplicate_headers': dup_hdr,
        'duplicate_skus': len(dups),
        'duplicate_sku_samples': dups[:10],
        'orphan_parents': orphans[:10],
        'orphan_parent_count': len(orphans),
        'variant_conflicts': len(vconf),
        'variant_conflict_samples': vconf[:10],
        'missing_weight': mw if i_wt is not None else -1,
        'missing_dims': md if None not in (i_l, i_w, i_h) else -1,
        'missing_de_price': mp if i_pr is not None else -1,
        'missing_image_links': mi if img_cols else -1,
        'missing_color': mc if i_col is not None else -1,
        'missing_size': ms if i_sz is not None else -1,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--out', required=True)
    ap.add_argument('--sources', nargs='+', required=True)
    ap.add_argument('--site', default=None, help='亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）')
    ap.add_argument('--json', default=None, help='可选：输出校验与风控 JSON 报告')
    ap.add_argument('--strict-risks', action='store_true', help='将风控异常（重复SKU/孤立子体/变体冲突/重复表头）计为不通过')
    args = ap.parse_args()
    site_code, price_re, color_cands = _load_site_cfg(args.site)

    out_hdr, rows, imgs, img_cols, heights = load(args.out)
    print(f'合并表: {os.path.basename(args.out)}  数据行 {len(rows)}  列 {len(out_hdr)}  图片 {sum(imgs.values())}')

    exp_rows, exp_imgs, exp_img_cols, exp_heights, fails = [], [], [], [], []
    src_stats = []
    for s in args.sources:
        _, r, i, ic, h = load(s)
        exp_rows += r
        exp_imgs += [i.get(k + 2, 0) for k in range(len(r))]      # 源表数据行从第 2 行起
        exp_img_cols += [ic.get(k + 2, []) for k in range(len(r))]
        exp_heights += [h.get(k + 2) for k in range(len(r))]
        print(f'  源 {os.path.basename(s)}: {len(r)} 行 {sum(i.values())} 图')
        src_stats.append({'file': os.path.basename(s), 'rows': len(r), 'images': sum(i.values())})

    if len(rows) != len(exp_rows):
        fails.append(f'行数不一致: 合并 {len(rows)} vs 期望 {len(exp_rows)}')

    for idx in range(min(len(rows), len(exp_rows))):
        ra, rb = rows[idx], exp_rows[idx]
        w = max(len(ra), len(rb))
        for c in range(w):
            va = ra[c] if c < len(ra) else None
            vb = rb[c] if c < len(rb) else None
            if va != vb and not (norm_cell(va) == '' and norm_cell(vb) == ''):
                fails.append(f'第 {idx + 2} 行数据不符（列 {c + 1}: 合并={va!r} vs 源={vb!r}）')
                break

    merged_per_row = [imgs.get(idx + 2, 0) for idx in range(len(rows))]
    img_bad = 0
    for idx in range(min(len(merged_per_row), len(exp_imgs))):
        if merged_per_row[idx] != exp_imgs[idx]:
            fails.append(f'第 {idx + 2} 行图片 {merged_per_row[idx]} 张，源表为 {exp_imgs[idx]} 张')
            img_bad += 1
            if img_bad >= 10:
                break

    col_bad = 0
    for idx in range(min(len(rows), len(exp_img_cols))):
        ac = img_cols.get(idx + 2, [])
        bc = exp_img_cols[idx]
        if ac != bc:
            fails.append(f'第 {idx + 2} 行图片列锚点漂移: 合并={ac} vs 源={bc}')
            col_bad += 1
            if col_bad >= 10:
                break

    h_bad = 0
    for idx in range(min(len(rows), len(exp_heights))):
        a = heights.get(idx + 2)
        b = exp_heights[idx]
        if b is not None and a != b:
            fails.append(f'第 {idx + 2} 行行高 {a}，源表 {b}')
            h_bad += 1
            if h_bad >= 10:
                break

    risks = assess_risks(out_hdr, rows, site_code=site_code, price_re=price_re, color_cands=color_cands)
    risk_warns = []
    if not risks.get('error'):
        if risks['duplicate_headers']:
            risk_warns.append(f"疑似重复表头行: {risks['duplicate_headers'][:10]}")
        if risks['duplicate_skus']:
            risk_warns.append(f"重复 SKU: {risks['duplicate_skus']} 个 ({risks['duplicate_sku_samples'][:5]})")
        if risks['orphan_parent_count']:
            risk_warns.append(f"孤立子体父引用: {risks['orphan_parent_count']} 个 ({risks['orphan_parents'][:5]})")
        if risks['variant_conflicts']:
            risk_warns.append(f"同父 (颜色,尺码) 冲突: {risks['variant_conflicts']} 处")
        for key, label in [
            ('missing_weight', '缺重量'),
            ('missing_dims', '缺长宽高'),
            ('missing_de_price', f'缺 {site_code} 建议价'),
            ('missing_image_links', '缺图片链接'),
            ('missing_color', '缺颜色'),
            ('missing_size', '缺尺寸'),
        ]:
            if risks.get(key, 0) > 0:
                risk_warns.append(f"{label}: {risks[key]} 行")
    if args.strict_risks:
        for k in ('duplicate_headers', 'duplicate_skus', 'orphan_parent_count', 'variant_conflicts'):
            val = risks.get(k)
            if val:
                fails.append(f'[strict-risks] {k}: {val}')

    if risk_warns:
        print(f'\n{site_code} 运营风控提示:')
        for w in risk_warns:
            print(' !', w)

    report = {
        'out': args.out,
        'rows': len(rows),
        'cols': len(out_hdr),
        'images': sum(imgs.values()),
        'sources': src_stats,
        'passed': len(fails) == 0,
        'fails': fails,
        'de_risks': risks,
    }
    if args.json:
        os.makedirs(os.path.dirname(os.path.abspath(args.json)), exist_ok=True)
        with open(args.json, 'w', encoding='utf-8') as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)

    if fails:
        print('\n结果: 不通过')
        for f in fails[:20]:
            print(' -', f)
        return 1
    print('\n结果: 通过（数据 / 每行图片与列锚点 / 行高 全部一致）')
    return 0


if __name__ == '__main__':
    sys.exit(main())
