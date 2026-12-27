#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""清点目录里的 ERP 商品表：SKU / 产品名称 / 产品类型 / 数据行 / 图片张数 / DE 前置风控。

用法:
    python inspect_tables.py --folder "<目录>" [--ext .xls,.xlsx] [--out report.json] [--summary]

输出标准 JSON（数组），每项一个文件。ERP 导出的 .xls 实际多为 xlsx，
必须用 BytesIO 读，直接 openpyxl.load_workbook(路径) 会因扩展名误判而报错。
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

ZIP_MAGIC = b'PK\x03\x04'
OLE_MAGIC = b'\xd0\xcf\x11\xe0'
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


def norm(v):
    return '' if v is None else str(v).strip()


def detect_magic(path):
    with open(path, 'rb') as fh:
        sig = fh.read(8)
    if sig.startswith(ZIP_MAGIC):
        return 'xlsx_zip'
    if sig.startswith(OLE_MAGIC):
        return 'ole_xls'
    return 'unknown'


def load_ws_readonly(path):
    kind = detect_magic(path)
    if kind == 'ole_xls':
        raise ValueError('检测到真正的旧版二进制 .xls (OLE2)，当前环境未安装 xlrd；请先另存为 .xlsx')
    with open(path, 'rb') as fh:
        data = fh.read()
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    sheet_name = ws.title
    wb.close()
    return sheet_name, rows, data, kind


def scan_zip_image_anchors(data_bytes, sheet_name):
    """快速从 xlsx zip 的 drawing*.xml 读取浮动图片锚点，不解压图片字节。"""
    ns_main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    ns_rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ns_xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
    row_counts = {}
    col_counts = {}
    try:
        with zipfile.ZipFile(io.BytesIO(data_bytes), 'r') as zf:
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
                            dp = t.lstrip('/') if t.startswith('/xl/') else posixpath.normpath(posixpath.join(posixpath.dirname(sheet_target), t))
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
                        if c:
                            col_counts[c] = col_counts.get(c, 0) + 1
    except Exception:
        return {}, {}
    return row_counts, col_counts


def col_of(header_cells, names):
    """按表头文字找列号（1 基），容忍空格与换行。"""
    norm_hdr = [norm(c).replace('\n', '') for c in header_cells]
    for want in names:
        for i, h in enumerate(norm_hdr, 1):
            if h == want:
                return i
    return None


def find_image_link_cols(header_cells):
    """识别全部图片 URL 列（代理链接 1..9 / 主图链接 / 图片链接），排除缩略图列。"""
    norm_hdr = [norm(c).replace('\n', '') for c in header_cells]
    cols = []
    for i, h in enumerate(norm_hdr, 1):
        if '缩略图' in h:
            continue
        if re.match(r'^代理链接\s*\d+$', h) or h in ('主图链接', '图片链接', '子图链接'):
            cols.append(i)
    return cols


def cell_val(row, col1):
    if col1 is None or col1 <= 0 or col1 - 1 >= len(row):
        return None
    return row[col1 - 1]


def to_pos_float(v):
    if isinstance(v, (int, float)):
        return float(v) if float(v) > 0 else None
    s = norm(v)
    if not s:
        return None
    m = re.search(r'\d[\d.,]*', s)
    if not m:
        return None
    tok = m.group(0)
    if re.fullmatch(r'\d{1,3}(?:\.\d{3})+(?:,\d+)?', tok):
        tok = tok.replace('.', '').replace(',', '.')
    elif re.fullmatch(r'\d{1,3}(?:,\d{3})+(?:\.\d+)?', tok):
        tok = tok.replace(',', '')
    elif ',' in tok and '.' not in tok:
        tok = tok.replace(',', '.')
    try:
        num = float(tok)
        return num if num > 0 else None
    except ValueError:
        return None


def compute_de_risks(header, data_rows, c_sku, c_par, c_color, c_size, price_re=None, site_code='DE'):
    """计算亚马逊对应站点上架前置风控指标（不改变原 JSON 结构，新增 risks 字段）。"""
    eff_price_re = price_re or DE_PRICE_RE
    c_wt = col_of(header, ['重量(g)', '重量', 'Weight'])
    c_len = col_of(header, ['长', '包装长', 'Length'])
    c_wid = col_of(header, ['宽', '包装宽', 'Width'])
    c_hei = col_of(header, ['高', '包装高', 'Height'])
    c_price = col_of(header, ['亚马逊建议价', f'{site_code}建议价', 'DE建议价', '建议价'])
    img_cols = find_image_link_cols(header)

    seen_sku = set()
    dup_skus = []
    miss_wt, miss_dim, miss_price, miss_img = [], [], [], []
    miss_color, miss_size = [], []
    parents, children = set(), {}
    var_keys = {}
    var_conflicts = []
    shell_rows = 0

    for rno, row in data_rows:
        sku = norm(cell_val(row, c_sku))
        par = norm(cell_val(row, c_par))
        color = norm(cell_val(row, c_color))
        size = norm(cell_val(row, c_size))

        if sku in seen_sku:
            dup_skus.append(sku)
        seen_sku.add(sku)

        is_shell = (',' in color or '，' in color or ',' in size or '，' in size)
        if is_shell:
            shell_rows += 1
        if par:
            children.setdefault(par, []).append(sku)
        else:
            parents.add(sku)

        if c_wt is not None and to_pos_float(cell_val(row, c_wt)) is None:
            miss_wt.append(sku)
        if c_len is not None and c_wid is not None and c_hei is not None:
            if (to_pos_float(cell_val(row, c_len)) is None or
                    to_pos_float(cell_val(row, c_wid)) is None or
                    to_pos_float(cell_val(row, c_hei)) is None):
                miss_dim.append(sku)
        if c_price is not None:
            pv = norm(cell_val(row, c_price))
            if not eff_price_re.search(pv):
                miss_price.append(sku)
        if img_cols:
            has_url = any(norm(cell_val(row, ic)).lower().startswith(('http://', 'https://')) for ic in img_cols)
            if not has_url:
                miss_img.append(sku)
        if c_color is not None and not color and (par or not is_shell):
            miss_color.append(sku)
        if c_size is not None and not size and (par or not is_shell):
            miss_size.append(sku)

        if par and not is_shell and (color or size):
            vk = (par, color, size)
            if vk in var_keys:
                var_conflicts.append({'parent': par, 'color': color, 'size': size, 'skus': [var_keys[vk], sku]})
            else:
                var_keys[vk] = sku

    orphan_parents = sorted(p for p in children if p not in parents)
    return {
        'parents': len(parents),
        'children': sum(len(v) for v in children.values()),
        'shell_rows': shell_rows,
        'duplicate_skus': len(dup_skus),
        'duplicate_sku_samples': dup_skus[:10],
        'orphan_parents': orphan_parents[:10],
        'orphan_parent_count': len(orphan_parents),
        'variant_conflicts': len(var_conflicts),
        'variant_conflict_samples': var_conflicts[:10],
        'missing_weight': len(miss_wt) if c_wt is not None else -1,
        'missing_dims': len(miss_dim) if (c_len and c_wid and c_hei) else -1,
        'missing_de_price': len(miss_price) if c_price is not None else -1,
        'missing_image_links': len(miss_img) if img_cols else -1,
        'missing_color': len(miss_color) if c_color is not None else -1,
        'missing_size': len(miss_size) if c_size is not None else -1,
        'samples': {
            'missing_weight': miss_wt[:10],
            'missing_dims': miss_dim[:10],
            'missing_de_price': miss_price[:10],
            'missing_image_links': miss_img[:10],
            'missing_color': miss_color[:10],
            'missing_size': miss_size[:10],
        },
        'detected_cols': {
            'weight': c_wt, 'len': c_len, 'wid': c_wid, 'hei': c_hei,
            'de_price': c_price, 'image_link_cols': img_cols,
        },
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--folder', required=True)
    ap.add_argument('--site', default=None, help='亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）')
    ap.add_argument('--ext', default='.xls,.xlsx')
    ap.add_argument('--out', default=None, help='可选：把 JSON 报告写入文件（UTF-8）')
    ap.add_argument('--summary', action='store_true', help='打印人类可读摘要而非纯 JSON')
    args = ap.parse_args()
    site_code, price_re, color_cands = _load_site_cfg(args.site)

    exts = {e.strip().lower() for e in args.ext.split(',') if e.strip()}
    folder = os.path.abspath(args.folder)
    if not os.path.isdir(folder):
        print(f'目录不存在: {folder}', file=sys.stderr)
        return 2

    items = []
    for name in sorted(os.listdir(folder)):
        p = os.path.join(folder, name)
        ext = os.path.splitext(name)[1].lower()
        if not os.path.isfile(p) or ext not in exts:
            continue
        if name.startswith('~$'):
            continue
        try:
            sheet_name, all_rows, raw_bytes, kind = load_ws_readonly(p)
        except Exception as e:
            items.append({'file': name, 'error': f'{type(e).__name__}: {e}'})
            continue

        if not all_rows:
            items.append({'file': name, 'sheet': sheet_name, 'cols': 0, 'data_rows': 0, 'error': '工作表为空'})
            continue

        header = list(all_rows[0])
        c_sku = col_of(header, ['SKU', 'Seller SKU', 'MSKU', '商品编码'])
        c_par = col_of(header, ['父SKU', '父 SKU', 'Parent SKU', '父体SKU'])
        c_name = col_of(header, ['产品名称', '中文品名', '商品名称'])
        c_type = col_of(header, ['产品类型'])
        c_title = col_of(header, ['产品标题', '英文标题'])
        c_color = col_of(header, color_cands)
        c_size = col_of(header, ['尺寸', 'Size', 'size'])

        data_rows = []
        skus = []
        for idx, row in enumerate(all_rows[1:], start=2):
            v = cell_val(row, c_sku) if c_sku else None
            sv = norm(v)
            if not sv:
                continue
            data_rows.append((idx, row))
            skus.append(sv)

        ic, col_dist = scan_zip_image_anchors(raw_bytes, sheet_name)
        first_row = data_rows[0][1] if data_rows else []
        risks = compute_de_risks(header, data_rows, c_sku, c_par, c_color, c_size, price_re=price_re, site_code=site_code) if c_sku else {'error': '未找到 SKU 列'}

        items.append({
            'file': name,
            'sheet': sheet_name,
            'cols': len(header),
            'data_rows': len(skus),
            'skus': skus,
            'sku': skus[0] if skus else '',
            'product_name': norm(cell_val(first_row, c_name)) if (c_name and first_row) else '',
            'product_type': norm(cell_val(first_row, c_type)) if (c_type and first_row) else '',
            'title': norm(cell_val(first_row, c_title))[:80] if (c_title and first_row) else '',
            'images': sum(ic.values()),
            'images_in_data_rows': sum(v for k, v in ic.items() if k >= 2),
            'image_anchor_cols': {str(k): v for k, v in sorted(col_dist.items())},
            'is_xlsx_disguised_as_xls': (ext == '.xls' and kind == 'xlsx_zip'),
            'file_bytes': len(raw_bytes),
            'risks': risks,
        })

    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, 'w', encoding='utf-8') as fh:
            json.dump(items, fh, ensure_ascii=False, indent=2)

    if args.summary:
        for it in items:
            if it.get('error'):
                print(f"[ERROR] {it['file']}: {it['error']}")
                continue
            rk = it.get('risks', {})
            tag = ' (.xls实为.xlsx)' if it.get('is_xlsx_disguised_as_xls') else ''
            print(
                f"{it['file']}{tag} | 行={it['data_rows']} 列={it['cols']} "
                f"父={rk.get('parents', '?')} 子={rk.get('children', '?')} 图={it['images']} | "
                f"缺重={rk.get('missing_weight', '?')} 缺尺={rk.get('missing_dims', '?')} "
                f"缺价={rk.get('missing_de_price', '?')} 缺图链={rk.get('missing_image_links', '?')} "
                f"重SKU={rk.get('duplicate_skus', '?')} 变体冲突={rk.get('variant_conflicts', '?')}"
            )
    else:
        print(json.dumps(items, ensure_ascii=False, indent=1))
    return 0


if __name__ == '__main__':
    sys.exit(main())
