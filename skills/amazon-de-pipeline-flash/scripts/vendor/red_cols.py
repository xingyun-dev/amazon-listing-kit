#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""列出上架模板「可能出红框」的列（给 red_frame_check.ps1 -ColsFile 用）。

原理：红框不是静态格式，而是 conditionalFormatting 引用的 dxf。
模板的 dxf 只有十几个，其中只有少数几个带红色边框/填充；与这些 dxfId 绑定的列才可能出红框，
其余列不可能出红（261215DE 的 COORDINATED_OUTFIT 模板：298 列里只有 130 列挂了红框 dxf，省 2.3 倍时间）。

用法：
    python red_cols.py <模板.xlsm> [--sheet Vorlage] [--out red_cols.txt] [--json]

输出（stdout）：
    RED_DXF=[3, 9]  ALL4=True        # 红框 dxf 编号；ALL4 表示四条边同色（可用 -Fast 只读一条边）
    COLS=130
    1,5,6,7,9,...                    # 逗号分隔的列号，可直接喂 -ColsFile
"""
import sys, re, json, zipfile, argparse
import xml.etree.ElementTree as ET

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'


def col_letters_to_index(letters):
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def is_red_rgb(rgb):
    """rgb 形如 FFFF0000（ARGB）。红：R>=150 且 G<=100 且 B<=100。"""
    if not rgb:
        return False
    s = rgb.strip()
    if len(s) == 8:
        s = s[2:]
    if len(s) != 6:
        return False
    try:
        r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return False
    return r >= 150 and g <= 100 and b <= 100


TEMPLATE_SHEET_CANDS = (
    'Vorlage', 'Template', 'Modèle', 'Modele', 'Modello', 'Plantilla', 'テンプレート',
)


def list_wb_sheets(z):
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    return [s.get('name') for s in wb.iter('{%s}sheet' % NS_MAIN) if s.get('name')]


def resolve_template_sheet(z, sheet_name=''):
    """若未指定或指定表不存在，按本地化模板表名自动定位。"""
    names = list_wb_sheets(z)
    if sheet_name and sheet_name in names:
        return sheet_name
    for cand in TEMPLATE_SHEET_CANDS:
        if cand in names:
            return cand
    low = {n.strip().lower(): n for n in names}
    for cand in TEMPLATE_SHEET_CANDS:
        hit = low.get(cand.strip().lower())
        if hit:
            return hit
    for n in names:
        nl = n.strip().lower()
        if any(c.lower() in nl for c in TEMPLATE_SHEET_CANDS):
            return n
    raise SystemExit('找不到模板主工作表（已尝试 %s），实际表名: %s' % (', '.join(TEMPLATE_SHEET_CANDS), names))


def sheet_path_from_wb(z, sheet_name=''):
    target_name = resolve_template_sheet(z, sheet_name)
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rid = None
    for s in wb.iter('{%s}sheet' % NS_MAIN):
        if s.get('name') == target_name:
            rid = s.get('{%s}id' % NS_REL)
            break
    if rid is None:
        raise SystemExit('找不到工作表: %s' % target_name)
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    for rel in rels.iter('{%s}Relationship' % NS_PKG_REL):
        if rel.get('Id') == rid:
            t = rel.get('Target')
            t = t.lstrip('/')
            if t.startswith('xl/'):
                return t
            return 'xl/' + t
    raise SystemExit('找不到工作表关系: %s' % rid)


def red_dxf_ids(z):
    """返回 (红框 dxfId 集合, 是否四边同色)。"""
    st = ET.fromstring(z.read('xl/styles.xml'))
    dxfs_el = st.find('{%s}dxfs' % NS_MAIN)
    red = set()
    all4 = True
    if dxfs_el is None:
        return red, all4
    for idx, dxf in enumerate(dxfs_el.findall('{%s}dxf' % NS_MAIN)):
        reds = []
        borders = dxf.find('{%s}border' % NS_MAIN)
        if borders is not None:
            for side in ('left', 'right', 'top', 'bottom'):
                el = borders.find('{%s}%s' % (NS_MAIN, side))
                if el is None:
                    continue
                c = el.find('{%s}color' % NS_MAIN)
                if c is not None and is_red_rgb(c.get('rgb')):
                    reds.append(side)
            if reds and len(reds) < 4:
                all4 = False
        fill = dxf.find('{%s}fill' % NS_MAIN)
        if fill is not None:
            for tag in ('fgColor', 'bgColor'):
                c = fill.find('.//{%s}%s' % (NS_MAIN, tag))
                if c is not None and is_red_rgb(c.get('rgb')):
                    reds.append('fill')
        if reds:
            red.add(idx)
    return red, all4


def red_columns(z, sheet_xml, red_ids):
    cols = set()
    root = ET.fromstring(z.read(sheet_xml))
    for cf in root.iter('{%s}conditionalFormatting' % NS_MAIN):
        dxf_ids = set()
        for rule in cf.findall('{%s}cfRule' % NS_MAIN):
            d = rule.get('dxfId')
            if d is not None:
                dxf_ids.add(int(d))
        if not (dxf_ids & red_ids):
            continue
        sq = (cf.get('sqref') or '').strip()
        for part in sq.split():
            m = re.match(r'\$?([A-Z]+)\$?\d+(?::\$?([A-Z]+)\$?\d+)?', part)
            if m:
                c1 = col_letters_to_index(m.group(1))
                c2 = col_letters_to_index(m.group(2)) if m.group(2) else c1
                for c in range(min(c1, c2), max(c1, c2) + 1):
                    cols.add(c)
    return sorted(cols)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('xlsm')
    ap.add_argument('--sheet', default='')
    ap.add_argument('--out', default='')
    ap.add_argument('--json', action='store_true')
    a = ap.parse_args()

    with zipfile.ZipFile(a.xlsm) as z:
        sheet_name = resolve_template_sheet(z, a.sheet)
        sheet_xml = sheet_path_from_wb(z, sheet_name)
        red_ids, all4 = red_dxf_ids(z)
        cols = red_columns(z, sheet_xml, red_ids)

    if a.json:
        print(json.dumps({'sheet': sheet_name, 'sheet_xml': sheet_xml, 'red_dxf': sorted(red_ids), 'all4_edges': all4,
                          'n_cols': len(cols), 'cols': cols}, ensure_ascii=False))
    else:
        print('RED_DXF=%s  ALL4=%s' % (sorted(red_ids), all4))
        print('COLS=%d' % len(cols))
        print(','.join(str(c) for c in cols))
    if a.out:
        with open(a.out, 'w', encoding='utf-8') as f:
            f.write(','.join(str(c) for c in cols))
        print('written: %s' % a.out, file=sys.stderr)


if __name__ == '__main__':
    main()
