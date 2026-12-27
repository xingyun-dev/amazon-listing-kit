# -*- coding: utf-8 -*-
"""修 18448（父体缺 item_length_description）+ 顺带清 90193（size_to 与 size 重复）。

用法:
  python3 fix_parent_length_desc.py --upload 261117DE加热马甲.xlsm --out 输出.xlsm
行为（XML 级补丁，保留宏/校验/格式）:
  1) 清空 apparel_size.size_to 中与 size 相同的值（仅子体行）
  2) 给 parentage_level=Eltern 且 item_length_description 为空的行补允许值（默认 Standardlänge）
"""
import argparse, io, re, sys, zipfile
from xml.sax.saxutils import escape as xml_escape
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

TEMPLATE_CANDS = ('Vorlage', 'Template', 'Modèle', 'Modele', 'Modello', 'Plantilla', 'テンプレート')
PARENT_VALS = {'eltern', 'parent', '親', 'padre'}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--upload', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--sheet', default=None, help='工作表名（默认自动识别 Vorlage/Template/Modèle/テンプレート 等）')
    ap.add_argument('--value', default='Standardlänge')
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.upload, read_only=True, data_only=True)
    try:
        if a.sheet:
            if a.sheet not in wb.sheetnames:
                raise SystemExit(f'找不到工作表：{a.sheet}（可选：{wb.sheetnames}）')
            sheet_name = a.sheet
        else:
            sheet_name = next((s for s in TEMPLATE_CANDS if s in wb.sheetnames), wb.sheetnames[0])
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if len(rows) < 6:
        raise SystemExit(f'工作表行数不足（至少需要 6 行表头）：{sheet_name}')
    h5 = rows[4]

    def _clean(x):
        return re.sub(r'\[[^\]]*\]', '', str(x or '')).strip()

    size_c = next((j for j, x in enumerate(h5, 1) if _clean(x).endswith('.size')), None)
    to_c = next((j for j, x in enumerate(h5, 1) if _clean(x).endswith('.size_to')), None)
    len_c = next((j for j, x in enumerate(h5, 1) if 'item_length_description' in _clean(x)), None)
    lvl_c = next((j for j, x in enumerate(h5, 1) if 'parentage_level' in _clean(x)), None)
    missing = [n for n, c in [('parentage_level', lvl_c), ('item_length_description', len_c)] if c is None]
    if missing:
        raise SystemExit(f'模板第 5 行缺少必需 API 列：{", ".join(missing)}')

    L_to = get_column_letter(to_c) if to_c else None
    L_len = get_column_letter(len_c)
    data = rows[6:]
    clear_rows, fill_rows = [], []
    for i, r in enumerate(data, start=7):
        if size_c and to_c:
            s = str(r[size_c - 1] or '').strip() if size_c - 1 < len(r) else ''
            t = str(r[to_c - 1] or '').strip() if to_c - 1 < len(r) else ''
            if s and s == t:
                clear_rows.append(i)
        lvl_val = str(r[lvl_c - 1] or '').strip().lower() if lvl_c - 1 < len(r) else ''
        len_val = str(r[len_c - 1] or '').strip() if len_c - 1 < len(r) else ''
        if lvl_val in PARENT_VALS and not len_val:
            fill_rows.append(i)

    import xml.etree.ElementTree as ET
    ns_main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ns_rel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    with zipfile.ZipFile(a.upload) as z:
        wb_root = ET.fromstring(z.read('xl/workbook.xml'))
        rels_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rid = None
        for sh in wb_root.findall(f'.//{{{ns_main}}}sheet'):
            if sh.attrib.get('name') == sheet_name:
                rid = sh.attrib.get(f'{{{ns_r}}}id')
                break
        if not rid:
            raise SystemExit(f'workbook.xml 中未找到工作表：{sheet_name}')
        target = None
        for rel in rels_root.findall(f'{{{ns_rel}}}Relationship'):
            if rel.attrib.get('Id') == rid:
                target = rel.attrib.get('Target')
                break
        if not target:
            raise SystemExit(f'workbook.xml.rels 中未找到关系：{rid}')
        t = target.lstrip('/')
        sheet_path = t if t.startswith('xl/') else 'xl/' + t
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    files = {i.filename: d for i, d in items}
    xml = files[sheet_path].decode('utf-8')

    use_inline = False
    idx = None
    if 'xl/sharedStrings.xml' in files:
        sst = files['xl/sharedStrings.xml'].decode('utf-8')
        sis = re.findall(r'<si>(.*?)</si>', sst, re.S)
        target_esc = xml_escape(a.value)
        idx = next(
            (i for i, s in enumerate(sis)
             if re.search(r'<t(?:\s[^>]*)?>' + re.escape(target_esc) + r'</t>', s)),
            None,
        )
        if idx is None and fill_rows:
            use_inline = True
    elif fill_rows:
        use_inline = True

    def span(n):
        return re.search(r'<row r="%d"[^>]*>.*?</row>' % n, xml, re.S)

    for n in clear_rows:
        m = span(n)
        if not m:
            continue
        blk = m.group(0)
        new = re.sub(r'<c r="%s%d"([^>]*?)(?:/>|>(?:<v>[^<]*</v>|<is>.*?</is>)</c>)' % (L_to, n),
                     lambda mm: '<c r="%s%d"%s/>' % (L_to, n, re.sub(r' t="[^"]*"', '', mm.group(1))),
                     blk, flags=re.S)
        xml = xml[:m.start()] + new + xml[m.end():]

    for n in fill_rows:
        m = span(n)
        if not m:
            continue
        blk = m.group(0)
        m_old = re.search(r'<c r="%s%d"([^>]*?)(?:/>|>.*?</c>)' % (L_len, n), blk, re.S)
        style_attr = ''
        if m_old:
            sm = re.search(r'\bs="(\d+)"', m_old.group(1))
            if sm:
                style_attr = ' s="%s"' % sm.group(1)
        if use_inline:
            cell = '<c r="%s%d"%s t="inlineStr"><is><t>%s</t></is></c>' % (L_len, n, style_attr, xml_escape(a.value))
        else:
            cell = '<c r="%s%d"%s t="s"><v>%d</v></c>' % (L_len, n, style_attr, idx)
        if m_old:
            new = blk[:m_old.start()] + cell + blk[m_old.end():]
        else:
            cells = re.findall(r'<c r="[A-Z]+\d+"[^>]*?(?:/>|>.*?</c>)', blk, re.S)
            pos = next((k for k, c in enumerate(cells)
                        if column_index_from_string(re.match(r'<c r="([A-Z]+)', c).group(1)) > len_c),
                       len(cells))
            new = blk.replace(cells[pos], cell + cells[pos], 1) if pos < len(cells) \
                else blk.replace('</row>', cell + '</row>', 1)
        xml = xml[:m.start()] + new + xml[m.end():]

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it, d in items:
            zo.writestr(it, xml.encode('utf-8') if it.filename == sheet_path else d)
    with open(a.out, 'wb') as fout:
        fout.write(buf.getvalue())
    print(f'清空 {L_to or "-"}（size_to）{len(clear_rows)} 格；补 {L_len}（item_length_description）{len(fill_rows)} 行 -> {a.out}')


if __name__ == '__main__':
    main()
