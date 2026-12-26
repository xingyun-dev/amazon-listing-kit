# -*- coding: utf-8 -*-
"""修 18448（父体缺 item_length_description）+ 顺带清 90193（size_to 与 size 重复）。

用法:
  python3 fix_parent_length_desc.py --upload 261117DE加热马甲.xlsm --out 输出.xlsm
行为（XML 级补丁，保留宏/校验/格式）:
  1) 清空 apparel_size.size_to 中与 size 相同的值（仅子体行）
  2) 给 parentage_level=Eltern 且 item_length_description 为空的行补允许值（默认 Standardlänge）
"""
import argparse, io, re, zipfile
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--upload', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--sheet', default='Vorlage')
    ap.add_argument('--value', default='Standardlänge')
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.upload, read_only=True, data_only=True)
    ws = wb[a.sheet]
    rows = list(ws.iter_rows(values_only=True))
    h4, h5 = rows[3], rows[4]
    def _clean(x):
        return re.sub(r'\[[^\]]*\]', '', str(x or '')).strip()
    size_c = next(j for j, x in enumerate(h5, 1) if _clean(x).endswith('.size'))
    to_c = next(j for j, x in enumerate(h5, 1) if _clean(x).endswith('.size_to'))
    len_c = next(j for j, x in enumerate(h5, 1) if 'item_length_description' in _clean(x))
    lvl_c = next(j for j, x in enumerate(h5, 1) if 'parentage_level' in _clean(x))
    L_to, L_len = get_column_letter(to_c), get_column_letter(len_c)
    data = rows[6:]
    clear_rows, fill_rows = [], []
    for i, r in enumerate(data, start=7):
        s = str(r[size_c - 1] or '').strip()
        t = str(r[to_c - 1] or '').strip()
        if s and s == t:
            clear_rows.append(i)
        if str(r[lvl_c - 1] or '') == 'Eltern' and not str(r[len_c - 1] or '').strip():
            fill_rows.append(i)
    wb.close()

    with zipfile.ZipFile(a.upload) as z:
        wbx = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        rid = re.search(r'<sheet[^>]*name="%s"[^>]*r:id="(rId\d+)"' % a.sheet, wbx).group(1)
        target = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels).group(1)
        t = target.lstrip('/')
        sheet_path = t if t.startswith('xl/') else 'xl/' + t
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    files = {i.filename: d for i, d in items}
    xml = files[sheet_path].decode('utf-8')

    sst = files['xl/sharedStrings.xml'].decode('utf-8')
    sis = re.findall(r'<si>(.*?)</si>', sst, re.S)
    idx = next((i for i, s in enumerate(sis) if '<t>%s</t>' % a.value in s), None)
    if idx is None:
        raise SystemExit('共享字符串里没有「%s」，请换成模板允许值' % a.value)

    def span(n):
        return re.search(r'<row r="%d"[^>]*>.*?</row>' % n, xml, re.S)

    for n in clear_rows:
        m = span(n)
        blk = m.group(0)
        new = re.sub(r'<c r="%s%d"([^>]*?)(?:/>|>(?:<v>[^<]*</v>|<is>.*?</is>)</c>)' % (L_to, n),
                     lambda mm: '<c r="%s%d"%s/>' % (L_to, n, re.sub(r' t="[^"]*"', '', mm.group(1))),
                     blk, flags=re.S)
        xml = xml[:m.start()] + new + xml[m.end():]

    for n in fill_rows:
        m = span(n)
        blk = m.group(0)
        cell = '<c r="%s%d" s="10" t="s"><v>%d</v></c>' % (L_len, n, idx)
        if re.search(r'<c r="%s%d"' % (L_len, n), blk):
            new = re.sub(r'<c r="%s%d"[^>]*?(?:/>|>.*?</c>)' % (L_len, n), cell, blk, flags=re.S)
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
    open(a.out, 'wb').write(buf.getvalue())
    print(f'清空 {L_to}（size_to）{len(clear_rows)} 格；补 {L_len}（item_length_description）{len(fill_rows)} 行 -> {a.out}')


if __name__ == '__main__':
    main()
