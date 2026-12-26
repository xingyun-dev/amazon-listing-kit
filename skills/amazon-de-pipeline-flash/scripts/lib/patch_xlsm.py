"""按单元格值填充 flat file 模板的 Vorlage 表，其余部件（其它 sheet、图片、样式、校验）原样保留。

做法：直接改 xlsx/xlsm 包里 Vorlage 表的 sheet XML，只重写 sheetData 中数据行的部分，
其余 zip 条目按原字节复制，因此说明页、内嵌截图、列宽、下拉校验、共享字符串都不会被动。
"""
import re
import zipfile
from xml.sax.saxutils import escape


def col_letter(idx):
    s = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s = chr(65 + rem) + s
    return s


def resolve_sheet_path(z, sheet_name):
    import xml.etree.ElementTree as ET
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    m = re.search(r'<sheet[^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(sheet_name), wb)
    if not m:
        raise KeyError(f"工作簿里没有 {sheet_name} 表")
    rid = m.group(1)
    target = None
    root = ET.fromstring(rels)
    for elem in root:
        if elem.attrib.get("Id") == rid:
            target = elem.attrib.get("Target")
            break
    if not target:
        raise KeyError(f"找不到 {sheet_name} 的关系目标")
    target = target[1:] if target.startswith("/") else "xl/" + target
    return target.replace("xl/xl/", "xl/")


def num_text(v):
    if isinstance(v, int):
        return str(v)
    f = float(v)
    if f == int(f):
        return str(int(f))
    return repr(round(f, 6))


def cell_xml(ref, value, style):
    s = f' s="{style}"' if style else ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s}><v>{num_text(value)}</v></c>'
    text = escape(str(value))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def fill_sheet(template_path, out_path, sheet_name, data_row, grid):
    """grid: {row_index: {col_index: value}}，行号从 data_row 起。"""
    with zipfile.ZipFile(template_path) as z:
        parts = [(info, z.read(info.filename)) for info in z.infolist()]
        target = resolve_sheet_path(z, sheet_name)
        xml = z.read(target).decode("utf-8")

    m = re.search(r"(<sheetData[^>]*>)(.*?)(</sheetData>)", xml, re.S)
    if not m:
        raise KeyError("sheet XML 里没有 sheetData")
    head0, body, tail0 = xml[: m.start()], m.group(2), xml[m.end():]
    sheet_data_open = m.group(1)

    rows = []
    for rm in re.finditer(r'<row\b[^>]*r="(\d+)"[^>]*(?:/>|>.*?</row>)', body, re.S):
        rows.append((int(rm.group(1)), rm.group(0)))
    rows.sort(key=lambda x: x[0])

    # 数据行沿用示例行（第 6 行）的行属性与单元格样式
    style_map = {}
    row_attrs = 'spans="1:%d" ht="12.75"'
    for rm in re.finditer(r'<row\b[^>]*r="6"[^>]*>(.*?)</row>', body, re.S):
        inner = rm.group(1)
        for cm in re.finditer(r'<c\b[^>]*>', inner):
            tag = cm.group(0)
            ref = re.search(r'r="([A-Z]+)6"', tag)
            sty = re.search(r'\bs="(\d+)"', tag)
            if ref and sty:
                style_map[ref.group(1)] = sty.group(1)
        opener = re.match(r"<row\b[^>]*>", rm.group(0)).group(0)
        spans = re.search(r'spans="([^"]+)"', opener)
        ht = re.search(r'ht="([^"]+)"', opener)
        row_attrs = 'spans="%s"%s' % (spans.group(1) if spans else "1:1", f' ht="{ht.group(1)}"' if ht else "")

    default_style = style_map.get("A") or None
    max_col = max((c for cells in grid.values() for c in cells), default=0)

    keep = [raw for idx, raw in rows if idx < data_row]
    new_rows = []
    for idx in sorted(grid):
        cells = grid[idx]
        inner = "".join(
            cell_xml(f"{col_letter(c)}{idx}", v, style_map.get(col_letter(c), default_style))
            for c, v in sorted(cells.items())
            if v not in (None, "")
        )
        if inner:
            attrs = row_attrs
            if "spans" in attrs and max_col:
                attrs = re.sub(r'spans="[^"]+"', f'spans="1:{max_col}"', attrs)
            new_rows.append(f"<row r=\"{idx}\" {attrs}>{inner}</row>")

    sheet_data = sheet_data_open + "".join(keep) + "".join(new_rows) + "</sheetData>"
    new_xml = head0 + sheet_data + tail0

    last_row = max(grid) if grid else data_row
    old_dim = re.search(r'<dimension ref="([^"]+)"', xml)
    extent_col = col_letter(max_col)
    if old_dim:
        mcol = re.match(r"([A-Z]+)\d*$", old_dim.group(1).split(":")[-1])
        if mcol:
            extent_col = mcol.group(1)
    dim_ref = f"A1:{extent_col}{last_row}"
    new_xml = re.sub(r'<dimension ref="[^"]+"\s*/?>', f'<dimension ref="{dim_ref}" />', new_xml, count=1)

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in parts:
            if info.filename == target:
                data = new_xml.encode("utf-8")
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = info.compress_type
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)

    return {"sheet": target, "rows": len(new_rows), "dimension": dim_ref}
