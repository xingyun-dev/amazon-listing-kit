#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""体检 ERP 导出的产品表：列填充率、父子 SKU 结构、组内一致性、亚马逊多站点运营前置风控。

用法:
  python3 audit_table.py book.xlsx [--site DE] [--sheet Sheet0] [--json report.json]
      [--out-md report.md] [--compare "重量(g),尺寸"] [--color-col 亚马逊德国站颜色]

输出为可直接转述给人的分段报告，同时可写出 JSON / Markdown 供后续脚本使用。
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

warnings.filterwarnings("ignore")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ZIP_MAGIC = b"PK\x03\x04"
OLE_MAGIC = b"\xd0\xcf\x11\xe0"
DE_PRICE_RE = re.compile(r"(?:DE:20%利润价格|亚马逊-DE|亚马逊德国站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))", re.I)

_PRICE_CURRENCY_RE = re.compile(
    r"(?:CA\$|AU\$|US\$|C\$|A\$|EUR|USD|GBP|JPY|CAD|AUD|€|\$|£|¥|￥|円)",
    re.I,
)
_PRICE_TOKEN_RE = re.compile(r"-?(?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,])")

_FALLBACK_SITE_SPECS = {
    "DE": {
        "code": "DE", "name_zh": "德国站", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:DE:20%利润价格|亚马逊-DE|亚马逊德国站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊德国站颜色", "德国站颜色", "颜色", "color", "Color", "Farbe"],
    },
    "US": {
        "code": "US", "name_zh": "美国站", "currency": "USD", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:US:20%利润价格|亚马逊-US|亚马逊美国站?建议价?)[：:][ \t]*(?:USD|US\$|\$)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:USD|US\$|\$)?(?![ \t]*(?:EUR|GBP|JPY|CAD|AUD|€|£|¥|￥|円|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊美国站颜色", "美国站颜色", "颜色", "Color", "color", "Farbe"],
    },
    "UK": {
        "code": "UK", "name_zh": "英国站", "currency": "GBP", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:UK:20%利润价格|GB:20%利润价格|亚马逊-UK|亚马逊-GB|亚马逊英国站?建议价?)[：:][ \t]*(?:GBP|£)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:GBP|£)?(?![ \t]*(?:EUR|USD|US\$|JPY|CAD|AUD|€|\$|¥|￥|円|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊英国站颜色", "英国站颜色", "颜色", "Colour", "Color", "color", "Farbe"],
    },
    "FR": {
        "code": "FR", "name_zh": "法国站", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:FR:20%利润价格|亚马逊-FR|亚马逊法国站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊法国站颜色", "法国站颜色", "颜色", "Couleur", "Color", "color", "Farbe"],
    },
    "IT": {
        "code": "IT", "name_zh": "意大利站", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:IT:20%利润价格|亚马逊-IT|亚马逊意大利站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊意大利站颜色", "意大利站颜色", "颜色", "Colore", "Color", "color", "Farbe"],
    },
    "ES": {
        "code": "ES", "name_zh": "西班牙站", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:ES:20%利润价格|亚马逊-ES|亚马逊西班牙站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊西班牙站颜色", "西班牙站颜色", "颜色", "Color", "color", "Farbe"],
    },
    "JP": {
        "code": "JP", "name_zh": "日本站", "currency": "JPY", "currency_decimals": 0, "default_tail": 0,
        "price_regex": r"(?:JP:20%利润价格|亚马逊-JP|亚马逊日本站?建议价?)[：:][ \t]*(?:JPY|¥|￥)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:JPY|¥|￥|円)?(?![ \t]*(?:EUR|USD|US\$|GBP|CAD|AUD|€|\$|£|CA\$|AU\$|C\$|A\$))",
        "color_column_cands": ["亚马逊日本站颜色", "日本站颜色", "颜色", "カラー", "色", "Color", "color", "Farbe"],
    },
    "CA": {
        "code": "CA", "name_zh": "加拿大站", "currency": "CAD", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:CA:20%利润价格|亚马逊-CA|亚马逊加拿大站?建议价?)[：:][ \t]*(?:CAD|CA\$|C\$|\$)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:CAD|CA\$|C\$|\$)?(?![ \t]*(?:EUR|USD|US\$|GBP|JPY|AUD|€|£|¥|￥|円|AU\$|A\$))",
        "color_column_cands": ["亚马逊加拿大站颜色", "加拿大站颜色", "颜色", "Color", "Colour", "color", "Farbe"],
    },
    "AU": {
        "code": "AU", "name_zh": "澳大利亚站", "currency": "AUD", "currency_decimals": 2, "default_tail": 0.98,
        "price_regex": r"(?:AU:20%利润价格|亚马逊-AU|亚马逊澳大利亚站?建议价?|亚马逊澳洲站?建议价?)[：:][ \t]*(?:AUD|AU\$|A\$|\$)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:AUD|AU\$|A\$|\$)?(?![ \t]*(?:EUR|USD|US\$|GBP|JPY|CAD|€|£|¥|￥|円|CA\$|C\$))",
        "color_column_cands": ["亚马逊澳大利亚站颜色", "亚马逊澳洲站颜色", "澳大利亚站颜色", "澳洲站颜色", "颜色", "Colour", "Color", "color", "Farbe"],
    },
}


def parse_price_number(s, currency="", currency_decimals=2, european_thousands=None, warn=False):
    """统一解析欧/英式千分位与小数价格字符串为 float。

    支持：1,980 -> 1980.0；1,299.00 -> 1299.0；19,99 -> 19.99；
          1.299,00 -> 1299.0；19,99 € -> 19.99；1.299 -> 1299.0（仅当
          currency_decimals==0 或欧式千分位规则启用时，不误伤普通小数 19.99）。
    """
    if s is None or isinstance(s, bool):
        return None
    if isinstance(s, (int, float)):
        val = float(s)
    else:
        raw = str(s).strip().replace("\xa0", " ")
        if not raw:
            return None
        cleaned = _PRICE_CURRENCY_RE.sub("", raw).replace(" ", "")
        m = _PRICE_TOKEN_RE.search(cleaned)
        if not m:
            return None
        tok = m.group(0)
        cur_up = str(currency or "").strip().upper()
        use_eu_thousands = (
            european_thousands
            if european_thousands is not None
            else (int(currency_decimals) == 0 or cur_up == "EUR")
        )
        if "," in tok and "." in tok:
            if tok.rfind(",") > tok.rfind("."):
                tok = tok.replace(".", "").replace(",", ".")
            else:
                tok = tok.replace(",", "")
        elif "," in tok:
            if tok.count(",") > 1 or re.match(r"^-?\d{1,3},\d{3}$", tok):
                tok = tok.replace(",", "")
            elif re.match(r"^-?\d+,\d{1,2}$", tok):
                tok = tok.replace(",", ".")
            else:
                tok = tok.replace(",", "")
        elif "." in tok:
            if tok.count(".") > 1:
                tok = tok.replace(".", "")
            elif use_eu_thousands and re.match(r"^-?\d{1,3}\.\d{3}$", tok):
                tok = tok.replace(".", "")
        try:
            val = float(tok)
        except ValueError:
            return None
    if warn:
        cur_up = str(currency or "").strip().upper()
        threshold = 100.0 if cur_up == "JPY" or int(currency_decimals) == 0 else 1.0
        if val < threshold:
            print(
                f"[警告] 解析价格偏低：{s!r} -> {val}（币种 {cur_up or '默认'} 合理阈值 >= {threshold:g}），"
                "请核对千分位/小数点或币种格式。",
                file=sys.stderr,
            )
    return val


def _load_site_profile(site=None):
    here = Path(__file__).resolve()
    candidates = [here.parent / "lib" / "site_profile.py", here.parent.parent / "lib" / "site_profile.py"]
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / "amazon-de-pipeline-flash" / "scripts" / "lib" / "site_profile.py")
    for p in candidates:
        if p.is_file():
            spec = importlib.util.spec_from_file_location("_flash_site_profile", str(p))
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod.load_site_profile(site=site)
    code = (str(site).strip().upper() if site else "DE")
    code = "UK" if code == "GB" else code
    if code not in _FALLBACK_SITE_SPECS:
        raise ValueError(f"不支持的站点代码: {site!r}（可选: {', '.join(_FALLBACK_SITE_SPECS)}）")
    return dict(_FALLBACK_SITE_SPECS[code])


SKU_CANDS = ("SKU", "sku", "Seller SKU", "MSKU", "商品编码")
PARENT_CANDS = ("父SKU", "父 SKU", "Parent SKU", "parent sku", "父体SKU")
COLOR_CANDS = ("亚马逊德国站颜色", "颜色", "color", "Color", "Farbe")
SIZE_CANDS = ("尺寸", "Size", "size")
WEIGHT_CANDS = ("重量(g)", "重量", "Weight")
LEN_CANDS = ("长", "包装长", "Length")
WID_CANDS = ("宽", "包装宽", "Width")
HEI_CANDS = ("高", "包装高", "Height")
PRICE_CANDS = ("亚马逊建议价", "DE建议价", "建议价")
IGNORE_FOR_GROUP = {
    "产品名称", "SKU", "父SKU", "自定义SKU", "自定义父SKU", "产品标题",
    "亚马逊德国站颜色", "库存", "在途库存", "缺货", "剩余库存", "剩余库存天数",
    "在途库存天数", "30天退款率", "亚马逊建议价",
}


def norm(v):
    return "" if v is None else str(v).strip()


def cell_at(row, idx):
    if idx is None or idx < 0 or idx >= len(row):
        return None
    return row[idx]


def to_pos_float(v):
    s = norm(v)
    if not s:
        return None
    try:
        num = float(s)
        return num if num > 0 else None
    except ValueError:
        m = re.search(r"[\d.]+", s)
        if m:
            try:
                num = float(m.group(0))
                return num if num > 0 else None
            except ValueError:
                return None
    return None


def scan_zip_image_anchors(raw_bytes, sheet_name):
    """快速从 xlsx zip 的 drawing*.xml 读取浮动图片锚点统计，不解压图片字节。"""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    total = 0
    one_cell = 0
    two_cell = 0
    col_dist = {}
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            names = set(zf.namelist())
            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            wb_rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rid_map = {el.attrib["Id"]: el.attrib["Target"] for el in wb_rels.findall(f"{{{ns_rel}}}Relationship")}
            sheet_target = None
            for sh in wb_root.findall(f".//{{{ns_main}}}sheet"):
                if sh.attrib.get("name") == sheet_name:
                    rid = sh.attrib.get(f"{{{ns_r}}}id")
                    t = rid_map.get(rid, "")
                    sheet_target = t.lstrip("/") if t.startswith("/xl/") else posixpath.normpath(posixpath.join("xl", t))
                    break
            drawing_paths = []
            if sheet_target:
                rels_path = posixpath.join(posixpath.dirname(sheet_target), "_rels", posixpath.basename(sheet_target) + ".rels")
                if rels_path in names:
                    s_rels = ET.fromstring(zf.read(rels_path))
                    for rel in s_rels.findall(f"{{{ns_rel}}}Relationship"):
                        if "drawing" in rel.attrib.get("Type", ""):
                            t = rel.attrib["Target"]
                            dp = t.lstrip("/") if t.startswith("/xl/") else posixpath.normpath(posixpath.join(posixpath.dirname(sheet_target), t))
                            if dp in names:
                                drawing_paths.append(dp)
            for dp in drawing_paths:
                root = ET.fromstring(zf.read(dp))
                for tag in ("twoCellAnchor", "oneCellAnchor"):
                    for anc in root.findall(f"{{{ns_xdr}}}{tag}"):
                        fr = anc.find(f"{{{ns_xdr}}}from")
                        if fr is None:
                            continue
                        total += 1
                        if tag == "oneCellAnchor":
                            one_cell += 1
                        else:
                            two_cell += 1
                        c_el = fr.find(f"{{{ns_xdr}}}col")
                        if c_el is not None and c_el.text is not None:
                            c1 = str(int(c_el.text) + 1)
                            col_dist[c1] = col_dist.get(c1, 0) + 1
    except Exception:
        return {"total": 0, "one_cell": 0, "two_cell": 0, "cols": {}}
    return {
        "total": total,
        "one_cell": one_cell,
        "two_cell": two_cell,
        "cols": dict(sorted(col_dist.items(), key=lambda kv: int(kv[0]))),
    }


def load(path, sheet=None, values=True):
    with open(path, "rb") as fh:
        raw = fh.read()
    ext = os.path.splitext(path)[1].lower()
    if raw.startswith(OLE_MAGIC):
        raise ValueError("检测到真正的旧版二进制 .xls (OLE2)，当前环境未安装 xlrd，请先另存为 .xlsx")
    is_disguised_xls = (ext == ".xls" and raw.startswith(ZIP_MAGIC))
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=values)
    if sheet and sheet not in wb.sheetnames:
        wb.close()
        raise ValueError(f"找不到工作表: {sheet}（可选: {wb.sheetnames}）")
    ws = wb[sheet] if sheet else wb.worksheets[0]
    title = ws.title
    raw_rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # 保留真实 Excel 行号（跳过顶部全空行后仍按原行号计数）
    numbered = [(i + 1, list(r)) for i, r in enumerate(raw_rows)]
    while numbered and all(norm(c) == "" for c in numbered[0][1]):
        numbered.pop(0)
    return title, numbered, raw, is_disguised_xls


def find_col(header, cands):
    names = [norm(h) for h in header]
    for c in cands:
        for i, h in enumerate(names):
            if h == c:
                return i
    for c in cands:
        cl = c.lower()
        for i, h in enumerate(names):
            if h and cl in h.lower():
                return i
    return None


def find_exact_col(header, cands):
    names = [norm(h).replace("\n", "") for h in header]
    for c in cands:
        for i, h in enumerate(names):
            if h == c:
                return i
    return None


def find_image_link_cols(header):
    cols = []
    for i, h in enumerate(header):
        hn = norm(h).replace("\n", "")
        if "缩略图" in hn:
            continue
        if re.match(r"^代理链接\s*\d+$", hn) or hn in ("主图链接", "图片链接", "子图链接"):
            cols.append(i)
    return cols


def audit(path, sheet=None, compare=None, color_col=None, site=None):
    prof = _load_site_profile(site)
    site_code = prof["code"]
    currency = prof.get("currency", "EUR")
    currency_decimals = int(prof.get("currency_decimals", 0 if currency == "JPY" else 2))
    price_re = re.compile(prof["price_regex"], re.I)
    color_cands = tuple(prof.get("color_column_cands") or COLOR_CANDS)
    base_price_cands = PRICE_CANDS if site_code == "DE" else tuple(c for c in PRICE_CANDS if c != "DE建议价")
    price_cands = (f"{site_code}建议价",) + base_price_cands
    ignore_for_group = IGNORE_FOR_GROUP | set(color_cands)
    try:
        title, numbered, raw_bytes, is_disguised_xls = load(path, sheet)
    except Exception as e:
        return {"file": path, "site": site_code, "error": f"{type(e).__name__}: {e}"}

    if not numbered:
        return {"file": path, "site": site_code, "sheet": title, "rows": 0, "columns": 0, "total_columns": 0, "error": "工作表为空"}

    hdr_row_num, header = numbered[0]
    data_items = [(rno, r) for rno, r in numbered[1:] if any(norm(c) != "" for c in r)]
    n = len(data_items)
    width = len(header)
    # 忽略尾部完全无表头且全空的幽灵列（仅用于统计更准确，但保留原始 total_columns）
    eff_width = width
    while eff_width > 0 and norm(header[eff_width - 1]) == "" and all(norm(cell_at(r, eff_width - 1)) == "" for _, r in data_items):
        eff_width -= 1
    header = header[:eff_width]
    width = eff_width

    sku_i = find_exact_col(header, SKU_CANDS)
    if sku_i is None:
        sku_i = find_col(header, SKU_CANDS)
    parent_i = find_exact_col(header, PARENT_CANDS)
    if parent_i is None:
        parent_i = find_col(header, PARENT_CANDS)
    if color_col:
        color_i = find_col(header, (color_col,))
    else:
        color_i = find_exact_col(header, color_cands)
        if color_i is None:
            color_i = find_col(header, color_cands)
    size_i = find_exact_col(header, SIZE_CANDS)
    if size_i is None:
        size_i = find_col(header, SIZE_CANDS)

    weight_i = find_exact_col(header, WEIGHT_CANDS)
    len_i = find_exact_col(header, LEN_CANDS)
    wid_i = find_exact_col(header, WID_CANDS)
    hei_i = find_exact_col(header, HEI_CANDS)
    price_i = find_exact_col(header, price_cands)
    img_cols = find_image_link_cols(header)

    img_anchors = scan_zip_image_anchors(raw_bytes, title)

    report = {
        "file": path, "site": site_code, "sheet": title, "header_row": hdr_row_num, "rows": n,
        "columns": 0, "total_columns": width,
        "is_xlsx_disguised_as_xls": is_disguised_xls,
        "empty_columns": [], "partial_columns": [],
        "duplicate_skus": [], "parent_cases": [],
        "children_without_parent": [], "parents_without_children": [],
        "color_mismatch": [], "size_blank_rows": [],
        "group_inconsistent": [], "whitespace_rows": [],
        "image_anchors": img_anchors,
        "de_risks": {},
    }
    if sku_i is None:
        report["error"] = "未找到 SKU 列，无法做结构检查"
        return report

    # 列填充率（使用真实 Excel 行号）
    complete_cols = 0
    for j, h in enumerate(header):
        missing_rnos = []
        uniq_vals = set()
        for rno, r in data_items:
            v = norm(cell_at(r, j))
            if v == "":
                missing_rnos.append(rno)
            else:
                uniq_vals.add(v)
        filled_cnt = n - len(missing_rnos)
        if filled_cnt == 0:
            report["empty_columns"].append({"col": j + 1, "name": norm(h) or f"列{j+1}"})
        elif filled_cnt < n:
            report["partial_columns"].append({
                "col": j + 1, "name": norm(h) or f"列{j+1}",
                "filled": filled_cnt, "total": n,
                "missing_row_numbers": missing_rnos,
                "unique": len(uniq_vals),
            })
        else:
            complete_cols += 1
    report["columns"] = complete_cols

    seen = {}
    blank_sku_rows = []
    for rno, r in data_items:
        s = norm(cell_at(r, sku_i))
        if not s:
            blank_sku_rows.append(rno)
            continue
        if s in seen:
            report["duplicate_skus"].append([seen[s], rno, s])
        else:
            seen[s] = rno

    # 父子结构 & DE 风控体检
    parents_set = set()
    children = {}
    parent_rows_map = {}
    child_rows_map = {}
    shell_rows = []
    variant_keys = {}
    variant_conflicts = []
    missing_weight, missing_dims, missing_de_price, missing_img_links = [], [], [], []
    missing_color = []

    for rno, r in data_items:
        s = norm(cell_at(r, sku_i))
        if not s:
            continue
        p = norm(cell_at(r, parent_i)) if parent_i is not None else ""
        color = norm(cell_at(r, color_i)) if color_i is not None else ""
        size = norm(cell_at(r, size_i)) if size_i is not None else ""
        is_shell = ("," in color or "，" in color or "," in size or "，" in size)
        if is_shell:
            shell_rows.append({"row": rno, "sku": s, "color": color, "size": size})

        if p:
            children.setdefault(p, []).append(s)
            child_rows_map.setdefault(p, []).append((rno, r))
            if not is_shell and (color or size):
                vk = (p, color, size)
                if vk in variant_keys:
                    prev_rno, prev_sku = variant_keys[vk]
                    variant_conflicts.append({
                        "parent": p, "color": color, "size": size,
                        "rows": [prev_rno, rno], "skus": [prev_sku, s],
                    })
                else:
                    variant_keys[vk] = (rno, s)
        else:
            parents_set.add(s)
            parent_rows_map.setdefault(s, []).append((rno, r))

        # DE 运营风控明细
        if weight_i is not None and to_pos_float(cell_at(r, weight_i)) is None:
            missing_weight.append({"row": rno, "sku": s, "val": norm(cell_at(r, weight_i))})
        if None not in (len_i, wid_i, hei_i):
            lv, wv, hv = cell_at(r, len_i), cell_at(r, wid_i), cell_at(r, hei_i)
            if to_pos_float(lv) is None or to_pos_float(wv) is None or to_pos_float(hv) is None:
                missing_dims.append({"row": rno, "sku": s, "l": norm(lv), "w": norm(wv), "h": norm(hv)})
        if price_i is not None:
            pv = norm(cell_at(r, price_i))
            pm = price_re.search(pv)
            parsed_pv = (
                parse_price_number(pm.group(1), currency=currency, currency_decimals=currency_decimals, warn=True)
                if pm
                else None
            )
            if not pm or parsed_pv is None or parsed_pv <= 0:
                missing_de_price.append({"row": rno, "sku": s, "val": pv})
        if img_cols:
            has_http = any(norm(cell_at(r, ic)).lower().startswith(("http://", "https://")) for ic in img_cols)
            if not has_http:
                missing_img_links.append({"row": rno, "sku": s})
        if color_i is not None and not color and (p or not is_shell):
            missing_color.append({"row": rno, "sku": s})
        if size_i is not None and not size and (p or not is_shell):
            report["size_blank_rows"].append({"row": rno, "sku": s})

    report["parent_cases"] = [{"parent": p, "children": len(c)} for p, c in children.items()]
    report["children_without_parent"] = sorted(p for p in children if p not in parents_set)
    report["parents_without_children"] = sorted(p for p in parents_set if p not in children)

    # 颜色：父体颜色清单 vs 子体颜色
    if color_i is not None:
        cmap = {norm(cell_at(r, sku_i)): norm(cell_at(r, color_i)) for _, r in data_items if norm(cell_at(r, sku_i))}
        for p, kids in children.items():
            plist = [x.strip() for x in cmap.get(p, "").replace("，", ",").split(",") if x.strip()]
            kid_colors = {cmap.get(k, "") for k in kids}
            # 容忍 01# 编号前缀匹配
            kid_base = set(kid_colors)
            for kc in kid_colors:
                if "#" in kc:
                    hd, tl = kc.split("#", 1)
                    if hd.strip().isdigit():
                        kid_base.add(tl.strip())
            missing = [c for c in plist if c not in kid_base]
            if missing:
                report["color_mismatch"].append({"parent": p, "missing_colors": missing, "children": kids})

    # 组内一致性（父体与子体、子体互相之间）
    names = [norm(h) for h in header]
    if compare:
        cmp_cols = [names.index(c) for c in [x.strip() for x in compare.split(",") if x.strip()] if c in names]
    else:
        cmp_cols = [
            j for j, h in enumerate(names)
            if h not in ignore_for_group and j != sku_i
            and any(k in h for k in ("重量", "尺寸", "面料", "成分", "材质", "长", "宽", "高"))
        ]
    for p in children:
        group_rows = parent_rows_map.get(p, []) + child_rows_map.get(p, [])
        for j in cmp_cols:
            vals = {norm(cell_at(r, j)) for _, r in group_rows}
            if len(vals - {""}) > 1:
                detail = {norm(cell_at(r, sku_i)): norm(cell_at(r, j)) for _, r in group_rows}
                report["group_inconsistent"].append({"parent": p, "column": names[j], "values": detail})

    # 文本双空格
    for rno, r in data_items:
        if any("  " in norm(c) for c in r):
            report["whitespace_rows"].append({"row": rno, "sku": norm(cell_at(r, sku_i))})

    report["de_risks"] = {
        "blank_sku_rows": blank_sku_rows,
        "missing_weight_count": len(missing_weight) if weight_i is not None else -1,
        "missing_weight": missing_weight[:50],
        "missing_dims_count": len(missing_dims) if None not in (len_i, wid_i, hei_i) else -1,
        "missing_dims": missing_dims[:50],
        "missing_de_price_count": len(missing_de_price) if price_i is not None else -1,
        "missing_de_price": missing_de_price[:50],
        "missing_image_links_count": len(missing_img_links) if img_cols else -1,
        "missing_image_links": missing_img_links[:50],
        "missing_color_count": len(missing_color) if color_i is not None else -1,
        "missing_color": missing_color[:50],
        "missing_size_count": len(report["size_blank_rows"]) if size_i is not None else -1,
        "duplicate_sku_count": len(report["duplicate_skus"]),
        "variant_conflict_count": len(variant_conflicts),
        "variant_conflicts": variant_conflicts[:50],
        "orphan_parent_count": len(report["children_without_parent"]),
        "shell_row_count": len(shell_rows),
        "detected_cols": {
            "sku": sku_i + 1 if sku_i is not None else None,
            "parent": parent_i + 1 if parent_i is not None else None,
            "color": color_i + 1 if color_i is not None else None,
            "size": size_i + 1 if size_i is not None else None,
            "weight": weight_i + 1 if weight_i is not None else None,
            "dims": [c + 1 for c in (len_i, wid_i, hei_i)] if None not in (len_i, wid_i, hei_i) else None,
            "de_price": price_i + 1 if price_i is not None else None,
            "image_link_cols": [c + 1 for c in img_cols],
        },
    }
    return report


def render(rep):
    out = []
    if rep.get("error"):
        return [f"⚠️ {rep['error']}"]
    tag = " (.xls 实为 .xlsx)" if rep.get("is_xlsx_disguised_as_xls") else ""
    img_info = rep.get("image_anchors", {})
    out.append(
        f"文件: {rep['file']}{tag} | 子表: {rep['sheet']} | 数据行: {rep['rows']} | "
        f"总列: {rep['total_columns']}（满列 {rep['columns']} / 部分空 {len(rep['partial_columns'])} / 全空 {len(rep['empty_columns'])}） | "
        f"浮动图: {img_info.get('total', 0)} 张"
    )

    dr = rep.get("de_risks", {})
    site_code = rep.get("site", "DE")
    out.append(f"\n【{site_code} 运营前置风控】")
    def fmt_cnt(val, label):
        return f"  - {label}: 未检出对应列" if val == -1 else f"  - {label}: {val}" + (" ✅" if val == 0 else " ⚠️")
    out.append(fmt_cnt(dr.get("missing_weight_count", -1), "缺重量/非法重量"))
    out.append(fmt_cnt(dr.get("missing_dims_count", -1), "缺长宽高/非法尺寸"))
    out.append(fmt_cnt(dr.get("missing_de_price_count", -1), f"缺 {site_code} 建议价"))
    out.append(fmt_cnt(dr.get("missing_image_links_count", -1), "缺图片链接(HTTP)"))
    out.append(fmt_cnt(dr.get("duplicate_sku_count", 0), "SKU 重复"))
    out.append(fmt_cnt(dr.get("missing_color_count", -1), "颜色缺失"))
    out.append(fmt_cnt(dr.get("missing_size_count", -1), "尺码缺失"))
    out.append(fmt_cnt(dr.get("variant_conflict_count", 0), "同父 (颜色,尺码) 冲突(VAR_DUP)"))
    out.append(fmt_cnt(dr.get("orphan_parent_count", 0), "孤立子体父引用"))
    if dr.get("blank_sku_rows"):
        out.append(f"  - 空 SKU 行: {dr['blank_sku_rows'][:20]}")
    if dr.get("variant_conflicts"):
        for vc in dr["variant_conflicts"][:10]:
            out.append(f"    * 冲突 {vc['parent']} / ({vc['color']}, {vc['size']}): {vc['skus']} @行{vc['rows']}")

    out.append(f"\n【整列全空】{len(rep['empty_columns'])} 列")
    for c in rep["empty_columns"]:
        out.append(f"  - 第{c['col']}列 {c['name']}")
    out.append(f"\n【部分为空】{len(rep['partial_columns'])} 列")
    for c in rep["partial_columns"]:
        miss = c["missing_row_numbers"]
        miss_txt = str(miss[:15]) + (f" ... 共{len(miss)}行" if len(miss) > 15 else "")
        out.append(f"  - 第{c['col']}列 {c['name']}: {c['filled']}/{c['total']}，缺行 {miss_txt}")
    out.append(f"\n【父子结构】父体 {len(rep['parent_cases'])} 个 / 子体合计 {sum(c['children'] for c in rep['parent_cases'])} 个 / 汇总空壳行 {dr.get('shell_row_count', 0)} 行")
    if rep["parents_without_children"]:
        out.append(f"  - 无子体的父体: {rep['parents_without_children'][:20]}")
    if rep["children_without_parent"]:
        out.append(f"  - 找不到父体的子体引用: {rep['children_without_parent'][:20]}")
    if rep["duplicate_skus"]:
        out.append(f"  - 重复 SKU: {rep['duplicate_skus'][:20]}")
    if rep["color_mismatch"]:
        for m in rep["color_mismatch"][:15]:
            out.append(f"  - 颜色缺子体: {m['parent']} 声明 {m['missing_colors']}，实际子体 {len(m['children'])} 行")
    if rep["size_blank_rows"]:
        sample = ", ".join(x["sku"] for x in rep["size_blank_rows"][:20])
        more = f" ... 共{len(rep['size_blank_rows'])}行" if len(rep["size_blank_rows"]) > 20 else ""
        out.append(f"\n【尺寸为空】{len(rep['size_blank_rows'])} 行: {sample}{more}")
    if rep["group_inconsistent"]:
        out.append(f"\n【组内不一致】{len(rep['group_inconsistent'])} 处")
        for g in rep["group_inconsistent"][:15]:
            items = list(g["values"].items())[:6]
            out.append(f"  - {g['parent']} / {g['column']}: {dict(items)}")
    if rep["whitespace_rows"]:
        sample = ", ".join(x["sku"] for x in rep["whitespace_rows"][:20])
        more = f" ... 共{len(rep['whitespace_rows'])}行" if len(rep["whitespace_rows"]) > 20 else ""
        out.append(f"\n【含双空格】{len(rep['whitespace_rows'])} 行: {sample}{more}")
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("file")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--json", default=None)
    ap.add_argument("--out-md", default=None, help="可选：将可读报告写入 Markdown 文件")
    ap.add_argument("--compare", default=None)
    ap.add_argument("--color-col", default=None)
    a = ap.parse_args()
    rep = audit(a.file, a.sheet, a.compare, a.color_col, site=a.site)
    text = "\n".join(render(rep))
    print(text)
    if a.json:
        os.makedirs(os.path.dirname(os.path.abspath(a.json)), exist_ok=True)
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump(rep, f, ensure_ascii=False, indent=2)
        print(f"\nJSON 已写入 {a.json}")
    if a.out_md:
        os.makedirs(os.path.dirname(os.path.abspath(a.out_md)), exist_ok=True)
        with open(a.out_md, "w", encoding="utf-8") as f:
            f.write(f"# 表格体检报告：{os.path.basename(a.file)}\n\n```text\n{text}\n```\n")
        print(f"Markdown 已写入 {a.out_md}")
    return 1 if rep.get("error") else 0


if __name__ == "__main__":
    sys.exit(main())
