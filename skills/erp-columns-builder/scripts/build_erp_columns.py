#!/usr/bin/env python3
"""ERP 产品表列生成引擎：自定义SKU 三列 + DE 定价四列，一次插入完成。

两组列可单独跑，也可一起跑；一起跑时只做一轮列宽重建、一轮图片锚点位移、一轮自检。

自定义SKU 三列（插在「父SKU」右侧）：
    自定义SKU前缀 = 前缀（整列常量，形如 SHOP260101）
    自定义SKU     = 前缀 + 前缀字母小写(shop) + SKU 去掉开头品牌字母
                    例 SHOP260101 + shop + 261208014A = SHOP260101shop261208014A
    自定义父SKU   = 前缀 + shop + 父SKU 去掉开头品牌字母
                    父体行父SKU为空 → 只写前缀本身
    原 SKU 单元格有底色 → 自定义SKU 同底色
    口径来源：config/口径.yaml 第 21 行「自定义SKU」，两边冲突以口径.yaml 为准

DE 定价四列（插在「亚马逊建议价」右侧）：
    整数部分      = 截断(DE价 / 成本占比 × 利润档位)
    售价(含运费)  = 整数部分 + 尾数
    最终展示售价  = 售价(含运费) − 运费

openpyxl 不会自动完成的保真动作，本脚本统一处理：
    1) 列宽不随插入右移 → 清空 DimensionHolder 后按新位置重建
    2) 图片锚点不随插入右移 → _from.col 与 to.col 都按映射位移
    3) 合并单元格区域、行高、字体/底色/红蓝字标注保持不变

用法：
    # 只做自定义SKU
    python3 build_erp_columns.py --input a.xlsx --output b.xlsx --prefix SHOP260101
    # 只做定价
    python3 build_erp_columns.py --input a.xlsx --output b.xlsx \
        --ratio 0.25 --multiplier 0.19 --tail 0.98 --freight 0
    # 两组一起（一次插入）
    python3 build_erp_columns.py --input a.xlsx --output b.xlsx --prefix SHOP260101 \
        --ratio 0.25 --multiplier 0.19 --tail 0.98 --freight-table 运费.xlsx
"""
import argparse
import importlib.util
import io
import math
import os
import posixpath
import re
import sys
import warnings
import xml.etree.ElementTree as ET
import zipfile
from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.dimensions import ColumnDimension, DimensionHolder

warnings.filterwarnings("ignore")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

SKU_CANDS = ("SKU", "sku", "Seller SKU", "MSKU", "商品编码")
PARENT_CANDS = ("父SKU", "父 SKU", "Parent SKU", "父体SKU")
SKU_HEADS = ("自定义SKU前缀", "自定义SKU", "自定义父SKU")
PRICE_HEADS = ("DE:20%利润价格", "售价(含运费)", "运费", "最终展示售价")
# 兼容旧版「DE:20%利润价格：16.98 EUR」与新版「亚马逊-DE：16.98 EUR」两种 ERP 建议价格式
DEFAULT_RE = r"(?:DE:20%利润价格|亚马逊-DE|亚马逊德国站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))"

_PRICE_CURRENCY_RE = re.compile(
    r"(?:CA\$|AU\$|US\$|C\$|A\$|EUR|USD|GBP|JPY|CAD|AUD|€|\$|£|¥|￥|円)",
    re.I,
)
_PRICE_TOKEN_RE = re.compile(r"-?(?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,])")

_FALLBACK_SITE_SPECS = {
    "DE": {"code": "DE", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:DE:20%利润价格|亚马逊-DE|亚马逊德国站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))"},
    "US": {"code": "US", "currency": "USD", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:US:20%利润价格|亚马逊-US|亚马逊美国站?建议价?)[：:][ \t]*(?:USD|US\$|\$)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:USD|US\$|\$)?(?![ \t]*(?:EUR|GBP|JPY|CAD|AUD|€|£|¥|￥|円|CA\$|AU\$|C\$|A\$))"},
    "UK": {"code": "UK", "currency": "GBP", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:UK:20%利润价格|GB:20%利润价格|亚马逊-UK|亚马逊-GB|亚马逊英国站?建议价?)[：:][ \t]*(?:GBP|£)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:GBP|£)?(?![ \t]*(?:EUR|USD|US\$|JPY|CAD|AUD|€|\$|¥|￥|円|CA\$|AU\$|C\$|A\$))"},
    "FR": {"code": "FR", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:FR:20%利润价格|亚马逊-FR|亚马逊法国站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))"},
    "IT": {"code": "IT", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:IT:20%利润价格|亚马逊-IT|亚马逊意大利站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))"},
    "ES": {"code": "ES", "currency": "EUR", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:ES:20%利润价格|亚马逊-ES|亚马逊西班牙站?建议价?)[：:][ \t]*(?:EUR|€)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:EUR|€)?(?![ \t]*(?:USD|US\$|GBP|JPY|CAD|AUD|\$|£|¥|￥|円|CA\$|AU\$|C\$|A\$))"},
    "JP": {"code": "JP", "currency": "JPY", "currency_decimals": 0, "default_tail": 0, "price_regex": r"(?:JP:20%利润价格|亚马逊-JP|亚马逊日本站?建议价?)[：:][ \t]*(?:JPY|¥|￥)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:JPY|¥|￥|円)?(?![ \t]*(?:EUR|USD|US\$|GBP|CAD|AUD|€|\$|£|CA\$|AU\$|C\$|A\$))"},
    "CA": {"code": "CA", "currency": "CAD", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:CA:20%利润价格|亚马逊-CA|亚马逊加拿大站?建议价?)[：:][ \t]*(?:CAD|CA\$|C\$|\$)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:CAD|CA\$|C\$|\$)?(?![ \t]*(?:EUR|USD|US\$|GBP|JPY|AUD|€|£|¥|￥|円|AU\$|A\$))"},
    "AU": {"code": "AU", "currency": "AUD", "currency_decimals": 2, "default_tail": 0.98, "price_regex": r"(?:AU:20%利润价格|亚马逊-AU|亚马逊澳大利亚站?建议价?|亚马逊澳洲站?建议价?)[：:][ \t]*(?:AUD|AU\$|A\$|\$)?[ \t]*((?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,]))[ \t]*(?:AUD|AU\$|A\$|\$)?(?![ \t]*(?:EUR|USD|US\$|GBP|JPY|CAD|€|£|¥|￥|円|CA\$|C\$))"},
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


# 自定义SKU 口径（config/口径.yaml 第 21 行）：
#   前缀 + 前缀字母小写 + SKU 去掉开头品牌字母；父体行只写前缀
#   例 前缀 SHOP260101、SKU ZJY261208014A → SHOP260101shop261208014A
def _prefix_letters_lower(prefix):
    m = re.match(r"^[A-Za-z]+", prefix)
    return m.group(0).lower() if m else ""


def _strip_brand_letters(sku):
    return re.sub(r"^[A-Za-z]+", "", str(sku or "").strip())


def find_col(header, cands):
    names = [("" if v is None else str(v).strip()) for v in header]
    for i, h in enumerate(names):
        if h in cands:
            return i
    for i, h in enumerate(names):
        for c in cands:
            if c.lower() in h.lower():
                return i
    return None


def snapshot(ws):
    dims = [(column_index_from_string(k), d.width, d.hidden, d.bestFit, d.customWidth)
            for k, d in ws.column_dimensions.items() if d.width or d.hidden]
    heights = {k: v.height for k, v in ws.row_dimensions.items() if v.height}
    imgs = []
    for i in ws._images:
        fr = i.anchor._from
        to = getattr(i.anchor, "to", None)
        imgs.append((
            fr.col, fr.colOff,
            to.col if to is not None else None,
            to.colOff if to is not None else None,
        ))
    merged = [(r.min_col, r.min_row, r.max_col, r.max_row) for r in ws.merged_cells.ranges]
    return dims, heights, imgs, merged


def shift_fill(ws, ins, n, mapping):
    """重建列宽：原列按 mapping 右移，新增列写自己的宽度。"""
    dims, _, _, _ = snapshot(ws)
    ws.column_dimensions = DimensionHolder(worksheet=ws)
    for idx, w, h, bf, cw in dims:
        l = get_column_letter(mapping(idx))
        ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, hidden=h, bestFit=bf, customWidth=cw)
    for k, w in enumerate(ins["widths"], start=ins["final_start"]):
        l = get_column_letter(k)
        ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, customWidth=True)


def shift_images(ws, mapping0):
    """图片锚点 _from.col / to.col 是 0-based，必须传入 0-based 映射函数 mapping0。"""
    for img in ws._images:
        an = img.anchor
        an._from.col = mapping0(an._from.col)
        if getattr(an, "to", None) is not None:
            an.to.col = mapping0(an.to.col)


def clear_merged(ws):
    for r in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(r))


def restore_merged(ws, rngs, mapping):
    # 插入前先全部拆掉，插入后按同一映射重建，避免二次位移
    for min_c, min_r, max_c, max_r in rngs:
        ws.merge_cells(start_row=min_r, start_column=mapping(min_c),
                       end_row=max_r, end_column=mapping(max_c))


def _sig(c):
    f, fl, b, al = c.font, c.fill, c.border, c.alignment
    fg = fl.fgColor if fl and fl.fgColor else None
    fc = (fg.value if fg.type == "rgb" else (fg.type, fg.theme, fg.tint)) if fg else None
    return (
        f.name if f else None, f.sz if f else None, f.bold if f else None,
        f.italic if f else None, f.underline if f else None,
        f.color.rgb if (f and f.color and f.color.type == "rgb") else None,
        fl.patternType if fl else None, str(fc), c.number_format,
        al.horizontal if al else None, al.vertical if al else None, al.wrap_text if al else None,
        b.left.style if (b and b.left) else None, b.right.style if (b and b.right) else None,
        b.top.style if (b and b.top) else None, b.bottom.style if (b and b.bottom) else None,
    )


def _read_zip_anchors(xlsx_path, sheet_name):
    """直接从 xlsx zip 的 drawing*.xml 读取该工作表全部图片锚点（避免重解压整本图片）。"""
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ns_xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    out = []
    with zipfile.ZipFile(xlsx_path, "r") as zf:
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
        if not drawing_paths:
            return None
        for dp in drawing_paths:
            root = ET.fromstring(zf.read(dp))
            for tag in ("twoCellAnchor", "oneCellAnchor"):
                for anc in root.findall(f"{{{ns_xdr}}}{tag}"):
                    fr = anc.find(f"{{{ns_xdr}}}from")
                    to = anc.find(f"{{{ns_xdr}}}to")
                    if fr is None:
                        continue
                    f_col = int(fr.find(f"{{{ns_xdr}}}col").text)
                    f_off = int(fr.find(f"{{{ns_xdr}}}colOff").text)
                    t_col = int(to.find(f"{{{ns_xdr}}}col").text) if to is not None else None
                    t_off = int(to.find(f"{{{ns_xdr}}}colOff").text) if to is not None else None
                    out.append((f_col, f_off, t_col, t_off))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    ap.add_argument("--prefix", default=None, help="自定义SKU 前缀；不传则不做这三列")
    ap.add_argument("--sku-mode", choices=("strip", "keep"), default="strip",
                    help="strip=沿用旧口径(前缀+小写+去开头字母)；keep=保留原SKU不剥字母(前缀-原SKU，适合TSHIRT-BLK-S等语义SKU)")
    ap.add_argument("--ratio", type=float, default=None, help="成本占比或汇率（除数）")
    ap.add_argument("--multiplier", type=float, default=None, help="利润档位或系数（乘数）")
    ap.add_argument("--tail", type=float, default=None, help="尾数，如 0.99/0.9/0.95")
    ap.add_argument("--freight", type=float, default=None, help="统一运费")
    ap.add_argument("--freight-table", default=None, help="按 SKU 的运费表（xlsx，表头 SKU/运费）")
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--price-col", default="亚马逊建议价")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--regex", default=None, help="自定义建议价正则（不传则按 --site 自动匹配站点价格正则）")
    ap.add_argument("--sku-col", default=None, help="默认按表头匹配 SKU")
    ap.add_argument("--parent-col", default=None, help="默认按表头匹配 父SKU")
    ap.add_argument("--widths", default="15,30,30", help="自定义SKU 三列列宽")
    ap.add_argument("--drop-empty-sku-col", action="store_true",
                    help="若 父SKU 右侧紧邻全空的『自定义SKU』占位列，则同轮删除后再插入")
    a = ap.parse_args()

    prof = _load_site_profile(a.site)
    site_code = prof["code"]
    currency = prof.get("currency", "EUR")
    currency_decimals = int(prof.get("currency_decimals", 0 if currency == "JPY" else 2))
    price_regex = a.regex if a.regex is not None else prof["price_regex"]
    price_heads = (f"{site_code}:20%利润价格", "售价(含运费)", "运费", "最终展示售价")

    do_sku = bool(a.prefix and a.prefix.strip())
    pfx = a.prefix.strip() if do_sku else ""
    low = _prefix_letters_lower(pfx) if do_sku else ""
    if do_sku and a.sku_mode == "strip" and not low:
        sys.exit("自定义SKU 前缀需含字母部分（如 SHOP260101），或改用 --sku-mode keep")
    price_args = [a.ratio, a.multiplier, a.tail]
    do_price = any(x is not None for x in price_args)
    if not do_sku and not do_price:
        sys.exit("两组列都没选：需要 --prefix（自定义SKU）或 --ratio/--multiplier/--tail（定价），至少一组。")
    if do_price and None in price_args:
        sys.exit("定价参数不全：--ratio、--multiplier、--tail 必须同时给，风险是猜错口径。")
    if do_price and (not math.isfinite(a.ratio) or a.ratio <= 0):
        sys.exit(f"成本占比 --ratio 必须为大于 0 的有限数值：{a.ratio}")
    if do_price and (not math.isfinite(a.multiplier) or a.multiplier <= 0):
        sys.exit(f"利润档位 --multiplier 必须为大于 0 的有限数值：{a.multiplier}")
    if do_price and not math.isfinite(a.tail):
        sys.exit(f"尾数 --tail 必须为有限数值：{a.tail}")
    if do_price and a.freight is None and not a.freight_table:
        sys.exit("缺少运费：需要统一 --freight，或按 SKU 的 --freight-table。")
    if do_price and a.freight is not None and (not math.isfinite(a.freight) or a.freight < 0):
        sys.exit(f"运费不能为负数或非有限数值：--freight={a.freight}（口径 1 公式为 最终展示售价 = 售价 - 运费）。")
    effective_tail = a.tail
    if do_price and currency_decimals == 0 and not float(effective_tail).is_integer():
        print(
            f"[警告] 站点 {site_code}（{currency}）为零小数币种，非整数尾数 {effective_tail} 已自动归 0。",
            file=sys.stderr,
        )
        effective_tail = 0.0

    fmap = {}
    if a.freight_table:
        with open(a.freight_table, "rb") as fh:
            fraw = fh.read()
        if fraw.startswith(b"\xd0\xcf\x11\xe0"):
            sys.exit("运费表是旧版二进制 .xls (OLE2)，请先另存为 .xlsx")
        fw = openpyxl.load_workbook(io.BytesIO(fraw), data_only=True)
        try:
            fs = fw.active
            fh_row = [str(c.value).strip() if c.value else "" for c in fs[1]]
            ski = next((i for i, h in enumerate(fh_row) if h.upper() == "SKU"), None)
            fri = next((i for i, h in enumerate(fh_row) if "运费" in h or "freight" in h.lower()), None)
            if ski is None or fri is None:
                sys.exit("运费表需含 SKU 与 运费 两列表头")
            for r in range(2, fs.max_row + 1):
                sku = fs.cell(r, ski + 1).value
                if sku:
                    raw_fv = fs.cell(r, fri + 1).value
                    if raw_fv is None or str(raw_fv).strip() == "":
                        fval = 0.0
                    else:
                        try:
                            fval = float(raw_fv)
                        except (TypeError, ValueError):
                            sys.exit(f"运费表第 {r} 行（SKU={sku}）运费不是有效数字：{raw_fv!r}")
                    if not math.isfinite(fval) or fval < 0:
                        sys.exit(f"运费表第 {r} 行（SKU={sku}）运费必须为有限非负数：{fval}")
                    fmap[str(sku).strip()] = fval
        finally:
            fw.close()

    with open(a.input, "rb") as fh:
        raw_in = fh.read()
    if raw_in.startswith(b"\xd0\xcf\x11\xe0"):
        sys.exit("检测到真正的旧版二进制 .xls (OLE2)，当前环境未安装 xlrd，请先另存为 .xlsx")
    wb = openpyxl.load_workbook(io.BytesIO(raw_in))
    if a.sheet and a.sheet not in wb.sheetnames:
        wb.close()
        sys.exit(f"找不到工作表: {a.sheet}（可选: {wb.sheetnames}）")
    ws = wb[a.sheet] if a.sheet else wb.worksheets[0]
    header = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    names = [("" if h is None else str(h).strip()) for h in header]

    # 定位
    if a.sku_col:
        sku_i = column_index_from_string(a.sku_col)
    else:
        idx = find_col(header, SKU_CANDS)
        if idx is None:
            sys.exit("找不到 SKU 列，请用 --sku-col 指定")
        sku_i = idx + 1

    par_i = pi = None
    if do_sku or a.drop_empty_sku_col:
        par_i = column_index_from_string(a.parent_col) if a.parent_col else None
        if par_i is None:
            idx = find_col(header, PARENT_CANDS)
            if idx is None and do_sku:
                sys.exit("找不到 父SKU 列，请用 --parent-col 指定")
            if idx is not None:
                par_i = idx + 1

    # 可选：检测并准备删除 父SKU 右侧紧邻的全空「自定义SKU」占位列
    dropped_col = None
    if a.drop_empty_sku_col and par_i is not None and par_i + 1 <= ws.max_column:
        cand_col = par_i + 1
        if names[cand_col - 1] == "自定义SKU":
            has_data = any(
                ws.cell(r, cand_col).value is not None and str(ws.cell(r, cand_col).value).strip() != ""
                for r in range(2, ws.max_row + 1)
            )
            if not has_data:
                dropped_col = cand_col

    dup = [
        h for i, h in enumerate(names, start=1)
        if (h in SKU_HEADS or h in PRICE_HEADS or h in price_heads) and i != dropped_col
    ]
    if dup:
        sys.exit(f"表里已存在这些列，避免重复插入（请从原始表重跑）：{dup}")

    if do_price:
        if a.price_col not in names:
            sys.exit(f"找不到价格列：{a.price_col}")
        pi = names.index(a.price_col) + 1
        if do_sku and par_i >= pi:
            sys.exit("父SKU 列在价格列右侧，两组列位置冲突，请先用 --parent-col 指定")

    dims, heights, imgs, merged = snapshot(ws)
    n_row, n_col = ws.max_row, ws.max_column

    if dropped_col is not None:
        if any(x[0] == dropped_col - 1 or (x[2] is not None and x[2] == dropped_col - 1) for x in imgs):
            sys.exit(f"待删空列 {dropped_col} 上存在图片锚点，中止删除以防丢图")
        if any(mc <= dropped_col <= xc for mc, _, xc, _ in merged):
            sys.exit(f"待删空列 {dropped_col} 与合并单元格重叠，中止删除")

    # 写前内存快照（值 + 样式签名），替代写后两次全量重载大图 xlsx
    pre_vals = [[ws.cell(r, c).value for c in range(1, n_col + 1)] for r in range(1, n_row + 1)]
    pre_styles = [[_sig(ws.cell(r, c)) for c in range(1, n_col + 1)] for r in range(1, n_row + 1)]

    def after_del(c):
        if dropped_col is None:
            return c
        return c - 1 if c > dropped_col else c

    sku_i_work = after_del(sku_i)
    par_i_work = after_del(par_i) if par_i is not None else None
    pi_work = after_del(pi) if pi is not None else None

    # 插入规划：按删除后位置升序算出最终列号，按位置降序实际插入
    inserts = []
    if do_sku:
        inserts.append((par_i_work + 1, 3))
    if do_price:
        inserts.append((pi_work + 1, 4))
    inserts.sort(key=lambda t: t[0])

    blocks, acc = {}, 0
    for idx, n in inserts:
        blocks[idx] = (idx + acc, n)
        acc += n

    def mapping_ins(c):
        return c + sum(n for idx, n in inserts if c >= idx)

    def mapping(c):
        """原 1-based 列号 -> 新 1-based 列号（被删空列返回 None）。"""
        if dropped_col is not None and c == dropped_col:
            return None
        return mapping_ins(after_del(c))

    def mapping0(c0):
        # openpyxl 图片锚点为 0-based 列号，转为 1-based 映射后再转回 0-based
        mc = mapping(c0 + 1)
        if mc is None:
            raise RuntimeError(f"图片锚点落在被删空列 c0={c0}")
        return mc - 1

    clear_merged(ws)  # 先拆合并，删列/插入后按映射重建，避免合并区域被二次位移
    if dropped_col is not None:
        ws.delete_cols(dropped_col, 1)
    for idx, n in sorted(inserts, reverse=True):
        ws.insert_cols(idx, n)
    restore_merged(ws, merged, mapping)

    ws.column_dimensions = DimensionHolder(worksheet=ws)
    for idx, w, h, bf, cw in dims:
        new_idx = mapping(idx)
        if new_idx is None:
            continue
        l = get_column_letter(new_idx)
        ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, hidden=h, bestFit=bf, customWidth=cw)
    if do_sku:
        for k, w in enumerate([float(x) for x in a.widths.split(",")], start=blocks[par_i_work + 1][0]):
            l = get_column_letter(k)
            ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, customWidth=True)
    if do_price:
        for k, w in enumerate((22, 16, 10, 16), start=blocks[pi_work + 1][0]):
            l = get_column_letter(k)
            ws.column_dimensions[l] = ColumnDimension(ws, index=l, width=w, customWidth=True)

    shift_images(ws, mapping0)
    for k, h in heights.items():
        ws.row_dimensions[k].height = h

    # 表头
    def put_header(start, heads, ref_col):
        ref = ws.cell(1, mapping_ins(ref_col))
        for k, name in enumerate(heads):
            c = ws.cell(1, start + k, name)
            c.font, c.fill = copy(ref.font), copy(ref.fill)
            c.border, c.alignment = copy(ref.border), copy(ref.alignment)

    if do_sku:
        put_header(blocks[par_i_work + 1][0], SKU_HEADS, par_i_work)
    if do_price:
        put_header(blocks[pi_work + 1][0], price_heads, pi_work)

    # 填值（插列后全部原列坐标统一经 mapping_ins 映射，避免非标准列序读错列）
    rows, marked, missing, unmatched = [], 0, [], []
    bad_prices = []
    seen_custom_skus = {}
    pat = re.compile(price_regex, re.I)
    sku_i_final = mapping_ins(sku_i_work)
    par_i_final = mapping_ins(par_i_work) if par_i_work is not None else None
    price_col_final = mapping_ins(pi_work) if do_price else None
    num_fmt = "0" if currency_decimals == 0 else "0." + "0" * currency_decimals
    for r in range(2, n_row + 1):
        sku = ws.cell(r, sku_i_final).value
        if sku is None or str(sku).strip() == "":
            continue
        sku = str(sku).strip()

        if do_sku:
            par = str(ws.cell(r, par_i_final).value or "").strip()
            start = blocks[par_i_work + 1][0]
            if a.sku_mode == "keep":
                custom_sku = f"{pfx}-{sku}"
                custom_par = f"{pfx}-{par}" if par else pfx
            else:
                stripped_sku = _strip_brand_letters(sku) or sku
                stripped_par = (_strip_brand_letters(par) or par) if par else ""
                custom_sku = pfx + low + stripped_sku
                custom_par = pfx + low + stripped_par if par else pfx
            seen_custom_skus.setdefault(custom_sku, []).append(sku)
            for k, v in enumerate((pfx, custom_sku, custom_par)):
                cell = ws.cell(r, start + k, v)
                ref = ws.cell(r, par_i_final)
                cell.font, cell.border = copy(ref.font), copy(ref.border)
                cell.alignment = copy(ref.alignment)
            src = ws.cell(r, sku_i_final)
            if src.fill and src.fill.patternType:
                ws.cell(r, start + 1).fill = copy(src.fill)
                marked += 1

        if not do_price:
            continue
        m = pat.search(str(ws.cell(r, price_col_final).value or ""))
        if not m:
            missing.append(sku)
            continue
        de = parse_price_number(m.group(1), currency=currency, currency_decimals=currency_decimals, warn=True)
        if de is None:
            missing.append(sku)
            continue
        freight = fmap.get(sku, a.freight)
        if fmap and sku not in fmap and a.freight is None:
            unmatched.append(sku)
            continue
        raw = de / a.ratio * a.multiplier
        base = math.trunc(raw)
        if currency_decimals == 0:
            de_out = int(round(de))
            sale = int(round(base + effective_tail))
            freight_out = int(round(freight)) if float(freight).is_integer() else freight
            final = int(round(sale - freight))
        else:
            de_out = de
            sale = round(base + effective_tail, currency_decimals)
            freight_out = freight
            final = round(sale - freight, currency_decimals)
        if final <= 0:
            bad_prices.append((sku, sale, freight, final))
            continue
        start = blocks[pi_work + 1][0]
        for k, v in enumerate((de_out, sale, freight_out, final)):
            cell = ws.cell(r, start + k, v)
            ref = ws.cell(r, price_col_final)
            cell.font, cell.border, cell.alignment = copy(ref.font), copy(ref.border), copy(ref.alignment)
            cell.number_format = num_fmt
        rows.append((sku, de_out, round(raw, 4), base, sale, final))

    if bad_prices:
        lines = ["[错误] 检测到最终展示售价 <= 0（可能运费过大或定价系数异常），已中止写入："]
        for bsku, bsale, bfr, bfin in bad_prices[:10]:
            lines.append(f"  - {bsku}: 售价={bsale} - 运费={bfr} = {bfin}")
        if len(bad_prices) > 10:
            lines.append(f"  ... 共 {len(bad_prices)} 条异常")
        print("\n".join(lines), file=sys.stderr)
        wb.close()
        sys.exit(1)

    if do_sku:
        collisions = {k: v for k, v in seen_custom_skus.items() if len(v) > 1}
        if collisions:
            lines = ["[错误] 检测到自定义SKU 全局碰撞，已中止写入（请改用 --sku-mode keep 或人工处理冲突 SKU）："]
            for c_sku, raw_list in collisions.items():
                lines.append(f"  - {c_sku} <- 原始 SKU: {raw_list}")
            print("\n".join(lines), file=sys.stderr)
            wb.close()
            sys.exit(1)

    out_dir = os.path.dirname(os.path.abspath(a.output))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    tmp_out = os.path.join(out_dir, f".tmp_{os.getpid()}_{os.path.basename(a.output)}")
    wb.save(tmp_out)

    # 自检：内存写前快照 vs 修改后 ws；zip 直读 drawing*.xml 校验落盘图片锚点
    val_diff = style_diff = 0
    for r in range(1, n_row + 1):
        rv = pre_vals[r - 1]
        rs = pre_styles[r - 1]
        for c in range(1, n_col + 1):
            nc = mapping(c)
            if nc is None:
                continue
            sv = rv[c - 1]
            nv = ws.cell(r, nc).value
            if (sv if sv is not None else "") != (nv if nv is not None else ""):
                val_diff += 1
            if rs[c - 1] != _sig(ws.cell(r, nc)):
                style_diff += 1

    zip_imgs = _read_zip_anchors(tmp_out, ws.title)
    if zip_imgs is not None:
        new_imgs = zip_imgs
    else:
        new_imgs = []
        for i in ws._images:
            fr = i.anchor._from
            to = getattr(i.anchor, "to", None)
            new_imgs.append((
                fr.col, fr.colOff,
                to.col if to is not None else None,
                to.colOff if to is not None else None,
            ))

    def _to_match(x, y):
        if x[2] is None and y[2] is None:
            return True
        if x[2] is None or y[2] is None:
            return False
        return mapping0(x[2]) == y[2] and x[3] == y[3]

    anchor_ok = len(new_imgs) == len(imgs) and all(
        mapping0(x[0]) == y[0] and x[1] == y[1] and _to_match(x, y)
        for x, y in zip(imgs, new_imgs))

    # 硬校验：若表头存在「缩略图」列，则全部图片的 from.col 必须落在表头含「图」的列上
    new_headers = [("" if ws.cell(1, c).value is None else str(ws.cell(1, c).value).strip())
                   for c in range(1, ws.max_column + 1)]
    has_thumb_hdr = any("缩略图" in h for h in new_headers)
    img_hdr_cols0 = {i for i, h in enumerate(new_headers) if "图" in h}
    misplaced_imgs = ([x[0] for x in new_imgs if x[0] not in img_hdr_cols0]
                      if has_thumb_hdr else [])
    if misplaced_imgs:
        anchor_ok = False

    new_heights = {k: v.height for k, v in ws.row_dimensions.items() if v.height}
    height_ok = new_heights == heights

    new_dims = {column_index_from_string(k): round(d.width, 4)
                for k, d in ws.column_dimensions.items() if d.width}
    width_bad = [c for c, w, *_ in dims if mapping(c) is not None and round(new_dims.get(mapping(c), -1), 4) != round(w, 4)]

    print(f"已生成 {a.output}")
    if dropped_col is not None:
        print(f"  已删空列: 自定义SKU @{dropped_col}")
    print(f"  插入: {'自定义SKU 3 列 @' + str(blocks[par_i_work + 1][0]) if do_sku else ''}"
          f"{' | ' if do_sku and do_price else ''}"
          f"{site_code + ' 定价 4 列 @' + str(blocks[pi_work + 1][0]) if do_price else ''}")
    print(f"  列数 {n_col} → {ws.max_column}")
    print(f"  内容差异(应0) {val_diff}；样式差异(应0) {style_diff}；列宽异常 {len(width_bad)}")
    print(f"  图片 {len(new_imgs)} 张，锚点校验({'zip' if zip_imgs is not None else 'mem'}): {'通过' if anchor_ok else '异常'}"
          f"{'（错位列 ' + str(sorted(set(misplaced_imgs))) + '）' if misplaced_imgs else ''}；行高保持: {'是' if height_ok else '否'}")
    if do_sku:
        print(f"  复制底色行数: {marked}")
    if do_price:
        print(f"  计算行数 {len(rows)}；缺 {site_code} 价 {len(missing)}；运费未匹配 {len(unmatched)}")
        if missing:
            print(f"  缺 {site_code} 价 SKU: {missing}")
        if unmatched:
            print(f"  运费未匹配 SKU: {unmatched}")
        for x in rows[:3]:
            print(f"  {x[0]} | {site_code}({currency}) {x[1]} → {x[2]} → 取整 {x[3]} | 售价 {x[4]} | 最终 {x[5]}")

    bad = val_diff or style_diff or width_bad or not anchor_ok or not height_ok or missing or unmatched
    if bad:
        try:
            if os.path.exists(tmp_out):
                os.remove(tmp_out)
        except OSError:
            pass
        sys.exit("自检未通过或有未处理项，未覆盖目标输出文件，请先向用户确认，勿直接交付")
    os.replace(tmp_out, a.output)


if __name__ == "__main__":
    main()
