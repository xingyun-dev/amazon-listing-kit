#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""万能第三方 ERP 产品表自动适配转换器（adapt_erp.py）。

用途：
  在不改动下游 14 步核心引擎的前提下，将主流第三方 ERP（店小秘 / 马帮 / 领星 /
  赛狐 / 妙手 / Odoo / ERPNext / Shopify）或卖家手填 Excel 自动标准化为本流程包
  可直接处理的标准产品表格式。

核心能力：
  1. 兼容真 .xlsx 与伪装 .xls（实为 xlsx zip），对老式 OLE2 二进制 .xls 给出清晰转存提示；
  2. 自动识别已标准化的自研 ERP 表（already_standard=True），无需多余转换；
  3. 自动匹配常见中英文表头别名，支持 --map 自定义覆盖 JSON，未映射原列全部保留在表尾；
  4. 自动将纯数字/带币种符号价格转为站点标准格式（如 亚马逊-US：19.99 USD），已达标原样保留；
  5. 自动换算常见重量/尺寸单位（kg→g、mm→cm、inch→cm）并记录日志；
  6. 自动拆分单列多图（逗号/分号/竖线/换行）至 `代理链接 1..9`；
  7. 自动兼容三种父子结构（已有标准父体行 / 仅子体+SPU 自动合成父体行 / 纯单品补空父SKU）。

用法：
  python adapt_erp.py --input 任意商品表.xlsx --inspect --site US
  python adapt_erp.py --input 任意商品表.xlsx --output 标准表.xlsx --site US
  python adapt_erp.py --input 任意商品表.xlsx --output 标准表.xlsx --site DE --map my_map.json
"""
import argparse
import io
import json
import os
import re
import sys
import zipfile
from collections import OrderedDict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    from openpyxl.drawing.image import Image as XLImage
except Exception:  # pragma: no cover
    XLImage = None

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from lib.site_profile import get_color_cands, get_price_regex, get_site_code, load_site_profile  # noqa: E402

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ZIP_MAGIC = b"PK\x03\x04"
OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# 标准化输出核心列顺序（颜色列会根据站点动态取首候选名）
BASE_OUT_COLS = (
    "SKU",
    "父SKU",
    "产品缩略图",
    "产品类型",
    "产品名称",
    "产品标题",
    "纯文字描述",
    "__SITE_COLOR__",
    "尺寸",
    "亚马逊建议价",
    "重量(g)",
    "长",
    "宽",
    "高",
    "面料大类",
    "材质品名",
    "材质大类(EU Material)",
    "纤维成分(EU Fabric)",
    "尺码表",
)
IMAGE_COLS = tuple(f"代理链接 {i}" for i in range(1, 10))

# 各标准字段对应的主流中英文 ERP 常见别名（按优先级排列，比对时去空格/转小写）
FIELD_ALIASES = OrderedDict([
    ("SKU", (
        "SKU", "商品SKU", "子SKU", "库存SKU", "本地SKU", "产品SKU", "编码", "商品编码",
        "商品货号", "货号", "Seller SKU", "Variant SKU", "Item SKU", "MSKU", "sku", "sku_code",
    )),
    ("父SKU", (
        "父SKU", "父 SKU", "父体SKU", "SPU", "主SKU", "款式编码", "款号", "母SKU",
        "Parent SKU", "ParentSKU", "parent_sku", "spu", "Handle", "Model",
    )),
    ("产品缩略图", (
        "产品缩略图", "缩略图", "商品缩略图", "Thumbnail", "Thumb",
    )),
    ("产品类型", (
        "产品类型", "类目", "分类", "产品分类", "商品类目", "Category", "Product Type", "Type",
    )),
    ("产品名称", (
        "产品名称", "商品名称", "品名", "中文品名", "中文名称", "产品中文名", "Name", "Product Name", "Item Name CN",
    )),
    ("产品标题", (
        "产品标题", "英文标题", "商品标题", "外文标题", "Title", "Product Title", "English Title",
        "Listing Title", "Item Title", "标题",
    )),
    ("纯文字描述", (
        "纯文字描述", "产品描述", "商品描述", "英文描述", "描述", "详情描述", "Description",
        "Body (HTML)", "Product Description", "Desc",
    )),
    ("__SITE_COLOR__", (
        "亚马逊德国站颜色", "亚马逊美国站颜色", "亚马逊英国站颜色", "亚马逊法国站颜色",
        "亚马逊意大利站颜色", "亚马逊西班牙站颜色", "亚马逊日本站颜色", "亚马逊加拿大站颜色",
        "亚马逊澳洲站颜色", "颜色", "规格颜色", "变体颜色", "外文颜色", "商品颜色",
        "Color", "Colour", "Farbe", "Couleur", "Colore", "カラー", "Option1 Value",
    )),
    ("尺寸", (
        "尺寸", "尺码", "规格", "大小", "商品尺码", "变体尺码", "Size", "Option2 Value", "Größe",
    )),
    ("亚马逊建议价", (
        "亚马逊建议价", "DE建议价", "建议价", "建议售价", "售价", "商品售价", "销售价格",
        "外币售价", "价格", "Price", "Suggested Price", "Variant Price", "Retail Price", "Our Price",
    )),
    ("重量(g)", (
        "重量(g)", "重量（g）", "毛重(g)", "毛重（g）", "包裹重量(g)", "包装重量(g)", "净重(g)",
        "重量(kg)", "重量（kg）", "毛重(kg)", "包装重量(kg)", "重量", "毛重", "净重",
        "Weight(g)", "Weight (g)", "Weight(kg)", "Weight (kg)", "Weight", "Package Weight",
        "Variant Grams", "Gross Weight",
    )),
    ("长", (
        "长", "长度", "长(cm)", "长（cm）", "包装长(cm)", "包裹长(cm)", "包装长", "长(mm)",
        "包装长(mm)", "长(in)", "Length(cm)", "Length (cm)", "Length(mm)", "Length(in)",
        "Length", "Package Length",
    )),
    ("宽", (
        "宽", "宽度", "宽(cm)", "宽（cm）", "包装宽(cm)", "包裹宽(cm)", "包装宽", "宽(mm)",
        "包装宽(mm)", "宽(in)", "Width(cm)", "Width (cm)", "Width(mm)", "Width(in)",
        "Width", "Package Width",
    )),
    ("高", (
        "高", "高度", "高(cm)", "高（cm）", "包装高(cm)", "包裹高(cm)", "包装高", "高(mm)",
        "包装高(mm)", "高(in)", "Height(cm)", "Height (cm)", "Height(mm)", "Height(in)",
        "Height", "Package Height",
    )),
    ("面料大类", (
        "面料大类", "面料类型", "织造方式", "Fabric Category", "Fabric Type",
    )),
    ("材质品名", (
        "材质品名", "材质名称", "面料品名", "细分材质", "Material Name",
    )),
    ("材质大类(EU Material)", (
        "材质大类(EU Material)", "材质大类", "材质", "主要材质", "面料材质", "Material", "EU Material",
    )),
    ("纤维成分(EU Fabric)", (
        "纤维成分(EU Fabric)", "纤维成分", "面料成分", "材质成分", "成分", "Composition",
        "Fabric Composition", "EU Fabric", "Content",
    )),
    ("尺码表", (
        "尺码表", "尺寸表", "规格表", "Size Chart", "Measurement", "Size Table",
    )),
])

# 多图单列或主/附图独立列别名
MULTI_IMG_ALIASES = (
    "图片链接", "所有图片", "产品图片", "商品图片", "图片URL", "Images", "Image URLs", "Picture URLs",
)
MAIN_IMG_ALIASES = (
    "代理链接 1", "代理链接1", "主图", "主图链接", "主图URL", "商品主图", "产品主图",
    "图片1", "图片 1", "产品图片1", "商品图片1", "Image 1", "Image URL 1", "Main Image",
    "Image Src", "image_url_1", "img1", "图1",
)
EXTRA_IMG_PATTERNS = {
    idx: (
        f"代理链接 {idx}", f"代理链接{idx}", f"附图{idx - 1}", f"附图 {idx - 1}",
        f"副图{idx - 1}", f"副图 {idx - 1}", f"细节图{idx - 1}", f"图片{idx}", f"图片 {idx}",
        f"产品图片{idx}", f"商品图片{idx}", f"Image {idx}", f"Image URL {idx}",
        f"Additional Image {idx - 1}", f"Other Image {idx - 1}", f"img{idx}", f"图{idx}",
    )
    for idx in range(2, 10)
}

UNIT_CLEAN_RE = re.compile(r"[\s_\-()（）]+")
NUM_RE = re.compile(r"-?(?:[\d]{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,])")
CURRENCY_STRIP_RE = re.compile(
    r"(?:CA\$|AU\$|US\$|C\$|A\$|EUR|USD|GBP|JPY|CAD|AUD|€|\$|£|¥|￥|円)",
    re.I,
)
INLINE_UNIT_RE = re.compile(
    r"(?<![A-Za-z])(kg|千克|公斤|lbs?|磅|oz|盎司|mm|毫米|cm|厘米|inches|inch|英寸|in|g|克|m|米)(?![A-Za-z])",
    re.I,
)
URL_SPLIT_RE = re.compile(r"[\n\r;|]+|,(?=\s*https?://)", re.I)
SCI_EAN_RE = re.compile(r"^\s*\d+(?:\.\d+)?[eE]\+?\d+\s*$")
EAN_HEADER_RE = re.compile(r"(?:^|[^a-z])(?:ean|gtin|upc|isbn|barcode)(?:$|[^a-z])|条码|条形码", re.I)


def _norm_key(s) -> str:
    return UNIT_CLEAN_RE.sub("", str(s or "").strip().lower())


def _is_empty(v) -> bool:
    return v is None or str(v).strip() == ""


def _parse_value_and_unit(
    v,
    *,
    currency_decimals: int | None = None,
    european_thousands: bool = False,
) -> tuple[float | None, str]:
    """剥离币种符号/代码与空格，解析欧/英式千分位小数，并顺手提取格内单位后缀。"""
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, (int, float)):
        return float(v), ""
    raw = str(v).strip().replace("\xa0", " ")
    if not raw:
        return None, ""
    cleaned = CURRENCY_STRIP_RE.sub("", raw)
    unit = ""
    um = INLINE_UNIT_RE.search(cleaned)
    if um:
        unit = um.group(1).lower()
    s = cleaned.replace(" ", "")
    m = NUM_RE.search(s)
    if not m:
        return None, unit
    tok = m.group(0)
    # 兼容欧式 19,99 / 1.299,00 与英式千分位 1,980 / 1,299.00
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
        elif (
            (currency_decimals == 0 or european_thousands)
            and re.match(r"^-?\d{1,3}(?:\.\d{3})+$", tok)
        ):
            tok = tok.replace(".", "")
    try:
        return float(tok), unit
    except ValueError:
        return None, unit


def _parse_float(
    v,
    return_unit: bool = False,
    *,
    currency_decimals: int | None = None,
    european_thousands: bool = False,
):
    num, unit = _parse_value_and_unit(
        v,
        currency_decimals=currency_decimals,
        european_thousands=european_thousands,
    )
    if return_unit:
        return num, unit
    return num


def _inline_unit_factor(unit: str, kind: str) -> tuple[float, str]:
    u = str(unit or "").strip().lower()
    if not u:
        return 1.0, ""
    if kind == "weight":
        if u in ("kg", "千克", "公斤"):
            return 1000.0, "kg->g(×1000)"
        if u in ("lb", "lbs", "磅"):
            return 453.59237, "lb->g(×453.59)"
        if u in ("oz", "盎司"):
            return 28.34952, "oz->g(×28.35)"
        if u in ("g", "克"):
            return 1.0, "g"
    elif kind == "dim":
        if u in ("cm", "厘米"):
            return 1.0, "cm"
        if u in ("mm", "毫米"):
            return 0.1, "mm->cm(÷10)"
        if u in ("m", "米"):
            return 100.0, "m->cm(×100)"
        if u in ("in", "inch", "inches", "英寸"):
            return 2.54, "in->cm(×2.54)"
    return 1.0, ""


def _detect_unit_factor(header_name: str, kind: str) -> tuple[float, str]:
    low = str(header_name or "").lower()
    if kind == "weight":
        if re.search(r"\bkg\b|千克|公斤", low):
            return 1000.0, "kg->g(×1000)"
        if re.search(r"\blbs?\b|磅", low):
            return 453.59237, "lb->g(×453.59)"
        if re.search(r"\boz\b|盎司", low):
            return 28.34952, "oz->g(×28.35)"
        return 1.0, ""
    if kind == "dim":
        # 先判 cm/厘米/mm/毫米，再判独立 inch/in，避免 "Length in cm" 被误判为英寸
        if re.search(r"\bcm\b|厘米|\bcentimet(?:er|re)s?\b", low):
            return 1.0, ""
        if re.search(r"\bmm\b|毫米|\bmillimet(?:er|re)s?\b", low):
            return 0.1, "mm->cm(÷10)"
        cleaned = re.sub(
            r"\bin\s+(?:cm|mm|m|centimet(?:er|re)s?|millimet(?:er|re)s?|厘米|毫米|米)\b",
            " ",
            low,
        )
        if re.search(r"(?:^|[\s(_（])(?:in|inch|inches|英寸)(?:$|[\s)_）])", cleaned):
            return 2.54, "in->cm(×2.54)"
        return 1.0, ""
    return 1.0, ""


def _has_xlsx_images(raw: bytes) -> bool:
    try:
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
            return any(
                n.startswith("xl/drawings/") or n.startswith("xl/media/")
                for n in zf.namelist()
            )
    except Exception:
        return False


def _build_header_alias_set() -> set[str]:
    s: set[str] = set()
    for aliases in FIELD_ALIASES.values():
        for a in aliases:
            s.add(_norm_key(a))
    for a in MULTI_IMG_ALIASES:
        s.add(_norm_key(a))
    for a in MAIN_IMG_ALIASES:
        s.add(_norm_key(a))
    for pats in EXTRA_IMG_PATTERNS.values():
        for a in pats:
            s.add(_norm_key(a))
    for extra in ("ean", "gtin", "upc", "barcode", "条码", "条形码"):
        s.add(_norm_key(extra))
    return s


_HEADER_ALIAS_KEYS = _build_header_alias_set()


def _detect_header_index(non_empty_numbered: list[tuple[int, list]]) -> int:
    """在前 5 行非空行中自动探测真实表头行（跳过第 1 行合并横幅标题）。"""
    limit = min(5, len(non_empty_numbered))
    if limit <= 1:
        return 0
    best_i = 0
    best_score = -1e9
    for i in range(limit):
        _, row = non_empty_numbered[i]
        vals = [str(v).strip() for v in row if not _is_empty(v)]
        if not vals:
            continue
        uniq = {_norm_key(v) for v in vals if _norm_key(v)}
        alias_hits = sum(1 for k in uniq if k in _HEADER_ALIAS_KEYS)
        score = alias_hits * 5.0 + len(uniq) * 0.5
        if len(vals) == 1:
            score -= 10.0
        if score > best_score:
            best_score = score
            best_i = i
    return best_i


def _read_excel_rows(
    path: Path,
    sheet: str = "",
    drop_images: bool = False,
) -> tuple[list[str], list[list], str, dict]:
    raw = path.read_bytes()
    if raw.startswith(OLE2_MAGIC):
        raise SystemExit(
            f"[错误] 文件是老式 Excel 97-2003 二进制 .xls 格式：{path}\n"
            f"请先用 Excel / WPS 打开另存为 .xlsx 格式后再交给 AI 处理。"
        )
    if not raw.startswith(ZIP_MAGIC):
        raise SystemExit(f"[错误] 无法识别的表格文件格式（非 xlsx/伪装 xls）: {path}")

    has_img_parts = _has_xlsx_images(raw)
    load_images = has_img_parts and (not drop_images)
    warnings_list: list[str] = []
    images_meta: list[dict] = []
    row_heights: dict[int, float] = {}

    wb = openpyxl.load_workbook(
        io.BytesIO(raw),
        data_only=True,
        read_only=not load_images,
    )
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise SystemExit(f"[错误] 找不到工作表: {sheet!r}（可选: {wb.sheetnames}）")
            ws = wb[sheet]
        else:
            ws = wb.worksheets[0]
        sheet_name = ws.title
        all_rows = [(i + 1, list(r)) for i, r in enumerate(ws.iter_rows(values_only=True))]
        if load_images:
            row_heights = {
                int(rk): float(rd.height)
                for rk, rd in ws.row_dimensions.items()
                if rd.height is not None
            }
            for idx, img in enumerate(getattr(ws, "_images", [])):
                try:
                    data = img._data()
                    if not data:
                        raise ValueError("图片二进制为空")
                    fr = getattr(img.anchor, "_from", None)
                    if fr is None:
                        raise ValueError("缺少锚点 _from")
                    images_meta.append({
                        "src_row": int(fr.row) + 1,
                        "src_col": int(fr.col),
                        "data": bytes(data),
                        "width": getattr(img, "width", None),
                        "height": getattr(img, "height", None),
                        "row_height": row_heights.get(int(fr.row) + 1),
                    })
                except Exception as exc:
                    warnings_list.append(f"第 {idx + 1} 张浮动图片读取失败，已跳过：{exc}")
    finally:
        wb.close()

    # 保留真实 1-based Excel 行号，跳过全空行
    non_empty = [(rno, r) for rno, r in all_rows if any(not _is_empty(v) for v in r)]
    if not non_empty:
        raise SystemExit(f"[错误] 表格为空: {path}")

    hdr_pos = _detect_header_index(non_empty)
    hdr_row_num, hdr_raw = non_empty[hdr_pos]
    if hdr_pos > 0:
        warnings_list.append(f"已自动跳过前 {hdr_pos} 行非表头内容（如合并横幅标题），使用第 {hdr_row_num} 行作为表头。")

    data_items = non_empty[hdr_pos + 1:]
    hdr = [("" if v is None else str(v).strip()) for v in hdr_raw]
    width = len(hdr)
    while width > 0 and hdr[width - 1] == "" and all(
        (width - 1 >= len(r)) or _is_empty(r[width - 1]) for _, r in data_items
    ):
        width -= 1
    hdr = hdr[:width]
    row_numbers = [rno for rno, _ in data_items]
    rows = [(r + [None] * width)[:width] for _, r in data_items]
    meta = {
        "header_row": hdr_row_num,
        "row_numbers": row_numbers,
        "images": images_meta,
        "row_heights": row_heights,
        "has_images": has_img_parts,
        "warnings": warnings_list,
    }
    return hdr, rows, sheet_name, meta


def _build_mapping(hdr: list[str], site: str, custom_map: dict | None = None) -> dict:
    site_prof = load_site_profile(site)
    site_color_col = get_color_cands(site)[0]
    color_cands = list(get_color_cands(site)) + list(FIELD_ALIASES["__SITE_COLOR__"])

    norm_to_idx: dict[str, list[int]] = {}
    for i, h in enumerate(hdr):
        if not h:
            continue
        norm_to_idx.setdefault(_norm_key(h), []).append(i)

    used_idx: set[int] = set()
    mapped: dict[str, int] = {}       # std_col -> src_idx
    notes: list[str] = []

    def _claim(std_col: str, src_idx: int, reason: str = ""):
        if src_idx in used_idx or std_col in mapped:
            return
        mapped[std_col] = src_idx
        used_idx.add(src_idx)
        if reason:
            notes.append(reason)

    # 1) 用户/AI 自定义 --map 优先
    if custom_map:
        for src_name, target_name in custom_map.items():
            sk = _norm_key(src_name)
            if sk in norm_to_idx:
                for idx in norm_to_idx[sk]:
                    if idx not in used_idx:
                        _claim(target_name, idx, f"自定义映射: {hdr[idx]} -> {target_name}")
                        break

    # 2) 标准业务列别名匹配
    for std_col, aliases in FIELD_ALIASES.items():
        real_std = site_color_col if std_col == "__SITE_COLOR__" else std_col
        if real_std in mapped:
            continue
        cands = color_cands if std_col == "__SITE_COLOR__" else aliases
        # 先精确匹配（忽略大小写和空白），再归一化匹配
        found = None
        for al in cands:
            al_low = al.strip().lower()
            for i, h in enumerate(hdr):
                if i not in used_idx and h.strip().lower() == al_low:
                    found = i
                    break
            if found is not None:
                break
        if found is None:
            for al in cands:
                ak = _norm_key(al)
                for idx in norm_to_idx.get(ak, []):
                    if idx not in used_idx:
                        found = idx
                        break
                if found is not None:
                    break
        if found is not None:
            _claim(real_std, found)

    # 3) 独立图片列匹配（代理链接 1..9 / 主图 / 附图1..8 / Image 1..9）
    for al in MAIN_IMG_ALIASES:
        ak = _norm_key(al)
        for idx in norm_to_idx.get(ak, []):
            if idx not in used_idx:
                _claim("代理链接 1", idx)
                break
        if "代理链接 1" in mapped:
            break
    for img_num in range(2, 10):
        std_img = f"代理链接 {img_num}"
        if std_img in mapped:
            continue
        for al in EXTRA_IMG_PATTERNS[img_num]:
            ak = _norm_key(al)
            for idx in norm_to_idx.get(ak, []):
                if idx not in used_idx:
                    _claim(std_img, idx)
                    break
            if std_img in mapped:
                break

    # 4) 检测是否有单列多图（如 `图片链接` / `Images`）
    multi_img_idx = None
    if "代理链接 1" not in mapped:
        for al in MULTI_IMG_ALIASES:
            ak = _norm_key(al)
            for idx in norm_to_idx.get(ak, []):
                if idx not in used_idx:
                    multi_img_idx = idx
                    used_idx.add(idx)
                    notes.append(f"单列多图自动拆分: {hdr[idx]} -> 代理链接 1..9")
                    break
            if multi_img_idx is not None:
                break

    unmapped_idx = [i for i in range(len(hdr)) if i not in used_idx and hdr[i] != ""]
    return {
        "site": site_prof["code"],
        "site_color_col": site_color_col,
        "mapped": mapped,
        "multi_img_idx": multi_img_idx,
        "unmapped_idx": unmapped_idx,
        "notes": notes,
    }


def _format_price(raw_val, site_prof: dict, price_rx: re.Pattern, price_mode: str) -> tuple[object, bool]:
    if _is_empty(raw_val):
        return raw_val, False
    s = str(raw_val).strip()
    if price_rx.search(s):
        return s, False
    if price_mode == "keep":
        return raw_val, False
    cur = site_prof["currency"]
    code = site_prof["code"]
    dec = int(site_prof.get("currency_decimals", 0 if cur == "JPY" else 2))
    eu_thousands = code in ("DE", "FR", "IT", "ES")
    num = _parse_float(
        raw_val,
        currency_decimals=dec,
        european_thousands=eu_thousands,
    )
    if num is None or num <= 0:
        return raw_val, False
    if dec == 0:
        formatted = f"亚马逊-{code}：{int(round(num))} {cur}"
    else:
        formatted = f"亚马逊-{code}：{num:.{dec}f} {cur}"
    return formatted, True


def _analyze_structure(rows: list[list], sku_i: int | None, parent_i: int | None) -> dict:
    total = len(rows)
    if sku_i is None:
        return {"kind": "missing_sku", "total_rows": total, "parent_rows": 0, "child_rows": 0, "spu_groups": 0}
    if parent_i is None:
        return {"kind": "standalone_no_parent_col", "total_rows": total, "parent_rows": 0, "child_rows": 0, "spu_groups": 0}

    skus = set()
    parent_rows = 0
    child_rows = 0
    self_ref = 0
    ref_parents = set()
    for r in rows:
        sku = str(r[sku_i] or "").strip()
        par = str(r[parent_i] or "").strip()
        if not sku:
            continue
        skus.add(sku)
        if not par:
            parent_rows += 1
        elif par == sku:
            self_ref += 1
        else:
            child_rows += 1
            ref_parents.add(par)

    missing_parents = sorted(p for p in ref_parents if p not in skus)
    if missing_parents and parent_rows == 0:
        kind = "children_with_spu_no_parent_rows"
    elif missing_parents:
        kind = "mixed_missing_parents"
    else:
        kind = "standard"
    return {
        "kind": kind,
        "total_rows": total,
        "parent_rows": parent_rows,
        "child_rows": child_rows,
        "self_ref_rows": self_ref,
        "missing_parent_count": len(missing_parents),
        "missing_parents_sample": missing_parents[:10],
    }


def _inspect_payload(
    path: Path,
    hdr: list[str],
    rows: list[list],
    sheet_name: str,
    mapping_info: dict,
    price_mode: str,
    meta: dict | None = None,
) -> dict:
    meta = meta or {}
    warnings_list: list[str] = list(meta.get("warnings") or [])
    site = mapping_info["site"]
    site_prof = load_site_profile(site)
    price_rx = re.compile(get_price_regex(site), re.I)
    mapped = mapping_info["mapped"]
    site_color_col = mapping_info["site_color_col"]

    sku_i = mapped.get("SKU")
    parent_i = mapped.get("父SKU")
    price_i = mapped.get("亚马逊建议价")
    struct = _analyze_structure(rows, sku_i, parent_i)

    # 检测重复原始 SKU
    dup_skus: dict[str, int] = {}
    if sku_i is not None:
        seen_sku: dict[str, int] = {}
        for r in rows:
            s = str(r[sku_i] or "").strip()
            if not s:
                continue
            seen_sku[s] = seen_sku.get(s, 0) + 1
        dup_skus = {k: v for k, v in seen_sku.items() if v > 1}
        if dup_skus:
            sample = ", ".join(f"{k}(×{c})" for k, c in list(dup_skus.items())[:10])
            warnings_list.append(f"检测到 {len(dup_skus)} 个重复原始 SKU：{sample}")

    # 检测科学计数法 EAN / 条码
    ean_cols = [i for i, h in enumerate(hdr) if EAN_HEADER_RE.search(str(h or ""))]
    sci_ean_hits = []
    for i in ean_cols:
        for r_idx, r in enumerate(rows):
            v = r[i] if i < len(r) else None
            if _is_empty(v):
                continue
            sv = str(v).strip()
            if SCI_EAN_RE.match(sv):
                excel_rno = (meta.get("row_numbers") or [r_idx + 2] * len(rows))[r_idx]
                sci_ean_hits.append(f"行{excel_rno}({hdr[i]}={sv})")
    if sci_ean_hits:
        warnings_list.append(
            f"检测到 {len(sci_ean_hits)} 个科学计数法 EAN/条码（可能已在源表丢失精度，请核对原值）："
            + ", ".join(sci_ean_hits[:10])
        )

    # 检测价格是否需要转换
    price_std_cnt = 0
    price_num_cnt = 0
    if price_i is not None:
        for r in rows:
            v = r[price_i]
            if _is_empty(v):
                continue
            if price_rx.search(str(v)):
                price_std_cnt += 1
            elif _parse_float(v) is not None:
                price_num_cnt += 1

    # 检测是否已是公司自研标准表（无需多余转换）
    col_exact_ok = (
        sku_i is not None and hdr[sku_i] == "SKU"
        and parent_i is not None and hdr[parent_i] == "父SKU"
        and price_i is not None and hdr[price_i] == "亚马逊建议价"
        and "代理链接 1" in mapped and hdr[mapped["代理链接 1"]] == "代理链接 1"
        and site_color_col in mapped and hdr[mapped[site_color_col]] == site_color_col
    )
    already_standard = (
        col_exact_ok
        and struct["kind"] == "standard"
        and price_num_cnt == 0
        and mapping_info["multi_img_idx"] is None
    )

    # 判断是否建议 --sku-mode keep（例如语义型 SKU：TSHIRT-A-BLK-S）
    semantic_sku_samples = []
    if sku_i is not None:
        for r in rows[:20]:
            s = str(r[sku_i] or "").strip()
            if s and ("-" in s or "_" in s or len(re.sub(r"^[A-Za-z]+", "", s)) < 5):
                semantic_sku_samples.append(s)
    recommend_sku_mode = "keep" if (semantic_sku_samples and not already_standard) else "strip"

    unit_conversions = []
    for std_c, kind in (("重量(g)", "weight"), ("长", "dim"), ("宽", "dim"), ("高", "dim")):
        if std_c in mapped:
            fac, desc = _detect_unit_factor(hdr[mapped[std_c]], kind)
            if desc:
                unit_conversions.append(f"{hdr[mapped[std_c]]} -> {std_c} ({desc})")

    col_map_readable = {std_c: hdr[idx] for std_c, idx in mapped.items()}
    unmapped_headers = [hdr[i] for i in mapping_info["unmapped_idx"]]
    missing_core = [c for c in ("SKU", "产品名称", "产品标题", site_color_col, "亚马逊建议价", "代理链接 1") if c not in mapped and not (c == "代理链接 1" and mapping_info["multi_img_idx"] is not None)]

    return {
        "input": str(path),
        "sheet": sheet_name,
        "header_row": meta.get("header_row", 1),
        "site": site,
        "already_standard": already_standard,
        "structure": struct,
        "price_stats": {"standard_format": price_std_cnt, "numeric_need_convert": price_num_cnt, "currency": site_prof["currency"]},
        "unit_conversions": unit_conversions,
        "recommend_sku_mode": recommend_sku_mode,
        "semantic_sku_samples": semantic_sku_samples[:5],
        "mapped_columns": col_map_readable,
        "multi_img_source": hdr[mapping_info["multi_img_idx"]] if mapping_info["multi_img_idx"] is not None else "",
        "unmapped_columns": unmapped_headers,
        "missing_core_columns": missing_core,
        "duplicate_skus": dup_skus,
        "scientific_ean_count": len(sci_ean_hits),
        "source_images": len(meta.get("images") or []),
        "warnings": warnings_list,
        "notes": mapping_info["notes"],
    }


def _normalize_ean_cell(val) -> tuple[object, bool]:
    """将数字型 EAN 转为纯文本字符串以避免写回 Excel 后变成科学计数法。"""
    if isinstance(val, bool) or val is None:
        return val, False
    if isinstance(val, int):
        return str(val), True
    if isinstance(val, float) and val.is_integer():
        return str(int(round(val))), True
    s = str(val).strip()
    if s.isdigit():
        return s, True
    return val, False


def _convert_and_write(
    out_path: Path,
    hdr: list[str],
    rows: list[list],
    mapping_info: dict,
    synth_parents: str,
    price_mode: str,
    meta: dict | None = None,
) -> dict:
    meta = meta or {}
    row_numbers: list[int] = list(meta.get("row_numbers") or range(2, len(rows) + 2))
    images_meta: list[dict] = list(meta.get("images") or [])
    site = mapping_info["site"]
    site_prof = load_site_profile(site)
    price_rx = re.compile(get_price_regex(site), re.I)
    mapped = mapping_info["mapped"]
    site_color_col = mapping_info["site_color_col"]
    multi_img_idx = mapping_info["multi_img_idx"]
    unmapped_idx = mapping_info["unmapped_idx"]

    if "SKU" not in mapped:
        raise SystemExit("[错误] 找不到 SKU 列，请用 --map JSON 显式指定（例如 {\"你的SKU列名\": \"SKU\"}）")

    # 构建输出表头：标准核心列 + 代理链接 1..9 + 自定义非标准目标列 + 未映射原列（自动去重后缀，零丢失）
    out_headers = [site_color_col if c == "__SITE_COLOR__" else c for c in BASE_OUT_COLS]
    out_headers.extend(IMAGE_COLS)
    seen_out: set[str] = set(out_headers)
    conv_warnings: list[str] = []

    custom_extra_cols: list[str] = []
    for std_c in mapped:
        if std_c not in seen_out:
            custom_extra_cols.append(std_c)
            out_headers.append(std_c)
            seen_out.add(std_c)
            conv_warnings.append(f"自定义映射目标列 {std_c!r} 不在标准表头内，已保留为额外列（未丢弃）。")

    unmapped_out_names: dict[int, str] = {}
    extra_headers: list[str] = []
    name_counts: dict[str, int] = {}
    for i in unmapped_idx:
        base_name = hdr[i]
        cnt = name_counts.get(base_name, 0) + 1
        name_counts[base_name] = cnt
        cand = base_name if cnt == 1 else f"{base_name}_{cnt}"
        suffix_n = cnt
        while cand in seen_out:
            suffix_n += 1
            cand = f"{base_name}_{suffix_n}"
        if cand != base_name:
            conv_warnings.append(f"未映射列存在重名 {base_name!r}，第 {cnt} 次出现已自动重命名为 {cand!r} 以防覆盖。")
        unmapped_out_names[i] = cand
        extra_headers.append(cand)
        seen_out.add(cand)
    out_headers.extend(extra_headers)
    ean_out_cols = {ci for ci, h in enumerate(out_headers, start=1) if EAN_HEADER_RE.search(str(h or ""))}

    w_fac, w_desc = _detect_unit_factor(hdr[mapped["重量(g)"]], "weight") if "重量(g)" in mapped else (1.0, "")
    l_fac, l_desc = _detect_unit_factor(hdr[mapped["长"]], "dim") if "长" in mapped else (1.0, "")
    wi_fac, wi_desc = _detect_unit_factor(hdr[mapped["宽"]], "dim") if "宽" in mapped else (1.0, "")
    h_fac, h_desc = _detect_unit_factor(hdr[mapped["高"]], "dim") if "高" in mapped else (1.0, "")

    eu_thousands = site in ("DE", "FR", "IT", "ES")
    cur_dec = int(site_prof.get("currency_decimals", 0 if site_prof.get("currency") == "JPY" else 2))
    converted_rows = []
    prices_converted = 0
    self_ref_cleared = 0
    unit_rows_converted = 0
    skipped_url_frags = 0

    def _convert_measure(val, hdr_fac: float, kind: str, decimals: int):
        nonlocal unit_rows_converted
        if _is_empty(val):
            return val
        num, inline_u = _parse_value_and_unit(
            val,
            currency_decimals=cur_dec,
            european_thousands=eu_thousands,
        )
        if num is None:
            return val
        if inline_u:
            fac, _ = _inline_unit_factor(inline_u, kind)
            if fac != 1.0 or isinstance(val, str):
                unit_rows_converted += 1
                return round(num * fac, decimals)
        if hdr_fac != 1.0:
            unit_rows_converted += 1
            return round(num * hdr_fac, decimals)
        return val

    for idx_r, r in enumerate(rows):
        # 跳过整行全空
        if all(_is_empty(v) for v in r):
            continue
        src_rno = row_numbers[idx_r] if idx_r < len(row_numbers) else (idx_r + 2)
        rec: dict[str, object] = {c: None for c in out_headers}
        for std_c, src_idx in mapped.items():
            val = r[src_idx]
            if std_c == "亚马逊建议价":
                val, chg = _format_price(val, site_prof, price_rx, price_mode)
                if chg:
                    prices_converted += 1
            elif std_c == "重量(g)":
                val = _convert_measure(val, w_fac, "weight", 1)
            elif std_c == "长":
                val = _convert_measure(val, l_fac, "dim", 2)
            elif std_c == "宽":
                val = _convert_measure(val, wi_fac, "dim", 2)
            elif std_c == "高":
                val = _convert_measure(val, h_fac, "dim", 2)
            rec[std_c] = val

        # 拆分单列多图到 代理链接 1..9（保全含逗号 CDN URL 并过滤非 http(s) 碎片）
        if multi_img_idx is not None and not _is_empty(r[multi_img_idx]):
            raw_urls = [u.strip() for u in URL_SPLIT_RE.split(str(r[multi_img_idx])) if u.strip()]
            urls = [u for u in raw_urls if u.lower().startswith(("http://", "https://"))]
            skipped_url_frags += len(raw_urls) - len(urls)
            for img_i, u in enumerate(urls[:9], start=1):
                rec[f"代理链接 {img_i}"] = u

        # 保留所有未映射原列（按去重后的列名写入，防止同名列覆盖）
        for src_idx in unmapped_idx:
            rec[unmapped_out_names[src_idx]] = r[src_idx]

        # 清理自指父 SKU（单品行 SKU == 父SKU -> 父SKU 留空）
        sku_s = str(rec.get("SKU") or "").strip()
        par_s = str(rec.get("父SKU") or "").strip()
        if sku_s and par_s and sku_s == par_s:
            rec["父SKU"] = None
            self_ref_cleared += 1

        converted_rows.append((src_rno, rec))

    # 自动合成缺失的父体行（SPU 模式）
    existing_skus = {str(rec.get("SKU") or "").strip() for _, rec in converted_rows if rec.get("SKU") is not None}
    ref_order: OrderedDict[str, list[dict]] = OrderedDict()
    for _, rec in converted_rows:
        par = str(rec.get("父SKU") or "").strip()
        if par and par not in existing_skus:
            ref_order.setdefault(par, []).append(rec)

    need_synth = False
    if synth_parents == "always" and ref_order:
        need_synth = True
    elif synth_parents == "auto" and ref_order:
        need_synth = True

    final_rows: list[tuple[int | None, dict, bool]] = []
    synth_count = 0
    if need_synth:
        emitted_parents: set[str] = set()
        for src_rno, rec in converted_rows:
            par = str(rec.get("父SKU") or "").strip()
            if par and par in ref_order and par not in emitted_parents:
                kids = ref_order[par]
                first = kids[0]
                prec = dict(first)
                prec["SKU"] = par
                prec["父SKU"] = None
                # 颜色与尺码去重逗号汇总
                colors = list(OrderedDict.fromkeys(str(k.get(site_color_col) or "").strip() for k in kids if not _is_empty(k.get(site_color_col))))
                sizes = list(OrderedDict.fromkeys(str(k.get("尺寸") or "").strip() for k in kids if not _is_empty(k.get("尺寸"))))
                if colors:
                    prec[site_color_col] = ",".join(colors)
                if sizes:
                    prec["尺寸"] = ",".join(sizes)
                final_rows.append((None, prec, True))
                emitted_parents.add(par)
                synth_count += 1
            is_par = _is_empty(rec.get("父SKU"))
            final_rows.append((src_rno, rec, is_par))
    else:
        for src_rno, rec in converted_rows:
            final_rows.append((src_rno, rec, _is_empty(rec.get("父SKU"))))

    # 写出标准 xlsx
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "产品数据"
    ws.append(out_headers)

    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    par_fill = PatternFill("solid", fgColor="FFF2CC")
    par_font = Font(bold=True, size=10)

    for ci in range(1, len(out_headers) + 1):
        c = ws.cell(1, ci)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border

    sku_col_1 = 1
    src_to_out_row: dict[int, int] = {}
    for r_idx, (src_rno, rec, is_par) in enumerate(final_rows, start=2):
        if src_rno is not None:
            src_to_out_row[src_rno] = r_idx
        row_vals = [rec.get(h) for h in out_headers]
        ws.append(row_vals)
        for ci in range(1, len(out_headers) + 1):
            c = ws.cell(r_idx, ci)
            if ci in ean_out_cols and not _is_empty(c.value):
                ean_val, is_text_ean = _normalize_ean_cell(c.value)
                c.value = ean_val
                if is_text_ean:
                    c.number_format = "@"
            c.border = border
            if is_par:
                c.font = par_font
                if ci == sku_col_1:
                    c.fill = par_fill

    # 保留并重锚定浮动缩略图
    images_preserved = 0
    images_failed = 0
    if images_meta:
        if XLImage is None:
            conv_warnings.append("当前环境未安装 Pillow/openpyxl 图像依赖，无法写回浮动缩略图。")
            images_failed = len(images_meta)
        else:
            thumb_col_1 = (out_headers.index("产品缩略图") + 1) if "产品缩略图" in out_headers else 3
            for im in images_meta:
                target_row = src_to_out_row.get(im["src_row"])
                if target_row is None:
                    images_failed += 1
                    conv_warnings.append(f"原第 {im['src_row']} 行缩略图无对应输出数据行，已跳过。")
                    continue
                try:
                    xl_img = XLImage(io.BytesIO(im["data"]))
                    if im.get("width"):
                        xl_img.width = im["width"]
                    if im.get("height"):
                        xl_img.height = im["height"]
                    target_col_letter = get_column_letter(thumb_col_1)
                    ws.add_image(xl_img, f"{target_col_letter}{target_row}")
                    if im.get("row_height"):
                        ws.row_dimensions[target_row].height = im["row_height"]
                    images_preserved += 1
                except Exception as exc:
                    images_failed += 1
                    conv_warnings.append(f"原第 {im['src_row']} 行缩略图写回失败：{exc}")

    for ci, h in enumerate(out_headers, start=1):
        w = 16
        if h in ("长", "宽", "高"):
            w = 7
        elif h in ("重量(g)", "尺寸"):
            w = 10
        elif h in ("产品标题", "纯文字描述", "尺码表"):
            w = 34
        elif h.startswith("代理链接"):
            w = 28
        elif h in ("产品类型", "产品名称", "亚马逊建议价"):
            w = 22
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "C2"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    wb.close()

    if skipped_url_frags:
        conv_warnings.append(f"已过滤 {skipped_url_frags} 个非 http(s) 图片链接碎片。")

    return {
        "output": str(out_path),
        "input_rows": len(converted_rows),
        "output_rows": len(final_rows),
        "synthesized_parents": synth_count,
        "self_ref_cleared": self_ref_cleared,
        "prices_converted": prices_converted,
        "unit_rows_converted": unit_rows_converted,
        "images_preserved": images_preserved,
        "images_failed": images_failed,
        "skipped_url_fragments": skipped_url_frags,
        "warnings": conv_warnings,
        "unit_notes": [x for x in (w_desc, l_desc, wi_desc, h_desc) if x],
        "kept_extra_columns": extra_headers,
    }


def _print_inspect(info: dict) -> None:
    print(f"== 万能 ERP 表头检测 | 站点={info['site']} | 工作表={info['sheet']} ==")
    print(f"输入文件     : {info['input']}")
    print(f"已是标准格式 : {'是（可直接进第 0 步，无需转换）' if info['already_standard'] else '否（建议运行本脚本转换为标准表）'}")
    st = info["structure"]
    print(f"父子结构     : {st['kind']} | 总行={st['total_rows']} | 现有父行={st['parent_rows']} | 子行={st['child_rows']} | 缺失父体={st.get('missing_parent_count', 0)}")
    ps = info["price_stats"]
    print(f"价格列状态   : 已达标={ps['standard_format']} | 纯数字待转({ps['currency']})={ps['numeric_need_convert']}")
    print(f"建议 SKU 模式: --sku-mode {info['recommend_sku_mode']}" + (f"（示例语义SKU: {', '.join(info['semantic_sku_samples'])}）" if info["semantic_sku_samples"] else ""))
    if info["unit_conversions"]:
        print("单位自动换算 : " + "；".join(info["unit_conversions"]))
    print("\n已识别列映射:")
    for std_c, src_c in info["mapped_columns"].items():
        mark = "（同名直通）" if std_c == src_c else "（自动对齐）"
        print(f"  {src_c:<24} -> {std_c} {mark}")
    if info["multi_img_source"]:
        print(f"  {info['multi_img_source']:<24} -> 代理链接 1..9 （单列多图拆分）")
    if info["missing_core_columns"]:
        print("\n[提示] 暂未识别到的核心列: " + ", ".join(info["missing_core_columns"]))
    if info["unmapped_columns"]:
        print("原样保留在表尾的额外列: " + ", ".join(info["unmapped_columns"]))
    if info.get("warnings"):
        print("\n[告警]")
        for w in info["warnings"]:
            print(f"  - {w}")


def main() -> int:
    ap = argparse.ArgumentParser(description="万能第三方 ERP 产品表自动适配转换器")
    ap.add_argument("--input", required=True, help="输入表格路径（.xlsx 或伪装 .xls）")
    ap.add_argument("--output", default="", help="输出标准表路径（--inspect 模式下可省略）")
    ap.add_argument("--sheet", default="", help="可选：指定工作表名称（默认读取第一个工作表）")
    ap.add_argument("--site", default="", help="目标站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--map", default="", dest="map_file", help="可选：自定义列映射 JSON（{\"原列名\": \"标准列名\"}）")
    ap.add_argument("--inspect", action="store_true", help="仅检测与输出列映射对照，不写文件")
    ap.add_argument("--json", action="store_true", help="输出 JSON 格式结果")
    ap.add_argument("--drop-images", action="store_true", help="显式丢弃源表中的浮动缩略图（默认保留并重锚定）")
    ap.add_argument("--synth-parents", choices=("auto", "always", "never"), default="auto",
                    help="仅子体+SPU 无独立父行时自动合成父体行（默认 auto）")
    ap.add_argument("--price-mode", choices=("auto", "numeric", "keep"), default="auto",
                    help="价格格式化模式：auto=纯数字自动补站点币种 / keep=原样保留")
    args = ap.parse_args()

    in_path = Path(args.input).resolve()
    if not in_path.is_file():
        print(f"[错误] 输入文件不存在: {in_path}", file=sys.stderr)
        return 2

    site = get_site_code(explicit=args.site or None)
    custom_map = None
    if args.map_file:
        custom_map = json.loads(Path(args.map_file).read_text(encoding="utf-8"))

    hdr, rows, sheet_name, meta = _read_excel_rows(
        in_path,
        sheet=args.sheet,
        drop_images=args.drop_images,
    )
    mapping_info = _build_mapping(hdr, site, custom_map=custom_map)
    info = _inspect_payload(in_path, hdr, rows, sheet_name, mapping_info, args.price_mode, meta=meta)

    if args.inspect:
        if args.json:
            print(json.dumps(info, ensure_ascii=False, indent=2))
        else:
            _print_inspect(info)
        return 0

    if not args.output:
        print("[错误] 非 --inspect 模式必须提供 --output", file=sys.stderr)
        return 2

    out_path = Path(args.output).resolve()
    res = _convert_and_write(out_path, hdr, rows, mapping_info, args.synth_parents, args.price_mode, meta=meta)
    all_warnings = list(info.get("warnings") or []) + list(res.get("warnings") or [])
    payload = {**info, "warnings": all_warnings, "convert": res}
    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        _print_inspect(info)
        print("\n== 转换完成 ==")
        print(f"输出文件     : {res['output']}")
        print(f"行数变化     : {res['input_rows']} -> {res['output_rows']}（自动合成父体 {res['synthesized_parents']} 行，清理自指父SKU {res['self_ref_cleared']} 行）")
        print(f"价格标准化   : {res['prices_converted']} 格")
        if res["unit_rows_converted"]:
            print(f"单位换算格数 : {res['unit_rows_converted']}")
        if res["images_preserved"] or res["images_failed"]:
            print(f"浮动缩略图   : 保留 {res['images_preserved']} 张，跳过/失败 {res['images_failed']} 张")
        if res.get("warnings"):
            print("[转换告警]")
            for w in res["warnings"]:
                print(f"  - {w}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
