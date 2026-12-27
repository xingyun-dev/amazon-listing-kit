#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""read_product_table.py — 从 ERP 产品表抽出做 A+ 需要的全部事实（按表头列名/别名定位，不按列号）。

用法：
    python read_product_table.py product_xxx.xlsx --parent AGX261124006
    python read_product_table.py product_xxx.xlsx --parent AGX261124006 --out profile.json

输出 JSON：
    parent / custom_parent / title / highlights / bullets[5] / material / fabric
    colors: [{name, size, weight_g, link1, link2}]   # 每色取第一行（最小码）的代理图
    size_rows: [{size, age, waist_cm, hip_cm, length_cm, leg_opening_cm, weight_g}]
遇到 代理链接 1 / 2 为空的颜色，会在 "warnings" 里点名，别静默跳过。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import openpyxl

SIZE_RE = re.compile(
    r"Recommended Age:\s*(?P<age>.+?)\s+Size:\s*(?P<size>\d+)\s+Size\.:.*?"
    r"Waist:\s*(?P<waist>\d+)cm.*?Hip:\s*(?P<hip>\d+)cm.*?"
    r"Pants Length:\s*(?P<length>\d+)cm.*?Leg opening:\s*(?P<leg>\d+)cm",
    re.S,
)

# 列名别名映射（规范化后匹配：去 BOM/NBSP/多余空白）
HEADER_ALIASES = {
    "SKU": ["SKU", "sku"],
    "父SKU": ["父SKU", "ParentSKU", "parent_sku"],
    "自定义父SKU": ["自定义父SKU", "平台父SKU", "custom_parent_sku"],
    "亚马逊德国站颜色": ["亚马逊德国站颜色", "DE颜色", "颜色", "Color", "Farbe"],
    "尺寸": ["尺寸", "尺码", "Size", "Größe"],
    "重量(g)": ["重量(g)", "重量（g）", "单品重量(g)", "重量", "Weight(g)"],
    "代理链接 1": ["代理链接 1", "代理链接1", "主图链接", "图片链接1", "Image1"],
    "代理链接 2": ["代理链接 2", "代理链接2", "图片链接2", "Image2"],
    "尺码表": ["尺码表", "尺码信息", "SizeChart"],
    "德语标题": ["德语标题", "标题", "Title"],
    "德语亮点": ["德语亮点", "亮点", "Highlight", "ItemHighlights"],
    "五点描述(完整)": ["五点描述(完整)", "五点描述（完整）", "五点完整"],
    "材质大类(EU Material)": ["材质大类(EU Material)", "材质大类（EU Material）", "材质大类", "EU Material"],
    "纤维成分(EU Fabric)": ["纤维成分(EU Fabric)", "纤维成分（EU Fabric）", "纤维成分", "EU Fabric"],
}
for _i in range(1, 6):
    HEADER_ALIASES[f"五点{_i}"] = [f"五点{_i}", f"五点 {_i}", f"Bullet{_i}"]


def norm(v) -> str:
    if v is None:
        return ""
    s = str(v).replace("\ufeff", "").replace("\u00a0", " ").strip()
    return s


def _norm_hdr(v) -> str:
    return re.sub(r"\s+", " ", norm(v))


def _canon_key(s: str) -> str:
    """更宽松的键名（去空格、统一括号）供兜底匹配。"""
    s = _norm_hdr(s).replace("（", "(").replace("）", ")")
    return re.sub(r"\s+", "", s).lower()


def _find_header_and_rows(ws):
    """在前 5 行中自动定位含 SKU 的真实表头行，防止标题横幅或空行导致崩溃。"""
    it = ws.iter_rows(values_only=True)
    buffered = []
    hdr = None
    for idx in range(5):
        row = next(it, None)
        if row is None:
            break
        normed = [_norm_hdr(h) for h in row]
        keys = {_canon_key(h) for h in normed if h}
        if "sku" in keys:
            hdr = normed
            break
        buffered.append(row)
    if hdr is None:
        if not buffered:
            raise SystemExit("产品表为空，找不到表头行")
        raise SystemExit("前 5 行内找不到 SKU 表头列，请检查产品表格式")
    return hdr, it


def _build_col_index(hdr: list[str]) -> dict[str, int]:
    exact = {h: i for i, h in enumerate(hdr) if h}
    loose = {}
    for i, h in enumerate(hdr):
        ck = _canon_key(h)
        if ck and ck not in loose:
            loose[ck] = i
    resolved = {}
    for canonical, aliases in HEADER_ALIASES.items():
        found = None
        for al in aliases:
            if al in exact:
                found = exact[al]
                break
        if found is None:
            for al in aliases:
                ck = _canon_key(al)
                if ck in loose:
                    found = loose[ck]
                    break
        if found is not None:
            resolved[canonical] = found
    return resolved


def extract(xlsx: str | Path, parent: str) -> dict:
    p = Path(xlsx)
    if not p.exists():
        raise SystemExit(f"找不到产品表文件：{p}")
    wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
    try:
        if not wb.sheetnames:
            raise SystemExit(f"工作簿无工作表：{p}")
        ws = wb[wb.sheetnames[0]]
        hdr, it = _find_header_and_rows(ws)
        ix = _build_col_index(hdr)

        def col(r, name):
            i = ix.get(name)
            return norm(r[i]) if i is not None and i < len(r) else ""

        target = norm(parent)
        parent_row, children = None, []
        fallback_parent_row, fallback_children = None, []
        for r in it:
            if not r or not any(v is not None and norm(v) != "" for v in r):
                continue
            sku = col(r, "SKU")
            psku = col(r, "父SKU")
            cpsku = col(r, "自定义父SKU")
            is_parent_flag = (not psku) or (psku == sku)
            if sku == target and is_parent_flag:
                parent_row = r
            elif psku == target:
                children.append(r)
            elif cpsku == target:
                if is_parent_flag:
                    fallback_parent_row = r
                else:
                    fallback_children.append(r)

        if parent_row is None and fallback_parent_row is not None:
            parent_row = fallback_parent_row
            children = fallback_children

        if parent_row is None:
            raise SystemExit(f"找不到父体行：{parent}（检查 --parent 是否为父 SKU 或自定义父 SKU）")

        colors, seen = [], set()
        warnings = []
        for r in children:
            c = col(r, "亚马逊德国站颜色")
            if not c or c in seen:
                continue
            seen.add(c)
            l1, l2 = col(r, "代理链接 1"), col(r, "代理链接 2")
            if not l1:
                warnings.append(f"{c}: 代理链接 1 为空（身份参考图缺失）")
            if not l2:
                warnings.append(f"{c}: 代理链接 2 为空（色卡实拍缺失）")
            colors.append({
                "name": c,
                "size": col(r, "尺寸"),
                "weight_g": col(r, "重量(g)"),
                "link1": l1,
                "link2": l2,
            })

        age_weight = {}
        for r in children:
            a, w = col(r, "尺寸"), col(r, "重量(g)")
            ak = re.sub(r"\s+", " ", a).strip().lower()
            if ak and ak not in age_weight:
                age_weight[ak] = w

        size_rows = []
        for m in SIZE_RE.finditer(col(parent_row, "尺码表")):
            d = m.groupdict()
            raw_age = re.sub(r"\s+", " ", m.group("age")).strip()
            age = re.sub(r"\s*Years?$", "", raw_age, flags=re.I).replace("-", "–") + " J."
            size_rows.append({
                "size": d["size"],
                "age": age,
                "waist_cm": int(d["waist"]),
                "hip_cm": int(d["hip"]),
                "length_cm": int(d["length"]),
                "leg_opening_cm": int(d["leg"]),
                "weight_g": age_weight.get(raw_age.lower(), ""),
            })

        bullets = [col(parent_row, f"五点{i}") for i in range(1, 6)]
        profile = {
            "parent": col(parent_row, "SKU") or target,
            "custom_parent": col(parent_row, "自定义父SKU"),
            "title": col(parent_row, "德语标题"),
            "highlights": col(parent_row, "德语亮点"),
            "bullets": bullets,
            "bullets_full": col(parent_row, "五点描述(完整)"),
            "material": col(parent_row, "材质大类(EU Material)"),
            "fabric": col(parent_row, "纤维成分(EU Fabric)"),
            "colors": colors,
            "size_rows": size_rows,
            "warnings": warnings,
        }
        return profile
    finally:
        wb.close()


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            try:
                _s.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    ap = argparse.ArgumentParser(description="从 ERP 产品表提取 A+ 所需事实 JSON")
    ap.add_argument("xlsx")
    ap.add_argument("--parent", required=True)
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    prof = extract(a.xlsx, a.parent)
    txt = json.dumps(prof, ensure_ascii=False, indent=2)
    if a.out:
        out_p = Path(a.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(txt, encoding="utf-8")
        print(f"写好了：{out_p}")
    else:
        print(txt)
