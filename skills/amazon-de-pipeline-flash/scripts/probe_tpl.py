# -*- coding: utf-8 -*-
"""探查模板结构并落盘缓存：模板表列映射 / 合法值表 / 节点池 / 颜色色系。
一次探查、跨批复用（按 product type + 模板指纹）。支持 DE/US/UK/FR/IT/ES/JP/CA/AU 本地化表名。
主对话只收一行摘要，不收明细。"""
import argparse, json, re, sys
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
import openpyxl
from lib.common import (load_cfg, tpl_fingerprint, cache_get, cache_set,
                        norm_api, build_header_map, read_rows)
from lib.site_profile import get_site_code, resolve_sheet_name


COLOR_FAMILY_KEYS = (
    "farbzuordnung", "standardisierte farbe", "farbe",
    "color map", "standardized color", "colour map", "standardized colour", "color", "colour",
    "couleur", "colore", "mapa de color", "カラー", "色",
)


def probe(tpl_path, force=False, site=None):
    tpl = Path(tpl_path)
    site_code = get_site_code(explicit=site)
    fp = tpl_fingerprint(tpl)
    cached = cache_get("tpl", fp)
    if cached and not force:
        return cached, True, fp

    wb = openpyxl.load_workbook(tpl, read_only=True, data_only=True)
    result = {"fingerprint": fp, "file": tpl.name, "site": site_code, "sheets": wb.sheetnames}

    # 1) 模板主表列映射（第5行 API 名，顺序读避免 read_only 随机 ws.cell 性能坑）
    tpl_sheet = resolve_sheet_name(wb.sheetnames, "template", site=site_code)
    if not tpl_sheet:
        wb.close()
        raise SystemExit(f"找不到模板主表（site={site_code}），工作簿实际表名: {wb.sheetnames}")
    ws = wb[tpl_sheet]
    result["template_sheet"] = tpl_sheet
    head_rows = list(ws.iter_rows(min_row=1, max_row=5, values_only=True))
    api_row = head_rows[4] if len(head_rows) >= 5 else ()
    label_row = head_rows[3] if len(head_rows) >= 4 else ()
    api_cols = {}
    label_cols = {}
    for c, raw in enumerate(api_row, 1):
        if raw:
            api_cols.setdefault(norm_api(raw), c)
    for c, raw in enumerate(label_row, 1):
        if raw:
            label_cols.setdefault(str(raw).replace("\xa0", " ").strip(), c)
    result["api_cols"] = api_cols
    result["label_cols"] = label_cols
    result["max_col"] = max(len(api_row), len(label_row))

    # 2) 合法值表（Gültige Werte / Valid Values / Valeurs valides 等）
    groups = {}
    valid_sheet = resolve_sheet_name(wb.sheetnames, "valid_values", site=site_code)
    result["valid_values_sheet"] = valid_sheet
    if valid_sheet:
        v = wb[valid_sheet]
        for row in v.iter_rows(values_only=True):
            cells = list(row)
            if len(cells) < 3 or not cells[1]:
                continue
            key = str(cells[1]).replace("\xa0", " ").strip()
            vals = [str(x).strip() for x in cells[2:] if x not in (None, "")]
            if vals:
                groups.setdefault(key, vals)
    result["valid_groups"] = groups

    # 3) 节点池（Daten durchsuchen / Browse Data / Données de navigation 等）
    nodes = []
    browse_sheet = resolve_sheet_name(wb.sheetnames, "browse_data", site=site_code)
    result["browse_data_sheet"] = browse_sheet
    if browse_sheet:
        ns = wb[browse_sheet]
        for row in ns.iter_rows(values_only=True):
            if row and row[0] and len(row) > 1:
                nodes.append([str(row[0]).strip(), str(row[1]).strip() if row[1] else ""])
    result["nodes"] = nodes
    result["node_count"] = len(nodes)

    # 4) 颜色色系（从合法值组里挑多语种色系/标准色组）
    color_families = {}
    for k, vals in groups.items():
        kl = k.lower()
        if any(t in kl for t in COLOR_FAMILY_KEYS):
            color_families[k] = vals
    result["color_families"] = color_families

    wb.close()
    cache_set("tpl", fp, result)
    return result, False, fp


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tpl", required=True, help="官方 flat file 模板路径")
    ap.add_argument("--product-type", default="", help="品类，如 PANTS；用于别名缓存")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--force", action="store_true", help="强制重探查（模板换版时用）")
    args = ap.parse_args()

    site_code = get_site_code(explicit=args.site or None)
    data, hit, fp = probe(args.tpl, args.force, site=site_code)
    if args.product_type:
        cache_set("tpl", args.product_type, data)
    # 主对话只回一行摘要
    print(f"[probe] {'CACHE HIT' if hit else 'PROBED'} site={site_code} fp={fp} "
          f"sheet={data.get('template_sheet', 'Vorlage')} "
          f"cols={len(data['api_cols'])} valid_groups={len(data['valid_groups'])} "
          f"nodes={data['node_count']} color_groups={len(data['color_families'])}")


if __name__ == "__main__":
    main()
