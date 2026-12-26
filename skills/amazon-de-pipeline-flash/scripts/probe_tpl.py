# -*- coding: utf-8 -*-
"""探查模板结构并落盘缓存：Vorlage 列映射 / Gültige Werte 合法值 / 节点池 / 颜色色系。
一次探查、跨批复用（按 product type + 模板指纹）。主对话只收一行摘要，不收明细。"""
import argparse, json, re, sys
from pathlib import Path
import openpyxl
from lib.common import (load_cfg, tpl_fingerprint, cache_get, cache_set,
                        norm_api, build_header_map, read_rows)


def probe(tpl_path, force=False):
    tpl = Path(tpl_path)
    fp = tpl_fingerprint(tpl)
    cached = cache_get("tpl", fp)
    if cached and not force:
        return cached, True, fp

    wb = openpyxl.load_workbook(tpl, read_only=True, data_only=True)
    result = {"fingerprint": fp, "file": tpl.name, "sheets": wb.sheetnames}

    # 1) Vorlage 列映射（第5行 API 名，顺序读避免 read_only 随机 ws.cell 性能坑）
    ws = wb["Vorlage"]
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

    # 2) Gültige Werte 合法值组
    v = wb["Gültige Werte"]
    groups = {}
    for row in v.iter_rows(values_only=True):
        cells = list(row)
        if len(cells) < 3 or not cells[1]:
            continue
        key = str(cells[1]).replace("\xa0", " ").strip()
        vals = [str(x).strip() for x in cells[2:] if x not in (None, "")]
        if vals:
            groups.setdefault(key, vals)
    result["valid_groups"] = groups

    # 3) 节点池（Daten durchsuchen）
    nodes = []
    if "Daten durchsuchen" in wb.sheetnames:
        ns = wb["Daten durchsuchen"]
        for row in ns.iter_rows(values_only=True):
            if row[0] and len(row) > 1:
                nodes.append([str(row[0]).strip(), str(row[1]).strip() if row[1] else ""])
    result["nodes"] = nodes
    result["node_count"] = len(nodes)

    # 4) 颜色色系（从合法值组里挑 Farbzuordnung / standardisierte Farbe）
    color_families = {}
    for k, vals in groups.items():
        if any(t in k.lower() for t in ["farbzuordnung", "standardisierte farbe", "farbe"]):
            color_families[k] = vals
    result["color_families"] = color_families

    wb.close()
    cache_set("tpl", fp, result)
    return result, False, fp


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tpl", required=True, help="官方 flat file 模板路径")
    ap.add_argument("--product-type", default="", help="品类，如 PANTS；用于别名缓存")
    ap.add_argument("--force", action="store_true", help="强制重探查（模板换版时用）")
    args = ap.parse_args()

    data, hit, fp = probe(args.tpl, args.force)
    if args.product_type:
        cache_set("tpl", args.product_type, data)
    # 主对话只回一行摘要
    print(f"[probe] {'CACHE HIT' if hit else 'PROBED'} fp={fp} "
          f"cols={len(data['api_cols'])} valid_groups={len(data['valid_groups'])} "
          f"nodes={data['node_count']} color_groups={len(data['color_families'])}")


if __name__ == "__main__":
    main()
