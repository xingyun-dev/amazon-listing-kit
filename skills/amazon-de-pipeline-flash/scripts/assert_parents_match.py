#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""模板 ↔ 产品表 父子结构一致性断言（flash v2.13，2026-12-24 用户要求。

背景：261223DE 产品表已把子款并入大链接，但填模板时被按子款前缀拆成 12 个父体
（用户：「产品表中明明已经合并大链接了，怎么在填模板时没有」）。
assert_filled.py 只校验模板内部父子完整，抓不到「模板父体结构 ≠ 产品表大链接」。
本脚本拿产品表的 父SKU / 自定义父SKU 当唯一准绳，逐父体比对模板：
  模板父体集合 == 源表父体集合（自定义SKU）
  每个父体下的子体集合 == 源表该父体的子体集合（自定义SKU）
差异逐条列出 → 退出码 1，不许交付。

口径：config/口径.yaml「模板填写 > 父子关系」

用法：
  python assert_parents_match.py --tpl <模板.xlsm> --src <源表.xlsx> [--src 第二张 ...]
  python assert_parents_match.py --tpl 模板.xlsm --src 源表1.xlsx --src 源表2.xlsx --json out.json
"""
import argparse
import json
import sys
from collections import defaultdict
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("需要 openpyxl")

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lib.assert_filled import (  # noqa: E402
    api_col_map, require_col, norm_text, PARENT_VALUES, CHILD_VALUES,
)
from lib.site_profile import (  # noqa: E402
    get_site_code, load_site_profile, resolve_sheet_name, get_color_cands,
)

SKU_KEYS = ("SKU", "sku")
PAR_KEYS = ("父SKU", "父 SKU", "父sku")
CSKU_KEYS = ("自定义SKU", "自定义 SKU", "自定义sku")
CPAR_KEYS = ("自定义父SKU", "自定义父 SKU", "自定义父sku")
COLOR_KEYS = ("亚马逊德国站颜色", "颜色", "Color", "Colour", "Farbe", "Couleur", "Colore", "カラー")
SIZE_KEYS = ("尺寸", "Size")


def _pick(hdr, names):
    for i, h in enumerate(hdr):
        if h is None:
            continue
        t = norm_text(h).replace(" ", "")
        for n in names:
            if t == norm_text(n).replace(" ", ""):
                return i
    return None


def read_source(paths, site=None):
    """从产品表（可多张）读出期望结构：parents={parent_csku: set(child_csku)}，以及每行来源。"""
    exp = defaultdict(set)
    meta = {}
    problems = []
    color_cands = tuple(dict.fromkeys(list(get_color_cands(site=site)) + list(COLOR_KEYS)))
    for p in paths:
        p = Path(p)
        wb = load_workbook(p, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        hdr = list(next(it))
        i_sky, i_par = _pick(hdr, SKU_KEYS), _pick(hdr, PAR_KEYS)
        i_cs, i_cp = _pick(hdr, CSKU_KEYS), _pick(hdr, CPAR_KEYS)
        miss = [n for n, v in (("SKU", i_sky), ("父SKU", i_par), ("自定义SKU", i_cs), ("自定义父SKU", i_cp)) if v is None]
        if miss:
            problems.append("%s 缺列: %s" % (p.name, ",".join(miss)))
            wb.close()
            continue
        i_col, i_siz = _pick(hdr, color_cands), _pick(hdr, SIZE_KEYS)
        rows = []
        for r in it:
            if r is None or len(r) <= max(i_cs, i_cp):
                continue
            csku = norm_text(r[i_cs])
            if not csku:
                continue
            par_raw = norm_text(r[i_par])
            cpar = norm_text(r[i_cp])
            color = norm_text(r[i_col]) if i_col is not None and i_col < len(r) else ""
            size = norm_text(r[i_siz]) if i_siz is not None and i_siz < len(r) else ""
            rows.append((norm_text(r[i_sky]), par_raw, csku, cpar, color, size))
        by_sku = {s: c for s, pr, c, cp, _c, _s in rows if s and not pr}
        n_par = 0
        for s, pr, c, cp, color, size in rows:
            if not pr:
                exp[c]  # ensure parent exists（含只有父体行的孤立父体）
                meta.setdefault(c, {"src": p.name, "children": 0})
                n_par += 1
                continue
            # 汇总/空壳行：颜色或尺码是逗号列举（多个取值）→ 不是真实变体，模板本就不填
            # 与填表器 build 脚本 stats["skipped"] 的判据一致
            if "," in color or "," in size:
                meta.setdefault("_skipped", {"src": p.name, "children": 0})
                meta["_skipped"]["children"] += 1
                continue
            pc = cp or by_sku.get(pr, "")
            if not pc:
                problems.append("%s 子体 %s 的父SKU %r 在表里找不到父行、自定义父SKU 也为空" % (p.name, c, pr))
                continue
            exp[pc].add(c)
            meta.setdefault(pc, {"src": p.name, "children": 0})["children"] += 1
        wb.close()
    return exp, meta, problems


def read_template(path, site=None):
    """读模板主表（自动识别 9 站本地化表名）：父体集合 + 父→子集合。"""
    site_code = get_site_code(explicit=site)
    site_prof = load_site_profile(site=site_code)
    parent_vals = set(PARENT_VALUES) | set(site_prof.get("parentage", {}).get("parent", ()))
    child_vals = set(CHILD_VALUES) | set(site_prof.get("parentage", {}).get("child", ()))
    wb = load_workbook(Path(path), read_only=True, data_only=True)
    tpl_sheet = resolve_sheet_name(wb.sheetnames, "template", site=site_code)
    if not tpl_sheet:
        wb.close()
        sys.exit(f"模板里找不到主工作表（site={site_code}，实际表名={wb.sheetnames}）: {path}")
    ws = wb[tpl_sheet]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    api_row = 4
    api = api_col_map(rows, api_row) if len(rows) > api_row else {}
    if not any(a.startswith("contribution_sku") for a in api):
        for ri in range(min(10, len(rows))):
            cand = api_col_map(rows, ri)
            if any(a.startswith("contribution_sku") for a in cand):
                api_row = ri
                api = cand
                break
    first_row = max(6, api_row + 2)
    c_sku = require_col(api, "contribution_sku#1.value", "SKU")
    c_lvl = require_col(api, "parentage_level#1.value", "父子层级")
    c_par = require_col(api, "child_parent_sku_relationship#1.parent_sku", "父SKU")
    got = defaultdict(set)
    parents = set()
    singles = set()
    n_rows = 0
    for r in range(first_row, len(rows)):
        row = rows[r]
        sku = norm_text(row[c_sku - 1]) if c_sku - 1 < len(row) else ""
        lvl = norm_text(row[c_lvl - 1]) if c_lvl - 1 < len(row) else ""
        par = norm_text(row[c_par - 1]) if c_par - 1 < len(row) else ""
        if not sku and not lvl:
            continue
        n_rows += 1
        if lvl in parent_vals:
            parents.add(sku)
            got.setdefault(sku, set())
        elif lvl in child_vals:
            got[par].add(sku)
        elif not lvl and not par:
            singles.add(sku)
    return got, parents, singles, n_rows


def compare(tpl, src_paths, site=None):
    tpl_got, tpl_parents, tpl_singles, n_rows = read_template(tpl, site=site)
    exp, meta, problems = read_source(src_paths, site=site)
    exp_singles = {p for p, kids in exp.items() if not kids}
    exp_parents = {p for p, kids in exp.items() if kids}
    diffs = []
    # 若模板与源表都无独立单品，则把源表 0 子体项仍视作父体报错（保持旧行为）
    if not tpl_singles and not exp_singles:
        exp_parents = set(exp)
    elif tpl_singles or exp_singles:
        for s in sorted(exp_singles - tpl_singles):
            if s not in tpl_parents:
                diffs.append("模板缺单品: %s（源表 %s）" % (s, meta.get(s, {}).get("src", "?")))
        for s in sorted(tpl_singles - exp_singles):
            diffs.append("模板多单品: %s（源表无此独立单品）" % s)
    for p in sorted(exp_parents - tpl_parents):
        diffs.append("模板缺父体: %s（源表 %s，应有 %d 子体）" % (p, meta.get(p, {}).get("src", "?"), len(exp[p])))
    for p in sorted(tpl_parents - exp_parents):
        diffs.append("模板多父体: %s（源表无此父体，模板挂 %d 子体 → 擅自拆分）" % (p, len(tpl_got.get(p, ()))))
    for p in sorted(exp_parents & tpl_parents):
        miss = exp[p] - tpl_got.get(p, set())
        extra = tpl_got.get(p, set()) - exp[p]
        for c in sorted(miss):
            diffs.append("父体 %s 模板少子体: %s" % (p, c))
        for c in sorted(extra):
            diffs.append("父体 %s 模板多子体: %s（源表不挂在该父下）" % (p, c))
    # 模板里子体挂到了别的父体下（防「挂错父」而不是缺/多）
    tpl_all_kids = {k for v in tpl_got.values() for k in v}
    exp_all_kids = {k for p in exp_parents for k in exp[p]}
    for c in sorted(exp_all_kids & tpl_all_kids):
        want = next((p for p in exp_parents if c in exp[p]), None)
        gotp = next((p for p, s in tpl_got.items() if c in s), None)
        if want is not None and gotp is not None and want != gotp:
            diffs.append("子体 %s 挂错父: 模板挂在 %s，源表在 %s" % (c, gotp, want))
    res = {
        "tpl": str(tpl), "rows": n_rows, "skipped_summary_rows": meta.get("_skipped", {}).get("children", 0),
        "tpl_parents": len(tpl_parents), "tpl_children": len(tpl_all_kids), "tpl_singles": len(tpl_singles),
        "exp_parents": len(exp_parents), "exp_children": len(exp_all_kids), "exp_singles": len(exp_singles),
        "problems": problems, "diffs": diffs,
        "ok": not diffs and not problems,
    }
    return res


def main():
    ap = argparse.ArgumentParser(description="模板父子结构 ↔ 产品表大链接一致性断言")
    ap.add_argument("--tpl", required=True, help="模板 .xlsm")
    ap.add_argument("--src", action="append", required=True, help="源产品表 .xlsx，可多次给（同模板覆盖多张表时全给）")
    ap.add_argument("--json", dest="json_out", default="", help="结果另存 JSON")
    ap.add_argument("--max-show", type=int, default=40)
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    a = ap.parse_args()
    res = compare(a.tpl, a.src, site=a.site or None)
    print(("[OK]  " if res["ok"] else "[FAIL] ") + Path(a.tpl).name)
    print("  模板: %d 行 / %d 父体 / %d 子体   源表: %d 父体 / %d 子体（另有 %d 条逗号列举汇总空壳行，不算真实变体）"
          % (res["rows"], res["tpl_parents"], res["tpl_children"], res["exp_parents"], res["exp_children"],
             res["skipped_summary_rows"]))
    for s in (res["problems"] + res["diffs"])[:a.max_show]:
        print("   - " + s)
    n = len(res["problems"]) + len(res["diffs"])
    if n > a.max_show:
        print("   ...（共 %d 条，只显示前 %d 条）" % (n, a.max_show))
    if a.json_out:
        Path(a.json_out).write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
