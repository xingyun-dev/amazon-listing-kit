# -*- coding: utf-8 -*-
"""通用非服装类目填模板器（纯配置驱动，支持家居/户外/厨房/宠物/配件等）。

设计原则：
  - 零服装专属硬编码（不写领型、袖长、服装尺码组、腰线、性别/人群等）。
  - 同一份脚本通吃「有变体大链接（Eltern/Kind，如仅颜色/自定义变体）」和「单品独立行」。
  - 任意品类特有字段全通过 profile JSON 的 column_map / fields / parent_fields / child_fields 注入。
  - Zip 级仅替换 Vorlage（lib/patch_xlsm.py），写出后强制调用 lib/assert_filled.py。

用法：
  python fill_template_generic.py --profile config/mappings/GENERIC_NON_APPAREL_EXAMPLE.json \
      --data-dir <交付> --tpl-dir <上传模板文件> --out-dir <交付/上架模板> \
      [--rowpos <工作/_tmp/white_bg_rows.json>] [--type HOME_ORGANIZER] [--stats-out stats.json]
"""
import argparse
import collections
import json
import re
import sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from lib.patch_xlsm import fill_sheet  # noqa: E402
from lib.common import load_cfg, norm_api, color_family_of, ensure_no_lock  # noqa: E402
from lib.assert_filled import assert_filled  # noqa: E402


def num(v):
    if v in (None, ""):
        return None
    try:
        f = float(v)
        return int(f) if f == int(f) else round(f, 2)
    except Exception:
        return None


class Tpl:
    """一次顺序读取模板：第 4 行 label、第 5 行 API 名、Gültige Werte 合法值枚举。"""

    def __init__(self, path):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb["Vorlage"]
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            rows.append(row)
            if i >= 6:
                break
        self.api, self.label = {}, {}
        max_c = max(len(r) for r in rows)
        for c in range(1, max_c + 1):
            a = rows[4][c - 1] if c - 1 < len(rows[4]) else None
            lab = rows[3][c - 1] if c - 1 < len(rows[3]) else None
            if a:
                self.api.setdefault(norm_api(a), c)
            if lab:
                self.label[c] = str(lab).replace("\xa0", " ").strip()
        self.valid = {}
        for gname in ("Gültige Werte", "Gueltige Werte"):
            if gname in wb.sheetnames:
                v = wb[gname]
                for row in v.iter_rows(values_only=True):
                    if len(row) < 2 or not row[1]:
                        continue
                    key = str(row[1]).split(" - [")[0].replace("\xa0", " ").strip()
                    vals = [str(x).strip() for x in row[2:] if x not in (None, "")]
                    if vals:
                        self.valid.setdefault(key, set()).update(vals)
                break
        wb.close()
        self.by_label = {}
        for c, lab in self.label.items():
            self.by_label.setdefault(lab, c)

    def C(self, name):
        if not name:
            return None
        if name in self.api:
            return self.api[name]
        cand = [(c, a) for a, c in self.api.items()
                if a.startswith(name + "#") or a.startswith(name + ".")]
        if not cand:
            return None
        cand.sort()
        return cand[0][0]


def merge_dict(base, override):
    out = dict(base or {})
    out.update(override or {})
    return out


def build_one(product_type, prof, common, rowpos, args, cfg):
    brand_cfg = cfg["品牌与主体"]
    tmpl_cfg = cfg["模板填写"]

    def opt(key, default=None):
        if key in prof:
            return prof[key]
        return common.get(key, default)

    BRAND = opt("brand", brand_cfg["品牌"])
    ORIGIN = opt("country_of_origin", brand_cfg["Ursprungsland"])
    MAIL = opt("dsa_email", brand_cfg["GPSR_邮箱"][0])
    MAKER_MAIL = opt("manufacturer_email", brand_cfg["GPSR_邮箱"][1])
    QTY = int(opt("quantity", tmpl_cfg["库存"]))
    LEAD = int(opt("lead_time", str(tmpl_cfg["备货时间"]).split("=")[-1].strip()))
    ACTION = opt("action", "Erstellen oder Ersetzen (Vollständige Aktualisierung)")
    IDTYPE = opt("id_type", "GTIN-Freistellung")
    THEME = opt("theme", "")
    USE_COLOR = bool(opt("use_color", True))
    START_POS = int(opt("start_pos", 1))
    FAM_MAP = merge_dict(common.get("fam_map"), prof.get("fam_map"))
    COLUMN_MAP = merge_dict(common.get("column_map"), prof.get("column_map"))
    NUMERIC_COLS = set(opt("numeric_columns", []))
    FIELDS = merge_dict(common.get("fields"), prof.get("fields"))
    PARENT_FIELDS = merge_dict(common.get("parent_fields"), prof.get("parent_fields"))
    CHILD_FIELDS = merge_dict(common.get("child_fields"), prof.get("child_fields"))
    NODE_DEF = prof.get("nodes")

    tpl_path = Path(args.tpl_dir) / prof["template"]
    tpl = Tpl(tpl_path)
    C, labels, by_label, valid_by_label = tpl.C, tpl.label, tpl.by_label, tpl.valid
    node_valid = set(valid_by_label.get("Empfohlene Stöbern-Kategorie", set()))

    grid = {}
    warns = []
    stats = {"parents": 0, "children": 0, "singles": 0, "skipped": 0, "nodes": collections.Counter()}

    def put(row, col, value, tag=""):
        if col is None or value in (None, ""):
            return
        lab = labels.get(col, "")
        vs = valid_by_label.get(lab)
        if vs and "Preis" not in lab and not lab.startswith("Mengen") and "Suchbegriffe" not in lab \
                and "Stöbern-Kategorie" not in lab:
            if str(value) not in vs:
                warns.append(f"R{row} C{col} {lab} = {value!r} 不在合法值 [{tag}]")
                return
        grid.setdefault(row, {})[col] = value

    def resolve_col(key):
        col = C(key)
        if col is None and key in by_label:
            col = by_label[key]
        return col

    def write_row(row, psku_val, r, *, is_parent, is_single, parent_csku, node, img_r, g):
        cls = g(r, "分类")
        title = g(r, "德语标题")
        hl = g(r, "德语亮点")
        desc = g(r, "五点描述(完整)")
        bullets = [g(r, f"五点{i}") for i in range(1, 6)]
        dims = (num(g(r, "长")), num(g(r, "宽")), num(g(r, "高")))

        put(row, C("product_type#1.value"), product_type)
        put(row, C("::record_action"), ACTION)
        put(row, C("contribution_sku#1.value"), psku_val)
        if THEME and not is_single:
            put(row, C("variation_theme#1.name"), THEME)
        put(row, C("item_name#1.value"), title)
        put(row, C("title_differentiation#1.value"), hl)
        put(row, C("brand#1.value"), BRAND)
        put(row, C("manufacturer#1.value"), BRAND)
        put(row, C("amzn1.volt.ca.product_id_type"), IDTYPE)
        if node:
            put(row, C("recommended_browse_nodes#1.value"), node)
        put(row, C("model_name#1.value"), g(r, "关键词"))
        put(row, C("product_description#1.value"), desc)
        for i, b in enumerate(bullets[:5], 1):
            put(row, C(f"bullet_point#{i}.value"), b)
        put(row, C("generic_keyword#1.value"), g(r, "250词"))
        put(row, C("number_of_items#1.value"), opt("number_of_items", 1))
        put(row, C("condition_type#1.value"), opt("condition_type", "Neu"))
        put(row, C("item_weight#1.value"), num(g(r, "重量(g)")))
        put(row, C("item_weight#1.unit"), "Gramm")
        put(row, C("item_package_weight#1.value"), num(g(r, "重量(g)")))
        put(row, C("item_package_weight#1.unit"), "Gramm")
        put(row, C("item_package_dimensions#1.length.value"), dims[0])
        put(row, C("item_package_dimensions#1.length.unit"), "Zentimeter")
        put(row, C("item_package_dimensions#1.width.value"), dims[1])
        put(row, C("item_package_dimensions#1.width.unit"), "Zentimeter")
        put(row, C("item_package_dimensions#1.height.value"), dims[2])
        put(row, C("item_package_dimensions#1.height.unit"), "Zentimeter")
        put(row, C("list_price#1.value_with_tax"), num(g(r, "最终展示售价")))
        put(row, C("purchasable_offer#1.our_price#1.schedule#1.value_with_tax"), num(g(r, "最终展示售价")))
        put(row, C("fulfillment_availability#1.fulfillment_channel_code"),
            opt("fulfillment_channel", "Versand durch Händler (Standard)"))
        put(row, C("fulfillment_availability#1.quantity"), QTY)
        put(row, C("fulfillment_availability#1.lead_time_to_ship_max_days"), LEAD)
        put(row, C("merchant_shipping_group#1.value"), opt("shipping_group", "0"))
        put(row, C("country_of_origin#1.value"), ORIGIN)
        put(row, C("dsa_responsible_party_address#1.value"), MAIL)
        put(row, C("gpsr_safety_attestation#1.value"), "Ja")
        maker_col = (resolve_col("gpsr_manufacturer_reference#1.gpsr_manufacturer_email_address")
                     or resolve_col("gpsr_manufacturer_email_address")
                     or by_label.get("E-Mail-Adresse oder elektronische Adresse des Herstellers"))
        put(row, maker_col, MAKER_MAIL)
        put(row, C("supplier_declared_dg_hz_regulation#1.value"), opt("dg_hz_regulation", "Nicht zutreffend"))

        # 通用固定字段
        for api_k, val in FIELDS.items():
            if val not in (None, ""):
                put(row, resolve_col(api_k), val, tag=f"field:{api_k}")

        # 动态列映射（产品表列名 -> 模板 API 名）
        for api_k, src_col in COLUMN_MAP.items():
            raw_v = g(r, src_col)
            if not raw_v:
                continue
            val = num(raw_v) if (src_col in NUMERIC_COLS or api_k in NUMERIC_COLS) else raw_v
            put(row, resolve_col(api_k), val, tag=f"map:{api_k}")

        # 父子层级与专属字段
        if is_parent:
            put(row, C("parentage_level#1.value"), "Eltern")
            for api_k, val in PARENT_FIELDS.items():
                if val not in (None, ""):
                    put(row, resolve_col(api_k), val, tag=f"pfield:{api_k}")
        else:
            if not is_single:
                put(row, C("parentage_level#1.value"), "Kind")
                put(row, C("child_parent_sku_relationship#1.parent_sku"), parent_csku)
            else:
                sp = opt("single_parentage", "")
                if sp:
                    put(row, C("parentage_level#1.value"), sp)
            put(row, C("model_number#1.value"), g(r, "SKU"))
            if USE_COLOR and C("color#1.value") is not None:
                col_raw = g(r, "亚马逊德国站颜色")
                if col_raw:
                    put(row, C("color#1.value"), col_raw)
                    fam = color_family_of(col_raw, FAM_MAP)
                    if fam:
                        put(row, C("color#1.standardized_values#1"), fam)
                    else:
                        warns.append(f"R{row} 颜色 {col_raw!r} 无色系映射")
            for api_k, val in CHILD_FIELDS.items():
                if val not in (None, ""):
                    put(row, resolve_col(api_k), val, tag=f"cfield:{api_k}")

        # 图片：rowpos 优先，否则按 start_pos 从 代理链接 1..9 顺取
        urls = [g(img_r, f"代理链接 {k}") for k in range(1, 10)]
        rsku = g(img_r, "SKU")
        info = rowpos.get(rsku, {})
        main_url = info.get("main_url") or info.get("fallback_url")
        if not main_url and urls:
            idx0 = max(0, min(len(urls) - 1, START_POS - 1))
            main_url = urls[idx0] or next((u for u in urls if u), None)
        if not main_url:
            warns.append(f"行 {rsku} 无可用主图")
        put(row, C("main_product_image_locator#1.media_location"), main_url)
        k = 1
        for u in urls:
            if not u or u == main_url:
                continue
            col = C(f"other_product_image_locator_{k}#1.media_location")
            if col:
                put(row, col, u)
            k += 1
            if k > 8:
                break

    for tabname in prof["sources"]:
        f = Path(args.data_dir) / tabname
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        rows = list(wb[wb.sheetnames[0]].iter_rows(values_only=True))
        wb.close()
        h = [str(x).strip() if x is not None else "" for x in rows[0]]
        ix = {n: k for k, n in enumerate(h) if n}

        def g(r, name):
            v = r[ix[name]] if name in ix else None
            return "" if v is None else str(v).strip()

        parents = [r for r in rows[1:] if not g(r, "父SKU") and g(r, "SKU")]
        children = collections.defaultdict(list)
        for r in rows[1:]:
            par = g(r, "父SKU")
            if not par:
                continue
            if "," in g(r, "尺寸") or "," in g(r, "亚马逊德国站颜色"):
                stats["skipped"] += 1
                continue
            children[par].append(r)

        for p in parents:
            ps = g(p, "SKU")
            csku = g(p, "自定义SKU") or ps
            kids = children.pop(ps, [])
            cls = g(p, "分类")
            nd = NODE_DEF.get(cls) if isinstance(NODE_DEF, dict) else NODE_DEF
            if nd and node_valid and nd not in node_valid:
                warns.append(f"父体 {ps} 节点不在合法值: {nd}")
                nd = None
            stats["nodes"][nd or "NONE"] += 1

            if not kids:
                row = 7 + stats["parents"] + stats["children"] + stats["singles"]
                write_row(row, csku, p, is_parent=False, is_single=True, parent_csku="",
                          node=nd, img_r=p, g=g)
                stats["singles"] += 1
                continue

            row = 7 + stats["parents"] + stats["children"] + stats["singles"]
            write_row(row, csku, p, is_parent=True, is_single=False, parent_csku="",
                      node=nd, img_r=kids[0], g=g)
            stats["parents"] += 1
            for r in kids:
                row = 7 + stats["parents"] + stats["children"] + stats["singles"]
                kcsku = g(r, "自定义SKU") or g(r, "SKU")
                write_row(row, kcsku, r, is_parent=False, is_single=False, parent_csku=csku,
                          node=nd, img_r=r, g=g)
                stats["children"] += 1

        if children:
            warns.append(f"{tabname} 有找不到父体的子体: {list(children)[:5]}")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_name = prof["out_name"].format(parents=stats["parents"] + stats["singles"])
    outp = out_dir / out_name
    info = fill_sheet(str(tpl_path), str(outp), "Vorlage", 7, grid)
    chk = assert_filled(outp)
    wc = collections.Counter(re.sub(r"^R\d+ C\d+ ", "", w).split(" = ")[0] for w in warns)
    total_rows = stats["parents"] + stats["children"] + stats["singles"]
    print(f"[{product_type}] 父体 {stats['parents']} + 子体 {stats['children']} + 单品 {stats['singles']} = "
          f"{total_rows} 行；跳过汇总行 {stats['skipped']}；告警 {len(warns)}")
    print(f"  写后断言通过: {chk['rows']} 行（父 {chk['parents']} / 子 {chk['children']}）")
    if warns:
        print(f"  告警分类: {wc.most_common(10)}")
    print(f"  输出: {outp.name} {outp.stat().st_size} bytes {info}")
    return {"type": product_type, "out": str(outp), **stats, "nodes": dict(stats["nodes"]), "warns": warns}


def main():
    ap = argparse.ArgumentParser(description="通用非服装类目填表器（纯配置驱动，写出必过写后断言）")
    ap.add_argument("--profile", required=True, help="配置 JSON，如 config/mappings/GENERIC_NON_APPAREL_EXAMPLE.json")
    ap.add_argument("--data-dir", required=True, help="产品表目录")
    ap.add_argument("--tpl-dir", required=True, help="官方空白模板目录")
    ap.add_argument("--out-dir", required=True, help="成品模板输出目录")
    ap.add_argument("--rowpos", default="", help="可选：主图位 JSON（不传则按 start_pos 取原表 代理链接）")
    ap.add_argument("--type", default="", help="只跑某几个类型，逗号分隔；默认配置里的全部")
    ap.add_argument("--stats-out", default="", help="汇总 JSON 输出路径（可选）")
    a = ap.parse_args()

    cfg = load_cfg()
    profile = json.loads(Path(a.profile).read_text(encoding="utf-8"))
    common = profile.get("common", {})
    rowpos = json.loads(Path(a.rowpos).read_text(encoding="utf-8")) if a.rowpos and Path(a.rowpos).exists() else {}
    ensure_no_lock(a.data_dir)
    ensure_no_lock(a.tpl_dir)

    types = list(profile["types"].keys())
    if a.type:
        want = [t.strip() for t in a.type.split(",") if t.strip()]
        missing = [t for t in want if t not in profile["types"]]
        if missing:
            raise SystemExit("配置里没有这些类型: %s" % missing)
        types = want

    results = [build_one(pt, profile["types"][pt], common, rowpos, a, cfg) for pt in types]
    if a.stats_out:
        Path(a.stats_out).write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"[generic] 完成 {len(results)} 份模板")


if __name__ == "__main__":
    main()
