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

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

import openpyxl

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from lib.patch_xlsm import fill_sheet  # noqa: E402
from lib.common import load_cfg, norm_api, color_family_of, ensure_no_lock  # noqa: E402
from lib.assert_filled import assert_filled  # noqa: E402
from lib.site_profile import (  # noqa: E402
    get_site_code, load_site_profile, resolve_sheet_name, get_color_cands, is_gpsr_required,
)

BROWSE_NODE_LABEL_SUBS = (
    "stöbern-kategorie", "stoebern-kategorie", "browse node",
    "nœud de navigation", "noeud de navigation", "nodo di navigazione",
    "nodo de búsqueda", "推奨ブラウズノード", "ブラウズノード",
)
FREE_TEXT_LABEL_SUBS = (
    "preis", "price", "prix", "prezzo", "precio", "価格",
    "mengen", "quantity", "quantité", "数量",
    "suchbegriffe", "keyword", "search", "キーワード",
)
MAKER_EMAIL_LABEL_SUBS = (
    "e-mail-adresse oder elektronische adresse des herstellers",
    "manufacturer email", "electronic address of the manufacturer",
    "adresse électronique du fabricant", "indirizzo e-mail o elettronico del produttore",
    "correo electrónico del fabricante",
)
_YES_BY_SITE = {
    "DE": ("Ja", "Yes", "True", "Wahr"),
    "FR": ("Oui", "Yes", "True", "Vrai"),
    "IT": ("Sì", "Si", "Yes", "True"),
    "ES": ("Sí", "Si", "Yes", "True"),
    "JP": ("はい", "Yes", "True"),
}
_ALL_YES = ("Ja", "Oui", "Sì", "Si", "Sí", "はい", "Yes", "True", "Wahr", "Vrai")


def _resolve_yes_value(tpl, col, site_code):
    """先按模板 Valid Values 匹配肯定值；无枚举表时按站点语言兜底（DE Ja / FR Oui / IT Sì / ES Sí / EN Yes）。"""
    prefs = _YES_BY_SITE.get(site_code, ("Yes", "True"))
    if col is not None:
        lab = tpl.label.get(col, "")
        vs = tpl.valid.get(lab)
        if vs:
            for cand in prefs:
                if cand in vs:
                    return cand
            vs_low = {str(x).strip().lower(): x for x in vs}
            for cand in prefs + _ALL_YES:
                hit = vs_low.get(cand.lower())
                if hit is not None:
                    return hit
            return None
    return prefs[0]


def num(v):
    if v in (None, ""):
        return None
    try:
        f = float(v)
        return int(f) if f == int(f) else round(f, 2)
    except Exception:
        return None


class Tpl:
    """一次顺序读取模板：第 4 行 label、第 5 行 API 名、本地化合法值枚举。"""

    def __init__(self, path, site=None):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        tpl_sheet = resolve_sheet_name(wb.sheetnames, "template", site=site)
        if not tpl_sheet:
            wb.close()
            raise SystemExit(f"模板里找不到主工作表（site={site}，实际表名={wb.sheetnames}）")
        self.sheet_name = tpl_sheet
        ws = wb[tpl_sheet]
        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            rows.append(row)
            if i >= 6:
                break
        self.api, self.label = {}, {}
        max_c = max(len(r) for r in rows)
        for c in range(1, max_c + 1):
            a = rows[4][c - 1] if len(rows) >= 5 and c - 1 < len(rows[4]) else None
            lab = rows[3][c - 1] if len(rows) >= 4 and c - 1 < len(rows[3]) else None
            if a:
                self.api.setdefault(norm_api(a), c)
            if lab:
                self.label[c] = str(lab).replace("\xa0", " ").strip()
        self.valid = {}
        self.node_valid = set()
        gname = resolve_sheet_name(wb.sheetnames, "valid_values", site=site)
        if gname:
            v = wb[gname]
            for row in v.iter_rows(values_only=True):
                if len(row) < 2 or not row[1]:
                    continue
                key = str(row[1]).split(" - [")[0].replace("\xa0", " ").strip()
                vals = [str(x).strip() for x in row[2:] if x not in (None, "")]
                if vals:
                    self.valid.setdefault(key, set()).update(vals)
                    if any(sub in key.lower() for sub in BROWSE_NODE_LABEL_SUBS):
                        self.node_valid.update(vals)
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
    site_code = get_site_code(explicit=getattr(args, "site", None) or None)
    site_prof = load_site_profile(site=site_code)
    gpsr_req = is_gpsr_required(site=site_code)
    PARENT_VAL = site_prof["parentage"]["parent"][0]
    CHILD_VAL = site_prof["parentage"]["child"][0]
    WEIGHT_UNIT = site_prof["units"]["weight"][0]
    DIM_UNIT = site_prof["units"]["dim"][0]
    DEF_FULFILL = site_prof.get("default_fulfillment", "DEFAULT")
    if site_code == "DE" and DEF_FULFILL == "DEFAULT":
        DEF_FULFILL = "Versand durch Händler (Standard)"
    cli_fc = (getattr(args, "fulfillment_channel", "") or "").strip()
    list_price_mode = (getattr(args, "list_price_mode", "same") or "same").strip().lower()
    copy_cols = site_prof.get("copy_columns", {})
    title_cands = list(copy_cols.get("title", [])) + ["德语标题", "标题", "Title"]
    hl_cands = list(copy_cols.get("highlight", [])) + ["德语亮点", "亮点", "Item Highlights"]
    desc_cands = list(copy_cols.get("bullets_full", [])) + ["五点描述(完整)"]
    color_cands = list(get_color_cands(site=site_code)) + ["亚马逊德国站颜色", "颜色"]
    gpsr_mails = brand_cfg.get("GPSR_邮箱") or ["", ""]
    mail0 = gpsr_mails[0] if len(gpsr_mails) >= 1 else ""
    mail1 = gpsr_mails[1] if len(gpsr_mails) >= 2 else ""

    def opt(key, default=None):
        if key in prof:
            return prof[key]
        return common.get(key, default)

    BRAND = opt("brand", brand_cfg["品牌"])
    ORIGIN = opt("country_of_origin", brand_cfg["Ursprungsland"])
    MAIL = opt("dsa_email", mail0)
    MAKER_MAIL = opt("manufacturer_email", mail1)
    QTY = int(opt("quantity", tmpl_cfg["库存"]))
    LEAD = int(opt("lead_time", str(tmpl_cfg["备货时间"]).split("=")[-1].strip()))
    ACTION = opt("action", site_prof["default_action"])
    IDTYPE = opt("id_type", "GTIN-Freistellung" if site_code == "DE" else "GTIN Exemption")
    THEME = opt("theme", "")
    USE_COLOR = bool(opt("use_color", True))
    START_POS = int(args.start_pos) if getattr(args, "start_pos", None) is not None else int(opt("start_pos", 1))
    image_mode = "probe" if getattr(args, "rowpos", "") else "original"
    FAM_MAP = merge_dict(common.get("fam_map"), prof.get("fam_map"))
    COLUMN_MAP = merge_dict(common.get("column_map"), prof.get("column_map"))
    NUMERIC_COLS = set(opt("numeric_columns", []))
    FIELDS = merge_dict(common.get("fields"), prof.get("fields"))
    PARENT_FIELDS = merge_dict(common.get("parent_fields"), prof.get("parent_fields"))
    CHILD_FIELDS = merge_dict(common.get("child_fields"), prof.get("child_fields"))
    NODE_DEF = prof.get("nodes")

    tpl_path = Path(args.tpl_dir) / prof["template"]
    tpl = Tpl(tpl_path, site=site_code)
    C, labels, by_label, valid_by_label = tpl.C, tpl.label, tpl.by_label, tpl.valid
    node_valid = set(tpl.node_valid or valid_by_label.get("Empfohlene Stöbern-Kategorie", set()))

    grid = {}
    warns = []
    stats = {"parents": 0, "children": 0, "singles": 0, "skipped": 0,
             "image_fallback_rows": 0, "nodes": collections.Counter()}

    def put(row, col, value, tag=""):
        if col is None or value in (None, ""):
            return
        lab = labels.get(col, "")
        lab_low = lab.lower()
        vs = valid_by_label.get(lab)
        if vs and not any(k in lab_low for k in FREE_TEXT_LABEL_SUBS) \
                and not any(k in lab_low for k in BROWSE_NODE_LABEL_SUBS):
            if str(value) not in vs:
                warns.append(f"R{row} C{col} {lab} = {value!r} 不在合法值 [{tag}]")
                return
        grid.setdefault(row, {})[col] = value

    def resolve_col(key):
        col = C(key)
        if col is None and key in by_label:
            col = by_label[key]
        return col

    def g_first(r, names, g):
        for nm in names:
            val = g(r, nm)
            if val:
                return val
        return ""

    def write_row(row, psku_val, r, *, is_parent, is_single, parent_csku, node, img_r, g, fallback_title=""):
        cls = g(r, "分类")
        title = g_first(r, title_cands, g) or fallback_title
        hl = g_first(r, hl_cands, g)
        desc = g_first(r, desc_cands, g)
        bullets = [g_first(r, list(copy_cols.get(f"bullets_{i}", [])) + [f"五点{i}"], g) for i in range(1, 6)]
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
        put(row, C("condition_type#1.value"), opt("condition_type", site_prof["default_condition"]))
        put(row, C("item_weight#1.value"), num(g(r, "重量(g)")))
        put(row, C("item_weight#1.unit"), WEIGHT_UNIT)
        put(row, C("item_package_weight#1.value"), num(g(r, "重量(g)")))
        put(row, C("item_package_weight#1.unit"), WEIGHT_UNIT)
        put(row, C("item_package_dimensions#1.length.value"), dims[0])
        put(row, C("item_package_dimensions#1.length.unit"), DIM_UNIT)
        put(row, C("item_package_dimensions#1.width.value"), dims[1])
        put(row, C("item_package_dimensions#1.width.unit"), DIM_UNIT)
        put(row, C("item_package_dimensions#1.height.value"), dims[2])
        put(row, C("item_package_dimensions#1.height.unit"), DIM_UNIT)
        if list_price_mode != "blank":
            put(row, C("list_price#1.value_with_tax") or C("list_price#1.value"), num(g(r, "最终展示售价")))
        put(row, C("purchasable_offer#1.our_price#1.schedule#1.value_with_tax") or C("purchasable_offer#1.our_price"),
            num(g(r, "最终展示售价")))
        fc_val = cli_fc or opt("fulfillment_channel", DEF_FULFILL)
        put(row, C("fulfillment_availability#1.fulfillment_channel_code"), fc_val)
        if not str(fc_val or "").strip().upper().startswith("AMAZON_"):
            put(row, C("fulfillment_availability#1.quantity"), QTY)
            put(row, C("fulfillment_availability#1.lead_time_to_ship_max_days"), LEAD)
            put(row, C("merchant_shipping_group#1.value"), opt("shipping_group", "0"))
        put(row, C("country_of_origin#1.value"), ORIGIN)
        if gpsr_req:
            put(row, C("dsa_responsible_party_address#1.value"), MAIL)
            att_col = C("gpsr_safety_attestation#1.value")
            att_val = _resolve_yes_value(tpl, att_col, site_code)
            if att_col is not None and att_val is not None:
                put(row, att_col, att_val, tag="gpsr_safety_attestation")
            maker_col = (resolve_col("gpsr_manufacturer_reference#1.gpsr_manufacturer_email_address")
                         or resolve_col("gpsr_manufacturer_email_address"))
            if maker_col is None:
                for lb, col_idx in by_label.items():
                    if any(sub in lb.lower() for sub in MAKER_EMAIL_LABEL_SUBS):
                        maker_col = col_idx
                        break
            put(row, maker_col, MAKER_MAIL)
        put(row, C("supplier_declared_dg_hz_regulation#1.value"), opt("dg_hz_regulation", site_prof["default_dg_hz"]))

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
            put(row, C("parentage_level#1.value"), PARENT_VAL)
            for api_k, val in PARENT_FIELDS.items():
                if val not in (None, ""):
                    put(row, resolve_col(api_k), val, tag=f"pfield:{api_k}")
        else:
            if not is_single:
                put(row, C("parentage_level#1.value"), CHILD_VAL)
                put(row, C("child_parent_sku_relationship#1.parent_sku"), parent_csku)
            else:
                sp = opt("single_parentage", "")
                if sp:
                    put(row, C("parentage_level#1.value"), sp)
            put(row, C("model_number#1.value"), g(r, "SKU"))
            if USE_COLOR and C("color#1.value") is not None:
                col_raw = g_first(r, color_cands, g)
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
        info = rowpos.get(rsku, {}) if image_mode == "probe" else {}
        main_url = info.get("main_url") or info.get("fallback_url")
        if not main_url and urls:
            idx0 = max(0, min(len(urls) - 1, START_POS - 1))
            if urls[idx0]:
                main_url = urls[idx0]
            else:
                fb_u = next((u for u in urls if u), None)
                if fb_u:
                    main_url = fb_u
                    stats["image_fallback_rows"] += 1
                    warns.append(f"R{row} {rsku} 主图位 {START_POS} 无图，已回退首个非空图位")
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
            if "," in g(r, "尺寸") or "," in g_first(r, color_cands, g):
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
            p_title = g_first(p, title_cands, g)
            write_row(row, csku, p, is_parent=True, is_single=False, parent_csku="",
                      node=nd, img_r=kids[0], g=g)
            stats["parents"] += 1
            for r in kids:
                row = 7 + stats["parents"] + stats["children"] + stats["singles"]
                kcsku = g(r, "自定义SKU") or g(r, "SKU")
                write_row(row, kcsku, r, is_parent=False, is_single=False, parent_csku=csku,
                          node=nd, img_r=r, g=g, fallback_title=p_title)
                stats["children"] += 1

        if children:
            warns.append(f"{tabname} 有找不到父体的子体: {list(children)[:5]}")

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_name = prof["out_name"].format(parents=stats["parents"] + stats["singles"])
    outp = out_dir / out_name
    info = fill_sheet(str(tpl_path), str(outp), tpl.sheet_name, 7, grid)
    chk = assert_filled(outp, site=site_code)
    wc = collections.Counter(re.sub(r"^R\d+ C\d+ ", "", w).split(" = ")[0] for w in warns)
    total_rows = stats["parents"] + stats["children"] + stats["singles"]
    print(f"[{product_type}] site={site_code} 父体 {stats['parents']} + 子体 {stats['children']} + 单品 {stats['singles']} = "
          f"{total_rows} 行；跳过汇总行 {stats['skipped']}；告警 {len(warns)}")
    print(f"  写后断言通过: {chk['rows']} 行（父 {chk['parents']} / 子 {chk['children']}）")
    if image_mode == "original":
        print(f"  主图模式: original (start_pos={START_POS}, 空位回退 {stats['image_fallback_rows']} 行) — "
              "已跳过白底探测，上传前请抽查主图防 100581/18027")
    else:
        print(f"  主图模式: probe (空位回退 {stats['image_fallback_rows']} 行)")
    if warns:
        print(f"  告警分类: {wc.most_common(10)}")
    print(f"  输出: {outp.name} {outp.stat().st_size} bytes {info}")
    return {"type": product_type, "out": str(outp), **stats,
            "image_mode": image_mode, "start_pos": START_POS,
            "nodes": dict(stats["nodes"]), "warns": warns}


def main():
    ap = argparse.ArgumentParser(description="通用非服装类目填表器（纯配置驱动，写出必过写后断言）")
    ap.add_argument("--profile", required=True, help="配置 JSON，如 config/mappings/GENERIC_NON_APPAREL_EXAMPLE.json")
    ap.add_argument("--data-dir", required=True, help="产品表目录")
    ap.add_argument("--tpl-dir", required=True, help="官方空白模板目录")
    ap.add_argument("--out-dir", required=True, help="成品模板输出目录")
    ap.add_argument("--rowpos", default="", help="可选：主图位 JSON（不传则走 original 零下载直填模式，按 --start-pos 取原表 代理链接）")
    ap.add_argument("--start-pos", type=int, default=None, help="可选：original 模式起始图位号（1..9，覆盖 profile.start_pos，默认 1）")
    ap.add_argument("--type", default="", help="只跑某几个类型，逗号分隔；默认配置里的全部")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--fulfillment-channel", default="", help="配送渠道代码（覆盖默认 DEFAULT，如 FBA: AMAZON_EU / AMAZON_NA / AMAZON_JP）")
    ap.add_argument("--list-price-mode", choices=["same", "blank"], default="same", help="划线价 list_price 模式：same=同售价（默认），blank=留空")
    ap.add_argument("--stats-out", default="", help="汇总 JSON 输出路径（可选）")
    a = ap.parse_args()

    cfg = load_cfg()
    profile = json.loads(Path(a.profile).read_text(encoding="utf-8"))
    common = profile.get("common", {})
    if a.start_pos is not None and not (1 <= a.start_pos <= 9):
        raise SystemExit(f"--start-pos 必须在 1..9 之间，收到: {a.start_pos}")
    if a.rowpos:
        rp_path = Path(a.rowpos)
        if not rp_path.is_file():
            raise SystemExit(f"找不到 --rowpos 指定的主图位文件: {rp_path}")
        rowpos = json.loads(rp_path.read_text(encoding="utf-8"))
    else:
        rowpos = {}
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
