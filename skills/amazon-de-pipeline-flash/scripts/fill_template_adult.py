# -*- coding: utf-8 -*-
"""通用成人服装系列填模板器（支持男装/女装/中性，全属性配置驱动）。

与 fill_template.py（童装裤 PANTS.json）并列的第二套填表器：
  - 支持成人多品类模板结构（shirt_size / bottoms_size / skirt_size / apparel_size / 领型袖长闭合 / 合规字段 / 系列风格），
    人群、性别、合规年龄、外观材质规则、special_feature、花纹、洗涤说明、防水等级、尺码体系等全部从
    config/mappings/<系列>.json 读取（旧版 ADULT_GLITTER.json 100% 向后兼容；新品类复制 ADULT_APPAREL_EXAMPLE.json）。
  - 支持 common 与 types.<TYPE> 两层配置覆盖及 extra_fields 扩展字段逃生口，不写死任何女装/亮片属性。
  - 一批可多张产品表合并填进同一份模板（如 SHIRT 3 张表）。
  - 写出后必须调 lib/assert_filled.py 做写后断言（红线 1）。
  - 父体行尺码组整段留空防 99022；颜色原值逐行透传、只对色系列查表；主图逐行按 rowpos 取。

用法：
  python fill_template_adult.py --profile config/mappings/ADULT_APPAREL_EXAMPLE.json \
      --data-dir <交付> --tpl-dir <上传模板文件> --out-dir <交付/上架模板> \
      --rowpos <工作/_tmp/white_bg_rows.json> [--type SHIRT,PANTS]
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
SKILL = HERE.parent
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
_NO_BY_SITE = {
    "DE": ("Nein", "No", "False", "Falsch"),
    "FR": ("Non", "No", "False", "Faux"),
    "IT": ("No", "False"),
    "ES": ("No", "False"),
    "JP": ("いいえ", "No", "False"),
}
_ALL_YES = ("Ja", "Oui", "Sì", "Si", "Sí", "はい", "Yes", "True", "Wahr", "Vrai")
_ALL_NO = ("Nein", "Non", "No", "いいえ", "False", "Falsch", "Faux")


def _resolve_bool_enum(tpl, col, site_code, truthy):
    table = _YES_BY_SITE if truthy else _NO_BY_SITE
    all_cands = _ALL_YES if truthy else _ALL_NO
    prefs = table.get(site_code, ("Yes", "True") if truthy else ("No", "False"))
    if col is not None:
        lab = tpl.label.get(col, "")
        vs = tpl.valid.get(lab)
        if vs:
            for cand in prefs:
                if cand in vs:
                    return cand
            vs_low = {str(x).strip().lower(): x for x in vs}
            for cand in prefs + all_cands:
                hit = vs_low.get(cand.lower())
                if hit is not None:
                    return hit
            return None
    return prefs[0]


def _resolve_localized_enum(tpl, col, site_code, candidates, de_default):
    if col is None:
        return None
    if site_code == "DE":
        return de_default
    lab = tpl.label.get(col, "")
    vs = tpl.valid.get(lab)
    if vs:
        for cand in candidates:
            if cand in vs:
                return cand
        vs_low = {str(x).strip().lower(): x for x in vs}
        for cand in candidates:
            hit = vs_low.get(cand.lower())
            if hit is not None:
                return hit
    return None


def num(v):
    if v in (None, ""):
        return None
    try:
        f = float(v)
        return int(f) if f == int(f) else round(f, 2)
    except Exception:
        return None


def guess_neck(title, valid, site_code="DE"):
    t_low = (title or "").lower()
    if site_code == "DE":
        pairs = [
            ("v-ausschnitt", ("V-Ausschnitt", "V-Neck")),
            ("one-shoulder", ("One Shoulder",)),
            ("schulterfrei", ("Carmenausschnitt", "Off Shoulder")),
            ("neckholder", ("Neckholder", "Halter")),
            ("wasserfallkragen", ("Wasserfall-Ausschnitt", "Cowl Neck")),
            ("stehkragen", ("Stehkragen", "Mock Neck")),
            ("hemdkragen", ("Mit Kragen", "Collared")),
            ("u-ausschnitt", ("U-Ausschnitt", "Scoop Neck")),
            ("rundhals", ("Crew Neck", "Rundhals")),
            ("rundausschnitt", ("Crew Neck", "Rundhals")),
            ("herzausschnitt", ("Herzausschnitt", "Sweetheart")),
            ("carmenausschnitt", ("Carmenausschnitt", "Off Shoulder")),
        ]
    else:
        pairs = [
            ("v-neck", ("V-Neck", "V Neck")),
            ("v neck", ("V-Neck", "V Neck")),
            ("one-shoulder", ("One Shoulder",)),
            ("one shoulder", ("One Shoulder",)),
            ("off-shoulder", ("Off Shoulder", "Carmenausschnitt")),
            ("off shoulder", ("Off Shoulder", "Carmenausschnitt")),
            ("halter", ("Halter", "Neckholder")),
            ("cowl neck", ("Cowl Neck",)),
            ("mock neck", ("Mock Neck",)),
            ("turtle neck", ("Turtleneck",)),
            ("turtleneck", ("Turtleneck",)),
            ("scoop neck", ("Scoop Neck",)),
            ("round neck", ("Crew Neck", "Round Neck")),
            ("crew neck", ("Crew Neck", "Round Neck")),
            ("sweetheart", ("Sweetheart",)),
        ]
    for kw, vals in pairs:
        if kw in t_low:
            for val in vals:
                if val in valid:
                    return val
    return None


def guess_collar(title, valid, site_code="DE"):
    """领型按标题实证判定；仅当目标词在模板 valid 集合内才返回。"""
    t_low = (title or "").lower()
    if site_code == "DE":
        pairs = [
            ("stehkragen", ("Stehkragen",)),
            ("hemdkragen", ("Umlegekragen",)),
            ("wasserfallkragen", ("Schalkragen",)),
            ("button-down", ("Button-Down-Kragen", "Button-Down")),
            ("polokragen", ("Polokragen",)),
            ("rundkragen", ("Rundkragen",)),
            ("rippkragen", ("Rippkragen",)),
            ("schalkragen", ("Schalkragen",)),
        ]
        fallback = ("Ohne Kragen",)
    else:
        pairs = [
            ("shirt collar", ("Spread", "Point Collar", "Club", "Shirt Collar", "Umlegekragen")),
            ("mandarin", ("Mandarin", "Band Collar")),
            ("button-down", ("Button-Down", "Button Down")),
            ("polo collar", ("Polo Collar",)),
            ("shawl collar", ("Shawl Collar",)),
            ("round collar", ("Round Collar",)),
        ]
        fallback = ("Collarless", "No Collar", "Ohne Kragen")
    for kw, vals in pairs:
        if kw in t_low:
            for val in vals:
                if val in valid:
                    return val
    for fb in fallback:
        if fb in valid:
            return fb
    return None


def guess_sleeve(title, cls, valid, site_code="DE"):
    t_low = (title or "").lower()
    if site_code == "DE":
        if cls == "D" or "ärmellos" in t_low or "tanktop" in t_low or "trägertop" in t_low:
            cands = ("Ärmellos", "Sleeveless")
        elif "dreiviertelarm" in t_low or "3/4" in t_low:
            cands = ("3/4-Ärmel", "3/4 Sleeve")
        elif "kurzarm" in t_low:
            cands = ("Kurzärmlig", "Short Sleeve")
        elif "langarm" in t_low:
            cands = ("Langärmlig", "Long Sleeve")
        else:
            cands = ()
    else:
        if cls == "D" or "sleeveless" in t_low or "tank top" in t_low or "cami" in t_low:
            cands = ("Sleeveless", "Ärmellos")
        elif "3/4 sleeve" in t_low or "three quarter" in t_low or "3/4" in t_low:
            cands = ("3/4 Sleeve", "3/4-Ärmel")
        elif "short sleeve" in t_low:
            cands = ("Short Sleeve", "Kurzärmlig")
        elif "long sleeve" in t_low:
            cands = ("Long Sleeve", "Langärmlig")
        else:
            cands = ()
    return next((c for c in cands if c in valid), None)


class Tpl:
    """一次顺序读完模板：列 API/label、本地化合法值表（按 label 归组）。"""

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
        for c in range(1, max(len(r) for r in rows) + 1):
            a = rows[4][c - 1] if len(rows) >= 5 and c - 1 < len(rows[4]) else None
            lab = rows[3][c - 1] if len(rows) >= 4 and c - 1 < len(rows[3]) else None
            if a:
                self.api.setdefault(norm_api(a), c)
            if lab:
                self.label[c] = str(lab).replace("\xa0", " ").strip()
        self.valid = {}
        self.node_valid = set()
        valid_sheet = resolve_sheet_name(wb.sheetnames, "valid_values", site=site)
        if valid_sheet:
            v = wb[valid_sheet]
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
        if name in self.api:
            return self.api[name]
        cand = [(c, a) for a, c in self.api.items()
                if a.startswith(name + "#") or a.startswith(name + ".")]
        if not cand:
            return None
        cand.sort()
        return cand[0][0]


def build_one(product_type, prof, common, rowpos, fb_map, args, cfg):
    brand_cfg = cfg["品牌与主体"]
    tmpl_cfg = cfg["模板填写"]
    site_code = get_site_code(explicit=getattr(args, "site", None) or None)
    site_prof = load_site_profile(site=site_code)
    gpsr_mails = brand_cfg.get("GPSR_邮箱") or ["", ""]
    mail0 = gpsr_mails[0] if len(gpsr_mails) >= 1 else ""
    mail1 = gpsr_mails[1] if len(gpsr_mails) >= 2 else ""
    return _build(product_type, prof, rowpos,
                  BRAND=brand_cfg["品牌"], ORIGIN=brand_cfg["Ursprungsland"],
                  MAIL=mail0, MAKER_MAIL=mail1,
                  QTY=int(tmpl_cfg["库存"]),
                  LEAD=int(str(tmpl_cfg["备货时间"]).split("=")[-1].strip()),
                  ACTION=common.get("action") or site_prof["default_action"],
                  IDTYPE=common["id_type"], THEME=common["theme"],
                  SIZE_MAP=common["size_map"], FAM_MAP=common["fam_map"],
                  mat_map=prof.get("mat_map") or common["mat_map"],
                  tpl_dir=args.tpl_dir, data_dir=args.data_dir, out_dir=args.out_dir,
                  fb_map=fb_map, common=common, site=site_code,
                  fulfillment_channel=getattr(args, "fulfillment_channel", "") or "",
                  image_mode=("probe" if getattr(args, "rowpos", "") else "original"),
                  start_pos=int(getattr(args, "start_pos", 1) or 1))


def _build(product_type, prof, rowpos, *, BRAND, ORIGIN, MAIL, MAKER_MAIL, QTY, LEAD,
           ACTION, IDTYPE, THEME, SIZE_MAP, FAM_MAP, mat_map, tpl_dir, data_dir, out_dir, fb_map,
           common=None, site=None, fulfillment_channel="", image_mode="probe", start_pos=1):
    common = common or {}
    site_code = get_site_code(explicit=site)
    site_prof = load_site_profile(site=site_code)
    gpsr_req = is_gpsr_required(site=site_code)
    PARENT_VAL = site_prof["parentage"]["parent"][0]
    CHILD_VAL = site_prof["parentage"]["child"][0]
    WEIGHT_UNIT = site_prof["units"]["weight"][0]
    DIM_UNIT = site_prof["units"]["dim"][0]
    DEF_COND = site_prof["default_condition"]
    DEF_DG_HZ = site_prof["default_dg_hz"]
    DEF_SIZE_SYS = site_prof["size_system_default"]
    DEF_FULFILL = site_prof.get("default_fulfillment", "DEFAULT")
    if site_code == "DE" and DEF_FULFILL == "DEFAULT":
        DEF_FULFILL = "Versand durch Händler (Standard)"
    copy_cols = site_prof.get("copy_columns", {})
    title_cands = list(copy_cols.get("title", [])) + ["德语标题", "标题", "Title"]
    hl_cands = list(copy_cols.get("highlight", [])) + ["德语亮点", "亮点", "Item Highlights"]
    desc_cands = list(copy_cols.get("bullets_full", [])) + ["五点描述(完整)"]
    color_cands = list(get_color_cands(site=site_code)) + ["亚马逊德国站颜色", "颜色"]

    def opt(key, default=None):
        if key in prof:
            return prof[key]
        return common.get(key, default)

    extra_fields = dict(common.get("extra_fields") or {})
    extra_fields.update(prof.get("extra_fields") or {})
    tpl_path = Path(tpl_dir) / prof["template"]
    tpl = Tpl(tpl_path, site=site_code)
    C, labels, by_label = tpl.C, tpl.label, tpl.by_label
    valid_by_label = tpl.valid
    node_def = prof["nodes"]
    node_valid = set(tpl.node_valid or valid_by_label.get("Empfohlene Stöbern-Kategorie", set()))

    grid = {}
    warns = []
    stats = {"parents": 0, "children": 0, "skipped": 0, "split": 0,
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

    size_p = prof["size_prefix"]
    item_type_cfg = prof["item_type"]
    style_val = prof["style"]
    lifestyle_val = prof["lifestyle"]
    split_on_dup = bool(prof.get("split_on_var_dup"))

    for tabname in prof["sources"]:
        f = Path(data_dir) / tabname
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        rows = list(wb[wb.sheetnames[0]].iter_rows(values_only=True))
        wb.close()
        h = [str(x).strip() if x is not None else "" for x in rows[0]]
        ix = {n: k for k, n in enumerate(h) if n}

        def g(r, name):
            v = r[ix[name]] if name in ix else None
            return "" if v is None else str(v).strip()

        def g_first(r, names):
            for nm in names:
                val = g(r, nm)
                if val:
                    return val
            return ""

        parents = [r for r in rows[1:] if not g(r, "父SKU")]
        # 汇总/空壳行（尺寸或颜色逗号列举）也可能是被混挂的真实父体，需纳入自定义SKU前缀匹配
        summary_by_csku = {}
        for r in rows[1:]:
            if not g(r, "父SKU") or "," in g(r, "尺寸") or "," in g_first(r, color_cands):
                cs = g(r, "自定义SKU")
                if cs:
                    summary_by_csku[cs] = r
        csku_by_sku = {g(p, "SKU"): g(p, "自定义SKU") for p in parents}
        children = collections.defaultdict(list)
        for r in rows[1:]:
            par = g(r, "父SKU")
            if not par:
                continue
            if "," in g(r, "尺寸") or "," in g_first(r, color_cands):
                stats["skipped"] += 1
                continue
            children[par].append(r)

        parent_cskus = sorted(summary_by_csku.keys(), key=len, reverse=True)

        def owner_csku(r):
            cs = g(r, "自定义SKU")
            return next((pc for pc in parent_cskus if cs.startswith(pc)),
                        csku_by_sku.get(g(r, "父SKU"), ""))

        extra = []
        if split_on_dup:
            # 仅当「合并后在同一个父体下」确实出现 (颜色,尺码) 重复（VAR_DUP）时才按子款前缀拆开；
            # 产品表已把子款并入大链接且颜色原值保留后无重复 → 保持产品表的大链接结构
            for par, kids in list(children.items()):
                own_cpar = csku_by_sku.get(par, "")
                keys = collections.Counter((g_first(r, color_cands), g(r, "尺寸")) for r in kids)
                if not any(v > 1 for v in keys.values()):
                    continue
                by_cpar = collections.defaultdict(list)
                for r in kids:
                    by_cpar[owner_csku(r)].append(r)
                children[par] = by_cpar.pop(own_cpar, [])
                for gcpar, gkids in by_cpar.items():
                    srow = summary_by_csku.get(gcpar)
                    if srow is None:
                        warns.append(f"拆分组 {gcpar} 找不到对应汇总父体行")
                        continue
                    extra.append((srow, gkids, gcpar, par))
                    stats["split"] += 1
        groups = [(p, children.pop(g(p, "SKU"), []), g(p, "自定义SKU"), g(p, "SKU"))
                  for p in parents]
        groups.extend(extra)

        for p, kids, csku, orig_par in groups:
            ps = g(p, "SKU")
            if not kids:
                warns.append(f"父体 {ps} 无子体")
                continue
            cls = g(p, "分类")
            title = g_first(p, title_cands)
            hl = g_first(p, hl_cands)
            desc = g_first(p, desc_cands)
            bullets = [g_first(p, list(copy_cols.get(f"bullets_{i}", [])) + [f"五点{i}"]) for i in range(1, 6)]
            # 包装尺寸取父体行（整组同一包裹规格，与交付件一致）
            dims = (num(g(p, "长")), num(g(p, "宽")), num(g(p, "高")))
            nd = node_def.get(cls) if isinstance(node_def, dict) else node_def
            if not nd:
                warns.append(f"父体 {ps} 分类 {cls!r} 未配置推荐节点")
            elif node_valid and nd not in node_valid:
                warns.append(f"父体 {ps} 节点不在合法值: {nd}")
                nd = None
            stats["nodes"][nd or "NONE"] += 1

            def common_row(row, psku_val, r, is_parent, node, img_r=None):
                img_r = img_r if img_r is not None else r
                put(row, C("product_type#1.value"), product_type)
                put(row, C("::record_action"), ACTION)
                put(row, C("variation_theme#1.name"), THEME)
                put(row, C("item_name#1.value"), title)
                put(row, C("title_differentiation#1.value"), hl)
                put(row, C("brand#1.value"), BRAND)
                put(row, C("amzn1.volt.ca.product_id_type"), IDTYPE)
                put(row, C("recommended_browse_nodes#1.value"), node)
                put(row, C("model_name#1.value"), g(r, "关键词"))
                put(row, C("manufacturer#1.value"), BRAND)
                put(row, C("product_description#1.value"), desc)
                for i, b in enumerate(bullets[:5], 1):
                    put(row, C(f"bullet_point#{i}.value"), b)
                put(row, C("generic_keyword#1.value"), g(r, "250词"))
                put(row, C("lifestyle#1.value"), lifestyle_val)
                put(row, C("style#1.value"), style_val)
                def put_local_enum(col_api, cfg_key, candidates, de_default):
                    col = C(col_api)
                    if col is None:
                        return
                    explicit = opt(cfg_key, None)
                    if explicit is not None:
                        if site_code == "DE":
                            put(row, col, explicit)
                        else:
                            lab = labels.get(col, "")
                            vs = valid_by_label.get(lab)
                            if not vs or str(explicit) in vs:
                                put(row, col, explicit)
                            else:
                                fallback = _resolve_localized_enum(tpl, col, site_code, candidates, None)
                                if fallback is not None:
                                    put(row, col, fallback)
                        return
                    val = _resolve_localized_enum(tpl, col, site_code, candidates, de_default)
                    if val is not None:
                        put(row, col, val)

                put_local_enum("department#1.value", "department",
                               ("Women", "Men", "Girls", "Boys", "Unisex", "Damen", "Herren"), "Damen")
                put_local_enum("target_gender#1.value", "target_gender",
                               ("Female", "Male", "Unisex", "Weiblich", "Männlich"), "Weiblich")
                put_local_enum("age_range_description#1.value", "age_range_description",
                               ("Adult", "Adulte", "Adulto", "大人", "Erwachsener"), "Erwachsener")
                put(row, C("fabric_type#1.value"), g(r, "纤维成分(EU Fabric)"))
                put(row, C("number_of_items#1.value"), opt("number_of_items", 1))
                it = item_type_cfg.get(cls, next(iter(item_type_cfg.values()))) \
                    if isinstance(item_type_cfg, dict) else item_type_cfg
                put(row, C("item_type_name#1.value"), it)
                put_local_enum("water_resistance_level#1.value", "water_resistance_level",
                               ("Not Water Resistant", "Non résistant à l'eau", "Non resistente all'acqua", "No resistente al agua", "Nicht wasserfest", "非防水"),
                               "Nicht wasserfest")
                put_local_enum("special_size_type#1.value", "special_size_type",
                               ("Standard", "Regular"), "Standard")
                put_local_enum("fit_type#1.value", "fit_type",
                               ("Regular", "Classic Fit", "Regulär", "Classique", "Regolare", "Estándar"),
                               "Regulär")
                def valid_for(col_api):
                    col = C(col_api)
                    if col is None:
                        return set()
                    lab = labels.get(col, "")
                    return valid_by_label.get(lab, set())

                wv = valid_for("weave_type#1.value")
                w_cands = opt("weave_candidates", ["Plain", "Glatt", "Leinwandbindung"])
                wchoice = next((x for x in w_cands if x in wv), None)
                put(row, C("weave_type#1.value"), wchoice)
                put_local_enum("care_instructions#1.value", "care_instructions",
                               ("Machine Wash", "Lavage en machine", "Lavabile in lavatrice", "Lavar a máquina", "Maschinenwäsche", "洗濯機洗い可"),
                               "Maschinenwäsche")
                pat_val = opt("pattern", None if site_code != "DE" else "Einfarbig")
                pat_rules = opt("pattern_rules", [])
                if pat_rules:
                    pv_set = valid_for("pattern#1.value")
                    hay = f"{g(r, '产品名称')} {title}"
                    for kw, ptarget in pat_rules:
                        if kw in hay and (not pv_set or ptarget in pv_set):
                            pat_val = ptarget
                            break
                if pat_val is not None:
                    put_local_enum("pattern#1.value", "pattern",
                                   ("Solid", "Plain", "Uni", "Tinta unita", "Liso", "無地", "Einfarbig"),
                                   pat_val)
                # 红框清零：领型（上衣）/ 裤腿型（裤）/ 内衬材质（裙）
                kv = valid_for("collar_style#1.value")
                if kv:
                    put(row, C("collar_style#1.value"), guess_collar(title, kv, site_code))
                if product_type == "PANTS":
                    lv = valid_for("leg#1.style#1.value")
                    if "Bootcut" in title and "Bootcut" in lv:
                        leg = "Bootcut"
                    elif "Gerades Bein" in title or "Jogginghose" in title or "Jogger" in title:
                        leg = "Gerade"
                    else:
                        leg = "Weit"  # Weites Bein / Palazzo
                    put(row, C("leg#1.style#1.value"), leg if leg in lv else None)
                if prof.get("lining_material"):
                    # 内衬材质按轮廓配置写（SKIRT：实物五点明确「mit einem Futter」）
                    put(row, C("inner#1.material#1.value"), prof["lining_material"])
                nv = valid_for("neck#1.neck_style#1.value")
                sv = valid_for("sleeve#1.length_description#1.value")
                cv = valid_for("closure#1.type#1.value")
                if nv:
                    put(row, C("neck#1.neck_style#1.value"), guess_neck(title, nv, site_code))
                if sv:
                    put(row, C("sleeve#1.length_description#1.value"), guess_sleeve(title, cls, sv, site_code))
                if cv:
                    cl = "Knopf" if ("Knopfleiste" in title or "Knopf" in title) and "Knopf" in cv \
                        else ("Knopfleiste" if "Knopfleiste" in title and "Knopfleiste" in cv
                              else ("Pull-On" if "Pull-On" in cv else ("Pull-on" if "Pull-on" in cv
                                    else ("Pull On" if "Pull On" in cv else None))))
                    put(row, C("closure#1.type#1.value"), cl)
                ov = valid_for("outer#1.material#1.value")
                mat_name_raw = g(r, "材质品名")
                outer = None
                for kw, otarget in (opt("outer_material_rules", []) or []):
                    if kw in mat_name_raw and (not ov or otarget in ov):
                        outer = otarget
                        break
                if outer is None:
                    o_def = opt("outer_material_default", "Synthetik" if site_code == "DE" else None)
                    o_fb = opt("outer_material_fallback", "Synthetik" if site_code == "DE" else None)
                    if o_def and (not ov or o_def in ov):
                        outer = o_def
                    elif o_fb and (not ov or o_fb in ov):
                        outer = o_fb
                if outer is not None:
                    put(row, C("outer#1.material#1.value"), outer)
                sfv = valid_for("special_feature#1.value")
                spec_feat = opt("special_feature", None)
                if spec_feat and (not sfv or spec_feat in sfv):
                    put(row, C("special_feature#1.value"), spec_feat)
                put(row, C("item_weight#1.value"), num(g(r, "重量(g)")))
                put(row, C("item_weight#1.unit"), WEIGHT_UNIT)
                put(row, C("condition_type#1.value"), opt("condition_type", DEF_COND))
                put(row, C("list_price#1.value_with_tax") or C("list_price#1.value"), num(g(r, "最终展示售价")))
                put(row, C("purchasable_offer#1.our_price#1.schedule#1.value_with_tax") or C("purchasable_offer#1.our_price"),
                    num(g(r, "最终展示售价")))
                fc_val = fulfillment_channel or opt("fulfillment_channel", DEF_FULFILL)
                put(row, C("fulfillment_availability#1.fulfillment_channel_code"), fc_val)
                if not str(fc_val or "").strip().upper().startswith("AMAZON_"):
                    put(row, C("fulfillment_availability#1.quantity"), QTY)
                    put(row, C("fulfillment_availability#1.lead_time_to_ship_max_days"), LEAD)
                    put(row, C("merchant_shipping_group#1.value"), "0")
                put(row, C("item_package_dimensions#1.length.value"), dims[0])
                put(row, C("item_package_dimensions#1.length.unit"), DIM_UNIT)
                put(row, C("item_package_dimensions#1.width.value"), dims[1])
                put(row, C("item_package_dimensions#1.width.unit"), DIM_UNIT)
                put(row, C("item_package_dimensions#1.height.value"), dims[2])
                put(row, C("item_package_dimensions#1.height.unit"), DIM_UNIT)
                put(row, C("item_package_weight#1.value"), num(g(r, "重量(g)")))
                put(row, C("item_package_weight#1.unit"), WEIGHT_UNIT)
                put(row, C("country_of_origin#1.value"), ORIGIN)
                if gpsr_req:
                    put(row, C("dsa_responsible_party_address#1.value"), MAIL)
                    att_col = C("gpsr_safety_attestation#1.value")
                    att_val = _resolve_bool_enum(tpl, att_col, site_code, True)
                    if att_col is not None and att_val is not None:
                        put(row, att_col, att_val)
                    # 该列 API 带 [marketplace_id=...] 且后缀为 .gpsr_manufacturer_email_address，
                    # 按第 4 行 label 定位并兜底按完整 API 名定位
                    maker_col = C("gpsr_manufacturer_reference#1.gpsr_manufacturer_email_address")
                    if maker_col is None:
                        for lb, col_idx in by_label.items():
                            if any(sub in lb.lower() for sub in MAKER_EMAIL_LABEL_SUBS):
                                maker_col = col_idx
                                break
                    put(row, maker_col, MAKER_MAIL)
                cav = valid_for("compliance_age_range#1.value")
                comp_age = opt("compliance_age_range", None)
                if comp_age and (not cav or comp_age in cav):
                    put(row, C("compliance_age_range#1.value"), comp_age)
                cwv = valid_for("compliance_weave_type#1.value")
                cw_raw = g(r, "面料大类")
                cw = "knitted" if cw_raw == "针织" else ("woven" if cw_raw == "梭织" else None)
                if cw and (not cwv or cw in cwv):
                    put(row, C("compliance_weave_type#1.value"), cw)
                hm_col = C("compliance_is_handmade#1.value")
                hm_cfg = opt("compliance_is_handmade", None)
                hm_val = hm_cfg if hm_cfg is not None else _resolve_bool_enum(tpl, hm_col, site_code, False)
                if hm_col is not None and hm_val is not None:
                    put(row, hm_col, hm_val)
                put(row, C("compliance_printing_method#1.value"), opt("compliance_printing_method", "Keine Drucke" if site_code == "DE" else None))
                put(row, C("supplier_declared_dg_hz_regulation#1.value"), opt("dg_hz_regulation", DEF_DG_HZ))
                for ek, ev in extra_fields.items():
                    if ev not in (None, ""):
                        put(row, C(ek), ev, tag=f"extra:{ek}")
                put(row, C("contribution_sku#1.value"), psku_val)
                if not is_parent:
                    put(row, C("parentage_level#1.value"), CHILD_VAL)
                    put(row, C("child_parent_sku_relationship#1.parent_sku"), csku)
                    put(row, C("model_number#1.value"), g(r, "SKU"))
                    # 颜色原值一律照抄原产品表（任意序号/标记前缀都不剥离）；仅色系映射按 '#' 后内容兜底
                    col_raw = g_first(r, color_cands)
                    fam = color_family_of(col_raw, FAM_MAP)
                    put(row, C("color#1.value"), col_raw)
                    put(row, C("color#1.standardized_values#1"), fam)
                    if fam is None:
                        warns.append(f"R{row} 颜色 {col_raw!r} 无色系映射")
                    mv = mat_map.get(g(r, "材质大类(EU Material)"))
                    put(row, C("material#1"), mv)
                    if mv is None:
                        warns.append(f"R{row} 材质 {g(r, '材质大类(EU Material)')!r} 无映射")
                    raw_sz = g(r, "尺寸")
                    sz = SIZE_MAP.get(raw_sz)
                    if raw_sz and sz is None:
                        warns.append(f"R{row} 尺码 {raw_sz!r} 无映射")
                    put(row, C(f"{size_p}#1.size_system"), opt("size_system", DEF_SIZE_SYS))
                    put(row, C(f"{size_p}#1.size_class"), opt("size_class", "Alphanumerisch" if site_code == "DE" else "Alpha"))
                    put(row, C(f"{size_p}#1.size"), sz)
                    b_type = opt("body_type", "Regular")
                    if b_type:
                        put(row, C(f"{size_p}#1.body_type"), b_type)
                    h_type = opt("height_type", "Regular")
                    if h_type:
                        put(row, C(f"{size_p}#1.height_type"), h_type)
                    rv = valid_for("rise#1.style#1.value")
                    if rv:
                        rs = opt("rise_style", "Hohe Taille" if product_type == "SKIRT" else "Mittlere Taille")
                        if rs and rs in rv:
                            put(row, C("rise#1.style#1.value"), rs)
                else:
                    put(row, C("parentage_level#1.value"), PARENT_VAL)
                # 图片：probe 模式按 rowpos 取白底主图；original 模式按 --start-pos 零下载直填原表图位
                urls = [g(img_r, f"代理链接 {k}") for k in range(1, 10)]
                rsku = g(img_r, "SKU")
                if image_mode == "original":
                    main_url = urls[start_pos - 1] if len(urls) >= start_pos else ""
                    if not main_url:
                        fallback_u = next((u for u in urls if u), None)
                        if fallback_u:
                            main_url = fallback_u
                            stats["image_fallback_rows"] += 1
                            warns.append(f"R{row} {rsku} 主图位 {start_pos} 无图，已回退首个非空图位")
                        else:
                            warns.append(f"行 {rsku} 无可用主图")
                else:
                    info = rowpos.get(rsku, {})
                    main_url = info.get("main_url") or info.get("fallback_url")
                    fb = fb_map.get(ps)
                    if not main_url and is_parent and img_r is p and fb:
                        main_url = urls[fb - 1] if len(urls) >= fb else None
                    if not main_url:
                        warns.append(f"行 {rsku} 无可用主图")
                        main_url = next((u for u in urls if u), None)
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

            ref = kids[0]  # 父体主图取代表子体图（与历史一致）
            parent_img_r = ref
            if image_mode == "probe" and fb_map.get(ps) and not rowpos.get(g(ref, "SKU"), {}).get("main_url"):
                parent_img_r = p
            row = 7 + stats["parents"] + stats["children"]
            common_row(row, csku, p, True, nd, img_r=parent_img_r)
            stats["parents"] += 1
            row = 7 + stats["parents"] + stats["children"]
            common_row(row, g(ref, "自定义SKU"), ref, False, nd)
            stats["children"] += 1
            for r in kids[1:]:
                row = 7 + stats["parents"] + stats["children"]
                cpar_chk = g(r, "自定义父SKU")
                if cpar_chk != csku:
                    warns.append(f"子体 {g(r, 'SKU')} 自定义父SKU {cpar_chk!r} != 父体 {csku!r}")
                common_row(row, g(r, "自定义SKU"), r, False, nd)
                stats["children"] += 1
        if children:
            warns.append(f"{tabname} 有找不到父体的子体: {list(children)[:5]}")

    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    out_name = prof["out_name"].format(parents=stats["parents"])
    outp = out_dir / out_name
    out_p_info = fill_sheet(str(tpl_path), str(outp), tpl.sheet_name, 7, grid)
    chk = assert_filled(outp, site=site_code)  # 红线 1：写后断言
    wc = collections.Counter(re.sub(r"^R\d+ C\d+ ", "", w).split(" = ")[0] for w in warns)
    print(f"[{product_type}] site={site_code} 父体 {stats['parents']} + 子体 {stats['children']} = "
          f"{stats['parents'] + stats['children']} 行；跳过汇总行 {stats['skipped']}；告警 {len(warns)}")
    print(f"  写后断言通过: {chk['rows']} 行（父 {chk['parents']} / 子 {chk['children']}）")
    if image_mode == "original":
        print(f"  主图模式: original (start_pos={start_pos}, 空位回退 {stats['image_fallback_rows']} 行) — "
              "已跳过白底探测，上传前请抽查主图防 100581/18027")
    else:
        print(f"  主图模式: probe (空位回退 {stats['image_fallback_rows']} 行)")
    print(f"  节点: {dict(stats['nodes'])}")
    if warns:
        print(f"  告警分类: {wc.most_common(10)}")
    print(f"  输出: {outp.name} {outp.stat().st_size} bytes {out_p_info}")
    return {"type": product_type, "out": str(outp), "parents": stats["parents"],
            "children": stats["children"], "skipped": stats["skipped"],
            "image_mode": image_mode, "start_pos": start_pos,
            "image_fallback_rows": stats["image_fallback_rows"], "warns": warns}


def main():
    ap = argparse.ArgumentParser(description="通用成人服装系列填表器（支持男装/女装/中性，全属性配置驱动，写出必过写后断言）")
    ap.add_argument("--profile", required=True, help="系列配置 JSON，如 config/mappings/ADULT_GLITTER.json 或 ADULT_APPAREL_EXAMPLE.json")
    ap.add_argument("--data-dir", required=True, help="产品表目录（含 product_*_03_列.xlsx）")
    ap.add_argument("--tpl-dir", required=True, help="官方空白模板目录（SHIRT.xlsm / PANTS.xlsm …）")
    ap.add_argument("--out-dir", required=True, help="成品模板输出目录")
    ap.add_argument("--rowpos", default="", help="可选：主图位 JSON（不传则走 original 零下载直填模式，按 --start-pos 取原表 代理链接）")
    ap.add_argument("--start-pos", type=int, default=1, help="original 模式起始图位号（1..9，默认 1）")
    ap.add_argument("--type", default="", help="只跑某几个类型，逗号分隔；默认配置里的全部")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--fulfillment-channel", default="", help="配送渠道代码（覆盖默认，如 FBA: AMAZON_EU / AMAZON_NA / AMAZON_JP）")
    ap.add_argument("--stats-out", default="", help="汇总 JSON 输出路径（可选）")
    a = ap.parse_args()

    cfg = load_cfg()
    profile = json.loads(Path(a.profile).read_text(encoding="utf-8"))
    common = profile["common"]
    fb_map = {k: int(v) for k, v in profile.get("parent_image_fallback", {}).items()
              if not k.startswith("_")}
    if not (1 <= a.start_pos <= 9):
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

    results = []
    for pt in types:
        results.append(build_one(pt, profile["types"][pt], common, rowpos, fb_map, a, cfg))
    if a.stats_out:
        Path(a.stats_out).write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"[adult] 完成 {len(results)} 份模板")


if __name__ == "__main__":
    main()
