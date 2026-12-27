# -*- coding: utf-8 -*-
"""参数化填上架模板：从零建链接，只改 Vorlage（zip 级换 sheet XML）。
口径读 config/口径.yaml；品类映射读 config/mappings/<PRODUCT_TYPE>.json；路径全走参数。
一批一调用，不再每批重写脚本。"""
import argparse, re, sys, json, collections
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
import openpyxl
from lib.common import load_cfg, norm_api, build_header_map, color_family_of
from lib.patch_xlsm import fill_sheet
from lib.assert_filled import assert_filled
from lib.site_profile import (
    get_site_code, load_site_profile, resolve_sheet_name, get_color_cands, is_gpsr_required,
)

SKILL = Path(__file__).resolve().parents[1]   # scripts/ 的上一级 = skill 根
CFG = load_cfg()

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


def load_mapping(product_type, mapping_path=""):
    if mapping_path:
        p = Path(mapping_path)
        if not p.exists():
            raise SystemExit(f"缺指定品类映射: {p}")
        return json.loads(p.read_text(encoding="utf-8"))
    p = SKILL / "config" / "mappings" / f"{product_type}.json"
    if not p.exists():
        raise SystemExit(f"缺品类映射: {p}（复制 PANTS.json 改名后按 Gültigewerte 调整）")
    return json.loads(p.read_text(encoding="utf-8"))


class Tpl:
    def __init__(self, path, site=None):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        tpl_sheet = resolve_sheet_name(wb.sheetnames, "template", site=site)
        if not tpl_sheet:
            wb.close()
            raise SystemExit(f"模板里找不到主工作表（site={site}，实际表名={wb.sheetnames}）")
        self.sheet_name = tpl_sheet
        ws = wb[tpl_sheet]
        rows = list(ws.iter_rows(min_row=1, max_row=6, values_only=True))
        self.api = {}; self.label = {}
        max_c = max(len(rows[3]), len(rows[4])) if len(rows) >= 5 else (len(rows[3]) if len(rows) >= 4 else 0)
        for c in range(max_c):
            a = rows[4][c] if len(rows) >= 5 and c < len(rows[4]) else None
            l = rows[3][c] if len(rows) >= 4 and c < len(rows[3]) else None
            if a:
                self.api.setdefault(norm_api(a), c + 1)
            if l:
                self.label[c + 1] = str(l).replace("\xa0", " ").strip()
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
                    kl = key.lower()
                    if any(sub in kl for sub in BROWSE_NODE_LABEL_SUBS):
                        self.node_valid.update(vals)
        wb.close()
        self.by_label = {}
        for c, lab in self.label.items():
            self.by_label.setdefault(lab, c)

    def col(self, prefix):
        if prefix in self.api:
            return self.api[prefix]
        cand = [(c, a) for a, c in self.api.items()
                if a.startswith(prefix) and len(a) > len(prefix) and a[len(prefix)] in "#."]
        if not cand:
            raise KeyError("模板里没有列 " + prefix)
        cand.sort()
        return cand[0][0]

    def col_opt(self, prefix):
        try:
            return self.col(prefix)
        except KeyError:
            return None


def _years(n, site_code="DE"):
    n = str(int(n))
    if site_code == "DE":
        return "1 Jahr" if n == "1" else "%s Jahre" % n
    return "1 Year" if n == "1" else "%s Years" % n


def _months(n, site_code="DE"):
    n = str(int(n))
    if site_code == "DE":
        return "%s Monate" % n
    return "1 Month" if n == "1" else "%s Months" % n


def norm_size(s, site_code="DE"):
    s = (s or "").strip()
    m = re.fullmatch(r"(\d+)\s*-\s*(\d+)\s*Years?", s, re.I)
    if m: return (_years(m.group(1), site_code), _years(m.group(2), site_code))
    m = re.fullmatch(r"(\d+)\s*Years?", s, re.I)
    if m: return (_years(m.group(1), site_code), "")
    m = re.fullmatch(r"(\d+)\s*-\s*(\d+)\s*Months?", s, re.I)
    if m: return (_months(m.group(1), site_code), _months(m.group(2), site_code))
    m = re.fullmatch(r"(\d+)\s*Months?", s, re.I)
    if m: return (_months(m.group(1), site_code), "")
    if re.fullmatch(r"\d+", s): return (s, "")
    raise ValueError("无法识别的尺码: %r" % s)


def norm_fabric(s, site_code="DE"):
    s = (s or "").strip()
    if site_code == "DE":
        s = s.replace("Elastane", "Elasthan").replace("Elastan", "Elasthan")
        s = s.replace("Viscose", "Viskose").replace("Cotton", "Baumwolle")
        s = re.sub(r"(\d+(?:\.\d+)?)\s*%", r"\1 %", s)
    s = re.sub(r"\s*,\s*", ", ", s)
    return s


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tpl", required=True)
    ap.add_argument("--data", required=True, help="产品表 xlsx（含文案列+分类+自定义SKU）")
    ap.add_argument("--mainpos", default="", help="可选：主图位 JSON（不传则走 original 零下载直填模式，按 --start-pos 取原表 代理链接）")
    ap.add_argument("--start-pos", type=int, default=1, help="original 模式起始图位号（1..9，默认 1）")
    ap.add_argument("--out", required=True)
    ap.add_argument("--product-type", default="PANTS")
    ap.add_argument("--mapping", default="", help="可选：自定义品类映射 JSON 路径（默认读 config/mappings/<product_type>.json）")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--fulfillment-channel", default="", help="配送渠道代码（覆盖默认，如 FBA: AMAZON_EU / AMAZON_NA / AMAZON_JP）")
    ap.add_argument("--stats-out", default="")
    args = ap.parse_args()

    site_code = get_site_code(explicit=args.site or None)
    site_prof = load_site_profile(site=site_code)
    gpsr_req = is_gpsr_required(site=site_code)
    PARENT_VAL = site_prof["parentage"]["parent"][0]
    CHILD_VAL = site_prof["parentage"]["child"][0]
    WEIGHT_UNIT = site_prof["units"]["weight"][0]
    DIM_UNIT = site_prof["units"]["dim"][0]
    DEF_FULFILL = site_prof.get("default_fulfillment", "DEFAULT")
    if site_code == "DE" and DEF_FULFILL == "DEFAULT":
        DEF_FULFILL = "Versand durch Händler (Standard)"
    copy_cols = site_prof.get("copy_columns", {})
    title_cands = list(copy_cols.get("title", [])) + ["德语标题", "标题", "Title"]
    hl_cands = list(copy_cols.get("highlight", [])) + ["德语亮点", "亮点", "Item Highlights"]
    desc_cands = list(copy_cols.get("bullets_full", [])) + ["五点描述(完整)"]
    color_cands = list(get_color_cands(site=site_code)) + ["亚马逊德国站颜色", "颜色"]

    mp = load_mapping(args.product_type, args.mapping)
    tpl = Tpl(args.tpl, site=site_code); C = tpl.col; C_opt = tpl.col_opt
    cfg_brand = CFG["品牌与主体"]
    BRAND = cfg_brand["品牌"]; ORIGIN = cfg_brand["Ursprungsland"]
    gpsr_mails = cfg_brand.get("GPSR_邮箱") or ["", ""]
    MAIL = gpsr_mails[0] if len(gpsr_mails) >= 1 else ""
    MAKER_MAIL = gpsr_mails[1] if len(gpsr_mails) >= 2 else ""
    tmpl_cfg = CFG["模板填写"]
    QTY = tmpl_cfg["库存"]; LEAD_TIME = tmpl_cfg["备货时间"].split("=")[-1].strip()
    QTY = int(QTY) if isinstance(QTY, str) else QTY
    LEAD_TIME = int(LEAD_TIME) if str(LEAD_TIME).isdigit() else 2
    ACTION = mp.get("action") or site_prof["default_action"]
    COND = mp.get("condition_type") or site_prof["default_condition"]
    FULFILL = args.fulfillment_channel or mp.get("fulfillment_channel") or DEF_FULFILL
    if not (1 <= args.start_pos <= 9):
        raise SystemExit(f"--start-pos 必须在 1..9 之间，收到: {args.start_pos}")
    IDTYPE = mp["id_type"]; THEME = mp["theme"]
    if args.mainpos:
        mp_path = Path(args.mainpos)
        if not mp_path.is_file():
            raise SystemExit(f"找不到 --mainpos 指定的主图位文件: {mp_path}")
        main_pos = json.loads(mp_path.read_text(encoding="utf-8"))
        image_mode = "probe"
    else:
        main_pos = {}
        image_mode = "original"

    wb = openpyxl.load_workbook(args.data, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = list(ws.iter_rows(values_only=True)); wb.close()
    hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
    ix = {h: i for i, h in enumerate(hdr) if h}

    def g(r, name):
        v = r[ix[name]] if name in ix else None
        return "" if v is None else str(v).strip()
    def g_first(r, names):
        for nm in names:
            val = g(r, nm)
            if val:
                return val
        return ""
    def num(v):
        if v in ("", None): return None
        try:
            f = float(v); return int(f) if f == int(f) else round(f, 2)
        except Exception: return None

    parents = []; child_map = collections.defaultdict(list); skipped = []
    for r in rows[1:]:
        if not g(r, "SKU"):
            continue
        par = g(r, "父SKU")
        if not par:
            parents.append(r)
        else:
            if "," in g_first(r, color_cands) or "," in g(r, "尺寸"):
                skipped.append(g(r, "SKU")); continue
            child_map[par].append(r)
    groups = []
    for p in parents:
        psku = g(p, "SKU")
        if psku not in child_map:
            raise SystemExit("父体 %s 没有子体" % psku)
        groups.append((p, child_map.pop(psku)))
    if child_map:
        raise SystemExit("存在找不到父体的子体: %s" % list(child_map)[:5])

    # 校验节点合法
    node_valid = tpl.node_valid or tpl.valid.get("Empfohlene Stöbern-Kategorie", set())
    all_nodes = [n for a in mp["audience"] for n in a["nodes"]]
    if node_valid:
        for nd in all_nodes:
            if nd not in node_valid:
                raise SystemExit("节点不在合法值: %s" % nd)

    grid = {}; warn = []; img_fallback_rows = 0
    def put(row, col, value, tag):
        if col is None:
            raise KeyError(f"列定位失败（{tag}）：模板里找不到对应列，拒绝静默跳过")
        if value in (None, ""): return
        lab = tpl.label.get(col); vs = tpl.valid.get(lab) if lab else None
        lab_low = (lab or "").lower()
        if vs and not any(k in lab_low for k in FREE_TEXT_LABEL_SUBS) \
                and not any(k in lab_low for k in BROWSE_NODE_LABEL_SUBS):
            if str(value) not in vs:
                warn.append("R%d C%d %s = %r 不在合法值" % (row, col, lab, value))
        grid.setdefault(row, {})[col] = value

    def put_opt(row, col, value, tag):
        if col is None or value in (None, ""):
            return
        put(row, col, value, tag)

    def put_site(row, prefix, value, tag):
        if site_code == "DE":
            put(row, C(prefix), value, tag)
        else:
            col = C_opt(prefix)
            if col is None or value in (None, ""):
                return
            lab = tpl.label.get(col)
            vs = tpl.valid.get(lab) if lab else None
            if vs and str(value) not in vs:
                warn.append("R%d %s(%s) = %r 不在 %s 站模板合法值，已跳过" % (row, tag, lab, value, site_code))
                return
            put(row, col, value, tag)

    def put_local_enum(row, prefix, candidates, de_default, tag):
        col = C(prefix) if site_code == "DE" else C_opt(prefix)
        if col is None:
            return
        val = _resolve_localized_enum(tpl, col, site_code, candidates, de_default)
        if val is not None:
            put(row, col, val, tag)

    def profile(parent):
        title = g_first(parent, title_cands)
        aud = None
        for a in mp["audience"]:
            if title.startswith(a["prefix"]):
                aud = a; break
        if not aud:
            raise SystemExit("标题开头无法判定人群: %s" % title)
        name = g(parent, "产品名称"); pattern = None
        for kw, pat in mp["pattern_by_keyword"].items():
            if kw in name: pattern = pat; break
        cls = g(parent, "分类")
        return dict(psku=g(parent, "SKU"), cls=cls, title=title, aud=aud, pattern=pattern,
                    attr=mp["class_attr"][cls], highlight=g_first(parent, hl_cands),
                    desc=g_first(parent, desc_cands),
                    bullets=[g_first(parent, list(copy_cols.get(f"bullets_{i}", [])) + [f"五点{i}"]) for i in range(1, 6)],
                    kw=g(parent, "关键词"), kw250=g(parent, "250词"),
                    fabric=norm_fabric(g(parent, "纤维成分(EU Fabric)"), site_code),
                    weight=num(g(parent, "重量(g)")),
                    dims=(num(g(parent, "长")), num(g(parent, "宽")), num(g(parent, "高"))),
                    price=num(g(parent, "最终展示售价")), child_par=g(parent, "自定义SKU"))

    def common(row, prof, fabric, weight, dims, price, part_no, model_name, kw250):
        aud = prof["aud"]
        put(row, C("product_type"), args.product_type, "type")
        put(row, C("::record_action"), ACTION, "action")
        put(row, C("variation_theme"), THEME, "theme")
        put(row, C("item_name"), prof["title"], "title")
        put_opt(row, C_opt("title_differentiation"), prof["highlight"], "highlight")
        put(row, C("brand"), BRAND, "brand")
        put(row, C("amzn1.volt.ca.product_id_type"), IDTYPE, "idtype")
        for i, nd in enumerate(aud["nodes"], 1):
            put(row, C("recommended_browse_nodes#%d" % i), nd, "node%d" % i)
        put(row, C("model_name"), model_name, "modelname")
        put(row, C("manufacturer"), BRAND, "maker")
        put(row, C("product_description"), prof["desc"], "desc")
        for i, b in enumerate(prof["bullets"], 1):
            put(row, C("bullet_point#%d" % i), b, "bullet%d" % i)
        put(row, C("generic_keyword"), kw250, "kw250")
        put_local_enum(row, "lifestyle", ("Casual", "Décontracté", "Lässig", "カジュアル"), "Lässig", "lifestyle")
        put_site(row, "department", aud["dept"], "dept")
        put_site(row, "target_gender", aud["gender"], "gender")
        put_site(row, "age_range_description", aud["age_range"], "age")
        put_site(row, "fabric_type", fabric, "fabric")
        put_site(row, "item_type_name", mp["item_type_name"], "itemtype")
        put_site(row, "special_size_type", mp["special_size_type"], "spezsize")
        put_site(row, "fit_type", prof["attr"]["fit"], "fit")
        put_local_enum(row, "care_instructions",
                       ("Machine Wash", "Lavage en machine", "Lavabile in lavatrice", "Lavar a máquina", "Maschinenwäsche", "洗濯機洗い可"),
                       "Maschinenwäsche", "care")
        if prof["pattern"]:
            put_site(row, "pattern", prof["pattern"], "pattern")
        put_local_enum(row, "apparel_fabric_stretch",
                       ("Medium Stretch", "Stretch moyen", "Elasticità media", "Elasticidad media", "Mittlere Elastizität"),
                       "Mittlere Elastizität", "stretch")
        put_site(row, "closure#1.type#1", prof["attr"]["clo"], "closure")
        put_site(row, "outer#1.material#1", mp["outer_by_class"][prof["cls"]], "outer")
        put_local_enum(row, "special_feature#1",
                       ("Breathable", "Respirant", "Traspirante", "Transpirable", "Atmungsaktiv", "通気性"),
                       "Atmungsaktiv", "sf1")
        put_local_enum(row, "water_resistance_level",
                       ("Not Water Resistant", "Non résistant à l'eau", "Non resistente all'acqua", "No resistente al agua", "Nicht wasserfest", "非防水"),
                       "Nicht wasserfest", "water")
        put_site(row, "pants_form_type", prof["attr"]["form"], "formtype")
        put_site(row, "style", prof["attr"]["style"], "style")
        put_site(row, "front_style", prof["attr"]["front"], "front")
        put_site(row, "leg#1.style", prof["attr"]["leg"], "leg")
        put_site(row, "weave_type", prof["attr"]["weave"], "weave")
        put_site(row, "pocket_description", prof["attr"]["pocket"], "pocket")
        col_hp = C("has_pockets") if site_code == "DE" else C_opt("has_pockets")
        put_opt(row, col_hp, _resolve_bool_enum(tpl, col_hp, site_code, True), "haspocket")
        put_site(row, "number_of_pockets", 2, "npocket")
        put_site(row, "rise#1.style", mp["size"]["rise"], "rise")
        put(row, C("number_of_items"), 1, "nitems")
        put_site(row, "item_package_quantity", 1, "npkg")
        col_g1 = C("gift_options#1.can_be_messaged") if site_code == "DE" else C_opt("gift_options#1.can_be_messaged")
        col_g2 = C("gift_options#1.can_be_wrapped") if site_code == "DE" else C_opt("gift_options#1.can_be_wrapped")
        put_opt(row, col_g1, _resolve_bool_enum(tpl, col_g1, site_code, False), "gift1")
        put_opt(row, col_g2, _resolve_bool_enum(tpl, col_g2, site_code, False), "gift2")
        put(row, C("condition_type"), COND, "cond")
        put(row, C("country_of_origin"), ORIGIN, "origin")
        col_age_lim = C_opt("is_this_product_subject_to_buyer_age_restrictions")
        if col_age_lim is not None and site_code == "DE":
            put_opt(row, col_age_lim, _resolve_bool_enum(tpl, col_age_lim, site_code, False), "agelimit")
        if gpsr_req:
            put_opt(row, C_opt("dsa_responsible_party_address"), MAIL, "dsa")
            att_col = C_opt("gpsr_safety_attestation")
            put_opt(row, att_col, _resolve_bool_enum(tpl, att_col, site_code, True), "gpsr")
            maker_col = C_opt("gpsr_manufacturer_reference")
            if maker_col is None:
                for lb, col_idx in tpl.by_label.items():
                    if any(sub in lb.lower() for sub in MAKER_EMAIL_LABEL_SUBS):
                        maker_col = col_idx
                        break
            put_opt(row, maker_col, MAKER_MAIL, "gpsrmail")
        put(row, C("item_weight#1.value"), weight, "weight")
        put(row, C("item_weight#1.unit"), WEIGHT_UNIT, "weightunit")
        put(row, C("item_package_weight#1.value"), weight, "pkgweight")
        put(row, C("item_package_weight#1.unit"), WEIGHT_UNIT, "pkgunit")
        for pcol, val in zip((C("item_package_dimensions#1.length.value"), C("item_package_dimensions#1.width.value"), C("item_package_dimensions#1.height.value")), dims):
            put(row, pcol, val, "dim")
        for ucol in (C("item_package_dimensions#1.length.unit"), C("item_package_dimensions#1.width.unit"), C("item_package_dimensions#1.height.unit")):
            put(row, ucol, DIM_UNIT, "dimunit")
        put(row, C("list_price"), price, "listprice")
        put(row, C("purchasable_offer#1.our_price"), price, "price")
        put(row, C("fulfillment_availability#1.fulfillment_channel_code"), FULFILL, "channel")
        if not str(FULFILL or "").strip().upper().startswith("AMAZON_"):
            put(row, C("fulfillment_availability#1.quantity"), QTY, "qty")
            put(row, C("fulfillment_availability#1.lead_time_to_ship_max_days"), LEAD_TIME, "lead")
            put_opt(row, C_opt("merchant_shipping_group"), "0", "shipping")
        put(row, C("part_number"), part_no, "partno")

    def fill_images(row, urls_by_pos, main_idx, tag, main_url_override=None):
        """按 1-based 原图位号取主图（防中间空图位偏移、防 main_idx=None 崩溃）。"""
        nonlocal img_fallback_rows
        ordered = [(k, urls_by_pos[k]) for k in sorted(urls_by_pos) if urls_by_pos[k]]
        if not ordered:
            warn.append("R%d %s 无可用图片" % (row, tag)); return
        main_url = main_url_override or (urls_by_pos.get(main_idx) if main_idx is not None else None)
        used_pos = main_idx if (main_url and main_idx in urls_by_pos and urls_by_pos[main_idx] == main_url) else None
        if not main_url:
            used_pos, main_url = ordered[0]
            img_fallback_rows += 1
            warn.append("R%d %s 主图位 %r 无图，已回退图位 %d" % (row, tag, main_idx, used_pos))
        put(row, C("main_product_image_locator"), main_url, tag + "main")
        k = 1
        for pos, u in ordered:
            if pos == used_pos or u == main_url:
                continue
            put(row, C("other_product_image_locator_%d" % k), u, tag + "other%d" % k)
            k += 1
            if k > 8: break

    def _pick_main(sku_key, fallback_sku=None):
        if image_mode == "original":
            return args.start_pos, None
        info = main_pos.get(sku_key) or (main_pos.get(fallback_sku) if fallback_sku else None) or {}
        if isinstance(info, int):
            return info, None
        m = info.get("main")
        if m is None:
            m = info.get("fallback")
        try:
            m_int = int(m) if m is not None else None
        except Exception:
            m_int = None
        m_url = info.get("main_url") or (info.get("fallback_url") if info.get("main") is None else None)
        return m_int, m_url

    row = 7; stats = []
    for parent, children in groups:
        prof = profile(parent)
        p_mi, p_murl = _pick_main(prof["psku"])
        common(row, prof, prof["fabric"], prof["weight"], prof["dims"], prof["price"],
               prof["child_par"], prof["kw"], prof["kw250"])
        put(row, C("parentage_level"), PARENT_VAL, "level")
        put(row, C("contribution_sku"), prof["child_par"], "psku")
        ref = children[0]   # 父体行主图取第一个子体代表行（与稳定版一致）
        fill_images(row, {k: g(ref, "代理链接 %d" % k) for k in range(1, 10)}, p_mi, "P", p_murl)
        row += 1
        for r in children:
            color = g_first(r, color_cands)
            size_a, size_b = norm_size(g(r, "尺寸"), site_code)
            sku = g(r, "自定义SKU"); cpar = g(r, "自定义父SKU")
            if cpar != prof["child_par"]:
                warn.append("R%d 自定义父SKU %r != %r" % (row, cpar, prof["child_par"]))
            fam = color_family_of(color, mp["color_family"])
            if not fam: warn.append("R%d 颜色 %r 无色系映射" % (row, color))
            mat = mp["material_map"].get(g(r, "材质大类(EU Material)"))
            if not mat: warn.append("R%d 材质 %r 无映射" % (row, g(r, "材质大类(EU Material)")))
            common(row, prof, norm_fabric(g(r, "纤维成分(EU Fabric)"), site_code), num(g(r, "重量(g)")),
                   (num(g(r, "长")), num(g(r, "宽")), num(g(r, "高"))), num(g(r, "最终展示售价")),
                   sku, g(r, "关键词"), g(r, "250词"))
            # 级联下拉冲突自护：月龄尺码在大龄/儿童年龄组下拉空白，自动切为幼儿/婴儿值
            if size_a and size_b == size_a:
                size_b = ""
            size_joined = f"{size_a} {size_b}".lower()
            is_month_sz = any(tok in size_joined for tok in ("monate", "monat", "month", "mois", "mesi", "meses", "ヶ月"))
            aud_age = str(prof["aud"]["age_range"] or "")
            if is_month_sz and aud_age.strip().lower() in ("kind", "kid", "kids", "child", "children", "enfant", "bambino", "niño"):
                age_col = C_opt("age_range_description")
                age_lab = tpl.label.get(age_col, "") if age_col else ""
                age_valid = tpl.valid.get(age_lab, set()) if age_lab else set()
                safe_cands = ("Kleinkind", "Baby") if site_code == "DE" else ("Toddler", "Infant", "Baby", "Tout-petit", "Bébé", "Neonato", "Bebé", "ベビー", "Kleinkind")
                safe_age = next((x for x in safe_cands if not age_valid or x in age_valid), safe_cands[0])
                put_opt(row, age_col, safe_age, "age_cascade")
                warn.append("R%d %s 月龄尺码(%s)原年龄组 %s 触发级联冲突，已自动改写为 %s" % (row, sku, size_a, aud_age, safe_age))
            put(row, C("parentage_level"), CHILD_VAL, "level")
            put(row, C("contribution_sku"), sku, "sku")
            put(row, C("child_parent_sku_relationship"), cpar, "parent")
            put(row, C("model_number"), g(r, "SKU"), "model")
            put(row, C("color#1.standardized_values"), fam, "colorfam")
            put(row, C("color#1.value"), color, "color")
            sz = mp["size"]
            put(row, C("bottoms_size#1.size_system"), sz.get("system") or site_prof["size_system_default"], "sizesys")
            put(row, C("bottoms_size#1.size_class"), sz["class"], "sizeclass")
            put(row, C("bottoms_size#1.size"), size_a, "size")
            put(row, C("bottoms_size#1.size_to"), size_b, "sizeto")
            put(row, C("bottoms_size#1.body_type"), "Regular", "body")
            put(row, C("material#1"), mat, "material")
            c_mi, c_murl = _pick_main(g(r, "SKU"), prof["psku"])
            fill_images(row, {k: g(r, "代理链接 %d" % k) for k in range(1, 10)}, c_mi, "C", c_murl)
            stats.append((row, sku, cpar, color, size_a, size_b, THEME, fam, mat))
            row += 1

    Path(args.out).parent.mkdir(parents=True, exist_ok=True)
    info = fill_sheet(args.tpl, args.out, tpl.sheet_name, 7, grid)
    # 写后静态断言：列定位/价格/双邮箱(按站点)/SKU/父子/尺码组/枚举/变体键，几秒内拦住结构错误
    chk = assert_filled(args.out, site=site_code)
    print(f"[fill] site={site_code} 写后断言通过: {chk['rows']} 行（父 {chk['parents']} / 子 {chk['children']}），"
          f"价格列 {chk['price_col']} / GPSR {chk['gpsr_maker_coverage']}")
    print(f"[fill] 父体 {len(groups)} + 子体 {len(stats)} = {len(groups)+len(stats)} 行；跳过空壳 {len(skipped)}")
    if image_mode == "original":
        print(f"[fill] 主图模式: original (start_pos={args.start_pos}, 空位回退 {img_fallback_rows} 行) — "
              "已跳过白底探测，上传前请抽查主图防 100581/18027")
    else:
        print(f"[fill] 主图模式: probe (空位回退 {img_fallback_rows} 行)")
    print(f"[fill] 写出 {args.out} ({Path(args.out).stat().st_size} 字节) {info}")
    if warn:
        wc = collections.Counter(re.sub(r" = .*", "", re.sub(r"^R\d+ C\d+ ", "", w)) for w in warn)
        print(f"[fill] 告警 {len(warn)} 条: " + "; ".join(f"{k}×{v}" for k, v in wc.most_common(6)))
    else:
        print("[fill] 无告警：枚举取值全部合法")
    print("[fill] 快速通道(quick)：本次仅填表 + 写后断言，未跑本地预检与红框 COM 检查；"
          "产物标「未校验」，上传前请回复「补检」（直接对已填文件补跑，不重填）")
    if args.stats_out:
        Path(args.stats_out).write_text(json.dumps(
            {"parent_count": len(groups), "child_count": len(stats), "skipped": skipped,
             "rows": len(groups) + len(stats), "image_mode": image_mode,
             "start_pos": args.start_pos, "image_fallback_rows": img_fallback_rows,
             "warnings": warn}, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
