# -*- coding: utf-8 -*-
"""填表器「写后静态断言」：模板写出的瞬间拦住结构性错误，失败即抛错，不静默放行。

覆盖 10 类返工点：
  1. 列定位失败（GPSR 第二邮箱 label 匹配失败静默 None）
  2. 同名 API 取错列（价格写进 B2B 的 our_price）
  3. 子体 SKU 误写父体自定义SKU / SKU 空或重复
  4. 父体尺码组半填（99022，覆盖全服装尺码组前缀）
  5. 尺码区间冲突（90193 size == size_to）与级联下拉冲突（R02b Monate 配 Kind/Erwachsener）
  6. 划线价倒挂（list_price < our_price）
  7. 价格 / GPSR 双邮箱缺失或格式非法（含覆盖率统计）
  8. 主图 URL 非空与合法性（scheme / host / 无空白字符）
  9. 父子 variation_theme 与实际差异维度一致性及 VAR_DUP
 10. 枚举外值、必填字段缺失

用法：
  from lib.assert_filled import api_col_map, require_col, assert_filled
  api = api_col_map(rows)                 # 同名 API 一律取第一个
  col = require_col(api, "item_name", "关键列名")   # 找不到立即抛 KeyError
  ...
  assert_filled(out_path)                 # fill_sheet 之后立刻调用

CLI：
  python scripts/lib/assert_filled.py <模板.xlsm>
"""

import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import urlparse

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("需要 openpyxl")

try:
    from lib.site_profile import (
        get_site_code, load_site_profile, resolve_sheet_name,
        get_currency_strip_tokens, is_gpsr_required,
    )
except ImportError:
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
        from lib.site_profile import (
            get_site_code, load_site_profile, resolve_sheet_name,
            get_currency_strip_tokens, is_gpsr_required,
        )
    except Exception:
        get_site_code = lambda explicit=None, cfg_path=None: (explicit or "DE").strip().upper()
        load_site_profile = lambda site=None, cfg_path=None: {"code": (site or "DE").upper(), "gpsr_required": (site or "DE").upper() in ("DE", "FR", "IT", "ES")}
        resolve_sheet_name = lambda names, kind, site=None: next((n for n in names if n in ("Vorlage", "Template", "Modèle", "Modello", "Plantilla", "テンプレート")), None) if kind == "template" else next((n for n in names if n in ("Gültige Werte", "Gueltige Werte", "Valid Values", "Valeurs valides", "Valori validi", "Valores válidos", "有効な値")), None)
        get_currency_strip_tokens = lambda site=None: ("EUR", "USD", "GBP", "JPY", "CAD", "AUD", "€", "$", "£", "¥", "￥", "円")
        is_gpsr_required = lambda site=None: (site or "DE").upper() in ("DE", "FR", "IT", "ES")


SIZE_GROUP_RE = re.compile(
    r"^(bottoms|apparel|shirt|skirt|dress|headwear|footwear|outerwear|pants|sock)_size#1\."
)
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
PARENT_VALUES = {"Eltern", "Parent", "parent", "Genitore", "genitore", "Principal", "principal", "親"}
CHILD_VALUES = {"Kind", "Child", "child", "Enfant", "enfant", "Figlio", "figlio", "Secundario", "secundario", "子"}
CURRENCY_TOKENS_ALL = ("US$", "CA$", "AU$", "C$", "A$", "EUR", "USD", "GBP", "JPY", "CAD", "AUD", "€", "$", "£", "¥", "￥", "円")
THEME_SIZE_TOKENS = ("GRÖSSE", "GROESSE", "GRÖßE", "SIZE", "TAILLE", "TAGLIA", "TALLA", "サイズ")
THEME_COLOR_TOKENS = ("FARBE", "COLOR", "COLOUR", "COULEUR", "COLORE", "カラー", "色")
MAKER_EMAIL_LABEL_HINTS = (
    "e-mail-adresse oder elektronische adresse des herstellers",
    "manufacturer email", "electronic address of the manufacturer",
    "adresse électronique du fabricant", "adresse e-mail du fabricant",
    "indirizzo e-mail o elettronico del produttore",
    "correo electrónico del fabricante", "dirección electrónica del fabricante",
)


class FilledTemplateError(AssertionError):
    """写后断言失败，携带全部错误明细。"""

    def __init__(self, errors):
        self.errors = list(errors)
        super().__init__("写后断言失败（%d 条）:\n  " % len(self.errors)
                         + "\n  ".join(str(e) for e in self.errors[:40]))


def norm_api(a):
    """去掉 [marketplace_id=...] / [audience=...] 等方括号参数，供同名 API 识别。"""
    return re.sub(r"\[[^\]]*\]", "", str(a or "")).strip()


def norm_text(v):
    return re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ")).strip()


_MONTH_SIZE_RE = re.compile(
    r"(?<![a-zäöüßàâéèêîïôùûçñáíóú])(?:monate|monat|months|month|mois|mesi|mese|meses|mes)(?![a-zäöüßàâéèêîïôùûçñáíóú])"
    r"|ヶ月|か月|カ月",
    re.I,
)
_YEAR_SIZE_RE = re.compile(
    r"(?<![a-zäöüßàâéèêîïôùûçñáíóú])(?:jahre|jahr|years|year|ans|anni|anno|años|año)(?![a-zäöüßàâéèêîïôùûçñáíóú])"
    r"|歳|才",
    re.I,
)
_OLDER_AGE_TOKENS = {
    "kind", "erwachsener", "erwachsene",
    "kid", "kids", "child", "children", "adult", "adults",
    "enfant", "adulte",
    "bambino", "bambina", "adulto",
    "niño", "niña", "nino", "nina",
    "キッズ", "子供", "子ども", "大人", "成人",
}
_BABY_AGE_TOKENS = {
    "baby", "bébé", "bebe", "neonato", "bebé", "ベビー", "乳児", "赤ちゃん",
}


def _to_float(v, site=None):
    """稳健解析多币种数值（兼容 23.98 / '23,98' / '¥2,000' / '$1,200' / '1.299' 等千分位格式）。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).replace("\xa0", " ").strip()
    tokens = list(get_currency_strip_tokens(site=site)) + list(CURRENCY_TOKENS_ALL)
    for tok in sorted(set(tokens), key=len, reverse=True):
        if tok:
            s = s.replace(tok, "")
    s = s.replace(" ", "").strip()
    if not s:
        return None
    m = re.search(r"-?(?:\d{1,3}(?:[.,]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)(?![\d.,])", s)
    if not m:
        return None
    tok = m.group(0)
    sc = (str(site or "")).strip().upper()
    use_eu_thousands = sc in ("DE", "FR", "IT", "ES", "JP")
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
        return float(tok)
    except ValueError:
        return None


def is_valid_http_url(u):
    """校验主图 URL：必须为 http(s)、无内部空白、具备有效 host。"""
    if not u:
        return False
    s = str(u).strip()
    if not s or any(ch.isspace() for ch in s):
        return False
    try:
        p = urlparse(s)
    except ValueError:
        return False
    if p.scheme.lower() not in ("http", "https"):
        return False
    host = p.hostname or ""
    if not host:
        return False
    if host == "localhost" or "." in host or ":" in host:
        return True
    return False


def is_valid_electronic_address(v):
    """GPSR 联系地址：标准邮箱，或合法 http(s) 电子联系地址。"""
    if not v:
        return False
    s = str(v).strip()
    return bool(EMAIL_RE.match(s)) or is_valid_http_url(s)


def _theme_flags(theme, site_prof=None):
    tu = (theme or "").upper()
    vtok = (site_prof or {}).get("variation_theme_tokens") or {}
    sz_tokens = set(THEME_SIZE_TOKENS) | {str(x).upper() for x in vtok.get("size", ())}
    co_tokens = set(THEME_COLOR_TOKENS) | {str(x).upper() for x in vtok.get("color", ())}
    has_size = any(tok in tu for tok in sz_tokens)
    has_color = any(tok in tu for tok in co_tokens)
    return has_size, has_color


def api_col_map(rows, header_row=4):
    """第 5 行 API 名 -> 列号（1-based）。同名 API 用 setdefault 保证取第一个（B2C 在前，B2B 在后）。"""
    m = {}
    for c, val in enumerate(rows[header_row], 1):
        if val is not None and str(val).strip():
            m.setdefault(norm_api(val), c)
    return m


def label_col_map(rows, header_row=3):
    """第 4 行 label -> 列号（1-based），同名 label 取第一个。"""
    m = {}
    for c, val in enumerate(rows[header_row], 1):
        if val is not None and str(val).strip():
            m.setdefault(norm_text(val), c)
    return m


def require_col(api, key, what="", labels=None, label_text=None):
    """按 API 名定位必需列，找不到立即抛错，绝不返回 None。

    顺序：API 精确 → API 前缀(#/. 边界) → label 精确（用于 GPSR 邮箱等 API 名随模板变化的列）。
    """
    if key in api:
        return api[key]
    cand = [(c, a) for a, c in api.items()
            if a.startswith(key + "#") or a.startswith(key + ".")]
    if cand:
        return min(cand)[0]
    if labels and label_text:
        for lb, c in labels.items():
            if label_text in lb:
                return c
    raise KeyError("模板里找不到必需列 %s%s（已尝试 API=%r / label=%r）"
                   % (key, "（%s）" % what if what else "", key, label_text))


def find_col_hint(api, labels=None, api_sub=None, label_sub=None):
    """按 API 子串或 label 子串找列，用于多模板兼容字段；找不到返回 None。"""
    if api_sub:
        for a, c in api.items():
            if api_sub in a.lower():
                return c
    if labels and label_sub:
        for lb, c in labels.items():
            if label_sub in lb.lower():
                return c
    return None


def assert_filled(path, sheet=None, label_row=3, api_row=4, first_row=6, include_skus=False, site=None):
    """对填好的模板做写后静态断言；全通过返回统计 dict，任一失败抛 FilledTemplateError。

    行号说明：openpyxl 0-based，label_row=3(第4行)、api_row=4(第5行)、first_row=6(第7行首条数据)。
    支持 9 站本地化表名、多币种、多语种父子字面值/变体主题词与按站点条件检查 GPSR。
    """
    path = Path(path)
    site_code = get_site_code(explicit=site)
    site_prof = load_site_profile(site=site_code)
    gpsr_req = is_gpsr_required(site=site_code)

    wb = load_workbook(path, read_only=True, data_only=True)
    if sheet and sheet in wb.sheetnames:
        tpl_sheet = sheet
    else:
        tpl_sheet = resolve_sheet_name(wb.sheetnames, "template", site=site_code)
    if not tpl_sheet:
        wb.close()
        raise FilledTemplateError([f"模板里找不到主工作表（site={site_code}，实际表名={wb.sheetnames}）"])
    ws = wb[tpl_sheet]
    rows = list(ws.iter_rows(values_only=True))
    gv_rows = []
    gname = resolve_sheet_name(wb.sheetnames, "valid_values", site=site_code)
    if gname:
        gv_rows = list(wb[gname].iter_rows(values_only=True))
    wb.close()

    # 若指定 api_row 没有 contribution_sku，则在头 10 行自动定位
    api = api_col_map(rows, api_row) if len(rows) > api_row else {}
    if "contribution_sku#1.value" not in api and not any(a.startswith("contribution_sku") for a in api):
        for ri in range(min(10, len(rows))):
            cand_api = api_col_map(rows, ri)
            if any(a.startswith("contribution_sku") for a in cand_api):
                api_row = ri
                label_row = max(0, ri - 1)
                first_row = max(first_row, ri + 2)
                api = cand_api
                break
    labels = label_col_map(rows, label_row) if len(rows) > label_row else {}
    errors = []
    warnings = []

    parent_vals = set(PARENT_VALUES) | set(site_prof.get("parentage", {}).get("parent", ()))
    child_vals = set(CHILD_VALUES) | set(site_prof.get("parentage", {}).get("child", ()))

    # 0) 必需列定位：任一缺失立即抛错（不是静默跳过）
    try:
        c_sku = require_col(api, "contribution_sku#1.value", "SKU")
        c_lvl = require_col(api, "parentage_level#1.value", "父子层级")
        c_par = require_col(api, "child_parent_sku_relationship#1.parent_sku", "父SKU")
        c_name = require_col(api, "item_name#1.value", "标题")
        c_img = require_col(api, "main_product_image_locator#1.media_location", "主图URL")
        c_price = require_col(api, "purchasable_offer#1.our_price", "售价(ALL)")
    except KeyError as e:
        raise FilledTemplateError([str(e)])

    # GPSR 两列：按站点决定是否强制存在
    c_dsa = find_col_hint(api, labels, "dsa_responsible_party_address")
    c_maker = find_col_hint(api, labels, "gpsr_manufacturer_email_address")
    if c_maker is None:
        for hint in MAKER_EMAIL_LABEL_HINTS:
            c_maker = find_col_hint(api, labels, None, hint)
            if c_maker is not None:
                break
    if gpsr_req:
        if c_dsa is None:
            raise FilledTemplateError([f"找不到 GPSR 责任人邮箱列 dsa_responsible_party_address（site={site_code} 强制要求 GPSR）"])
        if c_maker is None:
            raise FilledTemplateError(["找不到 GPSR 第二邮箱列（gpsr_manufacturer_email_address / "
                                       "E-Mail-Adresse oder elektronische Adresse des Herstellers）"])

    # 价格列：检查原始 API 与 label，同名 API 必须取第一个（ALL），绝不能落到 B2B 列
    raw_price_api = norm_text(rows[api_row][c_price - 1]) if c_price - 1 < len(rows[api_row]) else ""
    raw_price_lbl = norm_text(rows[label_row][c_price - 1]) if c_price - 1 < len(rows[label_row]) else ""
    if "b2b" in raw_price_api.lower() or "b2b" in raw_price_lbl.lower() or "business" in raw_price_lbl.lower():
        errors.append("价格列定位到 B2B 列: %s | %s" % (raw_price_lbl, raw_price_api))

    # 划线价列（可选存在，存在时校验 list_price >= our_price）
    c_list_price = next(
        (c for a, c in api.items() if a.startswith("list_price") and ".currency" not in a),
        None,
    )

    # 1) 一次性按列取值缓存
    last = len(rows)

    def vals(c):
        return {r: norm_text(rows[r][c - 1]) if c - 1 < len(rows[r]) else ""
                for r in range(first_row, last)}

    v_sku, v_lvl, v_par = vals(c_sku), vals(c_lvl), vals(c_par)
    v_name, v_img, v_price = vals(c_name), vals(c_img), vals(c_price)
    v_dsa = vals(c_dsa) if c_dsa is not None else {}
    v_maker = vals(c_maker) if c_maker is not None else {}
    v_list_price = vals(c_list_price) if c_list_price else {}
    data_rows = [
        r for r in range(first_row, last)
        if any(x not in (None, "") and str(x).strip() != "" for x in rows[r])
    ]
    parents = [r for r in data_rows if v_lvl.get(r) in parent_vals]
    kids = [r for r in data_rows if v_lvl.get(r) in child_vals]
    singles = [r for r in data_rows if not v_lvl.get(r) and not v_par.get(r)]

    # 2) SKU 非空唯一、父子层级合法（允许独立单品行：parentage_level 与 parent_sku 皆为空）
    seen = Counter(v for v in v_sku.values() if v)
    for r in data_rows:
        s = v_sku.get(r, "")
        if not s:
            errors.append("R%d SKU 为空" % (r + 1))
        elif seen[s] > 1:
            errors.append("R%d SKU 重复: %s（%d 行）" % (r + 1, s, seen[s]))
        lv_val = v_lvl.get(r, "")
        if lv_val and lv_val not in parent_vals and lv_val not in child_vals:
            errors.append("R%d parentage_level 非法: %r" % (r + 1, lv_val))
        elif lv_val == "" and v_par.get(r, ""):
            errors.append("R%d parentage_level 为空但存在父SKU: %r" % (r + 1, v_par.get(r, "")))

    # 3) 父子关系完整
    pset = {v_sku[r] for r in parents if v_sku.get(r)}
    kid_of = Counter()
    for r in kids:
        p = v_par.get(r, "")
        if not p or p not in pset:
            errors.append("R%d 子体父SKU 断裂: %r" % (r + 1, p))
        kid_of[p] += 1
    for r in parents:
        if kid_of.get(v_sku.get(r, ""), 0) == 0:
            errors.append("R%d 父体无子体: %s" % (r + 1, v_sku.get(r, "")))

    # 4) 必填基础字段 + 价格/双邮箱覆盖率 + 划线价 >= 售价 + 主图 URL 合法性
    # 非 DE 站点：Parent 行空 our_price / list_price 降级为 WARN（仅 Child 与单品行强校验）
    parent_set = set(parents)
    MUST = [("标题", v_name), ("主图URL", v_img)]
    if gpsr_req:
        MUST.extend([("GPSR责任人邮箱", v_dsa), ("GPSR第二邮箱", v_maker)])
    dsa_valid_cnt = 0
    maker_valid_cnt = 0
    for r in data_rows:
        tag = v_sku.get(r, "R%d" % (r + 1))
        for name, vv in MUST:
            if not vv.get(r):
                errors.append("R%d [%s] 必填缺失: %s" % (r + 1, tag, name))
        if not v_price.get(r):
            if site_code != "DE" and r in parent_set:
                warnings.append("R%d [%s] 父体行售价为空（%s 站骨架行豁免）" % (r + 1, tag, site_code))
            else:
                errors.append("R%d [%s] 必填缺失: 售价" % (r + 1, tag))
        # 主图 URL 严格合法性检查
        im = v_img.get(r, "")
        if im and not is_valid_http_url(im):
            errors.append("R%d [%s] 主图URL非法: %r" % (r + 1, tag, im[:80]))
        # 双邮箱格式与覆盖率统计（非 EU 站点仅在已填时校验格式）
        if c_dsa is not None:
            em_dsa = v_dsa.get(r, "")
            if em_dsa:
                if is_valid_electronic_address(em_dsa):
                    dsa_valid_cnt += 1
                else:
                    errors.append("R%d [%s] GPSR责任人邮箱格式非法: %r" % (r + 1, tag, em_dsa))
        if c_maker is not None:
            em_maker = v_maker.get(r, "")
            if em_maker:
                if is_valid_electronic_address(em_maker):
                    maker_valid_cnt += 1
                else:
                    errors.append("R%d [%s] GPSR第二邮箱格式非法: %r" % (r + 1, tag, em_maker))
        # 划线价 list_price < our_price
        if c_list_price:
            lp = _to_float(v_list_price.get(r, ""), site=site_code)
            op = _to_float(v_price.get(r, ""), site=site_code)
            if lp is not None and op is not None and lp < op - 1e-6:
                errors.append("R%d [%s] 划线价倒挂(list_price < our_price): %.2f < %.2f"
                              % (r + 1, tag, lp, op))

    # 5) 父体尺码组整段留空（防 99022，覆盖全部服装类 *_size#1.* 前缀）
    size_cols = [(c, a) for a, c in api.items() if SIZE_GROUP_RE.match(a)]
    for r in parents:
        for c, a in size_cols:
            v = norm_text(rows[r][c - 1]) if c - 1 < len(rows[r]) else ""
            if v:
                errors.append("R%d 父体尺码组半填(99022): %s = %r" % (r + 1, a, v))
                break

    # 6) 尺码区间冲突(90193)、级联下拉冲突(R02b)、variation_theme 一致性与同父变体键唯一(VAR_DUP)
    c_color = find_col_hint(api, labels, "color#1.value")
    c_sizes = [c for a, c in api.items() if a.endswith("#1.size")]
    c_size_tos = [c for a, c in api.items() if a.endswith("#1.size_to")]
    c_size = c_sizes[0] if c_sizes else None
    c_size_to = c_size_tos[0] if c_size_tos else None
    size_pairs = []
    for a, c in api.items():
        if a.endswith("#1.size"):
            pref = a[:-len("#1.size")]
            size_pairs.append((c, api.get(pref + "#1.size_to")))
    c_age = find_col_hint(api, labels, "age_range_description")
    c_theme = find_col_hint(api, labels, "variation_theme#1.name") or find_col_hint(api, labels, "variation_theme")
    v_color = vals(c_color) if c_color else {}
    v_by_col = {c: vals(c) for c in set(c_sizes) | set(c_size_tos)}
    v_size = {r: next((v_by_col[c].get(r, "") for c in c_sizes if v_by_col[c].get(r, "")), "")
              for r in data_rows} if c_sizes else {}
    v_size_to = {r: next((v_by_col[c].get(r, "") for c in c_size_tos if v_by_col[c].get(r, "")), "")
                 for r in data_rows} if c_size_tos else {}
    v_age = vals(c_age) if c_age else {}
    v_theme = vals(c_theme) if c_theme else {}

    for r in kids:
        tag = v_sku.get(r, "R%d" % (r + 1))
        sv = v_size.get(r, "")
        tv = v_size_to.get(r, "")
        av = v_age.get(r, "")
        for c_s, c_t in size_pairs:
            if c_t is not None:
                psv = v_by_col[c_s].get(r, "")
                ptv = v_by_col[c_t].get(r, "")
                if psv and ptv and psv == ptv:
                    errors.append("R%d [%s] 尺码区间冲突(90193): size 与 size_to 同值 %r" % (r + 1, tag, psv))
                    break
        if c_age:
            size_joined = f"{sv} {tv}".strip()
            av_low = av.strip().lower()
            if _MONTH_SIZE_RE.search(size_joined) and av_low in _OLDER_AGE_TOKENS:
                errors.append("R%d [%s] 级联下拉冲突(R02b): 月龄尺码(%s)配年龄组 %r" % (r + 1, tag, sv or tv, av))
            elif _YEAR_SIZE_RE.search(size_joined) and av_low in _BABY_AGE_TOKENS:
                warnings.append("R%d [%s] 级联提示(R02b): 岁码(%s)配 %s 年龄组" % (r + 1, tag, sv or tv, av))

    # 按父体聚合校验 variation_theme 与真实差异维度
    parent_row_by_sku = {v_sku[r]: r for r in parents if v_sku.get(r)}
    kids_by_par = defaultdict(list)
    for r in kids:
        kids_by_par[v_par.get(r, "")].append(r)

    if c_color or c_size or c_theme:
        for psku, krows in kids_by_par.items():
            if not psku:
                continue
            prow = parent_row_by_sku.get(psku)
            ptheme = v_theme.get(prow, "") if (c_theme and prow is not None) else ""
            if c_theme and not ptheme and len(krows) >= 2:
                errors.append("VAR_THEME_EMPTY 父体 %s 有 %d 个子体但 variation_theme 为空" % (psku, len(krows)))
            if c_theme:
                for r in krows:
                    ctheme = v_theme.get(r, "")
                    if ptheme and ctheme and ctheme != ptheme:
                        errors.append("R%d [%s] VAR_THEME_MISMATCH 子体主题 %r != 父体 %r"
                                      % (r + 1, v_sku.get(r, ""), ctheme, ptheme))
            eff_theme = ptheme or (v_theme.get(krows[0], "") if c_theme else "")
            if eff_theme:
                need_size, need_color = _theme_flags(eff_theme, site_prof=site_prof)
            else:
                need_size, need_color = bool(c_size), bool(c_color)

            if need_size and not c_size:
                errors.append("VAR_THEME_CONFLICT 父体 %s 主题 %r 含尺码维度但模板缺少尺码列" % (psku, eff_theme))
            if need_color and not c_color:
                errors.append("VAR_THEME_CONFLICT 父体 %s 主题 %r 含颜色维度但模板缺少颜色列" % (psku, eff_theme))

            keys = defaultdict(list)
            uniq_sizes, uniq_colors = set(), set()
            for r in krows:
                sv = v_size.get(r, "") if c_size else ""
                cv = v_color.get(r, "") if c_color else ""
                if need_size and c_size and not sv:
                    errors.append("R%d 子体尺码为空（主题 %r）" % (r + 1, eff_theme))
                if need_color and c_color and not cv:
                    errors.append("R%d 子体颜色为空（主题 %r）" % (r + 1, eff_theme))
                if sv:
                    uniq_sizes.add(sv)
                if cv:
                    uniq_colors.add(cv)
                key = (sv if need_size else "", cv if need_color else "")
                if key[0] or key[1]:
                    keys[key].append(r)

            # 单维主题但子体实际在未声明维度上发生分化 → BLOCKER
            if eff_theme and need_size and not need_color and len(uniq_colors) >= 2:
                errors.append("VAR_THEME_CONFLICT 父体 %s 主题仅为 %r 但子体存在 %d 种不同颜色"
                              % (psku, eff_theme, len(uniq_colors)))
            if eff_theme and need_color and not need_size and len(uniq_sizes) >= 2:
                errors.append("VAR_THEME_CONFLICT 父体 %s 主题仅为 %r 但子体存在 %d 种不同尺码"
                              % (psku, eff_theme, len(uniq_sizes)))
            # 双维主题但子体仅在单一维度上变化（真实批次偶发单色多码，降级为 WARN）
            if eff_theme and need_size and need_color and len(krows) >= 2:
                if len(uniq_colors) == 1 and len(uniq_sizes) >= 2:
                    warnings.append("VAR_THEME_OVERDECLARED 父体 %s 主题 %r 但 %d 个子体仅 1 种颜色"
                                    % (psku, eff_theme, len(krows)))
                elif len(uniq_sizes) == 1 and len(uniq_colors) >= 2:
                    warnings.append("VAR_THEME_OVERDECLARED 父体 %s 主题 %r 但 %d 个子体仅 1 种尺码"
                                    % (psku, eff_theme, len(krows)))

            for k, rs in keys.items():
                if len(rs) > 1:
                    dim_val = tuple(x for x in k if x)
                    errors.append("VAR_DUP 同父 %s 下变体键重复 %s × %d 行（首见 R%d）"
                                  % (psku, dim_val, len(rs), rs[0] + 1))

    # 7) 枚举合法（排除价格/数量/关键词/URL 等自由值列）
    enum = {}
    for gr in gv_rows:
        if len(gr) > 1 and gr[1] and "[" in str(gr[1]):
            key = norm_text(str(gr[1]).split(" - [")[0])
            s = {norm_text(x) for x in gr[2:] if x is not None}
            if s:
                enum.setdefault(key, set()).update(s)
    SKIP_ENUM = (
        "Preis", "Mengen", "Suchbegriffe", "URL", "E-Mail", "Email", "Kategorie", "Beschreibung",
        "Price", "Quantity", "Keyword", "Search", "Browse", "Node", "Description",
        "Prix", "Quantité", "Prezzo", "Precio", "価格", "数量", "キーワード", "説明",
    )
    for c, lab in labels.items():
        ev = enum.get(lab)
        if not ev or any(k.lower() in lab.lower() for k in SKIP_ENUM):
            continue
        for r in data_rows:
            v = norm_text(rows[r][c - 1]) if c - 1 < len(rows[r]) else ""
            if v and v not in ev:
                errors.append("R%d 枚举外值「%s」= %r" % (r + 1, lab, v))

    if errors:
        raise FilledTemplateError(errors)

    n_rows = len(data_rows)
    if c_dsa is None and not gpsr_req:
        dsa_cov = "N/A(非EU)"
    else:
        dsa_cov = f"{dsa_valid_cnt}/{n_rows} ({(100.0 * dsa_valid_cnt / n_rows) if n_rows else 100.0:.1f}%)"
    if c_maker is None and not gpsr_req:
        maker_cov = "N/A(非EU)"
    else:
        maker_cov = f"{maker_valid_cnt}/{n_rows} ({(100.0 * maker_valid_cnt / n_rows) if n_rows else 100.0:.1f}%)"
    out = {
        "file": path.name,
        "site": site_code,
        "template_sheet": tpl_sheet,
        "rows": n_rows,
        "parents": len(parents),
        "children": len(kids),
        "singles": len(singles),
        "price_col": c_price,
        "maker_mail_col": c_maker,
        "dsa_mail_col": c_dsa,
        "gpsr_required": gpsr_req,
        "gpsr_dsa_coverage": dsa_cov,
        "gpsr_maker_coverage": maker_cov,
        "warnings": warnings,
    }
    if include_skus:
        out["skus"] = sorted({v_sku[r] for r in data_rows if v_sku.get(r)})
    return out


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            try:
                _s.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    import argparse, json
    ap = argparse.ArgumentParser(description="填表器写后静态断言（支持多站点）")
    ap.add_argument("files", nargs="+", help="模板 .xlsm 文件")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    a = ap.parse_args()
    bad = 0
    for p in a.files:
        try:
            print("[OK]", json.dumps(assert_filled(p, site=a.site or None), ensure_ascii=False))
        except FilledTemplateError as e:
            bad += 1
            print("[FAIL]", p, "\n ", e)
    sys.exit(1 if bad else 0)
