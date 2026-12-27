#!/usr/bin/env python3
"""上架模板「上传前本地预检」：不用等亚马逊回传 summary，填完模板当场扫一遍。

与 fix_flatfile_errors.py 的分工：
  precheck_flatfile.py  上传前 → 只读扫描 → 提前拦住「必然报错」的结构问题（exit 1）
  fix_flatfile_errors.py 上传后 → 读 processing-summary → 按后端真实报错修表

覆盖的错误码与盲区规则（本地可判）：
  99022 父体尺码组半填（覆盖全部 *_size#1.* 前缀）
  90193 size == size_to
  R02b  级联下拉冲突（月龄 Monate 配 Kind/Erwachsener → BLOCKER；岁码配 Baby → WARN）
  R14   GPSR 双邮箱覆盖率与格式校验
  R15   划线价倒挂（list_price < our_price）
  SKU 空/重复、父子断裂、variation_theme 与实际差异维度一致性、VAR_DUP、
  枚举外值、节点 0/>3、必填缺值、主图 URL 合法性与非空

与 amazon-flatfile-error-fix/scripts/precheck_flatfile.py 保持字节级一致。

用法：
  python precheck_flatfile.py --tpl 模板.xlsm                 # 只出报告
  python precheck_flatfile.py --tpl 模板.xlsm --fail-on-blocker  # BLOCKER>0 时 exit 1
"""
import argparse
import os
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from urllib.parse import urlparse

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("需要 openpyxl")

# 安全加载多站点配置层（兼容 flash/scripts/vendor 与独立 skill 副本两种位置）
_SITE_PROFILE_MOD = None
_HERE_DIR = Path(__file__).resolve().parent
for _cand_lib in (
    _HERE_DIR.parent / "lib",
    _HERE_DIR.parents[1] / "amazon-de-pipeline-flash" / "scripts" / "lib",
):
    if (_cand_lib / "site_profile.py").is_file():
        _cand_parent = str(_cand_lib.parent)
        if _cand_parent not in sys.path:
            sys.path.insert(0, _cand_parent)
        try:
            from lib import site_profile as _SITE_PROFILE_MOD  # noqa: E402
            break
        except Exception:
            _SITE_PROFILE_MOD = None
if _SITE_PROFILE_MOD is None:
    print(
        "[WARN] 未找到 lib/site_profile.py，独立模式默认退回内置站点配置（默认 DE，不读取 口径.yaml）。",
        file=sys.stderr,
    )

_FALLBACK_TPL_SHEETS = (
    "Vorlage", "Template", "Modèle", "Modele", "Modello", "Plantilla", "テンプレート",
)
_FALLBACK_VALID_SHEETS = (
    "Gültige Werte", "Gueltige Werte", "Valid Values",
    "Valeurs valides", "Valori validi", "Valores válidos", "Valores validos", "有効な値",
)
_FALLBACK_EU_GPSR = {"DE", "FR", "IT", "ES"}
_FALLBACK_CURRENCY_TOKS = (
    "US$", "CA$", "AU$", "C$", "A$", "EUR", "USD", "GBP", "JPY", "CAD", "AUD", "€", "$", "£", "¥", "￥", "円",
)

PARENT_VALUES = {"Eltern", "Parent", "parent", "Genitore", "genitore", "Principal", "principal", "親"}
CHILD_VALUES = {"Kind", "Child", "child", "Enfant", "enfant", "Figlio", "figlio", "Secundario", "secundario", "子"}
THEME_SIZE_TOKENS = ("GRÖSSE", "GROESSE", "GRÖßE", "SIZE", "TAILLE", "TAGLIA", "TALLA", "サイズ")
THEME_COLOR_TOKENS = ("FARBE", "COLOR", "COLOUR", "COULEUR", "COLORE", "カラー", "色")
MAKER_EMAIL_LABEL_HINTS = (
    "e-mail-adresse oder elektronische adresse des herstellers",
    "manufacturer email", "electronic address of the manufacturer",
    "adresse électronique du fabricant", "indirizzo e-mail o elettronico del produttore",
    "correo electrónico del fabricante",
)
CHECK_ENUM_LABELS = (
    # DE
    "Abstammungsgrad", "Größenklassifizierung", "Bekleidungsgröße",
    "Größentyp", "Größensystem des Artikels", "Farbzuordnung",
    "Variationsthemabezeichnung", "Artikelzustand", "Art der Produkt-ID",
    "Altersgruppe (Beschreibung)", "Altersbereich", "Zielgeschlecht", "Abteilungsname",
    # EN (US / UK / CA / AU)
    "Parentage Level", "Parentage", "Apparel Size Class", "Apparel Size",
    "Apparel Size Body Type", "Apparel Size System", "Size System", "Size Class",
    "Color Map", "Colour Map", "Variation Theme", "Variation Theme Name",
    "Condition Type", "Item Condition", "Product ID Type", "External Product ID Type",
    "Age Range Description", "Target Gender", "Department Name", "Relationship Type",
    # FR
    "Niveau de parenté", "Type de condition", "État de l'article",
    "Thème de variation", "Nom du thème de variation", "Type d'ID produit",
    "Catégorie de taille", "Système de taille", "Correspondance couleur",
    "Couleur standardisée", "Tranche d'âge", "Genre cible", "Département",
    # IT
    "Livello di parentela", "Tipo di condizione", "Condizione articolo",
    "Tema della variazione", "Nome tema variazione", "Tipo di ID prodotto",
    "Classe di taglia", "Sistema taglie", "Mappa colore", "Colore standardizzato",
    "Fascia d'età", "Genere di destinazione", "Reparto",
    # ES
    "Nivel de jerarquía", "Nivel de parentesco", "Estado del artículo",
    "Tipo de condición", "Tema de variación", "Nombre del tema de variación",
    "Tipo de ID de producto", "Clase de talla", "Sistema de tallas",
    "Mapa de color", "Color estandarizado", "Rango de edad", "Género objetivo", "Departamento",
    # JP
    "親子レベル", "バリエーションテーマ", "バリエーションテーマ名",
    "コンディション", "商品のコンディション", "商品IDタイプ",
    "サイズクラス", "サイズシステム", "カラーマップ", "対象年齢", "対象性別", "部門",
)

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


def _get_site_code(explicit=None):
    if _SITE_PROFILE_MOD is not None:
        return _SITE_PROFILE_MOD.get_site_code(explicit=explicit or None)
    raw = (explicit or "DE").strip().upper()
    return "UK" if raw == "GB" else raw


def _get_site_profile(site_code):
    if _SITE_PROFILE_MOD is not None:
        return _SITE_PROFILE_MOD.load_site_profile(site=site_code)
    return {
        "code": site_code,
        "gpsr_required": site_code in _FALLBACK_EU_GPSR,
        "currency_symbols": list(_FALLBACK_CURRENCY_TOKS),
        "parentage": {"parent": list(PARENT_VALUES), "child": list(CHILD_VALUES)},
        "variation_theme_tokens": {"size": list(THEME_SIZE_TOKENS), "color": list(THEME_COLOR_TOKENS)},
    }


def _is_gpsr_req(site_code):
    if _SITE_PROFILE_MOD is not None:
        return bool(_SITE_PROFILE_MOD.is_gpsr_required(site=site_code))
    return site_code in _FALLBACK_EU_GPSR


def _resolve_sheet(sheetnames, kind, site_code):
    if _SITE_PROFILE_MOD is not None:
        return _SITE_PROFILE_MOD.resolve_sheet_name(sheetnames, kind, site=site_code)
    cands = _FALLBACK_TPL_SHEETS if kind == "template" else _FALLBACK_VALID_SHEETS
    for c in cands:
        if c in sheetnames:
            return c
    low = {str(n).strip().lower(): n for n in sheetnames}
    for c in cands:
        hit = low.get(c.strip().lower())
        if hit:
            return hit
    for n in sheetnames:
        nl = str(n).strip().lower()
        if any(c.lower() in nl for c in cands):
            return n
    return None

HDR = PatternFill("solid", fgColor="1F4E79")
HDRF = Font(bold=True, color="FFFFFF")
FILL = {"BLOCKER": PatternFill("solid", fgColor="FFC7CE"),
        "WARN": PatternFill("solid", fgColor="FFEB9C"),
        "INFO": PatternFill("solid", fgColor="DDEBF7")}

SIZE_GROUP_PREFIXES = (
    "bottoms_size#1.", "apparel_size#1.", "shirt_size#1.", "skirt_size#1.",
    "dress_size#1.", "headwear_size#1.", "footwear_size#1.", "outerwear_size#1.",
    "pants_size#1.", "sock_size#1.",
)
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def norm(s):
    return re.sub(r"\s+", " ", ("" if s is None else str(s)).replace("\xa0", " ")).strip()


def strip_api(a):
    """bottoms_size[marketplace_id=X]#1.size → bottoms_size#1.size（261210DE 踩坑）"""
    return re.sub(r"\[[^\]]*\]", "", "" if a is None else str(a)).strip()


def to_float(v, site_code=None):
    """稳健解析多币种数值（兼容 23.98 / '23,98' / '¥2,000' / '$1,200' / '1.299' 等千分位格式）。"""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).replace("\xa0", " ").strip()
    tokens = list(_FALLBACK_CURRENCY_TOKS)
    if _SITE_PROFILE_MOD is not None and site_code:
        try:
            tokens.extend(_SITE_PROFILE_MOD.get_currency_strip_tokens(site=site_code))
        except Exception:
            pass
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
    sc = (str(site_code or "")).strip().upper()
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
    return host == "localhost" or "." in host or ":" in host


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
    return (
        any(tok in tu for tok in sz_tokens),
        any(tok in tu for tok in co_tokens),
    )


class Tpl:
    def __init__(self, path, sheet=None, site_code="DE"):
        wb = load_workbook(path, read_only=True, data_only=True)
        tpl_sheet = sheet if (sheet and sheet in wb.sheetnames) else _resolve_sheet(wb.sheetnames, "template", site_code)
        if not tpl_sheet:
            wb.close()
            sys.exit(f"模板里找不到主工作表（site={site_code}，实际表名={wb.sheetnames}）")
        self.sheet_name = tpl_sheet
        ws = wb[tpl_sheet]
        self.rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row,
                                      max_col=ws.max_column, values_only=True))
        self._gv_rows = []
        gname = _resolve_sheet(wb.sheetnames, "valid_values", site_code)
        if gname:
            g = wb[gname]
            self._gv_rows = list(g.iter_rows(min_row=1, max_row=g.max_row,
                                             max_col=g.max_column, values_only=True))
        wb.close()

        self.label_row = next((i for i, r in enumerate(self.rows[:15])
                               if r and norm(r[0]) in ("SKU", "Seller SKU", "Contribution SKU", "sku")), None)
        if self.label_row is None:
            self.label_row = next((i for i, r in enumerate(self.rows[:15])
                                   if r and any("contribution_sku" in str(x or "") for x in r)), None)
            if self.label_row is not None:
                self.api_row = self.label_row
                self.label_row = max(0, self.api_row - 1)
            else:
                sys.exit("模板里找不到表头行（A 列 = SKU 或含 contribution_sku）")
        else:
            self.api_row = self.label_row + 1
        self.first = self.api_row + 2          # 第 6 行是示例行
        self.n = self.label_row                   # 0-based 用
        self.label = [norm(x) for x in self.rows[self.label_row]]
        self.api = [strip_api(x) for x in self.rows[self.api_row]]
        self.last = len(self.rows)

        # 枚举表：字段中文/德文名 → 合法值集合
        self.enum = {}
        for r in getattr(self, "_gv_rows", []):
            if len(r) > 1 and r[1] and "[" in str(r[1]):
                key = norm(str(r[1]).split(" - [")[0])
                vals = {norm(x) for x in r[2:] if x is not None}
                if vals:
                    self.enum.setdefault(key, set()).update(vals)
        # 列值缓存：避免 O(rows*cols*rows) 全表重扫
        self._vals_cache = {}
        self._nonempty_cache = {}

    # ---------- 列定位：一律按 API 名（不按列字母） ----------
    def col(self, suffix=None, startswith=None, exact=None, exclude_sub=None):
        for i, a in enumerate(self.api):
            if exclude_sub and any(ex.lower() in a.lower() for ex in exclude_sub):
                continue
            if exact and a == exact:
                return i
            if startswith and a.startswith(startswith):
                return i
            if suffix and a.endswith(suffix):
                return i
        return None

    def col_by_label(self, label_sub):
        low = label_sub.lower()
        for i, lab in enumerate(self.label):
            if low in lab.lower():
                return i
        return None

    def first_col(self, *specs):
        for kw in specs:
            c = self.col(**kw)
            if c is not None:
                return c
        return None

    def cols(self, startswith):
        return [i for i, a in enumerate(self.api) if a.startswith(startswith)]

    def vals(self, i):
        """列号 -> {行号: 规范化值}，同列只算一次（返回只读缓存，请勿修改）。"""
        if i is None:
            return {}
        if i not in self._vals_cache:
            self._vals_cache[i] = {
                r: (norm(self.rows[r][i]) if i < len(self.rows[r]) else "")
                for r in range(self.first, self.last)
            }
        return self._vals_cache[i]

    def nonempty(self, i):
        if i is None:
            return {}
        if i not in self._nonempty_cache:
            self._nonempty_cache[i] = {r: v for r, v in self.vals(i).items() if v}
        return self._nonempty_cache[i]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tpl", required=True)
    ap.add_argument("--report", default=None)
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--fail-on-blocker", action="store_true")
    a = ap.parse_args()
    args = a          # 后面有 for ... in enumerate(...) 会遮蔽 a

    site_code = _get_site_code(explicit=a.site or None)
    site_prof = _get_site_profile(site_code)
    gpsr_req = _is_gpsr_req(site_code)
    parent_vals = set(PARENT_VALUES) | set(site_prof.get("parentage", {}).get("parent", ()))
    child_vals = set(CHILD_VALUES) | set(site_prof.get("parentage", {}).get("child", ()))

    t = Tpl(a.tpl, site_code=site_code)
    report = args.report or os.path.splitext(a.tpl)[0] + "_预检报告.xlsx"

    ISSUES = []          # (级别, 代码, 规则, 行, SKU, 现值, 建议)

    def add(lv, code, rule, row=None, sku="", cur="", fix=""):
        ISSUES.append((lv, code, rule, row, sku, cur, fix))

    # ---------- 基础列 ----------
    c_sku = t.col(exact="contribution_sku#1.value")
    c_lvl = t.col(startswith="parentage_level")
    c_par = t.col(startswith="child_parent_sku_relationship")
    c_name = t.col(startswith="item_name")
    c_brand = t.col(startswith="brand")
    c_pidtype = t.col(exact="amzn1.volt.ca.product_id_type")
    c_pid = t.col(exact="amzn1.volt.ca.product_id_value")
    c_img = t.col(startswith="main_product_image_locator")
    c_cond = t.col(startswith="condition_type")
    c_channel = t.col(startswith="fulfillment_availability#1.fulfillment_channel_code")
    c_qty = t.col(startswith="fulfillment_availability#1.quantity")
    # 价格列优先命中 our_price（排除 B2B 与 currency）
    c_price = t.first_col(
        {"startswith": "purchasable_offer#1.our_price", "exclude_sub": ("currency",)},
        {"startswith": "purchasable_offer", "exclude_sub": ("currency", "audience")},
    )
    c_list_price = t.first_col(
        {"startswith": "list_price#1.value_with_tax"},
        {"startswith": "list_price", "exclude_sub": ("currency",)},
    )
    c_sizes = [i for i, a in enumerate(t.api) if a.endswith("#1.size")]
    c_tos = [i for i, a in enumerate(t.api) if a.endswith("#1.size_to")]
    api_to_col = {}
    for i, a in enumerate(t.api):
        if a and a not in api_to_col:
            api_to_col[a] = i
    size_pairs = []
    for i, a in enumerate(t.api):
        if a.endswith("#1.size"):
            pref = a[:-len("#1.size")]
            size_pairs.append((i, api_to_col.get(pref + "#1.size_to")))
    c_size = c_sizes[0] if c_sizes else None
    c_to = c_tos[0] if c_tos else None
    c_age = t.col(startswith="age_range_description")
    c_color = t.col(suffix="color#1.value")            # Farbe（具体颜色，变体键用这个）
    nodes = t.cols("recommended_browse_nodes")
    c_theme = t.col(exact="variation_theme#1.name") or t.col(startswith="variation_theme")
    c_dsa = t.col(startswith="dsa_responsible_party_address")
    c_maker = t.first_col(
        {"suffix": "gpsr_manufacturer_email_address"},
        {"startswith": "gpsr_manufacturer_reference"},
    )
    if c_maker is None:
        for hint in MAKER_EMAIL_LABEL_HINTS:
            c_maker = t.col_by_label(hint)
            if c_maker is not None:
                break

    # 跳过尾部全空行；保留有任意业务数据的行（避免漏报 SKU_EMPTY）
    data_rows = [
        r for r in range(t.first, t.last)
        if any(x not in (None, "") and str(x).strip() != "" for x in t.rows[r])
    ]
    data_set = set(data_rows)

    sku = {r: v for r, v in t.vals(c_sku).items() if r in data_set}
    lvl = {r: v for r, v in t.vals(c_lvl).items() if r in data_set}
    parents = [r for r in data_rows if lvl.get(r) in parent_vals]
    parent_set = set(parents)
    kids = [r for r in data_rows if lvl.get(r) in child_vals]
    pset = {sku[r] for r in parents if sku.get(r)}

    # ---------- 规则 ----------
    # R01 99022 父体尺码组半填（覆盖全部 *_size#1.* 尺码组前缀）
    grp = [i for i, x in enumerate(t.api) if x.startswith(SIZE_GROUP_PREFIXES)]
    for c in grp:
        filled = {r: v for r, v in t.nonempty(c).items() if r in parent_set}
        for r, v in filled.items():
            add("BLOCKER", "99022", "父体行尺码组半填（父体是骨架行，组内属性必须整段留空）",
                r + 1, sku.get(r, ""), f"{t.label[c]} = {v}",
                "清空父体行整组尺码字段；height_type=Regular 只写子体行，红框不要见红就填")

    # R02 90193 size == size_to（按同前缀成对检查全部 *_size#1.size / *_size#1.size_to 列）
    size_vals_by_col = {c: t.vals(c) for c in set(c_sizes) | set(c_tos)}
    vs_all = {
        r: next((size_vals_by_col[c].get(r, "") for c in c_sizes if size_vals_by_col[c].get(r, "")), "")
        for r in data_rows
    } if c_sizes else {}
    vt_all = {
        r: next((size_vals_by_col[c].get(r, "") for c in c_tos if size_vals_by_col[c].get(r, "")), "")
        for r in data_rows
    } if c_tos else {}
    for r in kids:
        for c_s, c_t in size_pairs:
            if c_t is not None:
                psv = size_vals_by_col[c_s].get(r, "")
                ptv = size_vals_by_col[c_t].get(r, "")
                if psv and ptv and psv == ptv:
                    add("BLOCKER", "90193", "尺码区间冲突：size 与 size_to 同值",
                        r + 1, sku.get(r, ""), f"{psv}", "清空 size_to（单尺码商品区间上限留空）")
                    break

    # R02b CASCADE_AGE_SIZE 月龄尺码与年龄组级联下拉冲突（多语种 DE/EN/FR/IT/ES/JP）
    if c_size is not None and c_age is not None:
        va = t.vals(c_age)
        for r in kids:
            sv = vs_all.get(r) or ""
            tv = vt_all.get(r) or ""
            av = va.get(r) or ""
            av_low = av.strip().lower()
            size_joined = f"{sv} {tv}".strip()
            has_month = bool(_MONTH_SIZE_RE.search(size_joined))
            has_year = bool(_YEAR_SIZE_RE.search(size_joined))
            if has_month and av_low in _OLDER_AGE_TOKENS:
                add("BLOCKER", "R02b", "级联下拉冲突：月龄尺码配大龄/成人年龄组会导致下拉空白",
                    r + 1, sku.get(r, ""), f"{sv or tv} / {av}", "将月龄子体行 age_range_description 改为婴儿/幼儿值（如 Kleinkind / Baby / Toddler / Infant）")
            elif has_year and av_low in _BABY_AGE_TOKENS:
                add("WARN", "R02b", "级联提示：岁码配 Baby 年龄组可能下拉冲突",
                    r + 1, sku.get(r, ""), f"{sv or tv} / {av}", "核对是否应改为儿童/幼儿值（如 Kind / Kids / Toddler）")

    # R03/R04 SKU 空 / 重复
    seen = Counter(v for v in sku.values() if v)
    for r in data_rows:
        v = sku.get(r, "")
        if not v:
            add("BLOCKER", "SKU_EMPTY", "SKU 为空", r + 1, "", "", "补 SKU 或删行")
        elif seen[v] > 1:
            add("BLOCKER", "SKU_DUP", f"SKU 重复（{seen[v]} 行）", r + 1, v, v, "全表 SKU 必须唯一")

    # R05 parentage_level 非法
    for r in data_rows:
        v = lvl.get(r, "")
        if v and v not in parent_vals and v not in child_vals:
            add("BLOCKER", "LEVEL_BAD", "parentage_level 非法（须为当前站点父/子字面值，如 Eltern/Kind 或 Parent/Child）",
                r + 1, sku.get(r, ""), v, "改回对应站点的父/子值")

    # R06 父子断裂
    cpar = t.vals(c_par) if c_par is not None else {}
    for r in kids:
        p = cpar.get(r, "")
        if not p:
            add("BLOCKER", "PAR_EMPTY", "子体行缺父 SKU", r + 1, sku.get(r, ""), "", "填父 SKU（同款父体）")
        elif p not in pset:
            add("BLOCKER", "PAR_MISS", "子体指向的父 SKU 不在本表 Eltern 行里", r + 1, sku.get(r, ""), p,
                "补父体行或改父 SKU")
    kid_of = Counter(cpar.get(r, "") for r in kids)
    for r in parents:
        if kid_of.get(sku.get(r, ""), 0) == 0:
            add("BLOCKER", "NO_CHILD", "父体下没有任何子体，变体挂不上", r + 1, sku.get(r, ""), "", "补子体或删父体行")

    # R07/R08 variation_theme 一致性 / 变体值缺失 / 同父变体键重复
    vc = t.vals(c_color) if c_color is not None else {}
    vs = vs_all
    vth = t.vals(c_theme) if c_theme is not None else {}
    parent_row_by_sku = {sku[r]: r for r in parents if sku.get(r)}
    kids_by_par = defaultdict(list)
    for r in kids:
        kids_by_par[cpar.get(r, "")].append(r)

    for psku, krows in kids_by_par.items():
        if not psku:
            continue
        prow = parent_row_by_sku.get(psku)
        ptheme = vth.get(prow, "") if (c_theme is not None and prow is not None) else ""
        if c_theme is not None and not ptheme and len(krows) >= 2:
            add("BLOCKER", "VAR_THEME_EMPTY", "父体下有多个子体但 variation_theme 为空",
                (prow + 1) if prow is not None else None, psku, "", "填写实际差异维度，如 GRÖSSE/FARBE")
        if c_theme is not None:
            for r in krows:
                ctheme = vth.get(r, "")
                if ptheme and ctheme and ctheme != ptheme:
                    add("BLOCKER", "VAR_THEME_MISMATCH", "子体 variation_theme 与父体不一致",
                        r + 1, sku.get(r, ""), f"子={ctheme} / 父={ptheme}", "统一父子 variation_theme")
        eff_theme = ptheme or (vth.get(krows[0], "") if c_theme is not None else "")
        if eff_theme:
            need_size, need_color = _theme_flags(eff_theme, site_prof=site_prof)
        else:
            need_size, need_color = (c_size is not None), (c_color is not None)

        if need_size and c_size is None:
            add("BLOCKER", "VAR_THEME_CONFLICT", "变体主题含尺码维度但模板缺少尺码列",
                (prow + 1) if prow is not None else None, psku, eff_theme, "核对模板与 variation_theme")
        if need_color and c_color is None:
            add("BLOCKER", "VAR_THEME_CONFLICT", "变体主题含颜色维度但模板缺少颜色列",
                (prow + 1) if prow is not None else None, psku, eff_theme, "核对模板与 variation_theme")

        keyseen = defaultdict(list)
        uniq_sizes, uniq_colors = set(), set()
        for r in krows:
            sv = vs.get(r, "") if c_size is not None else ""
            cv = vc.get(r, "") if c_color is not None else ""
            if c_size is not None and need_size and not sv:
                add("BLOCKER", "VAR_SIZE_EMPTY", "子体行尺码为空（变体主题含 GRÖSSE）",
                    r + 1, sku.get(r, ""), eff_theme, "补尺码")
            if c_color is not None and need_color and not cv:
                add("BLOCKER", "VAR_COLOR_EMPTY", "子体行颜色为空（变体主题含 FARBE）",
                    r + 1, sku.get(r, ""), eff_theme, "补颜色")
            if "," in cv:
                add("WARN", "COLOR_COMMA", "颜色值含逗号，疑似空壳/汇总行",
                    r + 1, sku.get(r, ""), cv[:60], "拆成独立颜色或删行")
            if sv:
                uniq_sizes.add(sv)
            if cv:
                uniq_colors.add(cv)
            key = (sv if need_size else "", cv if need_color else "")
            if key[0] or key[1]:
                keyseen[key].append(r)

        if eff_theme and need_size and not need_color and len(uniq_colors) >= 2:
            add("BLOCKER", "VAR_THEME_CONFLICT", "变体主题未声明颜色但子体存在多种颜色",
                (prow + 1) if prow is not None else None, psku,
                f"{eff_theme} / {len(uniq_colors)} 色", "改为 GRÖSSE/FARBE 或拆父体")
        if eff_theme and need_color and not need_size and len(uniq_sizes) >= 2:
            add("BLOCKER", "VAR_THEME_CONFLICT", "变体主题未声明尺码但子体存在多种尺码",
                (prow + 1) if prow is not None else None, psku,
                f"{eff_theme} / {len(uniq_sizes)} 码", "改为 GRÖSSE/FARBE 或拆父体")
        if eff_theme and need_size and need_color and len(krows) >= 2:
            if len(uniq_colors) == 1 and len(uniq_sizes) >= 2:
                add("WARN", "VAR_THEME_OVERDECLARED", "双维主题下该父体仅 1 种颜色（仅尺码变化）",
                    (prow + 1) if prow is not None else None, psku,
                    f"{eff_theme} / {len(krows)}子/1色", "核对是否刻意保留 GRÖSSE/FARBE")
            elif len(uniq_sizes) == 1 and len(uniq_colors) >= 2:
                add("WARN", "VAR_THEME_OVERDECLARED", "双维主题下该父体仅 1 种尺码（仅颜色变化）",
                    (prow + 1) if prow is not None else None, psku,
                    f"{eff_theme} / {len(krows)}子/1码", "核对是否刻意保留 GRÖSSE/FARBE")

        for k, rows in keyseen.items():
            if len(rows) > 1:
                dim_val = " / ".join(x for x in k if x)
                for r in rows:
                    add("BLOCKER", "VAR_DUP", f"同父下变体键重复（{len(rows)} 行）",
                        r + 1, sku.get(r, ""), dim_val, "变体键必须唯一")

    # R09 枚举外值（用模板自带的合法值表校验，只查已填值）
    for i, lab in enumerate(t.label):
        ev = t.enum.get(lab)
        if not ev or i in (c_sku, c_name) or lab not in CHECK_ENUM_LABELS:
            continue
        for r, v in t.nonempty(i).items():
            if r not in data_set:
                continue
            if v not in ev:
                add("BLOCKER", "ENUM_BAD", f"「{lab}」值不在模板合法枚举内",
                    r + 1, sku.get(r, ""), v, "从模板下拉里选合法值")

    # R10 必填基础字段 + 主图 URL 严格合法性
    v_pidtype = t.vals(c_pidtype) if c_pidtype is not None else {}
    v_channel = t.vals(c_channel) if c_channel is not None else {}
    MUST = [("商品标题", c_name), ("品牌", c_brand), ("产品ID类型", c_pidtype),
            ("商品状态", c_cond), ("配送渠道", c_channel),
            ("库存数量", c_qty), (f"价格({site_code})", c_price), ("主图URL", c_img)]
    for name, c in MUST:
        if c is None:
            add("WARN", "COL_MISS", f"模板里找不到「{name}」列，预检跳过", None, "", "", "确认模板结构")
            continue
        cv_map = t.vals(c)
        for r in data_rows:
            v = cv_map.get(r, "")
            if not v:
                if name == "库存数量" and v_channel.get(r, "").strip().upper().startswith("AMAZON_"):
                    continue
                if name.startswith("价格(") and site_code != "DE" and r in parent_set:
                    add("WARN", "PARENT_PRICE_EMPTY", f"父体行售价为空（{site_code} 站骨架行豁免）",
                        r + 1, sku.get(r, ""), "", "仅子体与单品行强校验价格")
                else:
                    add("BLOCKER", "MUST_EMPTY", f"必填缺失：{name}（{t.label[c]}）",
                        r + 1, sku.get(r, ""), "", "补值")
            elif name == "主图URL" and not is_valid_http_url(v):
                add("BLOCKER", "IMG_URL", "主图 URL 非法（需合法 http(s) 链接、有效域名且无空白）",
                    r + 1, sku.get(r, ""), v[:80], "改为可访问的合法图片链接")

    # R10b 产品ID：豁免（GTIN-Freistellung / GTIN Exemption / 免除）时才允许为空
    EXEMPT_TOKS = ("freistellung", "exempt", "免除", "exento", "esente", "exempté")
    if c_pid is not None:
        v_pid = t.vals(c_pid)
        for r in data_rows:
            v = v_pid.get(r, "")
            pt = v_pidtype.get(r, "")
            pt_low = pt.lower()
            if not v and not any(tok in pt_low for tok in EXEMPT_TOKS):
                add("BLOCKER", "PID_EMPTY", f"产品ID为空但ID类型是「{pt}」，未申请豁免就会报错",
                    r + 1, sku.get(r, ""), pt, "补 EAN/UPC，或把 ID 类型改成豁免类型")

    # R11 节点：0 个 / 超过 3 个（本批口径最多 3）
    for r in data_rows:
        nums = [t.vals(i).get(r, "") for i in nodes]
        n = sum(1 for v in nums if v)
        if n == 0:
            add("BLOCKER", "NODE_0", "没有填浏览节点，商品不会被归类", r + 1, sku.get(r, ""), "", "至少填 1 个节点")
        elif n > 3:
            add("BLOCKER", "NODE_GT3", f"节点 {n} 个，超过本批口径上限 3", r + 1, sku.get(r, ""), str(n), "保留最匹配的 3 个")

    # R12 同名/同标题：父体与子体标题不一致（提示，非错）
    vn = t.vals(c_name) if c_name is not None else {}
    name_by_par = defaultdict(set)
    for r in kids:
        p = cpar.get(r, "")
        if vn.get(r):
            name_by_par[p].add(vn[r])
    for p, s in name_by_par.items():
        if len(s) > 1:
            add("WARN", "NAME_MIX", "同一父体下子体标题不一致", None, p, f"{len(s)} 种标题", "确认是否有意为之")

    # R13 标题/五点长度（亚马逊硬限，超了会截断或报错）
    c_bul = t.cols("bullet_point")
    for r in kids:
        if vn.get(r) and len(vn[r]) > 200:
            add("WARN", "TITLE_LEN", f"标题超 200 字符（{site_code} 站官方上限）", r + 1, sku.get(r, ""), f"{len(vn[r])}", "精简到 200 内")
        for bi in c_bul:
            bv = t.vals(bi).get(r, "")
            if len(bv) > 500:
                add("WARN", "BULLET_LEN", "单条五点超 500 字符上限", r + 1, sku.get(r, ""), f"{len(bv)}", "拆短")

    # R14 GPSR 双邮箱覆盖率与格式校验（仅 EU 站点 DE/FR/IT/ES 强要求）
    n_total = len(data_rows)
    gpsr_stats = {}
    for gname, gc in (("GPSR责任人邮箱", c_dsa), ("GPSR第二邮箱(制造商)", c_maker)):
        if gc is None:
            if gpsr_req:
                add("WARN", "GPSR_COL_MISS", f"模板里找不到「{gname}」列，跳过覆盖率校验", None, "", "", "确认是否为欧盟/DE 合规模板")
                gpsr_stats[gname] = "缺列"
            else:
                gpsr_stats[gname] = "N/A(非EU)"
            continue
        gv = t.vals(gc)
        ok_cnt = 0
        for r in data_rows:
            em = gv.get(r, "")
            if not em:
                if gpsr_req:
                    add("BLOCKER", "GPSR_EMPTY", f"必填缺失：{gname}（{t.label[gc]}）",
                        r + 1, sku.get(r, ""), "", "补填合法邮箱或电子联系地址")
            elif not is_valid_electronic_address(em):
                add("BLOCKER", "GPSR_BAD_FORMAT", f"{gname} 格式非法",
                    r + 1, sku.get(r, ""), em[:80], "填写合法邮箱或 http(s) 电子联系地址")
            else:
                ok_cnt += 1
        if gpsr_req or ok_cnt > 0:
            pct = (100.0 * ok_cnt / n_total) if n_total else 100.0
            gpsr_stats[gname] = f"{ok_cnt}/{n_total} ({pct:.1f}%)"
        else:
            gpsr_stats[gname] = "N/A(非EU)"

    # R15 划线价倒挂：list_price < our_price
    if c_list_price is not None and c_price is not None:
        v_lp = t.vals(c_list_price)
        v_op = t.vals(c_price)
        for r in data_rows:
            lp = to_float(v_lp.get(r, ""), site_code=site_code)
            op = to_float(v_op.get(r, ""), site_code=site_code)
            if lp is not None and op is not None and lp < op - 1e-6:
                add("BLOCKER", "LIST_PRICE_LT_OUR", "划线价倒挂：list_price 小于售价 our_price",
                    r + 1, sku.get(r, ""), f"list={lp:.2f} < our={op:.2f}",
                    "将 list_price 调至 ≥ our_price")

    # ---------- 报告 ----------
    cnt = Counter(i[0] for i in ISSUES)
    byrule = Counter((i[0], i[1], i[2]) for i in ISSUES)
    gpsr_summary = " | ".join(f"{k}: {v}" for k, v in gpsr_stats.items())

    wb = Workbook()
    s = wb.active
    s.title = "预检总览"
    s.append(["项目", "值"])
    for k, v in [("模板", os.path.basename(args.tpl)), ("数据行", len(data_rows)),
                 ("父体行", len(parents)), ("子体行", len(kids)),
                 ("GPSR双邮箱覆盖率", gpsr_summary),
                 ("BLOCKER（必错）", cnt.get("BLOCKER", 0)),
                 ("WARN（建议核对）", cnt.get("WARN", 0)),
                 ("INFO", cnt.get("INFO", 0)),
                 ("结论", "可直接上传" if not cnt.get("BLOCKER") else "先修 BLOCKER 再传")]:
        s.append([k, v])
    s.append([])
    s.append(["规则", "级别", "命中所指", "条数", "处置"])
    for (lv, code, rule), n in byrule.most_common():
        fix = next((i[6] for i in ISSUES if i[1] == code), "")
        s.append([f"{code}｜{rule}", lv, "", n, fix])
    for c, w in zip(range(1, 6), [48, 10, 10, 8, 60]):
        s.column_dimensions[get_column_letter(c)].width = w
    for cell in s[1]:
        cell.fill, cell.font = HDR, HDRF

    d = wb.create_sheet("明细")
    d.append(["序号", "级别", "代码", "规则", "行号", "SKU", "当前值", "建议"])
    for i, (lv, code, rule, row, sk, cur, fix) in enumerate(
            sorted(ISSUES, key=lambda x: (x[0] != "BLOCKER", x[3] or 0, x[1])), 1):
        d.append([i, lv, code, rule, row, sk, str(cur)[:120], fix])
        d.cell(row=i + 1, column=2).fill = FILL.get(lv)
    for c, w in zip(range(1, 9), [6, 10, 22, 52, 8, 32, 40, 56]):
        d.column_dimensions[get_column_letter(c)].width = w
    for cell in d[1]:
        cell.fill, cell.font = HDR, HDRF
    d.freeze_panes = "A2"

    r3 = wb.create_sheet("规则说明")
    r3.append(["代码", "级别", "说明", "对应后台错误码"])
    RULES = [
        ("99022", "BLOCKER", "父体行尺码组（bottoms/apparel/shirt/skirt/dress 等 *_size#1.*）只填了一部分。父体是骨架行，整组必须留空。", "99022"),
        ("90193", "BLOCKER", "size 与 size_to 同值：单尺码商品区间上限应留空。", "90193"),
        ("R02b", "BLOCKER/WARN", "级联下拉冲突：月龄尺码（Monate/months/mois/mesi/meses/ヶ月）配大龄/成人年龄组阻断；岁码配 Baby/Bébé/ベビー 告警。", "级联冲突"),
        ("SKU_EMPTY/SKU_DUP", "BLOCKER", "SKU 空或全表重复，上传会互相覆盖/失败。", "—"),
        ("PAR_EMPTY/PAR_MISS/NO_CHILD", "BLOCKER", "父子关系断裂：子体指向的父 SKU 不在本表，或父体没有子体。", "8016/变体失败"),
        ("VAR_THEME_*/VAR_DUP", "BLOCKER/WARN", "variation_theme 为空/父子不一致/未声明实际分化维度或变体键重复；双维主题仅单维变化出 WARN。", "变体合并失败"),
        ("ENUM_BAD", "BLOCKER", "填的值不在模板 Gültige Werte 枚举里（模板下拉选不到的值后台会拒）。", "各字段校验错"),
        ("MUST_EMPTY/IMG_URL", "BLOCKER", "标题/品牌/ID类型/状态/渠道/库存/价格/主图 为空或主图 URL 非合法 http(s) 域名链接。", "各字段必填错"),
        ("GPSR_EMPTY/GPSR_BAD_FORMAT", "BLOCKER", "GPSR 责任人邮箱或制造商电子邮箱缺失/格式非法，汇总覆盖率。", "GPSR合规错"),
        ("LIST_PRICE_LT_OUR", "BLOCKER", "划线价 list_price 小于实际售价 our_price。", "定价冲突"),
        ("NODE_0/NODE_GT3", "BLOCKER", "浏览节点 0 个或超过 3 个（本批口径 ≤3）。", "分类缺失"),
        ("COLOR_COMMA/NAME_MIX/TITLE_LEN/BULLET_LEN", "WARN", "疑似空壳行、同父子体标题不一致、超长，上传不一定报错但影响展示。", "—"),
    ]
    for x in RULES:
        r3.append(list(x))
    for c, w in zip(range(1, 5), [28, 12, 96, 22]):
        r3.column_dimensions[get_column_letter(c)].width = w
    for cell in r3[1]:
        cell.fill, cell.font = HDR, HDRF

    rep_dir = os.path.dirname(os.path.abspath(report))
    if rep_dir:
        os.makedirs(rep_dir, exist_ok=True)
    wb.save(report)

    print(f"模板: {os.path.basename(args.tpl)}  站点 {site_code}  工作表 {t.sheet_name}  行 {len(data_rows)}（父 {len(parents)} / 子 {len(kids)}）")
    print(f"GPSR: {gpsr_summary}")
    print(f"BLOCKER {cnt.get('BLOCKER', 0)} / WARN {cnt.get('WARN', 0)} / INFO {cnt.get('INFO', 0)}")
    for (lv, code, rule), n in byrule.most_common(12):
        print(f"  [{lv}] {code} {rule} × {n}")
    print("报告:", report)
    if args.fail_on_blocker and cnt.get("BLOCKER"):
        sys.exit(1)


if __name__ == "__main__":
    main()
