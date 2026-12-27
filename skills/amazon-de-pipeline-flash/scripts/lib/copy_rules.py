# -*- coding: utf-8 -*-
"""flash 第 4 步文案共用规则库：口径读 config/口径.yaml v2.8，零外部 skill 依赖。

提供：字符/禁词/禁符边界、表格只读批量读取、按表头名定位、浮动图片锚点签名、
标题/亮点/五点/搜索词逐项检查。所有脚本共用本模块，杜绝每批重写。
"""
import os
import re
import zipfile
import collections
try:
    from lib.common import load_cfg
except ImportError:  # 作为顶层模块导入时
    from common import load_cfg
try:
    from lib.site_profile import load_site_profile as _load_site_profile
except ImportError:
    try:
        from site_profile import load_site_profile as _load_site_profile
    except ImportError:
        _load_site_profile = None

CFG = load_cfg()
COPY_CFG = CFG["文案约束"]
TITLE_MAX = int(COPY_CFG["标题"]["上限字符"])
TITLE_LO = 68                       # 内部下限（口径.yaml v2.8 文案约束）
HL_MAX = int(COPY_CFG["亮点"]["上限字符"])
HL_LO = 110
HL_PARTS = (4, 7)
B_ITEM = COPY_CFG["五点"]["每条字符"]
BULLET_LO, BULLET_HI = int(B_ITEM[0]), int(B_ITEM[1]) - 1   # 200-254，官方 <255
B250_MAX = int(CFG["表格结构"]["250词字节上限"])              # 249
B250_LO = int(CFG["表格结构"].get("250词字节下限", 230))   # 230
TITLE_REPEAT_MAX = int(COPY_CFG["标题"]["同词上限"])
TITLE_CROWD_FRONT_IF_PRESENT = bool(COPY_CFG["标题"].get("人群词含则前置", True))
TITLE_CROWDS = ("Damen", "Herren", "Mädchen", "Jungen", "Kinder", "Baby")

BAD_TITLE_CHARS = set("!$?_{}^¬¦")
BAD_BULLET_SYMS = "™®€…†‡º¢£¥©±~â"
BAD_HL_PUNCT = set("!?_;:|~#<>.")
TIME_WORDS = {"new", "now", "sale", "aktuell", "jetzt", "angebot", "rabatt", "gratis", "kostenlos",
              "free", "latest", "neu", "neue", "2026", "limited", "just"}
SUBJ_WORDS = {"best", "beste", "bester", "besten", "billig", "billigste", "cheapest", "perfekt",
              "nr", "number", "optimal", "effectiv", "effective", "fastest", "super", "premium",
              "garantiert", "100%", "100 %"}
ABS_PHRASES = [str(x).strip() for x in COPY_CFG.get("绝对化用语", []) if str(x).strip()]


def find_abs_phrases(text):
    """按口径.yaml 的 绝对化用语 列表检查文本（纯字母短语走词边界，含数字/符号按子串匹配）。

    "100 %" / "100%" 统一交由 EU_ABS_100_RE 判定，避免与合法材质成分表述冲突。
    """
    s = str(text or "")
    low = s.lower()
    hits = []
    for ph in ABS_PHRASES:
        pl = ph.lower()
        if re.fullmatch(r"100\s*%", pl):
            if EU_ABS_100_RE.search(s):
                hits.append(ph)
            continue
        pat = (r"(?<![a-zäöüß0-9])" + re.escape(pl) + r"(?![a-zäöüß0-9])"
               if re.fullmatch(r"[a-zäöüß]+", pl) else re.escape(pl))
        if re.search(pat, low):
            hits.append(ph)
    return hits


# 单 token 竞品/平台品牌词（不含 klein / under / balance 等德英常用普通词，多词品牌走 BRAND_PHRASES）
BRAND_WORDS = {
    "nike", "adidas", "puma", "champion", "levis", "g-star", "gstar", "wrangler", "diesel",
    "boss", "lacoste", "reebok", "asics", "converse", "vans", "kappa", "hilfiger", "gucci",
    "prada", "zara", "mango", "esprit", "uniqlo", "primark", "bonprix", "superdry", "carhartt",
    "dickies", "ellesse", "lonsdale", "bugatti", "guess", "brax", "fila", "kaporal", "timberland",
    "columbia", "patagonia", "salomon", "mammut", "vaude", "disney", "marvel", "pokemon", "lego",
    "barbie", "amazon", "shein", "temu", "ebay", "otto", "aliexpress", "zalando", "kaufland",
}
BRAND_PHRASES = (
    "under armour", "new balance", "calvin klein", "tommy hilfiger", "hugo boss",
    "ralph lauren", "tom tailor", "jack wolfskin", "the north face", "vero moda",
    "street one", "s.oliver", "levi's", "g-star", "h&m", "c&a", "fruit of the loom",
    "jack & jones", "jack and jones",
)
_BRAND_PHRASE_RES = [
    (p, re.compile(r"(?<![a-zäöüß0-9])" + re.escape(p) + r"(?![a-zäöüß0-9])", re.I))
    for p in BRAND_PHRASES
]


def find_brand_phrases(text):
    """检测多词/带符号第三方品牌短语（避免单 token 误杀 klein/under/balance 等普通词）。"""
    s = str(text or "")
    return [p for p, rx in _BRAND_PHRASE_RES if rx.search(s)]


# 欧盟高危宣称（无证医疗 / 抗菌杀菌 / 环保绿洗 / 第三方认证 / 非材质 100% 绝对化）
MATERIAL_NOUNS_LAT = (
    r"(?:polyester|elasthan|elastan|elastane|elastam|elastano|spandex|"
    r"baumwolle|baumwoll|cotton|coton|cotone|algod[oó]n|"
    r"viskose|viscose|viscosa|rayon|polyamid|polyamide|poliammide|poliamida|"
    r"poli[eé]ster|acryl|acrylic|acrylique|acrilico|acr[ií]lico|"
    r"wolle|wool|laine|lana|seide|silk|soie|seta|seda|"
    r"leinen|linen|lin|lino|lyocell|modal|nylon|"
    r"kaschmir|cashmere|cachemire|cachemira|"
    r"hanf|hemp|chanvre|canapa|c[aá]ñamo|canamo|"
    r"bambus|bamboo|bambou|bamb[uù]|bamb[uú]|"
    r"leder|leather|cuir|pelle|cuoio|cuero|piel|pu|"
    r"fleece|suede|daim|velvet|velours|velluto|terciopelo|denim|satin|chiffon|jersey|"
    r"[eé]lasthanne|[eé]lastane)"
)
MATERIAL_NOUNS_JA = (
    r"(?:ポリエステル|綿|コットン|ナイロン|レーヨン|ウール|シルク|リネン|麻|"
    r"ポリウレタン|スパンデックス|アクリル|カシミヤ|カシミア|モダール|テンセル|"
    r"シリコン|ステンレス|レザー|本革|合皮|フリース|デニム|ベルベット|サテン|シフォン|ジャージー|竹繊維|ヘンプ)"
)
MATERIAL_NOUNS = r"(?:" + MATERIAL_NOUNS_LAT + r"|" + MATERIAL_NOUNS_JA + r")"
_LAT_L = r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß])"
_LAT_R = r"(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß])"
_MAT_QUAL_RE = r"(?:(?:recycled|recycl[eé]e?s?|riciclat[oaie]|reciclad[oa]s?|再生|リサイクル)\s*)?"
EU_MEDICAL_RE = re.compile(
    _LAT_L + r"(heilend\w*|heilt|heilung|schmerzfrei\w*|schmerzlindernd\w*|therapie\w*|"
    r"therapeutisch\w*|medizinisch\w*|arthrose|rheuma\w*|durchblutung\w*|"
    r"entzündungshemmend\w*|entzuendungshemmend\w*|neurodermitis|ekzem\w*|orthopädisch\w*|"
    r"orthopaedisch\w*|desinfizierend\w*|antiviral\w*|keimfrei\w*|bakterienabtötend\w*)" + _LAT_R,
    re.I,
)
EU_ANTIBAC_RE = re.compile(
    _LAT_L + r"(antibakteriell\w*|antimikrobiell\w*|hypoallergen\w*)" + _LAT_R,
    re.I,
)
EU_ECO_RE = re.compile(
    _LAT_L + r"(umweltfreundlich\w*|klimaneutral\w*|co2[\s\-]?neutral\w*|nachhaltig\w*|"
    r"ökologisch\w*|oekologisch\w*|biologisch\s+abbaubar|schadstofffrei\w*|"
    r"frei\s+von\s+schadstoffen|chemiefrei\w*|eco[\s\-]?friendly|bio[\s\-]?zertifiziert\w*|"
    r"100\s*%\s*bio)" + _LAT_R,
    re.I,
)
EU_CERT_RE = re.compile(
    _LAT_L + r"(oeko[\s\-]?tex|ökotex|gots|grs[\s\-]?zertifiziert\w*|bluesign|"
    r"fair[\s\-]?trade|tüv[\s\-]?geprüft\w*|tuv[\s\-]?geprueft\w*|ce[\s\-]?geprüft\w*|"
    r"ce[\s\-]?zertifiziert\w*|dermatologisch\s+getestet|klinisch\s+getestet|"
    r"fsc[\s\-]?zertifiziert\w*|reach[\s\-]?konform\w*)" + _LAT_R,
    re.I,
)
# 100% 仅在未紧跟合法材质名词时作为绝对化宣称拦截；日文材质分支不加尾部单词边界
EU_ABS_100_RE = re.compile(
    r"100\s*%(?!\s*" + _MAT_QUAL_RE + r"(?:" + MATERIAL_NOUNS_LAT + _LAT_R + r"|" + MATERIAL_NOUNS_JA + r"))",
    re.I,
)


def find_eu_claim_issues(text, language=None):
    """返回 [(level, rule, match_text), ...]，覆盖欧盟及多语种高危宣称与无证认证。

    传入 language（如 en/fr/it/es/ja/de）时按站点语言过滤语种专属规则，
    通用认证（EU_CERT_RE）与非材质 100%（EU_ABS_100_RE）跨站点始终生效；
    language=None 时保持全语种兜底检测。
    """
    s = str(text or "")
    lang = str(language).strip().lower() if language else ""
    out = []
    seen_spans = set()

    def _emit(rx, lv, rule):
        for m in rx.finditer(s):
            sp = (lv, m.start(), m.end())
            if sp in seen_spans:
                continue
            seen_spans.add(sp)
            out.append((lv, rule, m.group(0)))

    if not lang or lang.startswith("de"):
        _emit(EU_MEDICAL_RE, "BLOCKER", "禁无证医疗/杀菌功效宣称(EU)")
        _emit(EU_ANTIBAC_RE, "WARN", "无证抗菌/低敏宣称需凭证(EU)")
        _emit(EU_ECO_RE, "WARN", "环保/可持续宣称需凭证(EU Green Claims)")
    _emit(EU_CERT_RE, "WARN", "第三方认证宣称需有效证书(EU)")
    _emit(EU_ABS_100_RE, "BLOCKER", "禁非材质100%绝对化宣称")
    for lv, rule, hit in find_multilang_claim_issues(s, language=language, _seen_spans=seen_spans):
        out.append((lv, rule, hit))
    return out


# 多语种违禁宣称（EN / FR / IT / ES / JA）：促销 / 医疗 / 抗菌 / 环保有机 / 绝对化保证
_ML_RULES_BY_LANG = {
    "en": (
        (re.compile(_LAT_L + r"(?:best\s*sellers?|free\s+shipping|free\s+delivery|100\s*%\s*guarantee[d]?)" + _LAT_R, re.I),
         "BLOCKER", "禁促销/排名/100%保证宣称(多语种)"),
        (re.compile(_LAT_L + r"(?:cure[sd]?|curing|back\s+pain|fda[\s\-]?approved|pain\s+relief|relieves?\s+pain|medically\s+proven|therapeutic)" + _LAT_R, re.I),
         "BLOCKER", "禁无证医疗/杀菌功效宣称(多语种)"),
        (re.compile(_LAT_L + r"(?:antibacterial|antimicrobial|eco[\s\-]?friendly|organic)" + _LAT_R, re.I),
         "WARN", "抗菌/环保/有机宣称需凭证(多语种)"),
    ),
    "fr": (
        (re.compile(_LAT_L + r"(?:livraison\s+gratuite|meilleur\s+vendeur|100\s*%\s*garantie)" + _LAT_R, re.I),
         "BLOCKER", "禁促销/排名/100%保证宣称(多语种)"),
        (re.compile(_LAT_L + r"(?:antibact[eé]rien(?:ne|s)?|[eé]cologique(?:s)?)" + _LAT_R, re.I),
         "WARN", "抗菌/环保/有机宣称需凭证(多语种)"),
    ),
    "it": (
        (re.compile(_LAT_L + r"(?:spedizione\s+gratuita|miglior\s+venditore|garanzia\s+100\s*%)" + _LAT_R, re.I),
         "BLOCKER", "禁促销/排名/100%保证宣称(多语种)"),
        (re.compile(_LAT_L + r"(?:antibatterico|ecologico)" + _LAT_R, re.I),
         "WARN", "抗菌/环保/有机宣称需凭证(多语种)"),
    ),
    "es": (
        (re.compile(_LAT_L + r"(?:env[ií]o\s+gratis|m[aá]s\s+vendido|garant[ií]a\s+100\s*%)" + _LAT_R, re.I),
         "BLOCKER", "禁促销/排名/100%保证宣称(多语种)"),
        (re.compile(_LAT_L + r"(?:antibacteriano|ecol[oó]gico)" + _LAT_R, re.I),
         "WARN", "抗菌/环保/有机宣称需凭证(多语种)"),
    ),
    "ja": (
        (re.compile(r"(?:送料無料|最安値|100\s*%\s*保証|１００％保証)"),
         "BLOCKER", "禁促销/排名/100%保证宣称(多语种)"),
        (re.compile(r"(?:医療用|肩こり解消|腰痛解消|治療|治る|殺菌|除菌)"),
         "BLOCKER", "禁无证医疗/杀菌功效宣称(多语种)"),
        (re.compile(r"(?:抗菌|エコフレンドリー|オーガニック)"),
         "WARN", "抗菌/环保/有机宣称需凭证(多语种)"),
    ),
}
MULTILANG_PROMO_RE = re.compile(
    _LAT_L + r"(?:"
    r"best\s*sellers?|free\s+shipping|free\s+delivery|100\s*%\s*guarantee[d]?|"
    r"livraison\s+gratuite|meilleur\s+vendeur|100\s*%\s*garantie|"
    r"spedizione\s+gratuita|miglior\s+venditore|garanzia\s+100\s*%|"
    r"env[ií]o\s+gratis|m[aá]s\s+vendido|garant[ií]a\s+100\s*%"
    r")" + _LAT_R
    + r"|(?:"
    r"送料無料|最安値|100\s*%\s*保証|１００％保証"
    r")",
    re.I,
)
MULTILANG_MEDICAL_RE = re.compile(
    _LAT_L + r"(?:"
    r"cure[sd]?|curing|back\s+pain|fda[\s\-]?approved|pain\s+relief|relieves?\s+pain|"
    r"medically\s+proven|therapeutic"
    r")" + _LAT_R
    + r"|(?:"
    r"医療用|肩こり解消|腰痛解消|治療|治る|殺菌|除菌"
    r")",
    re.I,
)
MULTILANG_ANTIBAC_ECO_RE = re.compile(
    _LAT_L + r"(?:"
    r"antibacterial|antimicrobial|eco[\s\-]?friendly|organic|"
    r"antibact[eé]rien(?:ne|s)?|[eé]cologique(?:s)?|"
    r"antibatterico|ecologico|antibacteriano|ecol[oó]gico"
    r")" + _LAT_R
    + r"|(?:"
    r"抗菌|エコフレンドリー|オーガニック"
    r")",
    re.I,
)


def find_multilang_claim_issues(text, language=None, _seen_spans=None):
    """检测 EN/FR/IT/ES/JA 常见违禁促销/医疗/抗菌/环保有机/100%保证宣称。

    传入 language 时仅启用对应站点语种规则（de 额外兼查 EN 常见宣称）；None 时查全部语种。
    """
    s = str(text or "")
    lang = str(language).strip().lower() if language else ""
    if not lang:
        keys = ("en", "fr", "it", "es", "ja")
    elif lang.startswith("de"):
        keys = ("en",)
    else:
        pfx = lang[:2]
        keys = (pfx,) if pfx in _ML_RULES_BY_LANG else ("en",)
    seen = _seen_spans if _seen_spans is not None else set()
    out = []
    for k in keys:
        for rx, lv, rule in _ML_RULES_BY_LANG[k]:
            for m in rx.finditer(s):
                sp = (lv, m.start(), m.end())
                if sp in seen:
                    continue
                seen.add(sp)
                out.append((lv, rule, m.group(0)))
    return out


# 德语轻量化词根归并（仅用于关键词覆盖率与 ST 去重，不改写文案）
_KW_ROOT_MAP = {
    "jogginganzüge": "jogginganzug", "jogginghosen": "jogginghose", "hosen": "hose",
    "jungen": "junge", "hoody": "hoodie", "hoodies": "hoodie", "tops": "top",
    "oberteile": "oberteil", "blusen": "bluse", "röcke": "rock", "kleider": "kleid",
    "hemden": "hemd", "jacken": "jacke", "mäntel": "mantel", "strickjacken": "strickjacke",
    "pailletten": "paillette", "shirts": "shirt", "pullover": "pullover",
}


def stem_de(word, language=None):
    """轻量德语词根（仅用于关键词覆盖率与去重比对，保持短词稳定；非德语站点原样小写返回）。"""
    w = str(word or "").strip().lower()
    if language is not None and not str(language).lower().startswith("de"):
        return w
    w = _KW_ROOT_MAP.get(w, w)
    w = (w.replace("ä", "a").replace("ö", "o").replace("ü", "u").replace("ß", "ss"))
    for suf in ("ern", "en", "er", "es", "e", "n", "s"):
        if w.endswith(suf) and len(w) - len(suf) >= 4:
            return w[:-len(suf)]
    return w


def _as_str_list(val):
    if val is None:
        return []
    if isinstance(val, str):
        return [val] if val.strip() else []
    return [str(x) for x in val if x is not None and str(x).strip()]


def calc_kw_coverage(d, top_n=10, site=None, language=None):
    """计算单条链接文案（标题/亮点/五点/250词）对关键词表核心词的覆盖率。"""
    kw_list = _as_str_list(d.get("kw"))
    c250_list = _as_str_list(d.get("c250"))
    if not kw_list:
        return None
    spec = get_site_copy_spec(site=site) if site is not None else None
    lang = language or (spec["language"] if spec else "de")
    is_ja = str(lang).lower().startswith("ja")
    stopwords = spec["stopwords"] if spec else FUNC_WORDS
    min_tok_len = 2 if is_ja else 3

    title_val = d.get("title") if d.get("title") is not None else d.get("德语标题")
    hl_val = d.get("hl") if d.get("hl") is not None else (
        d.get("highlight") if d.get("highlight") is not None else d.get("德语亮点")
    )
    b_raw = d.get("b")
    if isinstance(b_raw, list) and any(str(x or "").strip() for x in b_raw):
        b_list = [str(x or "") for x in b_raw]
    elif any(d.get(f"b{i}") for i in range(1, 6)):
        b_list = [str(d.get(f"b{i}") or "") for i in range(1, 6)]
    elif isinstance(d.get("bullets"), str) and d.get("bullets").strip():
        b_list = d["bullets"].split("<br><br>")
    else:
        b_list = [str(d.get(f"五点{i}") or "") for i in range(1, 6)]

    freq = collections.Counter()
    surf_by_root = {}
    for phrase in kw_list:
        raw_tokens = _TOKS_RE.findall(str(phrase or "").lower()) if is_ja else toks(phrase, language=lang)
        for w in raw_tokens:
            if w in stopwords or len(w) < min_tok_len:
                continue
            r = stem_de(w, language=lang)
            freq[r] += 1
            surf_by_root.setdefault(r, w)
    if not freq:
        return None
    all_roots = set(freq.keys())
    top_roots = [r for r, _ in freq.most_common(top_n)]

    if is_ja:
        def _covered(txt):
            ns = re.sub(r"\s+", "", str(txt or "").lower())
            if not ns:
                return set()
            hit = set()
            for r in all_roots:
                if r in ns:
                    hit.add(r)
                else:
                    grams = _ja_ngrams(r, 2)
                    if len(grams) >= 2 and all(g in ns for g in grams):
                        hit.add(r)
            return hit

        rt_t = _covered(title_val or "")
        rt_h = _covered(hl_val or "")
        rt_b = _covered(" ".join(b_list))
        rt_c250 = _covered(" ".join(c250_list))
    else:
        def _roots(txt):
            return {stem_de(w, language=lang) for w in toks(txt, language=lang)
                    if w not in stopwords and len(w) >= min_tok_len}

        rt_t = _roots(title_val or "")
        rt_h = _roots(hl_val or "")
        rt_b = _roots(" ".join(b_list))
        rt_c250 = _roots(" ".join(c250_list))

    rt_front = rt_t | rt_h | rt_b
    rt_all = rt_front | rt_c250

    n_all = len(all_roots)
    n_top = len(top_roots)
    missing_top = [surf_by_root[r] for r in top_roots if r not in rt_front][:5]
    return {
        "core_roots": n_all,
        "title_cov": round(len(all_roots & rt_t) / n_all, 4),
        "hl_cov": round(len(all_roots & rt_h) / n_all, 4),
        "bullets_cov": round(len(all_roots & rt_b) / n_all, 4),
        "front_cov": round(len(all_roots & rt_front) / n_all, 4),
        "total_cov": round(len(all_roots & rt_all) / n_all, 4),
        "top_front_cov": round(len(set(top_roots) & rt_front) / n_top, 4) if n_top else 0.0,
        "missing_top": missing_top,
    }
FUNC_WORDS = {"mit", "und", "für", "fur", "oder", "der", "die", "das", "am", "im", "zu", "von", "an",
              "aus", "in", "auf", "bei", "den", "dem", "des", "ein", "eine"}
COLORS = {"schwarz", "weiß", "weiss", "rot", "blau", "grün", "gruen", "grau", "beige", "lila",
          "gold", "silber", "rosa", "braun", "orange", "gelb", "khaki", "wein"}
EXPLICIT_SIZES = {"xs", "s", "m", "l", "xl", "xxl", "xxxl", "34", "36", "38", "40", "42", "44", "46", "48", "50", "52"}

# 尺码体系词（v2.22 硬禁用：标题一律不写，含变格与同义词；Slim Fit / Oversize 属版型，不在此列）
SIZE_SYSTEM_RE = re.compile(
    r"(?<![a-zäöüß0-9])(?:"
    r"gro(?:ß|ss)e[n]?\s+gr(?:ö|oe)(?:ß|ss)e[n]?"
    r"|plus[\s\-]?size[ns]?"
    r"|big[\s\-]?size[ns]?"
    r"|(?:ü|ue)bergr(?:ö|oe)(?:ß|ss)e[n]?"
    r"|kurzgr(?:ö|oe)(?:ß|ss)e[n]?"
    r"|langgr(?:ö|oe)(?:ß|ss)e[n]?"
    r")(?![a-zäöüß0-9])",
    re.I,
)

# 意图型长尾词（v2.22 收敛版 + 词根归一）：剔除 abend*/feier*/sport*/bewegungsfreiheit 高误报前缀
INTENT_RE = re.compile(
    r"(?<![a-zäöüß])(?:"
    r"party(?:s|abend\w*|outfit\w*|kleidung)?"
    r"|silvester(?:party|abend\w*|outfit\w*)?"
    r"|weihnachtsfeier\w*"
    r"|hochzeit(?:s\w*|en)?"
    r"|gala"
    r"|cocktail(?:party|abend\w*)?"
    r"|b(?:ü|ue)ro(?:s|alltag|tag\w*)?"
    r"|alltag(?:s\w*)?"
    r"|urlaub(?:s(?:reise|tag\w*))?"
    r"|freizeit(?:look|outfit)?"
    r"|yoga|fitness|jogging"
    r"|schwangerschaft\w*|umstands\w*"
    r"|mollig\w*|curvy"
    r"|gr(?:ö|oe)(?:ß|ss)e\s*(?:4[4-9]|5[0-6])"
    r")(?![a-zäöüß])",
    re.I,
)
INTENT_BULLET_MAX = 2      # 承载意图长尾的五点条数上限
INTENT_PER_BULLET_MAX = 2  # 单条内意图词根个数上限


def _norm_intent_root(tok):
    w = str(tok or "").strip().lower().replace("ä", "a").replace("ö", "o").replace("ü", "u").replace("ß", "ss")
    if w.startswith("party"):
        return "party"
    if w.startswith("silvester"):
        return "silvester"
    if w.startswith("weihnachtsfeier"):
        return "weihnachtsfeier"
    if w.startswith("hochzeit"):
        return "hochzeit"
    if w.startswith("cocktail"):
        return "cocktail"
    if w.startswith(("buero", "buro")):
        return "buero"
    if w.startswith("alltag"):
        return "alltag"
    if w.startswith("urlaub"):
        return "urlaub"
    if w.startswith("freizeit"):
        return "freizeit"
    if w.startswith(("schwangerschaft", "umstands")):
        return "umstand"
    if w.startswith(("mollig", "curvy")) or re.match(r"grosse\s*\d+", w):
        return "curvy_plus"
    return w


def count_intent_bullets(b, title=""):
    """仅统计五点正文（': ' 之后），按归一词根去重统计承载条数/单条最多词根/跨条重复/复述标题。"""
    parts, max_per, echo = 0, 0, 0
    seen = collections.Counter()
    t_toks = _content_toks(title) if title else set()
    for x in b:
        if not x:
            continue
        body_x = x.split(": ", 1)[1] if ": " in x else x
        roots = {_norm_intent_root(m.group(0)) for m in INTENT_RE.finditer(body_x)}
        if not roots:
            continue
        parts += 1
        max_per = max(max_per, len(roots))
        for r in roots:
            seen[r] += 1
        if t_toks:
            b_toks = _content_toks(body_x)
            if b_toks and len(b_toks & t_toks) / max(1, len(t_toks)) > 0.6:
                echo += 1
    dup = sorted(r for r, c in seen.items() if c >= 2)
    return {"parts": parts, "max_per": max_per, "dup": dup, "echo": echo}

CARE = re.compile(r"\b(waschen|waschbar|bügeln|buegeln|trocknen|bleichen|reinigung|pflege|pflegehinweis|waschanleitung|30°|40°)\b", re.I)
COMP = re.compile(r"\b(\d+\s*%\s*(polyester|elasthan|elastan|baumwolle|viskose|polyamid|acryl|wolle|seide)|zusammensetzung|materialzusammensetzung|fasergehalt)\b", re.I)
ORIGIN = re.compile(r"\b(herkunftsland|hergestellt in|made in|ursprungsland)\b", re.I)
ABBREV = re.compile(r"\b(qty|pkg|approx|ca\.)\b|w/", re.I)
NUM_WORDS = re.compile(r"\b(two|three|four|five|six|seven|eight|nine)\b", re.I)
MEASURE = re.compile(r"\b\d+\s*(cm|mm|g|kg)\b", re.I)
UNINCLUDED = re.compile(
    r"(?<![a-zäöüß\-])(?:"
    r"nicht\s+im\s+lieferumfang|nicht\s+enthalten|sind\s+nicht\s+dabei|abgebildete\w*"
    r"|ohne\s+(?:\w+\s+)?(?:hose|schuhe|tasche|gürtel|schal|mütze|kette|bh)\w*"
    r"|(?:hose|schuhe|tasche|gürtel|schal|mütze|kette|bh)\w*\s+(?:ist|sind)?\s*nicht\s+(?:dabei|enthalten|inklusive)"
    r")(?![a-zäöüß\-])",
    re.I,
)
SENTENCE_VERBS = re.compile(r"\b(ist|sind|bleibt|lässt|lassen|wirkt|zeigt|passt|sitzt|fällt|beträgt|kann|hat)\b", re.I)
GUARANTEE = re.compile(r"\b(ASIN|Rückgabe|Garantie|garantiert|Ersatz|Umtausch)\b", re.I)
COPY_COLS = ["德语标题", "德语亮点", "五点描述(完整)", "五点1", "五点2", "五点3", "五点4", "五点5"]
KW_COLS = ["关键词", "250词"]
REQUIRED_HEADER = ["SKU", "父SKU"] + COPY_COLS
_COPY_LOGICAL_KEYS = (
    "title", "highlight", "bullets_full",
    "bullets_1", "bullets_2", "bullets_3", "bullets_4", "bullets_5",
)


def get_site_copy_spec(site=None):
    """返回指定站点的文案规则与多语种列头映射（默认 DE，完全向下兼容）。"""
    if _load_site_profile is None:
        return {
            "code": "DE",
            "name_zh": "德国站",
            "language": "de",
            "title_lo": TITLE_LO,
            "title_hi": TITLE_MAX,
            "highlight_enabled": True,
            "hl_lo": HL_LO,
            "hl_hi": HL_MAX,
            "bullet_lo": BULLET_LO,
            "bullet_hi": BULLET_HI,
            "bullet5_header": "Lieferumfang:",
            "b250_max": B250_MAX,
            "b250_lo": B250_LO,
            "crowd_words": TITLE_CROWDS,
            "stopwords": set(_ST_STOPWORDS),
            "color_cands": ("亚马逊德国站颜色", "颜色", "color", "Color", "Farbe"),
            "copy_cols": list(COPY_COLS),
            "copy_col_cands": {k: [col] for k, col in zip(_COPY_LOGICAL_KEYS, COPY_COLS)},
        }
    prof = _load_site_profile(site=site)
    code = prof["code"]
    t_lo, t_hi = prof["title_range"]
    hl_en = bool(prof.get("highlight_enabled", True))
    hl_rng = prof.get("highlight_range") or [HL_LO, HL_MAX]
    b_lo, b_hi = prof["bullet_range"]
    col_cfg = prof.get("copy_columns") or {}
    cands = {
        k: list(col_cfg.get(k) or [default_col])
        for k, default_col in zip(_COPY_LOGICAL_KEYS, COPY_COLS)
    }
    cols = (list(COPY_COLS) if code == "DE" else [cands[k][0] for k in _COPY_LOGICAL_KEYS])
    raw_b250_max = int(prof.get("search_term_max_bytes") or B250_MAX)
    b250_lo = 400 if raw_b250_max >= 500 else (B250_LO if code == "DE" else min(B250_LO, raw_b250_max))
    return {
        "code": code,
        "name_zh": prof.get("name_zh", code),
        "language": prof.get("language", "de"),
        "title_lo": int(t_lo),
        "title_hi": int(t_hi),
        "highlight_enabled": hl_en,
        "hl_lo": int(hl_rng[0]) if hl_en else 0,
        "hl_hi": int(hl_rng[1]) if hl_en else 0,
        "bullet_lo": int(b_lo),
        "bullet_hi": int(b_hi),
        "bullet5_header": str(prof.get("bullet5_header") or "Lieferumfang:"),
        "b250_max": raw_b250_max,
        "b250_lo": b250_lo,
        "crowd_words": tuple(prof.get("crowd_words") or TITLE_CROWDS),
        "stopwords": {str(x).lower() for x in (prof.get("stopwords") or _ST_STOPWORDS)},
        "color_cands": tuple(prof.get("color_column_cands") or ("亚马逊德国站颜色", "颜色", "color", "Color", "Farbe")),
        "copy_cols": cols,
        "copy_col_cands": cands,
    }


def resolve_copy_columns(hdr, site=None):
    """按站点候选顺序在已有表头字典中定位 8 个文案列名；未命中则返回站点默认列名。"""
    spec = get_site_copy_spec(site=site)
    resolved = []
    for k, fallback in zip(_COPY_LOGICAL_KEYS, spec["copy_cols"]):
        hit = next((c for c in spec["copy_col_cands"].get(k, []) if c in hdr), None)
        resolved.append(hit or fallback)
    return resolved


_TOKS_RE = re.compile(r"[A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß]+|[\u3040-\u30ff\u4e00-\u9fff]+")


def _ja_ngrams(chunk, n=2):
    if len(chunk) <= n:
        return [chunk]
    return [chunk[i:i + n] for i in range(len(chunk) - n + 1)]


def toks(t, language=None):
    s = str(t or "").lower()
    if not str(language or "").lower().startswith("ja"):
        return _TOKS_RE.findall(s)
    out = []
    for m in _TOKS_RE.finditer(s):
        chunk = m.group(0)
        if re.search(r"[\u3040-\u30ff\u4e00-\u9fff]", chunk) and len(chunk) >= 3:
            out.append(chunk)
            out.extend(_ja_ngrams(chunk, 2))
        else:
            out.append(chunk)
    return out


def read_table(path):
    """一次 iter_rows(values_only=True) 读成 list，不随机 ws.cell 访问。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    rows = list(wb.active.iter_rows(values_only=True))
    wb.close()
    header = [str(x).strip() if x is not None else "" for x in rows[0]]
    return header, rows


def header_map(header):
    """表头名 → 0-based 列索引（重复表头取第一个）。"""
    return {n: i for i, n in enumerate(header) if n}


def img_sig(path):
    """浮动图片锚点签名：文件名 + 锚点类型 + from col/colOff/row。"""
    z = zipfile.ZipFile(path)
    names = [n for n in z.namelist() if n.startswith("xl/drawings/drawing") and n.endswith(".xml")]
    sig, total = [], 0
    for n in names:
        x = z.read(n).decode("utf-8", "ignore")
        total += len(re.findall(r"<(?:xdr:)?(oneCellAnchor|twoCellAnchor|absoluteCellAnchor)\b", x))
        for m in re.finditer(
            r"<(?:xdr:)?from>\s*<(?:xdr:)?col>(\d+)</(?:xdr:)?col>\s*<(?:xdr:)?colOff>(-?\d+)</(?:xdr:)?colOff>\s*<(?:xdr:)?row>(\d+)</(?:xdr:)?row>", x
        ):
            sig.append((n, m.group(1), m.group(2), m.group(3)))
    z.close()
    return len(names), total, sorted(sig)


def collect_links(rows, idx, required=REQUIRED_HEADER, kw=False, site=None):
    """按父SKU（无则SKU）聚合成 link 级文案字典，并校验同链接内文案一致。

    传递 site 时自动通过 resolve_copy_columns 解析本地化列名，并在返回字典中同时提供
    标准键（title / hl / bullets_full / b）与原始列名键（DE 默认保持 100% 兼容）。
    """
    spec = get_site_copy_spec(site=site) if site is not None else None
    if spec is not None:
        copy_cols = resolve_copy_columns(idx, site=spec["code"])
        # 非亮点站点不强制要求亮点列存在
        eff_required = ["SKU", "父SKU"] + [
            c for k, c in zip(_COPY_LOGICAL_KEYS, copy_cols)
            if not (k == "highlight" and not spec["highlight_enabled"] and c not in idx)
        ]
    else:
        copy_cols = list(COPY_COLS)
        eff_required = list(required)
    cols = list(eff_required) + (["分类"] if "分类" in idx else []) + (KW_COLS if kw else [])
    for n in cols:
        if n in idx:
            continue
        if n in ("分类", "关键词", "250词"):
            continue
        raise SystemExit(f"缺少必要表头列：{n}")
    title_col, hl_col, full_col = copy_cols[0], copy_cols[1], copy_cols[2]
    b_cols = copy_cols[3:8]
    links = {}
    for r in rows[1:]:
        s = str(r[idx["SKU"]] or "").strip()
        p = str(r[idx["父SKU"]] or "").strip()
        key = p or s
        if not key:
            continue
        if key not in links:
            d = {"tab": "", "cls": ""}
            for n in copy_cols:
                d[n] = str(r[idx[n]] or "") if n in idx else ""
            d["title"] = d[title_col]
            d["hl"] = d[hl_col]
            d["bullets_full"] = d[full_col]
            d["b"] = [d[bc] for bc in b_cols]
            if "德语标题" not in d:
                d["德语标题"] = d["title"]
            if "德语亮点" not in d:
                d["德语亮点"] = d["hl"]
            if "五点描述(完整)" not in d:
                d["五点描述(完整)"] = d["bullets_full"]
            if "分类" in idx:
                d["cls"] = str(r[idx["分类"]] or "").strip()
            if kw:
                d["kw"] = set()
                d["c250"] = set()
            links[key] = d
        d = links[key]
        for n in copy_cols:
            if n not in idx:
                continue
            if str(r[idx[n]] or "") != d[n]:
                raise SystemExit(f"同链接内文案不一致：{key} / {n}")
        if kw:
            v = str(r[idx["关键词"]] or "").strip() if "关键词" in idx else ""
            c = str(r[idx["250词"]] or "").strip() if "250词" in idx else ""
            if v:
                d["kw"].add(v)
            if c:
                d["c250"].add(c)
    return links


def _add(issues, lv, sku, field, rule, detail):
    issues.append(dict(level=lv, sku=sku, field=field, rule=rule, detail=detail))


def _style_ctx(style, spec):
    """从可选 copy_style 解析两层覆盖上下文（style=None 时保持 100% 原始行为）。"""
    if not style:
        return {
            "active": False,
            "t_lo": spec["title_lo"] if spec else TITLE_LO,
            "t_max": spec["title_hi"] if spec else TITLE_MAX,
            "t_repeat": TITLE_REPEAT_MAX,
            "crowd_first": TITLE_CROWD_FRONT_IF_PRESENT,
            "allow_size_system": False,
            "hl_enabled": spec["highlight_enabled"] if spec else True,
            "hl_lo": spec["hl_lo"] if spec and spec["highlight_enabled"] else HL_LO,
            "hl_max": spec["hl_hi"] if spec and spec["highlight_enabled"] else HL_MAX,
            "hl_parts": HL_PARTS,
            "hl_format": "comma_phrases",
            "b_lo": spec["bullet_lo"] if spec else BULLET_LO,
            "b_hi": spec["bullet_hi"] if spec else BULLET_HI,
            "header_style": "colon",
            "clause_style": "semicolon",
            "b5_mode": "lieferumfang",
            "b5_header": spec["bullet5_header"] if spec else "Lieferumfang:",
            "forbid_dedicated": True,
            "allow_words": set(),
            "ack_risks": set(),
            "off_t_max": spec["title_hi"] if spec else TITLE_MAX,
            "off_hl_max": 125,
            "off_b_max": spec["bullet_hi"] if spec else BULLET_HI,
        }
    st_t = style.get("title") or {}
    st_hl = style.get("highlight") or {}
    st_b = style.get("bullets") or {}
    st_lex = style.get("lexicon") or {}
    ack = set((style.get("platform_overrides") or {}).get("acknowledged_risks") or [])
    off = (style.get("_meta") or {}).get("site_official_limits") or {}
    off_t_max = int(off.get("title_max") or (spec["title_hi"] if spec else TITLE_MAX))
    off_b_max = int(off.get("bullet_max") or (spec["bullet_hi"] if spec else BULLET_HI))
    b5_mode = str(st_b.get("bullet5_mode") or "lieferumfang")
    b5_hdr = str(st_b.get("bullet5_custom_header") or "") if b5_mode == "custom" else str(st_b.get("default_bullet5_header") or (spec["bullet5_header"] if spec else "Lieferumfang:"))
    return {
        "active": True,
        "t_lo": int(st_t.get("lo") if st_t.get("lo") is not None else (spec["title_lo"] if spec else TITLE_LO)),
        "t_max": int(st_t.get("hi") if st_t.get("hi") is not None else off_t_max),
        "t_repeat": int(st_t.get("max_word_repeat", TITLE_REPEAT_MAX)),
        "crowd_first": bool(st_t.get("crowd_first", TITLE_CROWD_FRONT_IF_PRESENT)),
        "allow_size_system": bool(st_t.get("allow_size_system", False)),
        "hl_enabled": bool(st_hl.get("enabled") if st_hl.get("enabled") is not None else (spec["highlight_enabled"] if spec else True)),
        "hl_lo": int(st_hl.get("lo") if st_hl.get("lo") is not None else HL_LO),
        "hl_max": int(st_hl.get("hi") if st_hl.get("hi") is not None else HL_MAX),
        "hl_parts": (int(st_hl.get("min_parts", HL_PARTS[0])), int(st_hl.get("max_parts", HL_PARTS[1]))),
        "hl_format": str(st_hl.get("format") or "comma_phrases"),
        "b_lo": int(st_b.get("item_min") if st_b.get("item_min") is not None else (spec["bullet_lo"] if spec else BULLET_LO)),
        "b_hi": int(st_b.get("item_max") if st_b.get("item_max") is not None else off_b_max),
        "header_style": str(st_b.get("header_style") or "colon"),
        "clause_style": str(st_b.get("clause_style") or "semicolon"),
        "b5_mode": b5_mode,
        "b5_header": b5_hdr,
        "forbid_dedicated": bool(st_b.get("forbid_dedicated_fields", True)),
        "allow_words": {str(w).strip().lower() for w in (st_lex.get("allow_words") or []) if str(w).strip()},
        "ack_risks": ack,
        "off_t_max": off_t_max,
        "off_hl_max": 125,
        "off_b_max": off_b_max,
    }


def check_title(issues, sku, t, parent=True, brand="", site=None, style=None):
    spec = get_site_copy_spec(site=site) if site is not None else None
    sc = _style_ctx(style, spec)
    t_max = sc["t_max"]
    t_lo = sc["t_lo"]
    lang = spec["language"] if spec else "de"
    crowds = spec["crowd_words"] if spec else TITLE_CROWDS
    stopwords = spec["stopwords"] if spec else FUNC_WORDS
    is_ja = str(lang).lower().startswith("ja")
    allow_promo = "allow_promo_or_subjective" in sc["ack_risks"]
    allow_amp = "allow_ampersand" in sc["ack_risks"]
    n = len(t)
    if n > t_max:
        _add(issues, "BLOCKER", sku, "标题", f"官方≤{t_max}字符", f"{n}: {t}")
    elif n > sc["off_t_max"] and "title_max_exceeded" in sc["ack_risks"]:
        _add(issues, "WARN", sku, "标题", f"[用户确认风险降级] 超出官方上限{sc['off_t_max']}", f"{n}: {t}")
    if n < t_lo:
        _add(issues, "WARN", sku, "标题", f"我方口径{t_lo}–{t_max}", f"{n}: {t}")
    bad = [c for c in t if c in BAD_TITLE_CHARS and not (allow_amp and c == "&")]
    if bad:
        _add(issues, "BLOCKER", sku, "标题", "禁特殊字符", f"{bad}: {t}")
    elif allow_amp and "&" in t:
        _add(issues, "WARN", sku, "标题", "[用户确认风险降级] 含 & 符号", t)
    raw_cnt_toks = _TOKS_RE.findall(t.lower()) if is_ja else toks(t, language=lang)
    cnt = collections.Counter(raw_cnt_toks)
    over = {w: c for w, c in cnt.items() if c > sc["t_repeat"] and w not in stopwords}
    if over:
        _add(issues, "BLOCKER", sku, "标题", f"同一词≤{sc['t_repeat']}次", f"{over}: {t}")
    if not is_ja and t.isupper():
        _add(issues, "BLOCKER", sku, "标题", "禁全大写", t)
    if sc["crowd_first"] and not is_ja:
        crowds_low = {c.lower() for c in crowds}
        words = [w.strip(",.;:!?–—-\"'()").lower() for w in t.split() if w.strip(",.;:!?–—-\"'()")]
        present_crowds = [w for w in words if w in crowds_low]
        start_idx = len(toks(brand, language=lang)) if brand else 0
        if present_crowds and (start_idx >= len(words) or words[start_idx] not in crowds_low):
            _add(issues, "WARN", sku, "标题", "标题含人群词建议前置", f"{present_crowds}: {t[:40]}")
    for w in toks(t, language=lang):
        if w in TIME_WORDS:
            if allow_promo and w in sc["allow_words"]:
                _add(issues, "WARN", sku, "标题", "[用户确认风险降级] 豁免促销/时效词", w)
            else:
                _add(issues, "BLOCKER", sku, "标题", "禁促销/时效词", w)
        if w in SUBJ_WORDS:
            if allow_promo and w in sc["allow_words"]:
                _add(issues, "WARN", sku, "标题", "[用户确认风险降级] 豁免主观/绝对化词", w)
            else:
                _add(issues, "BLOCKER", sku, "标题", "禁主观/绝对化词", w)
        if w in BRAND_WORDS and w not in sc["allow_words"]:
            _add(issues, "BLOCKER", sku, "标题", "禁第三方品牌词", w)
    for bp in find_brand_phrases(t):
        _add(issues, "BLOCKER", sku, "标题", "禁第三方品牌词", bp)
    for ph in find_abs_phrases(t):
        if allow_promo and ph.lower() in sc["allow_words"]:
            _add(issues, "WARN", sku, "标题", "[用户确认风险降级] 豁免绝对化用语", ph)
        else:
            _add(issues, "BLOCKER", sku, "标题", "禁绝对化用语(口径)", ph)
    for lv, rule, hit in find_eu_claim_issues(t, language=lang):
        _add(issues, lv, sku, "标题", rule, hit)
    if "FSA" in t or "HSA" in t:
        _add(issues, "BLOCKER", sku, "标题", "禁FSA/HSA", t)
    m = NUM_WORDS.search(t)
    if m:
        _add(issues, "BLOCKER", sku, "标题", "数字用阿拉伯数字", m.group())
    m = MEASURE.search(t)
    if m:
        _add(issues, "WARN", sku, "标题", "不写尺寸/重量", m.group())
    if not sc["allow_size_system"]:
        m = SIZE_SYSTEM_RE.search(t)
        if m:
            _add(issues, "BLOCKER", sku, "标题", "标题不写尺码体系词(大码/Plus Size 归亮点与关键词)", m.group())
    if parent:
        ct = set(toks(t, language=lang))
        if lang == "de" and ct & COLORS:
            _add(issues, "WARN", sku, "标题", "父体不放颜色", str(ct & COLORS))
        if ct & EXPLICIT_SIZES:
            _add(issues, "WARN", sku, "标题", "父体不放尺码", str(ct & EXPLICIT_SIZES))
    if not is_ja:
        low = [w for w in re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß]+", t) if w[0].islower() and w.lower() not in stopwords]
        if low:
            _add(issues, "INFO", sku, "标题", "实词首字母大写", str(low))


def check_hl(issues, sku, hl, title="", site=None, style=None):
    spec = get_site_copy_spec(site=site) if site is not None else None
    sc = _style_ctx(style, spec)
    if not sc["hl_enabled"] and not str(hl or "").strip():
        return
    hl_max = sc["hl_max"]
    hl_lo = sc["hl_lo"]
    hl_parts_rng = sc["hl_parts"]
    allow_promo = "allow_promo_or_subjective" in sc["ack_risks"]
    lang = spec["language"] if spec else "de"
    n = len(hl)
    if n > hl_max:
        _add(issues, "BLOCKER", sku, "亮点", f"官方≤{hl_max}字符", f"{n}: {hl}")
    elif n > sc["off_hl_max"] and "highlight_max_exceeded" in sc["ack_risks"]:
        _add(issues, "WARN", sku, "亮点", f"[用户确认风险降级] 超出官方上限{sc['off_hl_max']}", f"{n}: {hl}")
    if sc["hl_format"] != "sentence":
        parts = [x.strip() for x in hl.split(",") if x.strip()]
        if "," not in hl:
            _add(issues, "BLOCKER", sku, "亮点", "逗号分隔短语", hl)
        if not (hl_parts_rng[0] <= len(parts) <= hl_parts_rng[1]):
            _add(issues, "WARN", sku, "亮点", f"口径{hl_parts_rng[0]}–{hl_parts_rng[1]}个逗号短语", f"{len(parts)}个: {hl}")
        if hl.rstrip().endswith("."):
            _add(issues, "WARN", sku, "亮点", "短语式非完整句(无句号)", hl)
        if any(c in hl for c in BAD_HL_PUNCT):
            _add(issues, "WARN", sku, "亮点", "避免装饰标点", hl)
        if lang == "de" and SENTENCE_VERBS.search(hl):
            _add(issues, "WARN", sku, "亮点", "非完整句", hl)
    for w in toks(hl, language=lang):
        if w in TIME_WORDS or w in SUBJ_WORDS or w in BRAND_WORDS:
            if w in sc["allow_words"] and (allow_promo or w in BRAND_WORDS):
                _add(issues, "WARN", sku, "亮点", "[用户确认风险降级] 豁免词汇", w)
            else:
                _add(issues, "BLOCKER", sku, "亮点", "禁促销/主观/品牌词", w)
    for bp in find_brand_phrases(hl):
        _add(issues, "BLOCKER", sku, "亮点", "禁第三方品牌词", bp)
    for ph in find_abs_phrases(hl):
        if allow_promo and ph.lower() in sc["allow_words"]:
            _add(issues, "WARN", sku, "亮点", "[用户确认风险降级] 豁免绝对化用语", ph)
        else:
            _add(issues, "BLOCKER", sku, "亮点", "禁绝对化用语(口径)", ph)
    for lv, rule, hit in find_eu_claim_issues(hl, language=lang):
        _add(issues, lv, sku, "亮点", rule, hit)
    if hl == title:
        _add(issues, "BLOCKER", sku, "亮点", "不整句复读标题", hl)
    if not (hl_lo <= n <= hl_max):
        _add(issues, "INFO", sku, "亮点", f"口径一般{hl_lo}–{hl_max}字符", f"{n}字符")


_SIZE_TABLE_HINTS = {
    "de": ("Größentabelle", "Maßtabelle"),
    "en": ("size chart", "size guide"),
    "fr": ("guide des tailles", "tableau des tailles"),
    "it": ("tabella delle taglie", "guida alle taglie"),
    "es": ("tabla de tallas", "guía de tallas"),
    "ja": ("サイズ表",),
}


def check_bullets(issues, sku, b, full=None, title="", site=None, style=None):
    spec = get_site_copy_spec(site=site) if site is not None else None
    sc = _style_ctx(style, spec)
    b_lo = sc["b_lo"]
    b_hi = sc["b_hi"]
    b5_header = sc["b5_header"]
    lang = spec["language"] if spec else "de"
    is_ja = str(lang).lower().startswith("ja")
    allow_promo = "allow_promo_or_subjective" in sc["ack_risks"]
    allow_amp = "allow_ampersand" in sc["ack_risks"]
    if full is not None and full != "<br><br>".join(b):
        _add(issues, "BLOCKER", sku, "五点描述(完整)", "与五点1–5拼接不一致",
             f'len {len(full)} vs {len("<br><br>".join(b))}')
    for i, x in enumerate(b, 1):
        field = f"五点{i}"
        if not x:
            _add(issues, "BLOCKER", sku, field, "必填", "空")
            continue
        n = len(x)
        if n > b_hi:
            _add(issues, "BLOCKER", sku, field, f"官方≤{b_hi}字符", str(n))
        elif n > sc["off_b_max"] and "bullet_max_exceeded" in sc["ack_risks"]:
            _add(issues, "WARN", sku, field, f"[用户确认风险降级] 超出官方上限{sc['off_b_max']}", str(n))
        if n < b_lo:
            _add(issues, "WARN", sku, field, f"口径内部下限{b_lo}字符", str(n))
        if not is_ja and not x[0].isupper() and sc["header_style"] != "bracket":
            _add(issues, "BLOCKER", sku, field, "大写字母开头", x[:40])
        if sc["header_style"] == "colon" and ": " not in x and (not is_ja or "：" not in x):
            _add(issues, "WARN", sku, field, "小标题: 描述", x[:40])
        elif sc["header_style"] == "bracket" and not re.match(r"^【[^【】]+】", x):
            _add(issues, "WARN", sku, field, "【小标题】描述", x[:40])
        if sc["clause_style"] != "sentence" and x.rstrip().endswith("."):
            _add(issues, "WARN", sku, field, "句末无标点", x[-40:])
        bad_syms = [c for c in x if c in BAD_BULLET_SYMS and not (allow_amp and c == "&")]
        if bad_syms:
            _add(issues, "BLOCKER", sku, field, "禁特殊符号", bad_syms)
        elif allow_amp and "&" in x:
            _add(issues, "WARN", sku, field, "[用户确认风险降级] 含 & 符号", x[:40])
        ded_rules = ((ABBREV, "禁缩写"),) if not sc["forbid_dedicated"] else (
            (CARE, "禁重复护理说明"), (COMP, "禁重复面料成分"), (ORIGIN, "禁重复原产国"), (ABBREV, "禁缩写")
        )
        for rx, rule in ded_rules:
            m = rx.search(x)
            if m:
                _add(issues, "BLOCKER", sku, field, rule, m.group())
        for bp in find_brand_phrases(x):
            _add(issues, "BLOCKER", sku, field, "禁第三方品牌词", bp)
        for ph in find_abs_phrases(x):
            if allow_promo and ph.lower() in sc["allow_words"]:
                _add(issues, "WARN", sku, field, "[用户确认风险降级] 豁免绝对化用语", ph)
            else:
                _add(issues, "BLOCKER", sku, field, "禁绝对化用语(口径)", ph)
        for lv, rule, hit in find_eu_claim_issues(x, language=lang):
            _add(issues, lv, sku, field, rule, hit)
        if "http" in x.lower() or "@" in x or "www." in x.lower():
            _add(issues, "BLOCKER", sku, field, "禁网址/联系方式", x[-60:])
        m = GUARANTEE.search(x)
        if m:
            _add(issues, "WARN", sku, field, "禁退款保证/ASIN", x[-60:])
        if not is_ja and x.isupper():
            _add(issues, "BLOCKER", sku, field, "禁全大写", x[:40])
    b5 = b[-1]
    if sc["b5_mode"] == "lieferumfang":
        if not b5.startswith(b5_header) and (not is_ja or not b5.startswith(b5_header.rstrip(":") + "：")):
            _add(issues, "WARN", sku, "五点5", f"统一 {b5_header} 开头", b5[:50])
        if lang == "de" and UNINCLUDED.search(b5):
            _add(issues, "BLOCKER", sku, "五点5", "不点名未含的其他商品", b5[:80])
        hints = _SIZE_TABLE_HINTS.get(str(lang).lower(), _SIZE_TABLE_HINTS["de"])
        if not any(h.lower() in b5.lower() for h in hints):
            _add(issues, "INFO", sku, "五点5", "提醒按尺码表核对", b5[:60])
    elif sc["b5_mode"] == "custom" and b5_header:
        b5_clean = b5_header.strip().strip(":：【】")
        if b5_clean and b5_clean.lower() not in b5.lower():
            _add(issues, "WARN", sku, "五点5", f"统一自定义 {b5_clean} 开头", b5[:50])
    heads = [re.split(r"[:：]", x, maxsplit=1)[0].strip() for x in b if (":" in x or "：" in x)]
    dh = [h for h, c in collections.Counter(heads).items() if c > 1]
    if dh:
        _add(issues, "WARN", sku, "五点", "小标题重复", str(dh))
    # v2.22 收敛版意图长尾校验（仅正文、归一词根，柔和 WARN / 0 条 INFO）
    if lang == "de":
        it = count_intent_bullets(b, title)
        bad = []
        if it["parts"] > INTENT_BULLET_MAX:
            bad.append(f"承载条数 {it['parts']}>{INTENT_BULLET_MAX}")
        if it["max_per"] > INTENT_PER_BULLET_MAX:
            bad.append(f"单条最多 {it['max_per']} 个>{INTENT_PER_BULLET_MAX}")
        if it["dup"]:
            bad.append("跨条重复 " + "、".join(it["dup"]))
        if bad:
            _add(issues, "WARN", sku, "五点", "意图长尾超配", "; ".join(bad))
        elif it["parts"] == 0:
            _add(issues, "INFO", sku, "五点", "无意图长尾位(可选)", f"0/{INTENT_BULLET_MAX}")
        if it["echo"]:
            _add(issues, "WARN", sku, "五点", "带长尾那条整条复述标题", f"{it['echo']} 条")


# =====================================================================
# 高转化文案质量诊断与 6 维 100 分评分引擎（v2.19）
# =====================================================================

ATTR_CONFLICT_PAIRS = (
    (
        "袖长冲突(短袖vs长袖)",
        r"(?<![a-zäöüß])(kurzarm|kurzärmel\w*|halbarm)(?![a-zäöüß])",
        r"(?<![a-zäöüß])(langarm|langärmel\w*)(?![a-zäöüß])",
    ),
    (
        "袖长冲突(3/4袖vs半袖/短袖/无袖)",
        r"(?<![a-zäöüß0-9])(3/4[\s\-]?arm|dreiviertel[\s\-]?arm|dreiviertel[\s\-]?ärmel\w*)(?![a-zäöüß])",
        r"(?<![a-zäöüß])(halbarm|kurzarm|kurzärmel\w*|ärmellos\w*)(?![a-zäöüß])",
    ),
    (
        "袖长冲突(无袖vs有袖)",
        r"(?<![a-zäöüß])(ärmellos\w*)(?![a-zäöüß])",
        r"(?<![a-zäöüß])(langarm|langärmel\w*|kurzarm|kurzärmel\w*|halbarm)(?![a-zäöüß])",
    ),
    (
        "领型冲突(V领vs圆领/高领)",
        r"(?<![a-zäöüß])(v[\s\-]?ausschnitt|v[\s\-]?neck)(?![a-zäöüß])",
        r"(?<![a-zäöüß])(rundhals\w*|rollkragen)(?![a-zäöüß])",
    ),
    (
        "版型冲突(修身vs宽松/阔腿)",
        r"(?<![a-zäöüß])(eng\s+anliegend\w*|slim[\s\-]?fit|figurbetont\w*)(?![a-zäöüß])",
        r"(?<![a-zäöüß])(weit\s+geschnitten\w*|baggy|oversize\w*|locker\s+fall\w*|weit\s+fall\w*)(?![a-zäöüß])",
    ),
)
_ATTR_CONFLICT_RES = [
    (label, re.compile(p1, re.I), re.compile(p2, re.I))
    for label, p1, p2 in ATTR_CONFLICT_PAIRS
]


def find_attr_contradictions(text):
    """检测标题或单条短语内直接矛盾的属性词组合，返回 [(label, hit1, hit2), ...]。"""
    s = str(text or "")
    hits = []
    for label, rx1, rx2 in _ATTR_CONFLICT_RES:
        m1 = rx1.search(s)
        m2 = rx2.search(s)
        if m1 and m2:
            hits.append((label, m1.group(0), m2.group(0)))
    return hits


COLOR_LEAK_RE = re.compile(
    r"(?<![a-zäöüß])("
    r"schwarz(?:e|er|es|en|em)?|weiß(?:e|er|es|en|em)?|weiss(?:e|er|es|en|em)?|"
    r"silber(?:ne|ner|nes|nen|nem|farben\w*)?|gold(?:ene|ener|enes|enen|enem|farben\w*)?|"
    r"rot(?:e|er|es|en|em)?|blau(?:e|er|es|en|em)?|grün(?:e|er|es|en|em)?|"
    r"gruen(?:e|er|es|en|em)?|grau(?:e|er|es|en|em)?|braun(?:e|er|es|en|em)?|"
    r"rosé\w*|rosa|pink|lila|beige|champagner|kupferfarben\w*|bronzen\w*|"
    r"anthrazit\w*|türkis\w*|tuerkis\w*|bordeaux\w*|orange|"
    r"marineblau\w*|dunkelblau\w*|hellblau\w*|weinrot\w*|dunkelrot\w*|dunkelgrün\w*"
    r")(?![a-zäöüß])",
    re.I,
)

# 标题内同义词重复检测（防止 3/4-Arm 与 Dreiviertelarm 等紧邻堆词）
TITLE_SYNONYM_PAIRS = (
    (
        "同义词重复(3/4-Arm vs Dreiviertelarm)",
        r"(?<![a-zäöüß0-9])3/4[\s\-]?arm(?![a-zäöüß])",
        r"(?<![a-zäöüß])dreiviertel[\s\-]?(?:arm|ärmel\w*)(?![a-zäöüß])",
    ),
    (
        "同义词重复(Kurzarm vs Kurzärmelig)",
        r"(?<![a-zäöüß])kurzarm(?![a-zäöüß])",
        r"(?<![a-zäöüß])kurzärmel\w*(?![a-zäöüß])",
    ),
    (
        "同义词重复(Langarm vs Langärmelig)",
        r"(?<![a-zäöüß])langarm(?![a-zäöüß])",
        r"(?<![a-zäöüß])langärmel\w*(?![a-zäöüß])",
    ),
    (
        "同义词重复(V-Ausschnitt vs V-Neck)",
        r"(?<![a-zäöüß])v[\s\-]?ausschnitt(?![a-zäöüß])",
        r"(?<![a-zäöüß])v[\s\-]?neck(?![a-zäöüß])",
    ),
    (
        "同义词重复(Rundhals vs Rundhalsausschnitt)",
        r"(?<![a-zäöüß])rundhals(?![a-zäöüß])",
        r"(?<![a-zäöüß])rundhalsausschnitt(?![a-zäöüß])",
    ),
    (
        "同义词重复(Große Größen vs Plus Size)",
        r"(?<![a-zäöüß])große\s+größen(?![a-zäöüß])",
        r"(?<![a-zäöüß])plus[\s\-]?size(?![a-zäöüß])",
    ),
    (
        "同义词重复(Ärmellos vs Ohne Ärmel)",
        r"(?<![a-zäöüß])ärmellos\w*(?![a-zäöüß])",
        r"(?<![a-zäöüß])ohne\s+ärmel(?![a-zäöüß])",
    ),
)
_TITLE_SYNONYM_RES = [(lbl, re.compile(p1, re.I), re.compile(p2, re.I)) for lbl, p1, p2 in TITLE_SYNONYM_PAIRS]


def find_title_synonym_dups(text):
    """检测标题内同义词重复，返回 [(label, hit1, hit2), ...]。"""
    s = str(text or "")
    return [(lbl, m1.group(0), m2.group(0))
            for lbl, rx1, rx2 in _TITLE_SYNONYM_RES
            for m1, m2 in [(rx1.search(s), rx2.search(s))] if m1 and m2]


# 裸欧码数字 / 尺码词（用于词池与后台 Search Terms 清洗）
BARE_SIZE_RE = re.compile(
    r"(?<![a-zäöüß0-9])(?:[3-5][02468]|60|xxs|xs|s|m|l|xl|xxl|xxxl|2xl|3xl|4xl|5xl|6xl)(?![a-zäöüß0-9])",
    re.I,
)
_ST_STOPWORDS = {
    "der", "die", "das", "den", "dem", "des", "ein", "eine", "einen", "einem", "einer",
    "und", "oder", "aber", "mit", "für", "fur", "von", "zu", "zum", "zur", "im", "in",
    "am", "an", "auf", "aus", "bei", "nach", "über", "ueber", "unter", "vor", "ohne",
    "for", "with", "and", "the", "of", "to", "a", "by",
}
_ST_JUNK_TOKENS = {"arm", "str", "gr", "cm", "mm", "kg", "pcs", "stk", "set"}


COLOR_FILTER_RE = re.compile(
    r"((?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß])(?:"
    # DE
    r"schwarz(?:e|er|es|en|em)?|weiß(?:e|er|es|en|em)?|weiss(?:e|er|es|en|em)?|"
    r"silber(?:ne|ner|nes|nen|nem|farben\w*)?|gold(?:ene|ener|enes|enen|enem|farben\w*)?|"
    r"rot(?:e|er|es|en|em)?|blau(?:e|er|es|en|em)?|grün(?:e|er|es|en|em)?|"
    r"gruen(?:e|er|es|en|em)?|grau(?:e|er|es|en|em)?|braun(?:e|er|es|en|em)?|"
    r"rosé\w*|rosa|pink|lila|beige|champagner|kupferfarben\w*|bronzen\w*|"
    r"anthrazit\w*|türkis\w*|tuerkis\w*|bordeaux\w*|orange|"
    r"marineblau\w*|dunkelblau\w*|hellblau\w*|weinrot\w*|dunkelrot\w*|dunkelgrün\w*|"
    # EN
    r"black|white|red|blue|green|grey|gray|brown|yellow|purple|navy|silver|gold|"
    r"maroon|burgundy|khaki|olive|teal|coral|"
    # FR
    r"noir(?:e|es|s)?|blanc(?:he|hes|s)?|rouge(?:s)?|bleu(?:e|es|s)?|vert(?:e|es|s)?|"
    r"gris(?:e|es)?|marron|jaune(?:s)?|violet(?:te|tes|s)?|dor[eé](?:e|es|s)?|argent[eé](?:e|es|s)?|"
    # IT
    r"ner[oaie]|bianc[oa]|bianch[ei]|ross[oaie]|blu|verd[ei]|grigi[oaie]|marron[ei]|"
    r"giall[oaie]|viola|arancion[ei]|argent[oa]|dorat[oaie]|"
    # ES
    r"negr[oa]s?|blanc[oa]s?|roj[oa]s?|azul(?:es)?|verdes?|grises?|marr[oó]n|"
    r"amarill[oa]s?|morad[oa]s?|rosad[oa]s?|naranjas?|platead[oa]s?|dorad[oa]s?"
    r")(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß])"
    # JA（仅匹配明确多字颜色词，避免无边界单汉字误杀赤ちゃん/空白/明白/青春/紫外線/黒板/お茶）
    r"|ブラック|ホワイト|レッド|ブルー|グリーン|グレー|ブラウン|イエロー|パープル|"
    r"ネイビー|ベージュ|ピンク|オレンジ|シルバー|ゴールド|カーキ|ワインレッド|アイボリー|"
    r"黒色|白色|赤色|青色|緑色|茶色|黄色|紫色|紺色|灰色|水色|桃色)",
    re.I,
)


def is_clean_model_kw(kw, multi_color=True, language=None):
    """判断关键词是否适合作为多色大链接的 Modellname（不含具体颜色与裸欧码数字）。"""
    s = str(kw or "").strip()
    if not s:
        return False
    is_de = (language is None or str(language).lower().startswith("de"))
    if multi_color and is_de and COLOR_LEAK_RE.search(s):
        return False
    if re.search(r"(?<![a-zäöüß0-9])(?:3[2468]|4[02468]|5[02468]|60)(?![a-zäöüß0-9])", s):
        return False
    return True


def clean_st_tokens(words, exclude_text="", max_bytes=249, strip_colors_sizes=True,
                    extra_words=None, target_min_bytes=None, banned_tokens=None, language=None):
    """逐 SKU 两段式构建洁净高密度后台 Search Terms（优先本类反查词池，不足目标下限时补充同品类扩展长尾词根）。"""
    lang = language or "de"
    is_ja = str(lang).lower().startswith("ja")
    min_tok_len = 2 if is_ja else 3
    if target_min_bytes is None:
        target_min_bytes = 400 if max_bytes >= 500 else B250_LO
    excl_raw_toks = _TOKS_RE.findall(str(exclude_text or "").lower()) if is_ja else toks(exclude_text, language=lang)
    excl_roots = {stem_de(w, language=lang) for w in excl_raw_toks if len(w) >= min_tok_len and w not in _ST_STOPWORDS}
    excl_nospace = re.sub(r"\s+", "", str(exclude_text or "").lower()) if is_ja else ""
    banned = {str(x).strip().lower() for x in (banned_tokens or ()) if str(x).strip()}
    seen_words, seen_roots = set(), set()

    def extract_clean(phrase_list):
        out = []
        for phrase in (phrase_list or ()):
            raw = re.sub(r"[-_/.,;:!?()\"'&]+", " ", str(phrase or "").lower())
            for tok in raw.split():
                tok = tok.strip()
                if not tok or len(tok) < min_tok_len:
                    continue
                if tok in _ST_STOPWORDS or tok in _ST_JUNK_TOKENS or tok in banned:
                    continue
                if tok in BRAND_WORDS or tok in TIME_WORDS or tok in SUBJ_WORDS:
                    continue
                if re.fullmatch(r"\d+", tok):
                    continue
                if find_brand_phrases(tok) or find_eu_claim_issues(tok, language=lang):
                    continue
                if strip_colors_sizes:
                    if COLOR_FILTER_RE.fullmatch(tok) or COLOR_LEAK_RE.fullmatch(tok):
                        continue
                    if BARE_SIZE_RE.fullmatch(tok):
                        continue
                rt = stem_de(tok, language=lang)
                if tok in seen_words or rt in seen_roots or rt in excl_roots:
                    continue
                if is_ja and excl_nospace and tok in excl_nospace:
                    continue
                seen_words.add(tok)
                seen_roots.add(rt)
                out.append(tok)
        return out

    kept_primary = extract_clean(words)
    cur = ""
    for tok in kept_primary:
        cand = f"{cur} {tok}".strip()
        if len(cand.encode("utf-8")) <= max_bytes:
            cur = cand
    # 第二段：不足 max_bytes（尤其 < target_min_bytes）时从同品类专属扩展词补满尾隙
    if extra_words and len(cur.encode("utf-8")) < max_bytes:
        kept_extra = extract_clean(extra_words)
        for tok in kept_extra:
            cand = f"{cur} {tok}".strip()
            if len(cand.encode("utf-8")) <= max_bytes:
                cur = cand
    return cur


def find_color_leaks(text, language=None):
    """检测多色父体文案中泄露的具体德语颜色词及其形容词变格/复合色词（仅德语启用，避免误伤非德语站点）。"""
    if language is not None and not str(language).lower().startswith("de"):
        return []
    s = str(text or "")
    found, seen = [], set()
    for m in COLOR_LEAK_RE.finditer(s):
        w = m.group(0)
        wl = w.lower()
        if wl not in seen:
            seen.add(wl)
            found.append(w)
    return found


_NEG_FRAMING_RE = re.compile(
    r"(?<![a-zäöüß])("
    r"unelastisch\w*|nicht\s+dehnbar\w*|nicht\s+elastisch\w*|kaum\s+dehnbar\w*|"
    r"ohne\s+stretch(?:\-?anteil)?|kein(?:en|em)?\s+stretch|"
    r"steif(?:e|er|es|en|em)?|"
    r"kratz(?:t|en|ig\w*|end\w*)?|fällt\s+klein|eng\s+geschnitten\w*|"
    r"hart(?:e|er|es|en|em)?"
    r")(?![a-zäöüß])",
    re.I,
)
_NEG_RELIEF_PREFIX_RE = re.compile(
    r"(vermeidet|verhindert|ohne|kein(?:e|er|es|en|em)?|nicht|statt|"
    r"mindert|reduziert|gegen|schützt\s+(?:\S+\s+)?vor|schutz\s+vor|nie)"
    r"(?:\s+(?:ein(?:e|en|es|em)?|unangenehm\w*|lästig\w*|stark\w*|zu))*\s*$",
    re.I,
)


def find_negative_framing(text):
    """检测负向劝退表达（豁免 'vermeidet Kratzen' / 'ohne steifes Gefühl' 等正向痛点消除句式）。"""
    s = str(text or "")
    hits = []
    for m in _NEG_FRAMING_RE.finditer(s):
        prefix = s[max(0, m.start() - 36):m.start()]
        if _NEG_RELIEF_PREFIX_RE.search(prefix):
            continue
        hits.append(m.group(0))
    return hits


AI_CLICHE_PATTERNS = (
    "überzeugt mit", "rundet das", "sorgt für", "verleiht", "bietet", "kombiniert", "begleitet",
)
PADDING_TAILS = (
    "einzeln verpackt geliefert",
    "sorgfältig verpackt für den versand",
    "ordentlich verpackt für den versand",
    "vielseitig kombinierbar",
    "pflegeleichte oberfläche",
)
TITLE_FILLER_TAILS = {"chic", "locker", "leger", "bequem", "schick", "modisch", "trendig", "edel", "toll"}
_BENEFIT_MARKERS_RE = re.compile(
    r"(?<![a-zäöüß])(abend|party|club|dinner|büro|alltag|urlaub|silvester|konzert|hochzeit|"
    r"empfang|gala|feier\w*|strand|reißverschluss|knopfleiste|kordelzug|taschen|überzuziehen|"
    r"schlupf\w*|blazer|jeans|rock|boots|pumps|sneaker\w*|heels|cardigan|bewegungsfreiheit|"
    r"freiheit|ausschnitt|schnitt|silhouett\w*|taillen\w*|träger\w*|futter|innenseite)(?![a-zäöüß])",
    re.I,
)


def count_ai_cliches(text):
    low = str(text or "").lower()
    return sum(low.count(p) for p in AI_CLICHE_PATTERNS)


def find_padding_tails(text):
    low = str(text or "").lower()
    return [p for p in PADDING_TAILS if p in low]


def _content_toks(text):
    return {w for w in toks(text) if w not in FUNC_WORDS and len(w) >= 3}


def _jaccard(s1, s2):
    if not s1 and not s2:
        return 0.0
    return len(s1 & s2) / max(1, len(s1 | s2))


def _grade_of(score):
    if score >= 90:
        return "S"
    if score >= 80:
        return "A"
    if score >= 70:
        return "B"
    if score >= 60:
        return "C"
    return "D"


def score_listing_batch(links, kw_cov_map=None, site=None):
    """对整批链接执行 6 维 100 分转化质量评分（v2.19，支持多站点口径）。

    支持 links 的 value 两种键名：
      - 表格聚合版：{'德语标题', '德语亮点', 'b': [b1..b5], 'multi_color'?: bool}
      - JSON 校验版：{'title', 'hl'/'highlight', 'b': [b1..b5], 'multi_color'?: bool}
    """
    spec = get_site_copy_spec(site=site) if site is not None else None
    t_lo = spec["title_lo"] if spec else TITLE_LO
    t_max = spec["title_hi"] if spec else TITLE_MAX
    hl_enabled = spec["highlight_enabled"] if spec else True
    hl_lo = spec["hl_lo"] if spec else HL_LO
    hl_max = spec["hl_hi"] if spec else HL_MAX
    b250_lo = spec["b250_lo"] if spec else B250_LO
    b250_max = spec["b250_max"] if spec else B250_MAX
    b5_hdr_low = (spec["bullet5_header"] if spec else "Lieferumfang:").rstrip(":：").strip().lower()
    lang = spec["language"] if spec else "de"
    crowds = spec["crowd_words"] if spec else TITLE_CROWDS
    is_de = str(lang).lower().startswith("de")
    is_ja = str(lang).lower().startswith("ja")
    hints = _SIZE_TABLE_HINTS.get(str(lang).lower(), _SIZE_TABLE_HINTS["de"])

    kw_cov_map = kw_cov_map or {}
    norm = {}
    for sku, d in links.items():
        t = str(d.get("title") if "title" in d else (d.get("德语标题") or ""))
        hl = str(d.get("hl") if "hl" in d else (d.get("highlight") if "highlight" in d else (d.get("德语亮点") or "")))
        b = list(d.get("b") or [])
        multi_color = bool(d.get("multi_color", True))
        norm[sku] = {"t": t, "hl": hl, "b": b, "multi_color": multi_color, "raw": d}

    skus = sorted(norm.keys())
    n_total = max(1, len(skus))

    # 1) 批量去重统计：完全重复标题 / 高相似标题 / 重复非 Lieferumfang 小标题 / 跨款重复分句
    title_groups = collections.defaultdict(list)
    title_sets = {}
    hdr_cnt = collections.Counter()
    clause_cnt = collections.Counter()
    for sku in skus:
        t = norm[sku]["t"]
        title_groups[t.strip()].append(sku)
        title_sets[sku] = _content_toks(t)
        for bx in norm[sku]["b"]:
            if ":" in bx or "：" in bx:
                hd = re.split(r"[:：]", bx, maxsplit=1)[0].strip()
                if hd.lower() != b5_hdr_low:
                    hdr_cnt[hd] += 1
                body = re.split(r"[:：]", bx, maxsplit=1)[1]
                for cl in body.split(";"):
                    cln = cl.strip()
                    if len(cln) >= 18:
                        clause_cnt[cln] += 1

    exact_dup_titles = {t: s_list for t, s_list in title_groups.items() if t and len(s_list) > 1}
    exact_dup_skus = {s for s_list in exact_dup_titles.values() for s in s_list}
    near_dup_pairs = []
    near_dup_skus = set()
    for i in range(len(skus)):
        for j in range(i + 1, len(skus)):
            s1, s2 = skus[i], skus[j]
            if norm[s1]["t"].strip() == norm[s2]["t"].strip():
                continue
            jac = _jaccard(title_sets[s1], title_sets[s2])
            if jac >= 0.70:
                near_dup_pairs.append((round(jac, 3), s1, s2, norm[s1]["t"], norm[s2]["t"]))
                near_dup_skus.add(s1)
                near_dup_skus.add(s2)
    near_dup_pairs.sort(reverse=True)

    # 非 Lieferumfang 小标题跨款重复率 > 25%（批次>=4才触发）
    over_headers = {
        hd: c for hd, c in hdr_cnt.items()
        if len(skus) >= 4 and c > max(2, int(len(skus) * 0.25))
    }
    over_clauses = {
        cl: c for cl, c in clause_cnt.items()
        if len(skus) >= 4 and c >= max(3, int(len(skus) * 0.25))
    }

    per_sku = {}
    all_color_leaks = {}
    all_contradictions = {}
    all_negatives = {}
    grades = collections.Counter()

    for sku in skus:
        t = norm[sku]["t"]
        hl = norm[sku]["hl"]
        b = norm[sku]["b"]
        multi_color = norm[sku]["multi_color"]
        full_b = " ".join(b)
        sugs = []

        # D1 移动端首屏与标题结构 (20分)
        d1 = 20.0
        nt = len(t)
        if nt > t_max or nt < max(20, t_lo - 13):
            d1 -= 8
            sugs.append(f"标题长度 {nt} 建议控制在 {t_lo}–{t_max} 字符")
        elif nt < t_lo:
            d1 -= 3
            sugs.append(f"标题 {nt} 偏短，建议补足到 {t_lo}–{t_max} 字符")
        first45 = t[:45]
        f45_words = [w for w in toks(first45, language=lang) if w not in FUNC_WORDS and len(w) >= (2 if is_ja else 3)]
        if len(f45_words) < (2 if is_ja else 4):
            d1 -= 4
            sugs.append("前 45 字符核心实词偏少，请把主品类词与关键属性前移")
        t_conf = find_attr_contradictions(t) if is_de else []
        if t_conf:
            d1 -= 8
            all_contradictions[sku] = t_conf
            sugs.append(f"标题存在属性矛盾：{', '.join(x[0] for x in t_conf)}")
        t_syn = find_title_synonym_dups(t) if is_de else []
        if t_syn:
            d1 -= 6
            sugs.append(f"标题存在同义词重复：{', '.join(f'{x[1]}/{x[2]}' for x in t_syn)}")
        t_toks = toks(t, language=lang)
        if is_de and t_toks and t_toks[-1] in TITLE_FILLER_TAILS:
            d1 -= 2.5
            sugs.append(f"标题尾部含泛化凑字词「{t_toks[-1]}」，建议换成真实场景/结构词")
        if TITLE_CROWD_FRONT_IF_PRESENT and not is_ja:
            crowds_low = {c.lower() for c in crowds}
            words = [w.strip(",.;:!?–—-\"'()").lower() for w in t.split() if w.strip(",.;:!?–—-\"'()")]
            present_c = [w for w in words if w in crowds_low]
            if present_c and (not words or words[0] not in crowds_low):
                d1 -= 2
                sugs.append("标题含人群词建议放在开头")
        d1 = max(0.0, round(d1, 1))

        # D2 全店差异化防内耗 (20分)
        d2 = 20.0
        if sku in exact_dup_skus:
            d2 -= 12
            sugs.append("与同店其他 SKU 标题 100% 重复，须调整差异化词序/卖点")
        elif sku in near_dup_skus:
            d2 -= 5
            sugs.append("与同店其他 SKU 标题高相似（Jaccard≥0.70），建议拉开词池差异")
        sku_over_hdrs = [
            re.split(r"[:：]", bx, maxsplit=1)[0].strip() for bx in b
            if (":" in bx or "：" in bx) and re.split(r"[:：]", bx, maxsplit=1)[0].strip() in over_headers
        ]
        if sku_over_hdrs:
            d2 -= min(4.0, 2.5 * len(sku_over_hdrs))
            sugs.append(f"五点小标题批量雷同：{sku_over_hdrs}，建议按轮换库差异化")
        sku_over_cls = [
            cl.strip() for bx in b for cl in re.split(r"[:：]", bx, maxsplit=1)[-1].split(";")
            if cl.strip() in over_clauses
        ]
        if sku_over_cls:
            d2 -= min(3.0, 1.5 * len(sku_over_cls))
            sugs.append("含批量高频雷同结尾/分句，建议换写具体利益点")
        d2 = max(0.0, round(d2, 1))

        # D3 标题-亮点协同增量 (15分)
        d3 = 15.0
        ov_rate = 0.0
        sku_color_leaks = []
        if hl_enabled or hl.strip():
            nh = len(hl)
            hl_parts = [x.strip() for x in hl.split(",") if x.strip()]
            if hl_enabled and (nh > hl_max or not (hl_lo <= nh <= hl_max)):
                d3 -= 4 if nh > hl_max else 2
            if hl_enabled and not (HL_PARTS[0] <= len(hl_parts) <= HL_PARTS[1]):
                d3 -= 2
            tw = _content_toks(t)
            hw = _content_toks(hl)
            ov_rate = len(tw & hw) / max(1, len(hw))
            if ov_rate > 0.35:
                d3 -= 4
                sugs.append(f"标题-亮点词重叠 {ov_rate:.0%} 偏高，亮点应补充标题未覆盖卖点")
            elif ov_rate > 0.25:
                d3 -= 2
                sugs.append(f"标题-亮点词重叠 {ov_rate:.0%} 略高（建议≤25%）")
            hl_pad = find_padding_tails(hl) if is_de else []
            if hl_pad:
                d3 -= 1.5
                sugs.append(f"亮点含泛化凑字短语：{hl_pad}")
        if multi_color and is_de:
            sku_color_leaks = find_color_leaks(t + " , " + hl + " ; " + full_b, language=lang)
            if sku_color_leaks:
                d3 -= 5
                all_color_leaks[sku] = sku_color_leaks
                sugs.append(f"多色父体全字段疑似泄露具体颜色词：{sku_color_leaks}")
        d3 = max(0.0, round(d3, 1))

        # D4 转化表达与痛点消除 (15分)
        d4 = 15.0
        negs = find_negative_framing(hl + " ; " + full_b) if is_de else []
        if negs:
            d4 -= min(7.0, 3.5 * len(set(negs)))
            all_negatives[sku] = sorted(set(negs))
            sugs.append(f"存在负向劝退表述：{sorted(set(negs))}，建议改写为正向体验或结构提示")
        cliche_n = count_ai_cliches(full_b) if is_de else 0
        if cliche_n > 2:
            d4 -= min(4.0, (cliche_n - 2) * 1.2)
            sugs.append(f"AI 模板腔动词出现 {cliche_n} 次（建议≤2 次），替换为具体动作/画面表达")
        b_pad = find_padding_tails(full_b) if is_de else []
        if b_pad:
            d4 -= min(3.0, len(b_pad) * 1.0)
            sugs.append(f"五点含凑字尾句：{b_pad}")
        if is_de:
            benefit_hits = len(set(m.group(0).lower() for m in _BENEFIT_MARKERS_RE.finditer(full_b)))
            if benefit_hits < 3:
                d4 -= 3
                sugs.append("五点缺少具体场景/搭配/穿脱利益锚点（建议≥3 类）")
        d4 = max(0.0, round(d4, 1))

        # D5 SEO 覆盖与后台效率 (20分)
        cov = kw_cov_map.get(sku)
        if cov:
            c250_vals = [str(x) for x in (norm[sku]["raw"].get("c250") or []) if str(x).strip()]
            if c250_vals:
                min_st_bytes = min(len(x.encode("utf-8")) for x in c250_vals)
                if min_st_bytes < b250_lo:
                    sugs.append(f"250词偏短({min_st_bytes}B<{b250_lo}B)，请补充高相关长尾词根至{b250_lo}-{b250_max}B")
            st_joined = " ".join(c250_vals)
            st_dirty_colors = find_color_leaks(st_joined, language=lang) if (multi_color and is_de) else []
            st_dirty_nums = re.findall(r"(?<![a-zäöüß0-9])(?:3[2468]|4[02468]|5[02468]|60)(?![a-zäöüß0-9])", st_joined)
            st_clean_score = 4.0
            if st_dirty_colors:
                st_clean_score -= 2.0
                sugs.append(f"250词含具体颜色脏词：{st_dirty_colors[:4]}")
            if st_dirty_nums:
                st_clean_score -= 2.0
                sugs.append(f"250词含裸欧码数字：{st_dirty_nums[:4]}")
            d5 = (
                min(5.0, (cov.get("title_cov", 0.0) / 0.32) * 5.0)
                + min(7.0, (cov.get("front_cov", 0.0) / 0.42) * 7.0)
                + min(4.0, (cov.get("total_cov", 0.0) / 0.90) * 4.0)
                + max(0.0, st_clean_score)
            )
            if cov.get("front_cov", 0.0) < 0.30:
                sugs.append(f"前台核心词覆盖率 {cov.get('front_cov', 0.0)*100:.1f}% 偏低，可优先补入 {cov.get('missing_top', [])[:3]}")
            d5 = round(d5, 1)
        else:
            d5 = 16.0

        # D6 官方与欧盟合规净度 (10分)
        d6 = 10.0
        tmp_iss = []
        check_title(tmp_iss, sku, t, parent=multi_color, site=site)
        if hl_enabled or hl.strip():
            check_hl(tmp_iss, sku, hl, title=t, site=site)
        check_bullets(tmp_iss, sku, b, title=t, site=site) if len(b) == 5 else _add(tmp_iss, "BLOCKER", sku, "五点", "条数", str(len(b)))
        n_blk = sum(1 for x in tmp_iss if x["level"] == "BLOCKER")
        n_eu_warn = sum(1 for x in tmp_iss if x["level"] == "WARN" and ("EU" in x["rule"] or "多语种" in x["rule"]))
        n_size_info = sum(1 for x in tmp_iss if x["level"] == "INFO" and x["field"] == "五点5")
        if n_blk:
            d6 -= min(10.0, n_blk * 5.0)
            sugs.append(f"存在 {n_blk} 项 BLOCKER 硬违规，须先清零")
        if n_eu_warn:
            d6 -= min(4.0, n_eu_warn * 2.0)
        if n_size_info:
            d6 -= 1.0
            sugs.append(f"五点 5 建议明确写出 {' 或 '.join(hints)}")
        d6 = max(0.0, round(d6, 1))

        total = round(d1 + d2 + d3 + d4 + d5 + d6, 1)
        # 硬伤封顶：存在标题属性矛盾 / 同义词重复 / 同批 100% 重复标题 / 全字段多色串色 / BLOCKER 时最高不超过 B 级（79.9）
        if t_conf or t_syn or sku in exact_dup_skus or sku_color_leaks or n_blk:
            total = min(total, 79.9)
        grade = _grade_of(total)
        grades[grade] += 1
        per_sku[sku] = {
            "total": total,
            "grade": grade,
            "dims": {"D1_title": d1, "D2_diversity": d2, "D3_hl_synergy": d3,
                     "D4_conversion": d4, "D5_seo": d5, "D6_compliance": d6},
            "tl_hl_overlap": round(ov_rate, 4),
            "ai_cliches": cliche_n,
            "suggestions": sugs,
        }

    batch_avg = round(sum(v["total"] for v in per_sku.values()) / n_total, 1) if per_sku else 0.0
    return {
        "batch_avg": batch_avg,
        "grades": dict(grades),
        "exact_dup_titles": exact_dup_titles,
        "near_dup_pairs": near_dup_pairs,
        "repeated_headers": over_headers,
        "repeated_clauses": over_clauses,
        "color_leaks": all_color_leaks,
        "contradictions": all_contradictions,
        "negative_framings": all_negatives,
        "per_sku": per_sku,
    }
