# -*- coding: utf-8 -*-
"""Solve Amazon DE titles + product highlights into exact character ranges (v2.8+).

Official-conform (2026-12): title <= 75 chars incl. spaces, product highlight <= 125 chars
(combined <= 200). Default ranges: title 68-75 (target 72), highlight 110-125 with 4-7
comma-separated phrases (no crowd prefix required, not a full sentence).

Usage (mirrored between solve_title_hl.py and solve_copy.py):
  python solve_title_hl.py <params.json> <out.json> [--banned-extra "herren,männer,men's,damen"] ...
  python solve_copy.py     <params.json> <out.json> [--banned-extra "herren,männer,men's,damen"] ...

Input JSON: list of objects with keys:
  sku, name (optional),
  crowd     (Herren / Damen / Mädchen / Jungen / Kinder / Baby; real audience)
  brand     (optional; placed first and counted in the length)
  main_kw   (list of real high-heat main keywords, ordered by heat + fit, from the category pool)
  extra_kw  (list of real pool words to top up to 68-75 chars)
  main_sell (optional, AT MOST ONE main selling point: collar / sleeve / cut / structure /
            fabric / style — selected by heat -> differentiation -> type; NO size-system words
            like Große Größen / Plus Size / Big Size / Übergrößen / Kurzgröße / Langgröße)
  hl_phrases (list of 4-7 comma-separated short phrases, drawn from verified product facts)

Output JSON: list of {sku, title, highlight, title_len, highlight_len, crowd, brand}
"""
import argparse
import importlib.util
import json
import os
import re
import sys
from itertools import combinations
from pathlib import Path

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

_FALLBACK_SITE_SPECS = {
    "DE": {"code": "DE", "language": "de", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "crowd_words": ["Damen", "Herren", "Mädchen", "Jungen", "Kinder", "Baby", "Unisex"]},
    "US": {"code": "US", "language": "en", "title_range": [140, 200], "highlight_enabled": False, "highlight_range": None, "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
    "UK": {"code": "UK", "language": "en", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
    "FR": {"code": "FR", "language": "fr", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "crowd_words": ["Femme", "Femmes", "Homme", "Hommes", "Fille", "Filles", "Garçon", "Garçons", "Enfant", "Enfants", "Bébé", "Mixte", "Unisexe"]},
    "IT": {"code": "IT", "language": "it", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "crowd_words": ["Donna", "Uomo", "Bambina", "Bambino", "Bambini", "Ragazza", "Ragazzo", "Neonato", "Unisex"]},
    "ES": {"code": "ES", "language": "es", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "crowd_words": ["Mujer", "Mujeres", "Hombre", "Hombres", "Niña", "Niñas", "Niño", "Niños", "Infantil", "Bebé", "Unisex"]},
    "JP": {"code": "JP", "language": "ja", "title_range": [60, 120], "highlight_enabled": False, "highlight_range": None, "crowd_words": ["レディース", "メンズ", "ガールズ", "ボーイズ", "キッズ", "ベビー", "男女兼用", "ユニセックス"]},
    "CA": {"code": "CA", "language": "en", "title_range": [140, 200], "highlight_enabled": False, "highlight_range": None, "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
    "AU": {"code": "AU", "language": "en", "title_range": [140, 200], "highlight_enabled": False, "highlight_range": None, "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
}


def _load_site_profile(site=None):
    here = Path(__file__).resolve()
    candidates = [here.parent / "lib" / "site_profile.py", here.parent.parent / "lib" / "site_profile.py"]
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / "amazon-de-pipeline-flash" / "scripts" / "lib" / "site_profile.py")
    for p in candidates:
        if p.is_file():
            spec = importlib.util.spec_from_file_location("_flash_site_profile", str(p))
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod.load_site_profile(site=site)
    code = (str(site).strip().upper() if site else "DE")
    code = "UK" if code == "GB" else code
    if code not in _FALLBACK_SITE_SPECS:
        raise ValueError(f"不支持的站点代码: {site!r}（可选: {', '.join(_FALLBACK_SITE_SPECS)}）")
    print(
        f"[WARN] 未找到 lib/site_profile.py，独立模式默认退回内置站点配置（site={code}，不读取 口径.yaml）。",
        file=sys.stderr,
    )
    return dict(_FALLBACK_SITE_SPECS[code])


def _load_copy_style(style_path=None, site_profile=None):
    here = Path(__file__).resolve()
    candidates = [here.parent / "lib" / "copy_style.py", here.parent.parent / "lib" / "copy_style.py"]
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / "amazon-de-pipeline-flash" / "scripts" / "lib" / "copy_style.py")
    for p in candidates:
        if p.is_file():
            spec = importlib.util.spec_from_file_location("_flash_copy_style", str(p))
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return mod.load_copy_style(style_path=style_path, site_profile=site_profile)
    sp = site_profile or _FALLBACK_SITE_SPECS["DE"]
    t_rng = sp.get("title_range") or [68, 75]
    hl_rng = sp.get("highlight_range") or [110, 125]
    return {
        "title": {"lo": int(t_rng[0]), "hi": int(t_rng[1]), "target": 72 if sp.get("code") == "DE" else (int(t_rng[0]) + int(t_rng[1])) // 2,
                  "crowd_first": True, "brand_in_title": False, "max_sell_points": 1,
                  "allow_size_system": False, "max_word_repeat": 2, "allow_dup_titles": False},
        "highlight": {"enabled": bool(sp.get("highlight_enabled", True)), "lo": int(hl_rng[0]), "hi": int(hl_rng[1]),
                      "min_parts": 4, "max_parts": 7, "format": "comma_phrases"},
        "lexicon": {"extra_banned_words": [], "allow_words": []},
        "platform_overrides": {"acknowledged_risks": []},
        "_meta": {"source_label": "内置回退默认", "custom_diffs": [], "acknowledged_risks": []},
    }


_LANG = "de"
CROWDS = ("Herren", "Damen", "Mädchen", "Jungen", "Kinder", "Baby")

# 跨品类通用禁词（品牌 + 礼品/节日）；错季/错品类词请按批次通过 --banned-extra 传入（避免误伤秋冬/加绒款）
# 德语复合词词干（如 weihnacht / geschenk）按前缀匹配，短词/品牌词按词边界匹配以避免误伤
BANNED_STEMS = ("geschenk", "geburtstag", "weihnacht", "einschulung", "überraschung", "gutschein")
BANNED = [
    "nike", "adidas", "puma", "champion", "under armour", "fruit of the loom",
    "new balance", "calvin klein", "tommy hilfiger", "hugo boss", "ralph lauren",
    "tom tailor", "jack wolfskin", "the north face", "vero moda", "street one",
    "s.oliver", "levi's", "g-star", "h&m", "c&a", "jack & jones", "jack and jones",
    "zara", "mango", "esprit", "uniqlo", "primark", "bonprix",
    "superdry", "carhartt", "dickies", "disney", "marvel", "pokemon", "lego",
    "barbie", "amazon", "ebay", "temu", "shein", "zalando", "otto",
    "geschenk", "geschenkidee", "geburtstag", "weihnacht", "einschulung",
    "ostern", "present", "gift", "gutschein", "überraschung",
]

# official "prohibited" wording (promotional / subjective / absolute claims)
PROMO = ["kostenlos", "kostenlose", "kostenloser", "gratis", "rabatt", "sale", "angebot",
         "aktion", "günstig", "billig", "versandkostenfrei", "qualitätsgarantie",
         "bestseller", "best seller", "free shipping", "hot item", "testsieger", "nr. 1", "nr.1",
         "nummer 1", "top-qualität", "perfekt", "unschlagbar", "neuheit", "neues produkt",
         "neu angekommen", "exklusiv", "reduziert", "beste", "besten", "bester", "garantiert", "ideal",
         "livraison gratuite", "meilleur vendeur", "spedizione gratuita", "miglior venditore",
         "envío gratis", "envio gratis", "más vendido", "mas vendido"]
PROMO_RE = re.compile(
    r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])(" + "|".join(re.escape(x) for x in sorted(set(PROMO), key=len, reverse=True)) + r")(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])"
    r"|(?:送料無料|最安値)",
    re.I,
)

# 欧盟及多语种高危医疗/杀菌/环保/认证/非材质 100% 绝对化宣称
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
_LAT_NUM_L = r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])"
_LAT_NUM_R = r"(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])"
_MAT_QUAL_RE = r"(?:(?:recycled|recycl[eé]e?s?|riciclat[oaie]|reciclad[oa]s?|再生|リサイクル)\s*)?"
EU_MEDICAL_RE = re.compile(
    _LAT_L + r"(heilend\w*|heilt|heilung|schmerzfrei\w*|schmerzlindernd\w*|therapie\w*|"
    r"therapeutisch\w*|medizinisch\w*|arthrose|rheuma\w*|durchblutung\w*|"
    r"entzündungshemmend\w*|entzuendungshemmend\w*|neurodermitis|ekzem\w*|orthopädisch\w*|"
    r"orthopaedisch\w*|desinfizierend\w*|antiviral\w*|keimfrei\w*|bakterienabtötend\w*|"
    r"cure[sd]?|curing|back\s+pain|fda[\s\-]?approved|"
    r"100\s*%\s*guarantee[d]?|100\s*%\s*garantie|garanzia\s+100\s*%|garant[ií]a\s+100\s*%)" + _LAT_R
    + r"|(?:医療用|肩こり解消|腰痛解消|治療|治る|殺菌|除菌|100\s*%\s*保証|１００％保証)",
    re.I,
)
EU_WARN_RE = re.compile(
    _LAT_L + r"(antibakteriell\w*|antimikrobiell\w*|hypoallergen\w*|"
    r"umweltfreundlich\w*|klimaneutral\w*|co2[\s\-]?neutral\w*|nachhaltig\w*|"
    r"ökologisch\w*|oekologisch\w*|biologisch\s+abbaubar|schadstofffrei\w*|"
    r"frei\s+von\s+schadstoffen|chemiefrei\w*|bio[\s\-]?zertifiziert\w*|100\s*%\s*bio|"
    r"antibacterial|antimicrobial|eco[\s\-]?friendly|organic|"
    r"antibact[eé]rien(?:ne|s)?|[eé]cologique(?:s)?|"
    r"antibatterico|ecologico|antibacteriano|ecol[oó]gico)" + _LAT_R
    + r"|(?:抗菌|エコフレンドリー|オーガニック)",
    re.I,
)
EU_CERT_RE = re.compile(
    _LAT_L + r"(oeko[\s\-]?tex|ökotex|gots|grs[\s\-]?zertifiziert\w*|bluesign|"
    r"fair[\s\-]?trade|tüv[\s\-]?geprüft\w*|tuv[\s\-]?geprueft\w*|ce[\s\-]?geprüft\w*|"
    r"ce[\s\-]?zertifiziert\w*|dermatologisch\s+getestet|klinisch\s+getestet|"
    r"fsc[\s\-]?zertifiziert\w*|reach[\s\-]?konform\w*)" + _LAT_R,
    re.I,
)
EU_ABS_100_RE = re.compile(
    r"100\s*%(?!\s*" + _MAT_QUAL_RE + r"(?:" + MATERIAL_NOUNS_LAT + _LAT_R + r"|" + MATERIAL_NOUNS_JA + r"))",
    re.I,
)

BAD_CHARS = set("!$?_{}^¬¦~#<>*™®©€…†‡¢£¥±")
CAPS_OK = {"XL", "XXL", "XXXL", "XS", "2XL", "3XL", "4XL", "5XL", "6XL", "7XL", "8XL", "USA",
           "USB", "LED", "UV", "UPF", "SPF", "HD", "PVC", "TPU", "ABS"}
FUNC_WORDS = {"mit", "für", "und", "oder", "der", "die", "das", "den", "dem", "des",
              "ein", "eine", "einen", "einem", "einer", "aus", "von", "bei", "am", "im",
              "in", "an", "auf", "zu", "zum", "zur", "the", "and", "or", "for", "with", "of"}
FUNC_WORDS_BY_LANG = {
    "de": {"mit", "für", "und", "oder", "der", "die", "das", "den", "dem", "des",
           "ein", "eine", "einen", "einem", "einer", "aus", "von", "bei", "am", "im",
           "in", "an", "auf", "zu", "zum", "zur"},
    "en": {"the", "and", "or", "for", "with", "of", "in", "on", "at", "to", "a", "an", "by", "from"},
    "fr": {"le", "la", "les", "de", "du", "des", "un", "une", "et", "ou", "en", "à", "au", "aux", "pour", "avec", "sans", "par", "sur", "dans"},
    "it": {"il", "lo", "la", "i", "gli", "le", "di", "del", "dello", "della", "un", "uno", "una", "e", "o", "in", "a", "da", "con", "su", "per"},
    "es": {"el", "la", "los", "las", "de", "del", "un", "una", "y", "o", "en", "a", "con", "sin", "para", "por", "al"},
    "ja": set(),
}
# verb forms that make a highlight a full sentence instead of comma-separated phrases
SENTENCE_VERBS = re.compile(r"\b(ist|sind|bleibt|lässt|lassen|wirkt|zeigt|passt|sitzt|fällt|beträgt|kann|hat)\b", re.I)
BAD_HL_PUNCT = set("!?_;:|~#<>.")
SIZE_ONLY = {"xs", "s", "m", "l", "xl", "xxl", "xxxl", "34", "36", "38", "40", "42", "44", "46", "48", "50", "52"}
SIZE_COLOR = SIZE_ONLY | {
    "schwarz", "weiß", "weiss", "rot", "blau", "grün", "grau", "beige", "lila", "gold", "silber", "rosa", "braun",
}


def hit_banned(text, banned):
    """匹配禁词：复合词词干走前缀匹配，其余词（含 C&A / s.Oliver / Levi's 等带符号品牌）走拉丁重音词边界匹配。"""
    low = str(text or "").lower()
    hits = []
    for b in banned:
        bl = b.strip().lower()
        if not bl:
            continue
        if bl in BANNED_STEMS:
            pat = _LAT_NUM_L + re.escape(bl)
        else:
            pat = _LAT_NUM_L + re.escape(bl) + _LAT_NUM_R
        if re.search(pat, low):
            hits.append(bl)
    return hits


def official_issues(s, language=None, allow_amp=False, allow_promo_words=None):
    """Return list of official-rule violations detectable on title/highlight text."""
    eff_lang = str(language or _LANG or "de").strip().lower()[:2]
    func_words = FUNC_WORDS_BY_LANG.get(eff_lang, FUNC_WORDS)
    issues = []
    bad = sorted({c for c in s if c in BAD_CHARS})
    if bad:
        issues.append("bad-chars:" + "".join(bad))
    if "&" in s and not allow_amp:
        issues.append("amp")
    for mo in PROMO_RE.finditer(s):
        hit_w = mo.group(0)
        if allow_promo_words and hit_w.lower() in allow_promo_words:
            continue
        issues.append("promo:" + hit_w)
        break
    mo_med = EU_MEDICAL_RE.search(s)
    if mo_med:
        issues.append("eu-medical:" + mo_med.group(0))
    cert_spans = []
    for mc in EU_CERT_RE.finditer(s):
        issues.append("eu-cert:" + mc.group(0))
        cert_spans.append((mc.start(), mc.end()))
    if EU_ABS_100_RE.search(s):
        issues.append("abs-100%")
    for m in re.finditer(r"[A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß]+", s):
        w = m.group(0)
        if any(cs <= m.start() and m.end() <= ce for cs, ce in cert_spans):
            continue
        if len(w) >= 3 and w.isupper() and w not in CAPS_OK:
            issues.append("allcaps:" + w)
    if eff_lang != "ja":
        for idx_w, w in enumerate(s.split()):
            if idx_w == 0:
                continue
            core = w.strip(",.;:!?–—-\"'()")
            if core and core[0].isupper() and core[1:].islower() and core.lower() in func_words:
                issues.append("func-word-capitalized:" + core)
    if "FSA" in s or "HSA" in s:
        issues.append("fsa-hsa")
    if re.search(r"\b(two|three|four|five|six|seven|eight|nine)\b", s, re.I):
        issues.append("spelled-number")
    return issues


def word_tokens(s):
    return [w.strip(",.;:!?\"'()–-").lower() for w in s.split() if w.strip(",.;:!?\"'()–-")]


def repeated_words(s, max_repeat):
    key = [w for w in word_tokens(s) if w not in FUNC_WORDS]
    return sorted({w for w in key if key.count(w) > max_repeat})


CROWDS_LOW = {c.lower() for c in CROWDS}


def _has_crowd_word(phrase, crowd):
    if not crowd:
        return False
    pat = re.compile(_LAT_L + re.escape(crowd) + _LAT_R, re.I)
    return bool(pat.search(phrase or ""))


# 属性矛盾检测（与 lib/copy_rules.py 同源）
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
_ATTR_CONFLICT_RES = [(lbl, re.compile(p1, re.I), re.compile(p2, re.I)) for lbl, p1, p2 in ATTR_CONFLICT_PAIRS]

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

TITLE_SYNONYM_PAIRS = (
    ("同义词重复(3/4-Arm vs Dreiviertelarm)", r"(?<![a-zäöüß0-9])3/4[\s\-]?arm(?![a-zäöüß])", r"(?<![a-zäöüß])dreiviertel[\s\-]?(?:arm|ärmel\w*)(?![a-zäöüß])"),
    ("同义词重复(Kurzarm vs Kurzärmelig)", r"(?<![a-zäöüß])kurzarm(?![a-zäöüß])", r"(?<![a-zäöüß])kurzärmel\w*(?![a-zäöüß])"),
    ("同义词重复(Langarm vs Langärmelig)", r"(?<![a-zäöüß])langarm(?![a-zäöüß])", r"(?<![a-zäöüß])langärmel\w*(?![a-zäöüß])"),
    ("同义词重复(V-Ausschnitt vs V-Neck)", r"(?<![a-zäöüß])v[\s\-]?ausschnitt(?![a-zäöüß])", r"(?<![a-zäöüß])v[\s\-]?neck(?![a-zäöüß])"),
    ("同义词重复(Rundhals vs Rundhalsausschnitt)", r"(?<![a-zäöüß])rundhals(?![a-zäöüß])", r"(?<![a-zäöüß])rundhalsausschnitt(?![a-zäöüß])"),
    ("同义词重复(Große Größen vs Plus Size)", r"(?<![a-zäöüß])große\s+größen(?![a-zäöüß])", r"(?<![a-zäöüß])plus[\s\-]?size(?![a-zäöüß])"),
    ("同义词重复(Ärmellos vs Ohne Ärmel)", r"(?<![a-zäöüß])ärmellos\w*(?![a-zäöüß])", r"(?<![a-zäöüß])ohne\s+ärmel(?![a-zäöüß])"),
)
_TITLE_SYNONYM_RES = [(lbl, re.compile(p1, re.I), re.compile(p2, re.I)) for lbl, p1, p2 in TITLE_SYNONYM_PAIRS]


def find_title_synonym_dups(text):
    s = str(text or "")
    return [(lbl, m1.group(0), m2.group(0))
            for lbl, rx1, rx2 in _TITLE_SYNONYM_RES
            for m1, m2 in [(rx1.search(s), rx2.search(s))] if m1 and m2]


_NEG_FRAMING_RE = re.compile(
    r"(?<![a-zäöüß])(unelastisch\w*|nicht\s+dehnbar\w*|nicht\s+elastisch\w*|kaum\s+dehnbar\w*|"
    r"ohne\s+stretch(?:\-?anteil)?|kein(?:en|em)?\s+stretch|"
    r"steif(?:e|er|es|en|em)?|kratz(?:t|en|ig\w*|end\w*)?|fällt\s+klein|eng\s+geschnitten\w*|hart(?:e|er|es|en|em)?)(?![a-zäöüß])",
    re.I,
)
_NEG_RELIEF_PREFIX_RE = re.compile(
    r"(vermeidet|verhindert|ohne|kein(?:e|er|es|en|em)?|nicht|statt|"
    r"mindert|reduziert|gegen|schützt\s+(?:\S+\s+)?vor|schutz\s+vor|nie)"
    r"(?:\s+(?:ein(?:e|en|es|em)?|unangenehm\w*|lästig\w*|stark\w*|zu))*\s*$",
    re.I,
)
TITLE_FILLER_TAILS = {"chic", "locker", "leger", "bequem", "schick", "modisch", "trendig", "edel", "toll"}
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
HL_PADDING_PHRASES = ("vielseitig kombinierbar", "pflegeleichte oberfläche")


def find_attr_contradictions(text):
    s = str(text or "")
    return [(lbl, m1.group(0), m2.group(0))
            for lbl, rx1, rx2 in _ATTR_CONFLICT_RES
            for m1, m2 in [(rx1.search(s), rx2.search(s))] if m1 and m2]


def find_color_leaks(text):
    s = str(text or "")
    out, seen = [], set()
    for m in COLOR_LEAK_RE.finditer(s):
        w = m.group(0)
        if w.lower() not in seen:
            seen.add(w.lower())
            out.append(w)
    return out


def find_negative_framing(text):
    s = str(text or "")
    hits = []
    for m in _NEG_FRAMING_RE.finditer(s):
        if not _NEG_RELIEF_PREFIX_RE.search(s[max(0, m.start() - 36):m.start()]):
            hits.append(m.group(0))
    return hits


def _parse_main_kw(raw_list):
    """兼容纯字符串列表与 {'kw': '...', 'vol': 12000} 对象列表，返回 (texts, weights_by_token)。"""
    texts = []
    tok_w = {}
    for idx, item in enumerate(raw_list or []):
        if isinstance(item, dict):
            kw = str(item.get("kw") or item.get("keyword") or "").strip()
            vol = item.get("vol") or item.get("volume")
            w = float(vol) if isinstance(vol, (int, float)) and vol > 0 else max(1.0, 10.0 - idx * 2.0)
        else:
            kw = str(item or "").strip()
            w = max(1.0, 10.0 - idx * 2.0)
        if not kw:
            continue
        texts.append(kw)
        for tk in word_tokens(kw):
            if tk not in FUNC_WORDS and len(tk) >= 3:
                tok_w[tk] = max(tok_w.get(tk, 0.0), w)
    # 归一化最大权重，避免大搜索量吞没其余维度
    mx = max(tok_w.values(), default=1.0)
    tok_w = {k: v / mx for k, v in tok_w.items()}
    return texts, tok_w


def _content_toks(s):
    return {w for w in word_tokens(s) if w not in FUNC_WORDS and len(w) >= 3}


def _jaccard(a, b):
    if not a and not b:
        return 0.0
    return len(a & b) / max(1, len(a | b))


def title_valid(s, banned, max_repeat, parent=False, crowd_front_if_present=True, brand="",
                allow_size_system=False, allow_amp=False, allow_promo_words=None):
    if s.endswith(" mit"):
        return False
    if not s or (_LANG != "ja" and not s[0].isupper()):
        return False
    if crowd_front_if_present:
        toks = word_tokens(s)
        present_crowds = [w for w in toks if w in CROWDS_LOW]
        if present_crowds:
            start_idx = len(word_tokens(brand)) if brand else 0
            # 只要标题含人群词，人群词必须位于品牌后的第一位，不得夹在中间或末尾
            if start_idx >= len(toks) or toks[start_idx] not in CROWDS_LOW:
                return False
            if any(w in CROWDS_LOW for w in toks[start_idx + 1:]):
                return False
    if hit_banned(s, banned):
        return False
    if not allow_size_system and SIZE_SYSTEM_RE.search(s):
        return False
    if official_issues(s, allow_amp=allow_amp, allow_promo_words=allow_promo_words) or repeated_words(s, max_repeat):
        return False
    if find_attr_contradictions(s) or find_title_synonym_dups(s):
        return False
    if parent:
        tok_set = set(word_tokens(s))
        if _LANG == "de":
            if (tok_set & SIZE_COLOR) or find_color_leaks(s):
                return False
        elif tok_set & SIZE_ONLY:
            return False
    return True


def _strip_crowd_word(phrase, crowd):
    if not crowd:
        return phrase.strip()
    pat = re.compile(_LAT_L + re.escape(crowd) + _LAT_R, re.I)
    return re.sub(r"\s+", " ", pat.sub(" ", phrase)).strip()


def build_title_candidates(p, banned, max_repeat, parent=False, crowd_first=True,
                           allow_size_system=False, allow_amp=False, allow_promo_words=None):
    """含则前置，不含不硬凑（2026-12-25 用户澄清）：
    仅当 main_kw（或 extra_kw 命中词）本身已包含人群词时，把 crowd 提到品牌后第一位并剥离重复；
    若不含人群词，不强行在开头硬凑人群词。"""
    brand = str(p.get("brand") or "").strip()
    crowd = str(p.get("crowd") or "").strip()
    main_raw, _ = _parse_main_kw(p.get("main_kw") or [])
    extra_raw = [str(x).strip() for x in (p.get("extra_kw") or []) if str(x).strip()]
    has_crowd_in_main = bool(crowd and any(_has_crowd_word(x, crowd) for x in main_raw))
    has_crowd_in_extra = bool(crowd and any(_has_crowd_word(x, crowd) for x in extra_raw))
    use_crowd = bool(crowd_first and crowd and (has_crowd_in_main or has_crowd_in_extra))

    if use_crowd:
        # 只在候选确实包含人群词时才前置；若人群词仅出现在 main_kw 则固定前置，若仅在 extra_kw 则同时保留不含人群词的候选
        modes = [True] if has_crowd_in_main else [False, True]
    else:
        modes = [False]

    sell = str(p.get("main_sell") or "").strip()
    seen = set()

    for place_crowd in modes:
        if place_crowd:
            main = [w for w in (_strip_crowd_word(x, crowd) for x in main_raw) if w]
            extra = [w for w in (_strip_crowd_word(x, crowd) for x in extra_raw) if w]
            head = ([brand] if brand else []) + [crowd]
        else:
            main = list(main_raw)
            extra = [w for w in extra_raw if not (crowd_first and crowd and _has_crowd_word(w, crowd))]
            head = ([brand] if brand else [])

        if not head and not main:
            continue

        def add_sell(parts):
            """Insert at most one selling point; always AFTER brand/crowd."""
            if not sell:
                return parts
            if sell.lower() in " ".join(parts).lower():
                return parts
            return parts + [sell]

        for cut in range(len(main), -1, -1):
            core = head + main[:cut]
            core = add_sell(core)
            core_s = " ".join(core)
            pool = [w for w in extra if w.lower() not in core_s.lower() and not (set(word_tokens(w)) & set(word_tokens(core_s)))]
            for r in range(min(4, len(pool)) + 1):
                for combo in combinations(pool, r):
                    s = " ".join(core + list(combo))
                    if s not in seen and title_valid(s, banned, max_repeat, parent, crowd_first, brand,
                                                     allow_size_system=allow_size_system, allow_amp=allow_amp,
                                                     allow_promo_words=allow_promo_words):
                        seen.add(s)
                        yield s

        for cut in range(len(main), 0, -1):
            s = " ".join(add_sell(head + main[:cut]))
            if s not in seen and title_valid(s, banned, max_repeat, parent, crowd_first, brand,
                                             allow_size_system=allow_size_system, allow_amp=allow_amp,
                                             allow_promo_words=allow_promo_words):
                seen.add(s)
                yield s


def fit_title(p, lo=68, hi=75, target=72, banned=(), max_repeat=2, parent=False,
              crowd_first=True, existing_titles=None, existing_toksets=None, allow_dup=False,
              allow_size_system=False, allow_amp=False, allow_promo_words=None):
    brand = str(p.get("brand") or "").strip()
    crowd = str(p.get("crowd") or "").strip()
    existing_titles = existing_titles or set()
    existing_toksets = existing_toksets or []

    # 优先模式（v2.20）：直接从自然德语完整候选 title_candidates 中优选，避免暴力拼词
    nat_cands = [re.sub(r"\s+", " ", str(x).strip()) for x in (p.get("title_candidates") or []) if str(x).strip()]
    if nat_cands:
        _, tok_w = _parse_main_kw(p.get("main_kw") or [])
        best = None
        best_div_warn = False
        for s in nat_cands:
            n = len(s)
            if not (lo <= n <= hi):
                continue
            if not title_valid(s, banned, max_repeat, parent, crowd_first, brand,
                               allow_size_system=allow_size_system, allow_amp=allow_amp,
                               allow_promo_words=allow_promo_words):
                continue
            is_exact_dup = s.lower() in existing_titles
            if is_exact_dup and not allow_dup:
                continue
            st = _content_toks(s)
            max_jac = max((_jaccard(st, ets) for ets in existing_toksets), default=0.0)
            f45_toks = _content_toks(s[:45])
            cov = sum(w for tk, w in tok_w.items() if tk in st) if tok_w else 0.0
            f45_score = sum(w for tk, w in tok_w.items() if tk in f45_toks) if tok_w else len(f45_toks) * 0.1
            natural_bonus = 0.6 if re.search(r"\b(mit|für|aus|und)\b", s) or "," in s else 0.0
            last_tok = word_tokens(s)[-1] if word_tokens(s) else ""
            filler_pen = -0.35 if last_tok in TITLE_FILLER_TAILS else 0.0
            dup_pen = -100.0 if is_exact_dup else (-4.0 if max_jac >= 0.75 else (-1.0 if max_jac >= 0.65 else 0.0))
            score = (round(dup_pen + cov * 1.5 + f45_score * 1.0 + natural_bonus + filler_pen, 4), -abs(n - target))
            if best is None or score > best[0]:
                best = (score, s, n)
                best_div_warn = (max_jac >= 0.75 and not is_exact_dup)
        if best:
            if best_div_warn:
                print(f"  [diversity] {p.get('sku', '?')} 最优自然候选与同批已有标题仍高相似")
            return (best[1], best[2])
        # 若自然候选未通过，直接失败暴露原因，不静默退化回暴力拼词
        return (None, 0)

    main_texts, tok_w = _parse_main_kw(p.get("main_kw") or [])
    if crowd_first and crowd and any(_has_crowd_word(x, crowd) for x in main_texts):
        cleaned_w = {}
        for k, v in tok_w.items():
            if k != crowd.lower():
                cleaned_w[k] = v
        tok_w = cleaned_w
    existing_titles = existing_titles or set()
    existing_toksets = existing_toksets or []
    best = None
    best_div_warn = False
    for s in build_title_candidates(p, banned, max_repeat, parent, crowd_first,
                                    allow_size_system=allow_size_system, allow_amp=allow_amp,
                                    allow_promo_words=allow_promo_words):
        n = len(s)
        if not (lo <= n <= hi):
            continue
        is_exact_dup = s.strip().lower() in existing_titles
        if is_exact_dup and not allow_dup:
            continue
        st = _content_toks(s)
        max_jac = max((_jaccard(st, ets) for ets in existing_toksets), default=0.0)
        # 移动端前 45 字符黄金区覆盖得分（按 main_kw 热度权重）
        f45_toks = _content_toks(s[:45])
        cov = sum(w for tk, w in tok_w.items() if tk in st)
        f45_score = sum(w for tk, w in tok_w.items() if tk in f45_toks)
        last_tok = word_tokens(s)[-1] if word_tokens(s) else ""
        filler_pen = -0.35 if last_tok in TITLE_FILLER_TAILS else 0.0
        dup_pen = -100.0 if is_exact_dup else (-4.0 if max_jac >= 0.75 else (-1.0 if max_jac >= 0.65 else 0.0))
        score = (round(dup_pen + cov * 1.5 + f45_score * 1.0 + filler_pen, 4), -abs(n - target), -len(s.split()))
        if best is None or score > best[0]:
            best = (score, s, n)
            best_div_warn = (max_jac >= 0.75 and not is_exact_dup)
    if best and best_div_warn:
        print(f"  [diversity] {p.get('sku', '?')} 最优可用标题与同批已有标题仍高相似（建议扩展差异化卖点词）")
    return (best[1], best[2]) if best else (None, 0)


def fit_highlight(p, lo=110, hi=125, min_parts=4, max_parts=7, banned=(), title="",
                  parent=False, multi_color=False, hl_format="comma_phrases",
                  allow_amp=False, allow_promo_words=None):
    phrases = [str(x).strip() for x in (p.get("hl_phrases") or []) if str(x).strip()]
    if not phrases:
        return (None, 0)
    title_low = title.lower()
    tw = _content_toks(title)
    check_color = bool(parent or multi_color)
    is_sentence = (hl_format == "sentence")
    best = None
    for r in range(min(min_parts, len(phrases)), min(max_parts, len(phrases)) + 1):
        for combo in combinations(phrases, r):
            s = ", ".join(combo)
            n = len(s)
            if not (lo <= n <= hi):
                continue
            if not is_sentence and (s.rstrip().endswith(".") or (_LANG == "de" and SENTENCE_VERBS.search(s))):
                continue
            if hit_banned(s, banned) or official_issues(s, allow_amp=allow_amp, allow_promo_words=allow_promo_words):
                continue
            if find_attr_contradictions(s):
                continue
            if check_color and _LANG == "de" and find_color_leaks(s):
                continue
            if len(set(combo)) != len(combo):
                continue
            if s.lower() in title_low or title_low in s.lower():
                continue
            hw = _content_toks(s)
            ov = len(tw & hw) / max(1, len(hw))
            low = s.lower()
            ov_pen = -max(0.0, ov - 0.20) * 12.0
            pad_pen = -1.5 * sum(1 for pd in HL_PADDING_PHRASES if pd in low)
            neg_pen = -5.0 * len(find_negative_framing(s))
            hl_target = (lo + hi) // 2
            score = (round(ov_pen + pad_pen + neg_pen, 4), -abs(n - hl_target), len(combo))
            if best is None or score > best[0]:
                best = (score, s, n)
    return (best[1], best[2]) if best else (None, 0)


def main():
    global CROWDS, CROWDS_LOW, _LANG
    ap = argparse.ArgumentParser(description="求解亚马逊多站点标题与亮点（默认 DE）")
    ap.add_argument("params")
    ap.add_argument("out")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--style", default=None, help="可选：单批 Listing 风格覆盖 JSON 路径（传 DEFAULT 忽略本机 copy_style.local.json）")
    ap.add_argument("--title-lo", type=int, default=None)
    ap.add_argument("--title-hi", type=int, default=None)
    ap.add_argument("--hl-lo", type=int, default=None)
    ap.add_argument("--hl-hi", type=int, default=None)
    ap.add_argument("--hl-min-parts", type=int, default=None)
    ap.add_argument("--hl-max-parts", type=int, default=None)
    ap.add_argument("--title-max-repeat", type=int, default=None)
    ap.add_argument("--parent", action="store_true", help="父体标题不放颜色与尺码")
    ap.add_argument("--no-crowd-first", action="store_true", help="关闭「标题含人群词则前置」规则")
    ap.add_argument("--allow-dup-titles", action="store_true", help="允许跨 SKU 重复标题（默认自动避让防内耗）")
    ap.add_argument("--banned-extra", default="", help="comma-separated extra banned words")
    a = ap.parse_args()

    prof = _load_site_profile(a.site)
    style = _load_copy_style(a.style, site_profile=prof)
    st_title = style["title"]
    st_hl = style["highlight"]
    st_lex = style["lexicon"]
    ack_risks = set((style.get("platform_overrides") or {}).get("acknowledged_risks") or [])

    site_code = prof["code"]
    _LANG = prof.get("language", "de")
    title_lo = a.title_lo if a.title_lo is not None else int(st_title["lo"])
    title_hi = a.title_hi if a.title_hi is not None else int(st_title["hi"])
    title_target = int(st_title["target"]) if (a.title_lo is None and a.title_hi is None) else (title_lo + title_hi) // 2
    hl_enabled = bool(st_hl["enabled"])
    hl_lo = a.hl_lo if a.hl_lo is not None else int(st_hl["lo"])
    hl_hi = a.hl_hi if a.hl_hi is not None else int(st_hl["hi"])
    hl_min_parts = a.hl_min_parts if a.hl_min_parts is not None else int(st_hl["min_parts"])
    hl_max_parts = a.hl_max_parts if a.hl_max_parts is not None else int(st_hl["max_parts"])
    hl_format = str(st_hl.get("format") or "comma_phrases")
    title_max_repeat = a.title_max_repeat if a.title_max_repeat is not None else int(st_title["max_word_repeat"])
    crowd_first = False if a.no_crowd_first else bool(st_title["crowd_first"])
    allow_dup = a.allow_dup_titles or bool(st_title["allow_dup_titles"])
    allow_size_system = bool(st_title["allow_size_system"])
    allow_amp = "allow_ampersand" in ack_risks
    allow_words = {str(w).strip().lower() for w in (st_lex.get("allow_words") or []) if str(w).strip()}
    allow_promo_words = allow_words if "allow_promo_or_subjective" in ack_risks else None
    if site_code != "DE" and prof.get("crowd_words"):
        CROWDS = tuple(prof["crowd_words"])
        CROWDS_LOW = {c.lower() for c in CROWDS}

    base_banned = [w for w in BANNED if w.lower() not in allow_words]
    extra_style_banned = [str(w).strip().lower() for w in (st_lex.get("extra_banned_words") or []) if str(w).strip()]
    banned = base_banned + extra_style_banned + [w.strip().lower() for w in a.banned_extra.split(",") if w.strip()]
    with open(a.params, encoding="utf-8-sig") as fh:
        params = json.load(fh)
    out, fails = [], []
    existing_titles, existing_toksets = set(), []
    for p in params:
        sku = p.get("sku", "?")
        is_multi_color = bool(p.get("multi_color", False))
        _sell = str(p.get("main_sell") or "").strip()
        if not allow_size_system and _sell and SIZE_SYSTEM_RE.search(_sell):
            print(f"  [params] {sku} main_sell={_sell!r} 属尺码体系词，标题禁写，已忽略；请移入 hl_phrases（亮点）与关键词列")
            p["main_sell"] = ""
        t, nt = fit_title(
            p, title_lo, title_hi, title_target, banned, title_max_repeat,
            a.parent, crowd_first,
            existing_titles=existing_titles, existing_toksets=existing_toksets,
            allow_dup=allow_dup,
            allow_size_system=allow_size_system,
            allow_amp=allow_amp,
            allow_promo_words=allow_promo_words,
        )
        if not t:
            print("  [title fail]", sku, "main_kw=", p.get("main_kw"), "extra_kw=", p.get("extra_kw"))
            fails.append((sku, "char-fit-or-rule", nt, 0))
            continue
        has_hl_input = bool(p.get("hl_phrases"))
        if not hl_enabled and not has_hl_input:
            h, nh = "", 0
        elif not hl_enabled and has_hl_input and a.hl_lo is None and a.hl_hi is None:
            # 非亮点站点若传入 hl_phrases 但未启用亮点，允许直接跳过而不误判失败
            h, nh = "", 0
        else:
            h, nh = fit_highlight(p, hl_lo, hl_hi, hl_min_parts, hl_max_parts, banned, t or "",
                                  parent=a.parent, multi_color=is_multi_color,
                                  hl_format=hl_format, allow_amp=allow_amp, allow_promo_words=allow_promo_words)
            if not h:
                print("  [highlight fail]", sku, "hl_phrases=", p.get("hl_phrases"))
                fails.append((sku, "char-fit-or-rule", nt, nh))
                continue
        existing_titles.add(t.strip().lower())
        existing_toksets.append(_content_toks(t))
        out.append({"sku": sku, "name": p.get("name", ""),
                    "title": t, "highlight": h,
                    "title_len": nt, "highlight_len": nh,
                    "crowd": p.get("crowd") or "",
                    "brand": p.get("brand") or ""})

    print("solved:", len(out), "failed:", fails)
    if out:
        print("title range:", min(x["title_len"] for x in out), "-", max(x["title_len"] for x in out))
        print("highlight range:", min(x["highlight_len"] for x in out), "-", max(x["highlight_len"] for x in out))
    if fails:
        raise SystemExit("Fix parameter JSON before writing output.")

    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as fh:
        json.dump([{k: v for k, v in x.items() if k != "name"} for x in out],
                  fh, ensure_ascii=False, indent=2)
    print("written:", a.out)


if __name__ == "__main__":
    main()
