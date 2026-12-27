# -*- coding: utf-8 -*-
"""Machine-verify generated Amazon DE copy against v2.8+ hard constraints + official Amazon rules.

Usage:
  python validate.py <copy.json> <bullets.json> [--banned-extra "herren,damen"] [--title-lo 68] ...

Defaults (synced with amazon-de-pipeline-flash/config/口径.yaml v2.8+):
  - title 68-75 chars, keyword-first + at most 1 main selling point, no word >2 times
  - highlight 110-125 chars, 4-7 comma-separated phrases, no crowd prefix required
  - 5 bullets, each 200-254 chars (official EU guideline: 10-<255), total 1024-1294 incl. 4x "<br><br>"
  - "Header: description" (colon + space), sentence fragments separated by "; ", no "." inside,
    no trailing punctuation, no composition/care/origin repetition, bullet 5 = Lieferumfang positive delivery
"""
import argparse
import collections
import importlib.util
import json
import re
import sys
from pathlib import Path

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

_FALLBACK_SITE_SPECS = {
    "DE": {"code": "DE", "language": "de", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "bullet_range": [200, 254], "bullet5_header": "Lieferumfang:", "crowd_words": ["Damen", "Herren", "Mädchen", "Jungen", "Kinder", "Baby", "Unisex"]},
    "US": {"code": "US", "language": "en", "title_range": [140, 200], "highlight_enabled": False, "highlight_range": None, "bullet_range": [150, 499], "bullet5_header": "Package Includes:", "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
    "UK": {"code": "UK", "language": "en", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "bullet_range": [200, 254], "bullet5_header": "Package Includes:", "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
    "FR": {"code": "FR", "language": "fr", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "bullet_range": [200, 254], "bullet5_header": "Contenu:", "crowd_words": ["Femme", "Femmes", "Homme", "Hommes", "Fille", "Filles", "Garçon", "Garçons", "Enfant", "Enfants", "Bébé", "Mixte", "Unisexe"]},
    "IT": {"code": "IT", "language": "it", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "bullet_range": [200, 254], "bullet5_header": "Contenuto:", "crowd_words": ["Donna", "Uomo", "Bambina", "Bambino", "Bambini", "Ragazza", "Ragazzo", "Neonato", "Unisex"]},
    "ES": {"code": "ES", "language": "es", "title_range": [68, 75], "highlight_enabled": True, "highlight_range": [110, 125], "bullet_range": [200, 254], "bullet5_header": "Contenido:", "crowd_words": ["Mujer", "Mujeres", "Hombre", "Hombres", "Niña", "Niñas", "Niño", "Niños", "Infantil", "Bebé", "Unisex"]},
    "JP": {"code": "JP", "language": "ja", "title_range": [60, 120], "highlight_enabled": False, "highlight_range": None, "bullet_range": [100, 250], "bullet5_header": "セット内容:", "crowd_words": ["レディース", "メンズ", "ガールズ", "ボーイズ", "キッズ", "ベビー", "男女兼用", "ユニセックス"]},
    "CA": {"code": "CA", "language": "en", "title_range": [140, 200], "highlight_enabled": False, "highlight_range": None, "bullet_range": [150, 499], "bullet5_header": "Package Includes:", "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
    "AU": {"code": "AU", "language": "en", "title_range": [140, 200], "highlight_enabled": False, "highlight_range": None, "bullet_range": [150, 499], "bullet5_header": "Package Includes:", "crowd_words": ["Women", "Men", "Girls", "Boys", "Kids", "Toddler", "Toddlers", "Baby", "Unisex"]},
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
    b_rng = sp.get("bullet_range") or [200, 254]
    code = sp.get("code", "DE")
    return {
        "title": {"lo": int(t_rng[0]), "hi": int(t_rng[1]), "crowd_first": True,
                  "allow_size_system": False, "max_word_repeat": 2, "allow_dup_titles": False},
        "highlight": {"enabled": bool(sp.get("highlight_enabled", True)), "lo": int(hl_rng[0]), "hi": int(hl_rng[1]),
                      "min_parts": 4, "max_parts": 7, "format": "comma_phrases"},
        "bullets": {"count": 5, "item_min": int(b_rng[0]), "item_max": int(b_rng[1]),
                    "bulk_lo": 1024 if code == "DE" else 5 * int(b_rng[0]) + 32,
                    "bulk_hi": 1294 if code == "DE" else 5 * int(b_rng[1]) + 32,
                    "header_style": "colon", "clause_style": "semicolon",
                    "bullet5_mode": "lieferumfang", "bullet5_custom_header": "",
                    "forbid_dedicated_fields": True, "default_bullet5_header": sp.get("bullet5_header", "Lieferumfang:")},
        "lexicon": {"extra_banned_words": [], "allow_words": []},
        "platform_overrides": {"acknowledged_risks": []},
        "_meta": {"source_label": "内置回退默认", "custom_diffs": [], "acknowledged_risks": [],
                  "site_official_limits": {"code": code, "title_max": int(t_rng[1]), "hl_max": 125, "bullet_max": int(b_rng[1])}},
    }


CROWDS = ("Herren", "Damen", "Mädchen", "Jungen", "Kinder", "Baby")

# 跨品类通用禁词（品牌 + 礼品/节日）；错季/错品类词请按批次通过 --banned-extra 传入（避免误伤秋冬/加绒款）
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

PROMO = ["kostenlos", "kostenlose", "kostenloser", "gratis", "rabatt", "sale", "angebot",
         "aktion", "günstig", "billig", "versandkostenfrei", "qualitätsgarantie",
         "bestseller", "best seller", "free shipping", "hot item", "testsieger", "nr. 1", "nr.1",
         "nummer 1", "top-qualität", "perfekt", "unschlagbar", "neuheit", "neues produkt",
         "neu angekommen", "exklusiv", "reduziert", "beste", "besten", "bester",
         "livraison gratuite", "meilleur vendeur", "spedizione gratuita", "miglior venditore",
         "envío gratis", "envio gratis", "más vendido", "mas vendido"]

CLAIMS = ["garantiert", "garantieren", "garantie", "maximal", "maximale", "maximalen", "maximaler",
          "hochwertig", "hochwertige", "hochwertiger", "hochwertiges", "langlebig", "langlebige",
          "langlebiger", "ideal", "ideale", "idealer", "stets", "perfekt", "perfekte", "perfekter",
          "absolut", "bestseller", "testsieger", "nr. 1", "nr.1", "nummer 1", "unschlagbar",
          "beste", "bester", "besten"]
PROMO_RE = re.compile(
    r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])(" + "|".join(re.escape(x) for x in sorted(set(PROMO + CLAIMS), key=len, reverse=True)) + r")(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])"
    r"|(?:送料無料|最安値)",
    re.I,
)

# 欧盟及多语种高危宣称（无证医疗/杀菌/100%保证/非材质 100% 为错误；抗菌/环保/有机/第三方认证为警告）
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
    r"oeko[\s\-]?tex|ökotex|gots|grs[\s\-]?zertifiziert\w*|bluesign|fair[\s\-]?trade|"
    r"tüv[\s\-]?geprüft\w*|tuv[\s\-]?geprueft\w*|ce[\s\-]?geprüft\w*|ce[\s\-]?zertifiziert\w*|"
    r"dermatologisch\s+getestet|klinisch\s+getestet|fsc[\s\-]?zertifiziert\w*|reach[\s\-]?konform\w*|"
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
_SIZE_TABLE_HINTS = {
    "de": ("Größentabelle", "Maßtabelle"),
    "en": ("size chart", "size guide"),
    "fr": ("guide des tailles", "tableau des tailles"),
    "it": ("tabella delle taglie", "guida alle taglie"),
    "es": ("tabla de tallas", "guía de tallas"),
    "ja": ("サイズ表",),
}
PLACEHOLDERS = ["n/a", "tbd", "todo", "待定", "文案待定", "待补", "占位"]
ASIN_RE = re.compile(r"\bB0[A-Z0-9]{8}\b")
EMOJI_RE = re.compile("[\U0001F300-\U0001FAFF\u2600-\u27BF\uFE0F]")
GUARANTEE = ["geld-zurück", "geld zurück", "rückerstattung", "zufriedenheitsgarantie",
             "ohne wenn und aber", "unbedingte garantie", "volle rückgabe"]
COMPARE = ["besser als", "im vergleich zu", "testsieger", "nr. 1", "nr.1", "nummer 1"]
DEDICATED_FIELD_RE = re.compile(
    r"\b(waschen|waschbar|bügeln|buegeln|trocknen|bleichen|reinigung|pflege|pflegehinweis|waschanleitung|"
    r"30°|40°|zusammensetzung|materialzusammensetzung|fasergehalt|herkunftsland|hergestellt in|ursprungsland|made in|"
    r"\d+\s*%\s*(polyester|elasthan|elastan|baumwolle|viskose|polyamid|acryl|wolle|seide))\b", re.I)
EN_DEDICATED_FIELD_RE = re.compile(
    r"\b(machine\s+wash\w*|hand\s+wash\w*|dry\s+clean\w*|tumble\s+dry|do\s+not\s+bleach|"
    r"\d+\s*%\s*(?:cotton|polyester|silk|wool|linen|viscose|elastane|nylon|spandex|rayon|acrylic))\b",
    re.I,
)
UNINCLUDED_RE = re.compile(r"\b(nicht im lieferumfang|abgebildete\w*|nicht enthalten|sind nicht dabei|ohne\s+\w+\s+nicht)\b", re.I)
SENTENCE_VERBS = re.compile(r"\b(ist|sind|bleibt|lässt|lassen|wirkt|zeigt|passt|sitzt|fällt|beträgt|kann|hat)\b", re.I)
BAD_HL_PUNCT = set("!?_;:|~#<>.")
PNG_PUNCT = ".!?"
SIZE_ONLY = {"xs", "s", "m", "l", "xl", "xxl", "xxxl", "34", "36", "38", "40", "42", "44", "46", "48", "50", "52"}
SIZE_COLOR = SIZE_ONLY | {
    "schwarz", "weiß", "weiss", "rot", "blau", "grün", "grau", "beige", "lila", "gold", "silber", "rosa", "braun",
}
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
# 意图型长尾词（v2.22 收敛版 + 词根归一）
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


def _norm_intent_root(tok):
    w = str(tok or "").strip().lower().replace("ä", "a").replace("ö", "o").replace("ü", "u").replace("ß", "ss")
    for pfx, dst in (
        ("party", "party"), ("silvester", "silvester"), ("weihnachtsfeier", "weihnachtsfeier"),
        ("hochzeit", "hochzeit"), ("cocktail", "cocktail"), ("buero", "buero"), ("buro", "buero"),
        ("alltag", "alltag"), ("urlaub", "urlaub"), ("freizeit", "freizeit"),
    ):
        if w.startswith(pfx):
            return dst
    if w.startswith(("schwangerschaft", "umstands")):
        return "umstand"
    if w.startswith(("mollig", "curvy")) or re.match(r"grosse\s*\d+", w):
        return "curvy_plus"
    return w


def hit_banned(text, banned):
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


def word_tokens(s):
    return [w.strip(",.;:!?\"'()–-").lower() for w in s.split() if w.strip(",.;:!?\"'()–-")]


def official_issues(s, check_title_style=True, language="de", allow_amp=False, allow_promo_words=None):
    eff_lang = str(language or "de").strip().lower()[:2]
    func_words = FUNC_WORDS_BY_LANG.get(eff_lang, FUNC_WORDS)
    issues = []
    bad = sorted({c for c in s if c in BAD_CHARS})
    if bad:
        issues.append("bad-chars:" + "".join(bad))
    if "&" in s and not allow_amp:
        issues.append("amp")
    if EMOJI_RE.search(s):
        issues.append("emoji")
    for mo in PROMO_RE.finditer(s):
        hw = mo.group(0)
        if allow_promo_words and hw.lower() in allow_promo_words:
            continue
        issues.append("promo-or-claim:" + hw)
        break
    mo_med = EU_MEDICAL_RE.search(s)
    if mo_med:
        issues.append("eu-medical:" + mo_med.group(0))
    cert_spans = [(mc.start(), mc.end()) for mc in EU_CERT_RE.finditer(s)]
    if EU_ABS_100_RE.search(s):
        issues.append("abs-100%")
    for m in re.finditer(r"[A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß]+", s):
        w = m.group(0)
        if any(cs <= m.start() and m.end() <= ce for cs, ce in cert_spans):
            continue
        if len(w) >= 3 and w.isupper() and w not in CAPS_OK:
            issues.append("allcaps:" + w)
    if check_title_style and eff_lang != "ja":
        for idx_w, w in enumerate(s.split()):
            if idx_w == 0:
                continue
            core = w.strip(",.;:!?–—-\"'()")
            if core and core[0].isupper() and core[1:].islower() and core.lower() in func_words:
                issues.append("func-word-capitalized:" + core)
    low = s.lower()
    for ph in PLACEHOLDERS:
        if ph in low:
            issues.append("placeholder:" + ph)
    if ASIN_RE.search(s):
        issues.append("asin")
    if "http" in low or "www." in low or "@" in s or "tel." in low:
        issues.append("external-contact")
    if re.search(r"\b(two|three|four|five|six|seven|eight|nine)\b", low):
        issues.append("spelled-number")
    return issues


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
AI_CLICHE_PATTERNS = ("überzeugt mit", "rundet das", "sorgt für", "verleiht", "bietet", "kombiniert", "begleitet")
PADDING_TAILS = (
    "einzeln verpackt geliefert",
    "sorgfältig verpackt für den versand",
    "ordentlich verpackt für den versand",
    "vielseitig kombinierbar",
    "pflegeleichte oberfläche",
)
TITLE_FILLER_TAILS = {"chic", "locker", "leger", "bequem", "schick", "modisch", "trendig", "edel", "toll"}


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


def _content_toks(s):
    return {w for w in word_tokens(s) if w not in FUNC_WORDS and len(w) >= 3}


def _jaccard(a, b):
    if not a and not b:
        return 0.0
    return len(a & b) / max(1, len(a | b))


def _score_copy_batch(copy, by_sku, exact_dup_skus, near_dup_skus, over_headers, parent=False,
                      title_lo=68, title_hi=75, hl_enabled=True, lang="de"):
    """独立内置 0–100 评分卡（避免 validate.py 依赖 lib/ 目录，保持双脚本字节级镜像）。"""
    eff_lang = str(lang or "de").strip().lower()
    size_hints = _SIZE_TABLE_HINTS.get(eff_lang[:2], _SIZE_TABLE_HINTS["de"])
    per_sku = {}
    for x in copy:
        sku = x["sku"]
        t, hl = x["title"], str(x.get("highlight") or "")
        b_obj = by_sku.get(sku) or {}
        b = b_obj.get("bullets", "").split("<br><br>") if b_obj.get("bullets") else []
        full_b = " ".join(b)
        sugs = []
        # D1 标题 (20)
        d1 = 20.0
        if not (title_lo <= len(t) <= title_hi):
            d1 -= 8 if len(t) > title_hi or len(t) < max(40, title_lo - 13) else 3
        if len([w for w in word_tokens(t[:45]) if w not in FUNC_WORDS and len(w) >= 3]) < 4:
            d1 -= 4
            sugs.append("前45字符核心词偏少")
        tc = find_attr_contradictions(t)
        if tc:
            d1 -= 8
            sugs.append(f"属性矛盾:{[c[0] for c in tc]}")
        tsyn = find_title_synonym_dups(t)
        if tsyn:
            d1 -= 6
            sugs.append(f"同义重复:{[f'{c[1]}/{c[2]}' for c in tsyn]}")
        tt = word_tokens(t)
        if tt and tt[-1] in TITLE_FILLER_TAILS:
            d1 -= 2.5
            sugs.append(f"尾词泛化:{tt[-1]}")
        d1 = max(0.0, round(d1, 1))
        # D2 差异化 (20)
        d2 = 20.0
        if sku in exact_dup_skus:
            d2 -= 12
            sugs.append("同批标题100%重复")
        elif sku in near_dup_skus:
            d2 -= 5
            sugs.append("同批标题高相似")
        ovh = [pt.split(":", 1)[0].strip() for pt in b if ":" in pt and pt.split(":", 1)[0].strip() in over_headers]
        if ovh:
            d2 -= min(4.0, 2.5 * len(ovh))
            sugs.append(f"小标题雷同:{ovh}")
        d2 = max(0.0, round(d2, 1))
        # D3 亮点协同 (15)
        d3 = 15.0
        tw, hw = _content_toks(t), _content_toks(hl)
        ov = (len(tw & hw) / max(1, len(hw))) if hw else 0.0
        if hl_enabled and ov > 0.35:
            d3 -= 4
            sugs.append(f"标题-亮点重叠{ov:.0%}")
        elif hl_enabled and ov > 0.25:
            d3 -= 2
        full_leaks = find_color_leaks(t + " , " + hl + " ; " + full_b) if (parent and eff_lang.startswith("de")) else []
        if full_leaks:
            d3 -= 5
            sugs.append(f"多色全字段串色:{full_leaks}")
        if any(pd in hl.lower() for pd in PADDING_TAILS):
            d3 -= 1.5
        d3 = max(0.0, round(d3, 1))
        # D4 转化表达 (15)
        d4 = 15.0
        negs = sorted(set(find_negative_framing(hl + " ; " + full_b)))
        if negs:
            d4 -= min(7.0, 3.5 * len(negs))
            sugs.append(f"负向劝退:{negs}")
        cl_n = sum(full_b.lower().count(p) for p in AI_CLICHE_PATTERNS)
        if cl_n > 2:
            d4 -= min(4.0, (cl_n - 2) * 1.2)
            sugs.append(f"AI模板腔{cl_n}次")
        b_pad = [pd for pd in PADDING_TAILS if pd in full_b.lower()]
        if b_pad:
            d4 -= min(3.0, len(b_pad) * 1.0)
            sugs.append(f"注水尾句:{b_pad}")
        d4 = max(0.0, round(d4, 1))
        # D5 SEO 中性 (20，JSON 模式无词池)
        d5 = 16.0
        # D6 合规净度 (10)
        d6 = 10.0
        if b and not any(h.lower() in b[-1].lower() for h in size_hints):
            d6 -= 1.0
        if EU_WARN_RE.search(t + " " + hl + " " + full_b):
            d6 -= 2.0
        total = round(d1 + d2 + d3 + d4 + d5 + d6, 1)
        if tc or tsyn or sku in exact_dup_skus or full_leaks:
            total = min(total, 79.9)
        grade = "S" if total >= 90 else ("A" if total >= 80 else ("B" if total >= 70 else ("C" if total >= 60 else "D")))
        per_sku[sku] = {"total": total, "grade": grade, "ov": round(ov, 3), "suggestions": sugs}
    avg = round(sum(v["total"] for v in per_sku.values()) / max(1, len(per_sku)), 1)
    return avg, per_sku


def title_repeats(s, max_repeat):
    key = [w for w in word_tokens(s) if w not in FUNC_WORDS]
    return sorted({w for w in key if key.count(w) > max_repeat})


def main():
    global CROWDS
    ap = argparse.ArgumentParser(description="校验亚马逊多站点文案 JSON（默认 DE）")
    ap.add_argument("copy")
    ap.add_argument("bullets")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--style", default=None, help="可选：单批 Listing 风格覆盖 JSON 路径（传 DEFAULT 忽略本机 copy_style.local.json）")
    ap.add_argument("--title-lo", type=int, default=None)
    ap.add_argument("--title-hi", type=int, default=None)
    ap.add_argument("--hl-lo", type=int, default=None)
    ap.add_argument("--hl-hi", type=int, default=None)
    ap.add_argument("--hl-min-parts", type=int, default=None)
    ap.add_argument("--hl-max-parts", type=int, default=None)
    ap.add_argument("--title-max-repeat", type=int, default=None)
    ap.add_argument("--bulk-lo", type=int, default=None, help="total bullets chars floor")
    ap.add_argument("--bulk-hi", type=int, default=None, help="total bullets chars cap")
    ap.add_argument("--item-min", type=int, default=None, help="per-bullet chars floor")
    ap.add_argument("--item-max", type=int, default=None, help="per-bullet chars cap")
    ap.add_argument("--parent", action="store_true", help="父体标题不放颜色与尺码")
    ap.add_argument("--no-crowd-first", action="store_true", help="关闭「标题含人群词则前置」校验")
    ap.add_argument("--allow-dup-titles", action="store_true", help="同批重复标题降级为 WARN（默认 ERROR）")
    ap.add_argument("--score", action="store_true", help="输出 0–100 高转化文案质量评分卡")
    ap.add_argument("--banned-extra", default="", help="comma-separated extra banned words")
    a = ap.parse_args()

    prof = _load_site_profile(a.site)
    style = _load_copy_style(a.style, site_profile=prof)
    st_t = style["title"]
    st_hl = style["highlight"]
    st_b = style["bullets"]
    st_lex = style["lexicon"]
    ack_risks = set((style.get("platform_overrides") or {}).get("acknowledged_risks") or [])
    off_limits = (style.get("_meta") or {}).get("site_official_limits") or {}

    site_code = prof["code"]
    lang = prof.get("language", "de")
    official_title_max = int(off_limits.get("title_max") or (prof.get("title_range") or [68, 75])[1])
    official_hl_max = int(off_limits.get("hl_max") or 125)
    official_bullet_max = int(off_limits.get("bullet_max") or (prof.get("bullet_range") or [200, 254])[1])

    title_lo = a.title_lo if a.title_lo is not None else int(st_t["lo"])
    title_hi = a.title_hi if a.title_hi is not None else int(st_t["hi"])
    hl_enabled = bool(st_hl["enabled"])
    hl_lo = a.hl_lo if a.hl_lo is not None else int(st_hl["lo"])
    hl_hi = a.hl_hi if a.hl_hi is not None else int(st_hl["hi"])
    hl_min_parts = a.hl_min_parts if a.hl_min_parts is not None else int(st_hl["min_parts"])
    hl_max_parts = a.hl_max_parts if a.hl_max_parts is not None else int(st_hl["max_parts"])
    hl_format = str(st_hl.get("format") or "comma_phrases")
    title_max_repeat = a.title_max_repeat if a.title_max_repeat is not None else int(st_t["max_word_repeat"])
    crowd_first = False if a.no_crowd_first else bool(st_t["crowd_first"])
    allow_dup_titles = a.allow_dup_titles or bool(st_t["allow_dup_titles"])
    allow_size_system = bool(st_t["allow_size_system"])
    bullet_count = int(st_b.get("count", 5))
    item_min = a.item_min if a.item_min is not None else int(st_b["item_min"])
    item_max = a.item_max if a.item_max is not None else int(st_b["item_max"])
    bulk_lo = a.bulk_lo if a.bulk_lo is not None else int(st_b["bulk_lo"])
    bulk_hi = a.bulk_hi if a.bulk_hi is not None else int(st_b["bulk_hi"])
    header_style = str(st_b.get("header_style") or "colon")
    clause_style = str(st_b.get("clause_style") or "semicolon")
    forbid_dedicated = bool(st_b.get("forbid_dedicated_fields", True))
    b5_mode = str(st_b.get("bullet5_mode") or "lieferumfang")
    bullet5_header = str(st_b.get("bullet5_custom_header") or "") if b5_mode == "custom" else str(st_b.get("default_bullet5_header") or "Lieferumfang:")
    b5_hdr_low = bullet5_header.strip().strip(":：【】").lower()
    allow_amp = "allow_ampersand" in ack_risks
    allow_words = {str(w).strip().lower() for w in (st_lex.get("allow_words") or []) if str(w).strip()}
    allow_promo_words = allow_words if "allow_promo_or_subjective" in ack_risks else None
    if site_code != "DE" and prof.get("crowd_words"):
        CROWDS = tuple(prof["crowd_words"])

    with open(a.copy, encoding="utf-8-sig") as fh:
        copy = json.load(fh)
    with open(a.bullets, encoding="utf-8-sig") as fh:
        bullets = json.load(fh)
    by_sku = {x["sku"]: x for x in bullets}
    base_banned = [w for w in BANNED if w.lower() not in allow_words]
    extra_style_banned = [str(w).strip().lower() for w in (st_lex.get("extra_banned_words") or []) if str(w).strip()]
    banned = base_banned + extra_style_banned + [w.strip().lower() for w in a.banned_extra.split(",") if w.strip()]

    errors, warnings, infos = [], [], []
    if len(copy) != len(bullets):
        errors.append("copy/bullets record count mismatch")
    if set(x["sku"] for x in copy) != set(by_sku):
        errors.append("SKU sets differ between copy and bullets")

    for x in copy:
        sku = x["sku"]
        t = x["title"]
        h = str(x.get("highlight") or "")
        nt, nh = len(t), len(h)
        check_hl = hl_enabled or bool(h)
        if not (title_lo <= nt <= title_hi):
            errors.append(f"{sku} title {nt} out of [{title_lo},{title_hi}]")
        elif nt > official_title_max and "title_max_exceeded" in ack_risks:
            warnings.append(f"[用户确认风险降级:title_max_exceeded] {sku} title {nt} 超过官方上限 {official_title_max}")
        if check_hl and hl_lo is not None and hl_hi is not None:
            if not (hl_lo <= nh <= hl_hi):
                errors.append(f"{sku} highlight {nh} out of [{hl_lo},{hl_hi}]")
            elif nh > official_hl_max and "highlight_max_exceeded" in ack_risks:
                warnings.append(f"[用户确认风险降级:highlight_max_exceeded] {sku} highlight {nh} 超过官方上限 {official_hl_max}")
        if "FSA" in t or "HSA" in t:
            errors.append(f"{sku} title FSA/HSA")
        if not allow_size_system:
            m_size = SIZE_SYSTEM_RE.search(t)
            if m_size:
                errors.append(f"{sku} title 尺码体系词禁入标题: {m_size.group(0)}（大码/Plus Size 归亮点与关键词列）")
        check_fields = (("title", t), ("highlight", h)) if check_hl else (("title", t),)
        for field, txt in check_fields:
            iss = official_issues(txt, check_title_style=True, language=lang,
                                  allow_amp=allow_amp, allow_promo_words=allow_promo_words)
            if iss:
                errors.append(f"{sku} {field} official: {iss}")
            if allow_amp and "&" in txt:
                warnings.append(f"[用户确认风险降级:allow_ampersand] {sku} {field} contains '&'")
            if allow_promo_words:
                for mp in PROMO_RE.finditer(txt):
                    if mp.group(0).lower() in allow_promo_words:
                        warnings.append(f"[用户确认风险降级:allow_promo_or_subjective] {sku} {field} allowed word: {mp.group(0)}")
            for mw in EU_WARN_RE.finditer(txt):
                warnings.append(f"{sku} {field} EU claim needs proof: {mw.group(0)}")
        reps = title_repeats(t, title_max_repeat)
        if reps:
            errors.append(f"{sku} title repeats >{title_max_repeat}: {reps}")
        if a.parent:
            t_tok_set = set(word_tokens(t))
            if (lang == "de" and (t_tok_set & SIZE_COLOR)) or (lang != "de" and (t_tok_set & SIZE_ONLY)):
                errors.append(f"{sku} parent title contains color/size")
        t_conf = find_attr_contradictions(t)
        if t_conf:
            errors.append(f"{sku} title attribute contradiction: {t_conf}")
        t_syn = find_title_synonym_dups(t)
        if t_syn:
            errors.append(f"{sku} title synonym duplication: {t_syn}")
        if a.parent and lang == "de":
            if check_hl:
                h_leaks = find_color_leaks(h)
                if h_leaks:
                    warnings.append(f"{sku} parent highlight color leak: {h_leaks}")
            t_leaks = find_color_leaks(t)
            if t_leaks:
                errors.append(f"{sku} parent title color leak: {t_leaks}")
        if check_hl:
            hl_conf = find_attr_contradictions(h)
            if hl_conf:
                warnings.append(f"{sku} highlight attribute contradiction: {hl_conf}")
            negs_hl = find_negative_framing(h)
            if negs_hl:
                warnings.append(f"{sku} highlight negative framing: {negs_hl}")
        brand = str(x.get("brand") or "").strip()
        if crowd_first:
            crowds_low = {c.lower() for c in CROWDS}
            toks = word_tokens(t)
            present_crowds = [w for w in toks if w in crowds_low]
            if present_crowds:
                start_idx = len(word_tokens(brand)) if brand else 0
                if start_idx >= len(toks) or toks[start_idx] not in crowds_low:
                    errors.append(f"{sku} title contains crowd word {present_crowds} not at start")
        if check_hl:
            parts = [p.strip() for p in h.split(",") if p.strip()]
            if hl_lo is not None and hl_hi is not None and not (hl_min_parts <= len(parts) <= hl_max_parts):
                errors.append(f"{sku} highlight parts {len(parts)} out of [{hl_min_parts},{hl_max_parts}]")
            if hl_format != "sentence":
                if h.rstrip().endswith(".") or any(c in h for c in BAD_HL_PUNCT):
                    errors.append(f"{sku} highlight punctuation/ending")
                if lang == "de" and SENTENCE_VERBS.search(h):
                    errors.append(f"{sku} highlight contains full-sentence verb")
            if h.lower() in t.lower() or t.lower() in h.lower():
                errors.append(f"{sku} highlight repeats title verbatim")
        hits = hit_banned(t + (" " + h if h else ""), banned)
        if hits:
            errors.append(f"{sku} banned {hits}")

        b = by_sku.get(sku)
        if not b:
            continue
        text = b["bullets"]
        parts = text.split("<br><br>")
        total = len(text)
        if not (bulk_lo <= total <= bulk_hi):
            errors.append(f"{sku} bullets total {total} out of [{bulk_lo},{bulk_hi}]")
        if len(parts) != bullet_count:
            errors.append(f"{sku} bullet count {len(parts)} != {bullet_count}")
        for part in parts:
            n = len(part)
            if n > item_max or n < item_min:
                errors.append(f"{sku} bullet len {n} out of [{item_min},{item_max}]")
            elif site_code in ("DE", "UK", "FR", "IT", "ES") and n >= 255 and "bullet_max_exceeded" in ack_risks:
                warnings.append(f"[用户确认风险降级:bullet_max_exceeded] {sku} bullet len {n} >= 255")
        iss = official_issues(text.replace("<br><br>", " "), check_title_style=False, language=lang,
                              allow_amp=allow_amp, allow_promo_words=allow_promo_words)
        if iss:
            errors.append(f"{sku} bullets official: {iss}")
        if allow_amp and "&" in text:
            warnings.append(f"[用户确认风险降级:allow_ampersand] {sku} bullets contains '&'")
        if allow_promo_words:
            for mp in PROMO_RE.finditer(text.replace("<br><br>", " ")):
                if mp.group(0).lower() in allow_promo_words:
                    warnings.append(f"[用户确认风险降级:allow_promo_or_subjective] {sku} bullets allowed word: {mp.group(0)}")
        for mw in EU_WARN_RE.finditer(text.replace("<br><br>", " ")):
            warnings.append(f"{sku} bullets EU claim needs proof: {mw.group(0)}")
        bhits = hit_banned(text.replace("<br><br>", " "), banned)
        if bhits:
            errors.append(f"{sku} bullets banned {bhits}")
        for g in GUARANTEE:
            if g in text.lower():
                errors.append(f"{sku} guarantee wording: {g}")
        for c in COMPARE:
            if c in text.lower():
                errors.append(f"{sku} comparative wording: {c}")
        dup_parts = []
        for i, part in enumerate(parts, 1):
            if header_style != "bracket" and ("【" in part or "】" in part):
                errors.append(f"{sku} bullet {i} uses 【】 (official style: 'Header: description')")
            if header_style == "colon":
                if lang == "ja" and "：" in part and ": " not in part:
                    head, sep, body = part.partition("：")
                else:
                    head, sep, body = part.partition(": ")
                if not sep:
                    errors.append(f"{sku} bullet {i} missing 'Header: ' colon structure")
                elif not (2 <= len(head) <= 80) or ":" in head or "：" in head:
                    errors.append(f"{sku} bullet {i} header invalid: {head!r}")
                elif lang != "ja" and not head[0].isupper():
                    errors.append(f"{sku} bullet {i} header not uppercase")
                if body and lang != "ja" and not (body[0].isupper() or body[0].isdigit()):
                    errors.append(f"{sku} bullet {i} body not uppercase")
            elif header_style == "bracket":
                m_br = re.match(r"^【([^【】]{1,80})】(.*)$", part)
                if not m_br:
                    errors.append(f"{sku} bullet {i} missing '【Header】body' bracket structure")
                    body = part
                else:
                    body = m_br.group(2).strip()
            else:
                body = part
            if clause_style != "sentence":
                if "." in part:
                    errors.append(f"{sku} bullet {i} contains full stop (use '; ' fragments)")
                if part.rstrip()[-1:] in PNG_PUNCT:
                    errors.append(f"{sku} bullet {i} ends with punctuation")
            if forbid_dedicated:
                if lang == "de":
                    m = DEDICATED_FIELD_RE.search(part)
                    if m:
                        errors.append(f"{sku} bullet {i} repeats dedicated field: {m.group(0)}")
                if lang == "en" or lang == "de":
                    me = EN_DEDICATED_FIELD_RE.search(part)
                    if me:
                        warnings.append(f"{sku} bullet {i} may repeat dedicated field (care/material): {me.group(0)}")
            if lang == "de":
                m = UNINCLUDED_RE.search(part)
                if m:
                    errors.append(f"{sku} bullet {i} names unincluded item: {m.group(0)}")
            dup_parts.append(body.strip())
        if len(set(dup_parts)) < bullet_count:
            errors.append(f"{sku} duplicate bullet bodies")
        if b5_mode == "lieferumfang":
            if not parts[-1].startswith(bullet5_header) and not (
                lang == "ja" and parts[-1].startswith(bullet5_header.rstrip(":：") + "：")
            ):
                errors.append(f"{sku} bullet 5 must start with '{bullet5_header}'")
        elif b5_mode == "custom" and bullet5_header:
            b5_clean = bullet5_header.strip().strip(":：【】")
            if b5_clean and b5_clean.lower() not in parts[-1].lower():
                errors.append(f"{sku} bullet 5 must include custom header '{b5_clean}'")
        if a.parent and lang == "de":
            b_leaks = find_color_leaks(" ; ".join(parts))
            if b_leaks:
                warnings.append(f"{sku} parent bullets color leak: {b_leaks}")
        negs_b = find_negative_framing(" ; ".join(parts))
        if negs_b:
            warnings.append(f"{sku} bullets negative framing: {sorted(set(negs_b))}")
        if re.search(r"\d+\s*%", text):
            warnings.append(f"{sku} bullets mention percentage composition (dedicated field exists)")
        # v2.22 收敛版意图长尾配额（仅正文、归一词根，WARN / 0 条 INFO；仅德语启用）
        if lang == "de":
            bodies_only = [(pt.split(": ", 1)[1] if ": " in pt else pt) for pt in parts]
            intent_sets = [{_norm_intent_root(m.group(0)) for m in INTENT_RE.finditer(pt)} for pt in bodies_only]
            carry = [s for s in intent_sets if s]
            max_per = max((len(s) for s in intent_sets), default=0)
            seen_i = collections.Counter(r for s in intent_sets for r in s)
            dup_i = sorted(r for r, c in seen_i.items() if c >= 2)
            bad = []
            if len(carry) > 2:
                bad.append(f"承载条数 {len(carry)}>2")
            if max_per > 2:
                bad.append(f"单条最多 {max_per} 个>2")
            if dup_i:
                bad.append("跨条重复 " + "、".join(dup_i))
            if bad:
                warnings.append(f"{sku} 意图长尾超配 (" + "; ".join(bad) + ")，埋词改放亮点或 250 词")
            elif not carry:
                infos.append(f"{sku} 无意图长尾位 (0/2，可选)")
            t_toks = _content_toks(t)
            for pt, s in zip(bodies_only, intent_sets):
                if not s:
                    continue
                bt = _content_toks(pt)
                if t_toks and bt and len(bt & t_toks) / max(1, len(t_toks)) > 0.6:
                    warnings.append(f"{sku} 带意图长尾的五点整条复述标题: {pt[:40]}")
                    break

    # 批量级查重与雷同校验（防同店内耗）
    title_groups = collections.defaultdict(list)
    title_sets = {}
    hdr_cnt = collections.Counter()
    for x in copy:
        sku = x["sku"]
        title_groups[x["title"].strip()].append(sku)
        title_sets[sku] = _content_toks(x["title"])
        b_obj = by_sku.get(sku)
        if b_obj and b_obj.get("bullets"):
            for pt in b_obj["bullets"].split("<br><br>"):
                if ":" in pt or "：" in pt:
                    hd = re.split(r"[:：]", pt, maxsplit=1)[0].strip()
                    if hd.lower() != b5_hdr_low:
                        hdr_cnt[hd] += 1
    exact_dup_skus = set()
    for t_txt, s_list in title_groups.items():
        if t_txt and len(s_list) > 1:
            exact_dup_skus.update(s_list)
            msg = f"duplicate titles across SKUs {s_list}: {t_txt}"
            if a.allow_dup_titles or allow_dup_titles:
                warnings.append(msg)
            else:
                errors.append(msg)
    near_dup_skus = set()
    skus = [x["sku"] for x in copy]
    for i in range(len(skus)):
        for j in range(i + 1, len(skus)):
            s1, s2 = skus[i], skus[j]
            if s1 in exact_dup_skus and s2 in exact_dup_skus:
                continue
            jac = _jaccard(title_sets[s1], title_sets[s2])
            if jac >= 0.75:
                near_dup_skus.add(s1)
                near_dup_skus.add(s2)
                warnings.append(f"near-duplicate titles ({jac:.2f}): {s1} <-> {s2}")
    over_headers = {hd: c for hd, c in hdr_cnt.items() if len(copy) >= 4 and c > max(2, int(len(copy) * 0.25))}
    for hd, c in over_headers.items():
        warnings.append(f"bullet header over-repeated across batch ({c}/{len(copy)}): {hd}")

    print(f"records: copy={len(copy)} bullets={len(bullets)}")
    if infos:
        print(f"INFOS ({len(infos)}):")
        for i in infos:
            print(" .", i)
    if warnings:
        print(f"WARNINGS ({len(warnings)}):")
        for w in warnings:
            print(" ~", w)
    if a.score and copy:
        avg_sc, sc_map = _score_copy_batch(
            copy, by_sku, exact_dup_skus, near_dup_skus, over_headers,
            parent=a.parent, title_lo=title_lo, title_hi=title_hi, hl_enabled=hl_enabled, lang=lang,
        )
        print(f"QUALITY SCORE avg={avg_sc}/100")
        for s, info in sorted(sc_map.items(), key=lambda kv: kv[1]["total"]):
            sug_str = "; ".join(info["suggestions"][:3]) if info["suggestions"] else "无明显短板"
            print(f"  [{info['grade']}] {s}: {info['total']}/100 (ov={info['ov']:.0%}) | {sug_str}")
    if not errors:
        print("ALL PASS")
        print("title range:", min(len(x["title"]) for x in copy), "-", max(len(x["title"]) for x in copy))
        print("highlight range:", min(len(str(x.get("highlight") or "")) for x in copy), "-", max(len(str(x.get("highlight") or "")) for x in copy))
        print("bullets total:", min(len(x["bullets"]) for x in bullets), "-", max(len(x["bullets"]) for x in bullets))
        blens = [len(p) for x in bullets for p in x["bullets"].split("<br><br>")]
        print("single bullet:", min(blens), "-", max(blens))
        return
    print(f"FAILURES ({len(errors)}):")
    for e in errors:
        print(" -", e)
    raise SystemExit(1)


if __name__ == "__main__":
    main()
