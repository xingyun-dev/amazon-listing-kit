# -*- coding: utf-8 -*-
"""Generate Amazon DE five-bullet copy in official Seller Central Europe format.

Usage:
  python solve_bullets.py <params.json> <out.json> [--min 200] [--max 254] [--banned-extra "herren,damen"]

Input JSON: list of objects:
  {"sku": "...", "bullets": [{"h": "Header phrase", "c": ["Clause one", "Clause two", ...]}, ... 5 items]}

Each bullet is assembled as  "<Header>: <clause>; <clause>; ..."  (semicolon-separated
sentence fragments, uppercase start, NO ending punctuation, no full stops inside).
The solver picks, for each bullet, the subset of clauses whose total length lands in
[--min, --max] (default 200-254 characters, official EU guideline: <255 per bullet),
preferring the longest fitting text; clauses keep their given order.

Hard checks (fail the run):
  - exactly 5 bullets
  - header starts uppercase, contains no colon / bracket, body starts uppercase
  - no trailing sentence punctuation and no "." inside a bullet
  - no "&", no "【】", no bad symbols/emoji, no banned/promotional/absolute-claim/EU-medical wording

Output JSON: list of {sku, bullets, b1..b5} (bullets joined with "<br><br>").
"""
import argparse
import collections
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
    "DE": {"code": "DE", "language": "de", "bullet_range": [200, 254], "bullet5_header": "Lieferumfang:"},
    "US": {"code": "US", "language": "en", "bullet_range": [150, 499], "bullet5_header": "Package Includes:"},
    "UK": {"code": "UK", "language": "en", "bullet_range": [200, 254], "bullet5_header": "Package Includes:"},
    "FR": {"code": "FR", "language": "fr", "bullet_range": [200, 254], "bullet5_header": "Contenu:"},
    "IT": {"code": "IT", "language": "it", "bullet_range": [200, 254], "bullet5_header": "Contenuto:"},
    "ES": {"code": "ES", "language": "es", "bullet_range": [200, 254], "bullet5_header": "Contenido:"},
    "JP": {"code": "JP", "language": "ja", "bullet_range": [100, 250], "bullet5_header": "セット内容:"},
    "CA": {"code": "CA", "language": "en", "bullet_range": [150, 499], "bullet5_header": "Package Includes:"},
    "AU": {"code": "AU", "language": "en", "bullet_range": [150, 499], "bullet5_header": "Package Includes:"},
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


_LANG = "de"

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

# 官方「避免主观 / 性能 / 对比声明（除非包装可证）」：本 skill 直接禁用
CLAIMS = ["garantiert", "garantieren", "garantie", "maximal", "maximale", "maximalen", "maximaler",
          "hochwertig", "hochwertige", "hochwertiger", "hochwertiges", "langlebig", "langlebige",
          "langlebiger", "ideal", "ideale", "idealer", "stets", "perfekt", "perfekte", "perfekter",
          "absolut", "bestseller", "best seller", "free shipping", "testsieger", "nr. 1", "nr.1",
          "nummer 1", "unschlagbar", "beste", "bester", "besten",
          "livraison gratuite", "meilleur vendeur", "spedizione gratuita", "miglior venditore",
          "envío gratis", "envio gratis", "más vendido", "mas vendido"]
CLAIM_RE = re.compile(
    r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])(" + "|".join(re.escape(x) for x in sorted(set(CLAIMS), key=len, reverse=True)) + r")(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])"
    r"|(?:送料無料|最安値)",
    re.I,
)

# 欧盟及多语种高危医疗/杀菌/环保/非材质 100% 绝对化宣称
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
EU_ABS_100_RE = re.compile(
    r"100\s*%(?!\s*" + _MAT_QUAL_RE + r"(?:" + MATERIAL_NOUNS_LAT + _LAT_R + r"|" + MATERIAL_NOUNS_JA + r"))",
    re.I,
)

BAD_CHARS = set("!$?_{}^¬¦~#<>*™®©€…†‡¢£¥±")
# 专用字段不在五点重复（面料成分 / 护理说明 / 原产国）
DEDICATED_FIELD_RE = re.compile(
    r"\b(waschen|waschbar|bügeln|buegeln|trocknen|bleichen|reinigung|pflege|pflegehinweis|waschanleitung|"
    r"zusammensetzung|materialzusammensetzung|fasergehalt|herkunftsland|hergestellt in|ursprungsland|"
    r"\d+\s*%\s*(polyester|elasthan|elastan|baumwolle|viskose|polyamid|acryl|wolle|seide))\b", re.I)
UNINCLUDED_RE = re.compile(r"\b(nicht im lieferumfang|abgebildete\w*|nicht enthalten|sind nicht dabei)\b", re.I)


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


def _clean(s):
    return re.sub(r"\s+", " ", s.strip())


def build_candidates(item, item_min, item_max):
    """Return candidate texts for one {h, c} bullet.

    Clause 0 is the mandatory lead clause (uppercase start); the remaining clauses are
    optional and are joined in order with "; ".
    """
    h = _clean(item["h"])
    clauses = [_clean(c) for c in item["c"] if _clean(c)]
    cands = []
    rest = len(clauses) - 1
    for k in range(0, rest + 1):
        for idx in combinations(range(1, len(clauses)), k):
            body = "; ".join(clauses[i] for i in (0,) + idx)
            cands.append((f"{h}: {body}", (0,) + idx))
    return cands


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
_FUNC_W = {"mit", "und", "für", "fur", "oder", "der", "die", "das", "den", "dem", "des",
           "ein", "eine", "einen", "einem", "einer", "aus", "von", "bei", "am", "im", "in", "an", "auf", "zu", "zum", "zur"}


def _body_toks(s):
    if _LANG == "ja":
        txt = re.sub(r"[\s;:,、。()（）]+", "", str(s or ""))
        return {txt[i:i + 2] for i in range(max(0, len(txt) - 1))} if len(txt) >= 2 else ({txt} if txt else set())
    return {w for w in re.findall(r"[a-zäöüß]+", str(s or "").lower()) if len(w) >= 3 and w not in _FUNC_W}


def _jaccard(a, b):
    if not a and not b:
        return 0.0
    return len(a & b) / max(1, len(a | b))


def one_bullet(item, item_min, item_max, target=228):
    cands = build_candidates(item, item_min, item_max)
    ok = []
    for t, idx in cands:
        n = len(t)
        if not (item_min <= n <= item_max):
            continue
        low = t.lower()
        pad_n = sum(1 for p in PADDING_TAILS if p in low)
        cliche_n = sum(low.count(c) for c in AI_CLICHE_PATTERNS)
        # 优先无注水尾句、低模板腔、长度贴近 target（默认 228，避免无脑凑满 254）
        ok.append((pad_n, cliche_n, abs(n - target), len(idx), t))
    if not ok:
        lens = sorted({len(t) for t, _ in cands})
        return None, lens
    ok.sort(key=lambda x: (x[0], x[1], x[2], x[3]))
    return ok[0][4], None


def check_text(text, banned):
    errs = []
    if "&" in text:
        errs.append("amp")
    if "【" in text or "】" in text:
        errs.append("brackets")
    bad = sorted({c for c in text if c in BAD_CHARS})
    if bad:
        errs.append("bad-chars:" + "".join(bad))
    if text.rstrip()[-1:] in ".!?":
        errs.append("trailing-punct")
    if "." in text:
        errs.append("full-stop-inside")
    if _LANG != "ja" and not text[0].isupper():
        errs.append("not-uppercase-start")
    hits = hit_banned(text, banned)
    if hits:
        errs.append("banned:" + ",".join(hits))
    m = CLAIM_RE.search(text)
    if m:
        errs.append("claim:" + m.group(0))
    m = EU_MEDICAL_RE.search(text)
    if m:
        errs.append("eu-medical:" + m.group(0))
    if EU_ABS_100_RE.search(text):
        errs.append("abs-100%")
    if _LANG == "de":
        m = DEDICATED_FIELD_RE.search(text)
        if m:
            errs.append("dedicated-field:" + m.group(0))
        m = UNINCLUDED_RE.search(text)
        if m:
            errs.append("unincluded-item:" + m.group(0))
    if _LANG == "ja" and "：" in text and ": " not in text:
        head, sep, body = text.partition("：")
    else:
        head, sep, body = text.partition(": ")
    if not sep or not head or len(head) > 80 or ":" in head or "：" in head:
        errs.append("header-format")
    elif not body or (_LANG != "ja" and not (body[0].isupper() or body[0].isdigit())):
        errs.append("body-not-uppercase-start")
    return errs


def main():
    global _LANG
    ap = argparse.ArgumentParser(description="生成亚马逊多站点五点描述（默认 DE）")
    ap.add_argument("params")
    ap.add_argument("out")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--min", dest="item_min", type=int, default=None)
    ap.add_argument("--max", dest="item_max", type=int, default=None)
    ap.add_argument("--target", type=int, default=None, help="单条五点目标紧凑长度（默认 DE=228，其余取范围中值）")
    ap.add_argument("--banned-extra", default="", help="comma-separated extra banned words")
    a = ap.parse_args()

    prof = _load_site_profile(a.site)
    site_code = prof["code"]
    _LANG = prof.get("language", "de")
    b_rng = prof.get("bullet_range") or [200, 254]
    item_min = a.item_min if a.item_min is not None else int(b_rng[0])
    item_max = a.item_max if a.item_max is not None else int(b_rng[1])
    target = a.target if a.target is not None else (228 if site_code == "DE" else (item_min + item_max) // 2)
    b5_hdr_low = str(prof.get("bullet5_header") or "Lieferumfang:").rstrip(":").strip().lower()

    banned = BANNED + [w.strip().lower() for w in a.banned_extra.split(",") if w.strip()]
    with open(a.params, encoding="utf-8-sig") as fh:
        params = json.load(fh)
    out, fails = [], []
    hdr_counter = collections.Counter()
    intra_warns = []
    for p in params:
        sku = p.get("sku", "?")
        items = p.get("bullets") or []
        if len(items) != 5:
            fails.append((sku, "bullet-count", len(items)))
            continue
        parts, ok = [], True
        for i, it in enumerate(items, 1):
            text, lens = one_bullet(it, item_min, item_max, target=target)
            if text is None:
                fails.append((sku, f"bullet {i} length-fit", f"attainable={lens}"))
                ok = False
                break
            errs = check_text(text, banned)
            if errs:
                fails.append((sku, f"bullet {i} check", errs, text))
                ok = False
                break
            parts.append(text)
        if not ok:
            continue
        bodies = [
            (pt.split("：", 1)[1] if (_LANG == "ja" and "：" in pt and ": " not in pt) else pt.split(": ", 1)[1])
            for pt in parts
        ]
        if len(set(bodies)) < 5:
            fails.append((sku, "duplicate bullet bodies"))
            continue
        # 质量预警：同一 SKU 内两条五点正文词 Jaccard >= 0.60
        bsets = [_body_toks(bd) for bd in bodies]
        for i in range(5):
            for j in range(i + 1, 5):
                jac = _jaccard(bsets[i], bsets[j])
                if jac >= 0.60:
                    intra_warns.append((sku, i + 1, j + 1, round(jac, 2)))
        for pt in parts:
            hd = (pt.split("：", 1)[0] if (_LANG == "ja" and "：" in pt and ": " not in pt) else pt.split(": ", 1)[0]).strip()
            if hd.lower() != b5_hdr_low:
                hdr_counter[hd] += 1
        joined = "<br><br>".join(parts)
        out.append({"sku": sku, "bullets": joined,
                    "b1": parts[0], "b2": parts[1], "b3": parts[2], "b4": parts[3], "b5": parts[4]})

    print("solved:", len(out), "failed:", len(fails))
    for w in intra_warns[:10]:
        print(f"  [quality warn] {w[0]} 五点{w[1]} 与 五点{w[2]} 内容高重叠 Jaccard={w[3]}")
    if len(out) >= 4:
        lim = max(2, int(len(out) * 0.25))
        over_hdrs = {hd: c for hd, c in hdr_counter.items() if c > lim}
        if over_hdrs:
            print(f"  [diversity warn] 跨款小标题重复率>25%: {over_hdrs}")
    for f in fails:
        print("  FAIL", f)
    if out:
        lens_all = [len(x[k]) for x in out for k in ("b1", "b2", "b3", "b4", "b5")]
        tot = [len(x["bullets"]) for x in out]
        print("single bullet:", min(lens_all), "-", max(lens_all))
        print("total:", min(tot), "-", max(tot))
    if fails:
        raise SystemExit("Fix parameter JSON before writing output.")

    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)
    print("written:", a.out)


if __name__ == "__main__":
    main()
