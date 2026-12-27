# -*- coding: utf-8 -*-
"""250 词「整词多格 + 词级规范化 + 可选词根去重」打包 —— 兼容 口径.yaml 唯一权威。

核心口径：
- 关键词表（`回填关键词` sheet 与 `_gjc.txt`）严格保留德/英高频介词 `für / mit / for`；
- 后台 250 字节 Search Terms（`250词` sheet）严格 < 250 UTF-8 字节（即 ≤249 字节，ä/ö/ü/ß 各占 2 字节），
  打包时自动剔除纯停用词冗余（含 der/die/das/und/für/mit/for 等），不浪费后台字节；
- 默认模式：整词不拆，锚词自适应，每格 200–249 字节（<200 字节的短格删除，词仍留在回填关键词/_gjc.txt）；
- 可选 `--exclude-text`（可重复传文本或 .txt/.json/.csv 文件）：剔除标题/亮点等前台已覆盖词根；
- 可选 `--dedup-root`：启用高密度词根去重打包（每格内零重复词、零重复单复数词根、零停用词），
  并用贪心补位逼近 249 UTF-8 字节上限，默认保留末格（可用 `--min-bytes` 显式控制下限）。

用法：
  python scripts/pack_250_cells.py --xlsx 词表.xlsx --out 输出目录/A_250词.xlsx
  python scripts/pack_250_cells.py --xlsx 词表.xlsx --out out.xlsx --anchors "主词1,主词2"
  python scripts/pack_250_cells.py --xlsx 词表.xlsx --out out.xlsx --exclude-text "Damen Pailletten Oberteil" --dedup-root
"""
import argparse
import csv
import importlib.util
import json
import math
import os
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

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

LIMIT = 250            # 每格必须 < 250 UTF-8 字节（内部上限 249；JP=500）
DEFAULT_MIN_CELL_BYTES = 200
MIN_POOL_BYTES = 230   # 词池字节闸默认值（与 口径.yaml 250词字节下限 对齐）

_FALLBACK_SITE_SPECS = {
    "DE": {"code": "DE", "language": "de", "search_term_max_bytes": 249, "stopwords": ["für", "fur", "und", "mit", "der", "die", "das", "von", "vom", "im", "in", "am", "an", "auf", "aus", "zu", "zum", "zur", "bei", "oder", "ein", "eine", "einen", "einem", "einer", "dem", "den", "des", "the", "and", "for", "with", "of", "by", "to", "a"]},
    "US": {"code": "US", "language": "en", "search_term_max_bytes": 249, "stopwords": ["the", "and", "for", "with", "of", "by", "to", "a", "an", "in", "on", "at", "from", "or", "as", "is", "are", "be", "into", "over", "under", "your", "our", "all"]},
    "UK": {"code": "UK", "language": "en", "search_term_max_bytes": 249, "stopwords": ["the", "and", "for", "with", "of", "by", "to", "a", "an", "in", "on", "at", "from", "or", "as", "is", "are", "be", "into", "over", "under", "your", "our", "all"]},
    "FR": {"code": "FR", "language": "fr", "search_term_max_bytes": 249, "stopwords": ["le", "la", "les", "de", "du", "des", "un", "une", "et", "ou", "en", "à", "au", "aux", "pour", "avec", "sans", "par", "sur", "dans", "sous", "chez", "the", "and", "for", "with"]},
    "IT": {"code": "IT", "language": "it", "search_term_max_bytes": 249, "stopwords": ["il", "lo", "la", "i", "gli", "le", "di", "del", "dello", "della", "dei", "degli", "delle", "un", "uno", "una", "e", "o", "in", "a", "da", "con", "su", "per", "tra", "fra", "senza", "the", "and", "for", "with"]},
    "ES": {"code": "ES", "language": "es", "search_term_max_bytes": 249, "stopwords": ["el", "la", "los", "las", "de", "del", "un", "una", "unos", "unas", "y", "o", "en", "a", "con", "sin", "para", "por", "sobre", "entre", "al", "the", "and", "for", "with"]},
    "JP": {"code": "JP", "language": "ja", "search_term_max_bytes": 500, "stopwords": ["の", "に", "は", "を", "た", "が", "で", "て", "と", "し", "れ", "さ", "ある", "いる", "も", "や", "から", "まで", "用", "向け"]},
    "CA": {"code": "CA", "language": "en", "search_term_max_bytes": 249, "stopwords": ["the", "and", "for", "with", "of", "by", "to", "a", "an", "in", "on", "at", "from", "or", "as", "is", "are", "be", "into", "over", "under", "your", "our", "all"]},
    "AU": {"code": "AU", "language": "en", "search_term_max_bytes": 249, "stopwords": ["the", "and", "for", "with", "of", "by", "to", "a", "an", "in", "on", "at", "from", "or", "as", "is", "are", "be", "into", "over", "under", "your", "our", "all"]},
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


def _load_compliance_check():
    """加载同包内的 compliance_rules.check；找不到时打印 WARN 并返回 None。"""
    here = Path(__file__).resolve()
    candidates = [here.parent / "compliance_rules.py"]
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / "amazon-de-250-words-backfill" / "scripts" / "compliance_rules.py")
    if len(here.parents) > 3:
        candidates.append(here.parents[3] / "amazon-de-250-words-backfill" / "scripts" / "compliance_rules.py")
    for p in candidates:
        if p.is_file():
            spec = importlib.util.spec_from_file_location("_backfill_compliance_rules", str(p))
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
            return getattr(mod, "check", None)
    print("[WARN] 未找到 compliance_rules.py，独立模式跳过内置合规过滤。", file=sys.stderr)
    return None


_LANG = "de"
_SITE_CODE = "DE"

# 关键词表口径（config/口径.yaml）：für / mit / for 必须保留在 回填关键词 与 _gjc.txt
KW_KEEP_PREPS = {"für", "mit", "for"}
# 后台 250 字节 Search Terms 冗余停用词（仅在构建 250词 字节串时剔除）
ST_STOPWORDS = {
    "für", "fur", "und", "mit", "der", "die", "das", "von", "vom", "im", "in", "am", "an",
    "auf", "aus", "zu", "zum", "zur", "bei", "oder", "ein", "eine", "einen", "einem", "einer",
    "dem", "den", "des", "the", "and", "for", "with", "of", "by", "to", "a",
}
STOPWORDS = ST_STOPWORDS - KW_KEEP_PREPS

TOKEN_MAP = {
    "jogginganzüge": "jogginganzug", "jogginghosen": "jogginghose", "hosen": "hose",
    "jungen": "junge", "hoody": "hoodie", "hoodies": "hoodie", "tops": "top",
    "oberteile": "oberteil", "blusen": "bluse", "röcke": "rock", "kleider": "kleid",
    "hemden": "hemd", "jacken": "jacke", "mäntel": "mantel", "strickjacken": "strickjacke",
    "pailletten": "paillette", "shirts": "shirt",
}
PHRASE_MAP = [  # 连写/分写同形词 → 统一到月搜索量更高的写法（换批次先看 vol 再改方向）
    ("kinder kleidung", "kinderkleidung"), ("langarm shirt", "langarmshirt"), ("sportshirt", "sport shirt"),
    ("sport kleidung", "sportkleidung"), ("sport outfit", "sportoutfit"), ("jogging anzug", "jogginganzug"),
    ("babykleidung", "baby kleidung"), ("baby sachen", "babysachen"),
]


def stem_de(word):
    """轻量德语词根（仅用于 --dedup-root 与 --exclude-text 去重比对，不改写文案原词）。"""
    w = str(word or "").strip().lower()
    if _LANG != "de":
        return w
    w = TOKEN_MAP.get(w, w)
    w = w.replace("ä", "a").replace("ö", "o").replace("ü", "u").replace("ß", "ss")
    for suf in ("ern", "en", "er", "es", "e", "n", "s"):
        if w.endswith(suf) and len(w) - len(suf) >= 4:
            return w[:-len(suf)]
    return w


def normalize_kw(s, strip_st_stopwords=False):
    """返回 (规范后词形, 触发的规则列表)。

    strip_st_stopwords=False（默认）：用于 回填关键词 / _gjc.txt，严格保留 für / mit / for；
    strip_st_stopwords=True：仅用于后台 250 字节 Search Terms 打包，剔除全部纯停用词冗余。
    """
    raw = str(s or "").strip().lower()
    changed = []
    s = re.sub(r"[’\u2010-\u2015]", "'", raw).replace("–", "-")
    s = re.sub(r"[\s\-]+", " ", s).strip()
    if s != re.sub(r"\s+", " ", raw).strip():
        changed.append("标点/连字符改空格")
    if _LANG == "de":
        for a, b in PHRASE_MAP:
            new = re.sub(r"(?<!\w)" + re.escape(a) + r"(?!\w)", b, s)
            if new != s:
                s = new
                changed.append("连写/分写同形归并")
    toks = [t for t in s.split(" ") if t]
    mapped = [TOKEN_MAP.get(t, t) for t in toks] if _LANG == "de" else toks
    if mapped != toks:
        changed.append("单复数/拼写归并")
    sw = ST_STOPWORDS if strip_st_stopwords else STOPWORDS
    toks2 = [t for t in mapped if t not in sw]
    if len(toks2) != len(mapped):
        changed.append("去ST停用词" if strip_st_stopwords else "去停用词(保留für/mit/for)")
    return " ".join(toks2), changed


def _parse_float(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s or s in ("-", "--", "N/A", "n/a"):
        return 0.0
    # 兼容千分位逗号（如 "1,234"）
    if re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _blen(s):
    return len(s.encode("utf-8"))


def norm(s):
    s = str(s or "").strip().lower().replace("’", "'").replace("–", "-")
    return re.sub(r"[\s\-]+", " ", s).strip()


def _wtoks(w):
    return [t for t in re.split(r"[\s\-]+", str(w or "").lower())
            if t and not re.fullmatch(r"\d+", t) and t not in ST_STOPWORDS]


def _extract_tokens_for_exclude(val):
    """支持直接传入文本，或传入 .txt / .json / .csv 文件路径。"""
    chunks = []
    is_path = False
    if len(val) < 260:
        try:
            is_path = os.path.isfile(val)
        except OSError:
            is_path = False
    if is_path:
        ext = os.path.splitext(val)[1].lower()
        if ext == ".json":
            with open(val, encoding="utf-8-sig") as fh:
                data = json.load(fh)
            items = data if isinstance(data, list) else (data.get("items") or list(data.values()))
            for it in items:
                if isinstance(it, dict):
                    for k in ("title", "highlight", "德语标题", "德语亮点", "hl"):
                        if it.get(k):
                            chunks.append(str(it[k]))
                elif isinstance(it, str):
                    chunks.append(it)
        elif ext == ".csv":
            with open(val, encoding="utf-8-sig", newline="") as fh:
                for row in csv.DictReader(fh):
                    for k in ("title", "highlight", "德语标题", "德语亮点", "关键词"):
                        if row.get(k):
                            chunks.append(str(row[k]))
        else:
            with open(val, encoding="utf-8-sig") as fh:
                chunks.append(fh.read())
    else:
        chunks.append(val)
    toks = []
    for c in chunks:
        c = re.sub(r"[\s\-/,.;:!?()\[\]{}'\"–—]+", " ", str(c).lower())
        for t in c.split():
            t = re.sub(r"^[^\w]+|[^\w]+$", "", t, flags=re.UNICODE)
            if t and t not in ST_STOPWORDS and not (len(t) == 1 and t.isascii() and t.isalpha() and t not in ("s", "m", "l", "x")):
                toks.append(t)
    return set(toks), {stem_de(t) for t in toks}


def rank(x):
    # 反查词在前（月搜索量降序、流量占比降序），联想补词最后
    is_extra = 0 if x.get("source") == "反查" else 1
    return (is_extra, -(x.get("vol") or 0), -(x.get("share") or 0), x["kw"])


def apply_normalize(terms):
    """规范化（严格保留 für / mit / for）+ 同形合并（保留 vol 最高写法），返回 (terms, audit)。"""
    groups = {}
    audit = []
    for it in terms:
        orig = it["kw"]
        nk, flags = normalize_kw(orig, strip_st_stopwords=False)
        st_kw, _ = normalize_kw(orig, strip_st_stopwords=True)
        if not nk:
            audit.append([orig, "", "剔除", "整词仅剩停用词/空", it.get("vol") or 0])
            continue
        g = groups.get(nk)
        if g is None:
            g = groups[nk] = dict(it)
            g["kw"] = nk
            g["st_kw"] = st_kw
            g["orig_forms"] = [orig]
            audit.append([orig, nk, "规范化" if orig != nk else "原样保留",
                          "、".join(flags) if flags else "", it.get("vol") or 0])
        else:
            if orig not in g["orig_forms"]:
                g["orig_forms"].append(orig)
            if (it.get("vol") or 0) > (g.get("vol") or 0):
                g["vol"] = it.get("vol") or 0
                g["share"] = it.get("share") or 0
                g["source"] = it.get("source") or g.get("source", "")
            audit.append([orig, nk, "并入同形词",
                          ("、".join(flags) + "；" if flags else "") + "保留月搜索量最高的写法",
                          it.get("vol") or 0])
    terms = sorted(groups.values(), key=rank)
    return terms, audit


def load_terms(path):
    """返回 [{'kw','vol','share','source'}]，按 (反查优先, vol 降序, share 降序, 词形) 排好。"""
    ext = os.path.splitext(path)[1].lower()
    terms = []
    if ext in (".txt", ""):
        with open(path, encoding="utf-8-sig") as fh:
            for line in fh:
                w = line.strip()
                if w:
                    terms.append({"kw": w, "vol": 0.0, "share": 0.0, "source": ""})
    elif ext == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as fh:
            for r in csv.DictReader(fh):
                kw = str(r.get("关键词") or r.get("流量词") or r.get("Keyword") or "").strip()
                if not kw:
                    continue
                terms.append({
                    "kw": kw,
                    "vol": _parse_float(r.get("月搜索量")),
                    "share": _parse_float(r.get("流量占比")),
                    "source": str(r.get("来源") or "").strip(),
                })
    else:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            it = ws.iter_rows(values_only=True)
            hdr = [str(c).strip() if c is not None else "" for c in next(it)]
            ki = next((i for i, h in enumerate(hdr) if h in ("关键词", "流量词", "Keyword")), None)
            if ki is None:
                raise SystemExit("表头里找不到「关键词」或「流量词」列: %s" % hdr)
            vi = next((i for i, h in enumerate(hdr) if "月搜索量" in h), None)
            si = next((i for i, h in enumerate(hdr) if "流量占比" in h), None)
            oi = next((i for i, h in enumerate(hdr) if h == "来源"), None)
            for r in it:
                if not r or ki >= len(r) or r[ki] is None:
                    continue
                kw = str(r[ki]).strip()
                if not kw:
                    continue
                terms.append({
                    "kw": kw,
                    "vol": _parse_float(r[vi] if vi is not None and vi < len(r) else None),
                    "share": _parse_float(r[si] if si is not None and si < len(r) else None),
                    "source": str(r[oi]).strip() if oi is not None and oi < len(r) and r[oi] else "",
                })
        finally:
            wb.close()
    seen = {}
    for t in terms:
        k = norm(t["kw"])
        if k not in seen or t["vol"] > seen[k]["vol"]:
            seen[k] = t
    return sorted(seen.values(), key=rank)


def build_st_candidates(terms, excl_roots=()):
    """从保留了 für/mit/for 的词池派生后台 250词 候选列表（剔除停用词与前台已覆盖整词）。"""
    seen = {}
    excl_skipped = []
    excl_set = set(excl_roots)
    for it in terms:
        st_kw = it.get("st_kw") or normalize_kw(it["kw"], strip_st_stopwords=True)[0]
        if not st_kw:
            continue
        if excl_set:
            toks = _wtoks(st_kw)
            if toks and all(stem_de(t) in excl_set for t in toks):
                excl_skipped.append(it["kw"])
                continue
        if st_kw not in seen:
            seen[st_kw] = {
                "kw": st_kw,
                "orig_kw": it["kw"],
                "vol": it.get("vol") or 0,
                "share": it.get("share") or 0,
                "source": it.get("source") or "",
            }
        elif (it.get("vol") or 0) > (seen[st_kw]["vol"] or 0):
            seen[st_kw]["vol"] = it.get("vol") or 0
            seen[st_kw]["share"] = it.get("share") or 0
    return sorted(seen.values(), key=rank), excl_skipped


def default_anchors(terms):
    """按词池字节数定锚词数（锚 <= 总字节 // 240），取排在最前的 N 个词做锚。"""
    total = sum(_blen(t["kw"]) + 1 for t in terms)
    n = max(1, int(math.floor(total / 240)))
    return [t["kw"] for t in terms[:n]]


def pack_cells(terms, anchors, limit=LIMIT):
    items = terms
    used = [False] * len(items)
    anchor_idx = {}
    for a in anchors:
        na = normalize_kw(a, strip_st_stopwords=True)[0]
        idx = next((i for i, it in enumerate(items) if normalize_kw(it["kw"], strip_st_stopwords=True)[0] == na), None)
        if idx is None:
            raise SystemExit("锚词不在 ST 候选词池里: %s" % a)
        anchor_idx[idx] = a
    cells = []

    def new_cell(i):
        used[i] = True
        w = items[i]["kw"]
        c = {"anchor": w, "words": [w], "text": w, "tokens": set(_wtoks(w))}
        cells.append(c)
        return c

    def fill(cell):
        while True:
            room = (limit - 1) - _blen(cell["text"]) - 1
            cur = cell["tokens"]
            hit = False
            for i, it in enumerate(items):
                if used[i]:
                    continue
                w = it["kw"]
                if _blen(w) > room:
                    continue
                tw = _wtoks(w)
                if not any(t not in cur for t in tw):
                    continue
                cell["text"] += " " + w
                cell["words"].append(w)
                cell["tokens"] |= set(tw)
                used[i] = True
                hit = True
                break
            if not hit:
                break
        while True:
            room = (limit - 1) - _blen(cell["text"]) - 1
            hit = False
            for i, it in enumerate(items):
                if used[i]:
                    continue
                w = it["kw"]
                if _blen(w) > room:
                    continue
                cell["text"] += " " + w
                cell["words"].append(w)
                cell["tokens"] |= set(_wtoks(w))
                used[i] = True
                hit = True
                break
            if not hit:
                break

    for i in anchor_idx:
        new_cell(i)
    for c in cells:
        fill(c)
    for i, it in enumerate(items):
        if used[i]:
            continue
        w = it["kw"]
        tw = set(_wtoks(w))
        cands = [c for c in cells if _blen(c["text"]) + 1 + _blen(w) < limit]
        if not cands:
            continue
        cands.sort(key=lambda c: (-len(tw - c["tokens"]), -(limit - _blen(c["text"]))))
        c = cands[0]
        c["text"] += " " + w
        c["words"].append(w)
        c["tokens"] |= tw
        used[i] = True
    while True:
        idx = next((i for i in range(len(items)) if not used[i]), None)
        if idx is None:
            break
        fill(new_cell(idx))
    leftover = [items[i]["kw"] for i in range(len(items)) if not used[i]]
    return cells, leftover


def pack_with_adaptive_anchors(terms, anchors, limit=LIMIT, min_cell_bytes=DEFAULT_MIN_CELL_BYTES):
    vol_by = {normalize_kw(t["kw"], strip_st_stopwords=True)[0]: (t.get("vol") or 0) for t in terms}
    anchors = sorted(anchors, key=lambda a: (-vol_by.get(normalize_kw(a, strip_st_stopwords=True)[0], 0), a))
    dropped_anchors = []
    while True:
        cells_all, leftover = pack_cells(terms, anchors, limit)
        amap = {normalize_kw(a, strip_st_stopwords=True)[0]: a for a in anchors}
        starved = [amap[normalize_kw(c["anchor"], strip_st_stopwords=True)[0]] for c in cells_all
                   if _blen(c["text"]) < min_cell_bytes and normalize_kw(c["anchor"], strip_st_stopwords=True)[0] in amap]
        if not starved or len(anchors) <= 1:
            break
        for a in starved:
            anchors.remove(a)
            dropped_anchors.append(a)
    cells = [c for c in cells_all if _blen(c["text"]) >= min_cell_bytes]
    short_cells = [c for c in cells_all if _blen(c["text"]) < min_cell_bytes]
    return cells, short_cells, leftover, anchors, dropped_anchors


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
BARE_SIZE_RE = re.compile(r"^(?:3[2468]|4[02468]|5[02468]|60|xxs|xs|s|m|l|xl|xxl|xxxl|2xl|3xl|4xl|5xl|6xl)$", re.I)


def pack_dedup_root(terms, excl_roots=(), limit=LIMIT, min_cell_bytes=0, strip_colors_sizes=False):
    """高密度词根去重打包：剔除 ST 停用词、重复词根（单复数/变音折算）及 --exclude-text 已覆盖词根。

    返回 (cells, short_cells, stats)。每格严格 < limit 字节，逼近 limit-1 (249) 字节利用率。
    """
    excl_set = set(excl_roots)
    token_pool = {}
    dup_root_dropped = 0
    excl_dropped = []
    order = 0
    for it in terms:
        st_kw = it.get("st_kw") or normalize_kw(it["kw"], strip_st_stopwords=True)[0]
        for raw_tok in re.split(r"[\s\-]+", st_kw.lower()):
            tok = re.sub(r"^[^\w]+|[^\w]+$", "", raw_tok, flags=re.UNICODE)
            if not tok or tok in ST_STOPWORDS:
                continue
            if strip_colors_sizes and (COLOR_FILTER_RE.fullmatch(tok) or BARE_SIZE_RE.fullmatch(tok)):
                continue
            if len(tok) == 1 and tok.isascii() and tok.isalpha() and tok not in ("s", "m", "l", "x"):
                continue
            root = stem_de(tok)
            if root in excl_set:
                if tok not in excl_dropped:
                    excl_dropped.append(tok)
                continue
            if root in token_pool:
                dup_root_dropped += 1
                continue
            if _blen(tok) >= limit:
                continue
            token_pool[root] = {
                "tok": tok,
                "root": root,
                "orig_kw": it["kw"],
                "vol": it.get("vol") or 0,
                "share": it.get("share") or 0,
                "source": it.get("source") or "",
                "order": order,
                "bytes": _blen(tok),
            }
            order += 1

    pool = sorted(token_pool.values(), key=lambda x: x["order"])
    used = [False] * len(pool)
    cells_all = []
    max_bytes = limit - 1

    while True:
        first = next((i for i in range(len(pool)) if not used[i]), None)
        if first is None:
            break
        used[first] = True
        toks = [pool[first]["tok"]]
        cur_bytes = pool[first]["bytes"]
        # 顺序贪心填：优先高权重词根
        for i in range(len(pool)):
            if used[i]:
                continue
            need = 1 + pool[i]["bytes"]
            if cur_bytes + need <= max_bytes:
                toks.append(pool[i]["tok"])
                cur_bytes += need
                used[i] = True
        # 空隙回填：从剩余词根里找能塞进剩余字节的最长词，逼近 249 字节
        while True:
            room = max_bytes - cur_bytes - 1
            if room <= 0:
                break
            cands = [(pool[i]["bytes"], -pool[i]["order"], i) for i in range(len(pool))
                     if not used[i] and pool[i]["bytes"] <= room]
            if not cands:
                break
            cands.sort(reverse=True)
            pick = cands[0][2]
            toks.append(pool[pick]["tok"])
            cur_bytes += 1 + pool[pick]["bytes"]
            used[pick] = True
        cells_all.append({
            "anchor": toks[0],
            "words": toks,
            "text": " ".join(toks),
            "tokens": set(toks),
            "roots": {stem_de(t) for t in toks},
        })

    cells = [c for c in cells_all if _blen(c["text"]) >= min_cell_bytes]
    short_cells = [c for c in cells_all if _blen(c["text"]) < min_cell_bytes]
    stats = {
        "unique_roots": len(pool),
        "dup_root_dropped": dup_root_dropped,
        "excl_dropped": excl_dropped,
    }
    return cells, short_cells, stats


# ---------- 样式 ----------
thin = Side(style="thin", color="D9D9D9")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HFILL = PatternFill("solid", fgColor="D9E1F2")
HFONT = Font(bold=True, size=10)
BFONT = Font(size=10)


def add_table_sheet(wb, title, header, data, widths, wrap_cols=()):
    ws = wb.create_sheet(title)
    ws.append(header)
    for row in data:
        ws.append(row)
    for c in range(1, len(header) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = HFONT
        cell.fill = HFILL
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in range(2, ws.max_row + 1):
        for c in range(1, len(header) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = BFONT
            cell.border = BORDER
            cell.alignment = (Alignment(wrap_text=True, vertical="top") if c in wrap_cols
                              else Alignment(vertical="top"))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(header)), max(ws.max_row, 1))
    return ws


def add_note_sheet(wb, lines):
    ws = wb.create_sheet("说明")
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 120
    for i, (k, v) in enumerate(lines, 1):
        if v is None:
            ws.cell(row=i, column=1, value=k).font = Font(size=13, bold=True)
            continue
        a = ws.cell(row=i, column=1, value=k)
        b = ws.cell(row=i, column=2, value=v)
        a.font = Font(bold=True, size=10)
        b.font = BFONT
        a.alignment = Alignment(vertical="top", wrap_text=True)
        b.alignment = Alignment(vertical="top", wrap_text=True)
    return ws


def note_lines(n_terms, cells, short_cells, leftover, dropped_anchors, anchors, mode_desc, extra_lines=()):
    lo = min(c["bytes"] for c in cells) if cells else 0
    hi = max(c["bytes"] for c in cells) if cells else 0
    max_b = LIMIT - 1
    avg_util = (sum(c["bytes"] for c in cells) / (len(cells) * max_b) * 100) if cells else 0.0
    byte_note = "ä/ö/ü/ß 各占 2 字节" if _LANG == "de" else ("日文汉字/假名多占 3 字节" if _LANG == "ja" else "多字节字符按 UTF-8 实际字节计")
    kw_title = ("250 词打包口径（关键词表保留 für/mit/for，后台 ST 剔除停用词省字节）"
                if _LANG == "de" else f"后台搜索词打包口径（{_SITE_CODE} / ≤{max_b} 字节）")
    lines = [
        (kw_title, None),
        ("打包模式", mode_desc),
        ("关键词表口径", "回填关键词 sheet 与 `_gjc.txt` 严格保留德/英高频介词 für / mit / for（对齐 config/口径.yaml）。"
         if _LANG == "de" else f"回填关键词 sheet 与 `_gjc.txt` 保留原词，仅在生成后台搜索词时剔除 {_SITE_CODE} 站点停用词。"),
        ("后台 ST 口径", f"250词 sheet 每格 UTF-8 字节严格 < {LIMIT}（即 ≤{max_b}，{byte_note}），自动剔除 pure stopword 冗余。"),
        ("本包规模", "词条 %d → 250词 %d 格（每格 %d–%d 字节，均值利用率 %.1f%%），锚词 %d 个：%s" % (
            n_terms, len(cells), lo, hi, avg_util, len(anchors), " / ".join(anchors) if anchors else "自动")),
    ]
    for k, v in extra_lines:
        lines.append((k, v))
    if dropped_anchors:
        lines.append(("未成格锚词", "、".join(dropped_anchors) + "（该锚词格不足下限被删；词本身仍在词池/回填关键词，未被删词）"))
    if short_cells:
        lines.append(("删除的短格", "；".join("%d 字节（%s）" % (_blen(c["text"]), ", ".join(c["words"])) for c in short_cells)))
    if leftover:
        lines.append(("未入格词", "、".join(leftover)))
    return lines


def _default_byte_thresholds(max_st_bytes):
    """按站点 search_term_max_bytes 动态联动默认单格下限与词池字节闸。"""
    if max_st_bytes >= 500:
        return 400, 420
    if max_st_bytes <= 249:
        return DEFAULT_MIN_CELL_BYTES, MIN_POOL_BYTES
    return max(100, int(max_st_bytes * 0.80)), max(120, int(max_st_bytes * 0.85))


def main():
    global LIMIT, ST_STOPWORDS, STOPWORDS, _LANG, _SITE_CODE
    ap = argparse.ArgumentParser(description="后台搜索词整词多格 + 词级规范化 + 可选词根去重打包（按站点上限，DE=249 / JP=500）")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--xlsx", "--csv", "--txt", dest="src", required=True, help="词表：xlsx / csv / txt")
    ap.add_argument("--out", required=True, help="输出的 <品类>_250词.xlsx")
    ap.add_argument("--anchors", default="", help="锚词，逗号分隔；不给则按排序取前 N 个（N=总字节//240）")
    ap.add_argument("--gjc", default="", help="词池 txt 输出路径；不给则与 --out 同名的 _gjc.txt")
    ap.add_argument("--exclude-text", action="append", default=[],
                    help="可选（可重复）：前台已覆盖文案文本或 .txt/.json/.csv 路径，用于剔除重复词根")
    ap.add_argument("--dedup-root", action="store_true",
                    help="启用高密度词根去重打包（每格零重复词、零重复单复数词根、逼近站点字节上限）")
    ap.add_argument("--strip-colors-sizes", action="store_true",
                    help="在后台 250词 中自动剔除具体颜色词与裸欧码数字（不影响 回填关键词 与 _gjc.txt）")
    ap.add_argument("--min-bytes", type=int, default=None,
                    help="删短格字节下限（默认随站点动态联动：DE 整词 200 / JP 400；--dedup-root 或 --allow-short 为 0）。"
                         "注意：词池不足请补词（见 --min-pool-bytes）")
    ap.add_argument("--min-pool-bytes", type=int, default=None,
                    help="词池字节闸：打包后实际可入格字节低于此值直接退出并提示补词（默认随站点动态联动：DE=230 / JP=420，0=关闭）")
    ap.add_argument("--allow-short", action="store_true",
                    help="用户已拍板接受低于字节闸的短格时放行字节闸（默认模式同时将删短格下限降为 0 并写入说明页）")
    ap.add_argument("--no-compliance", action="store_true",
                    help="跳过内置 compliance_rules.check 合规过滤（默认启用，剔除项记入『合规剔除』sheet；仅用于已上游清洗或调试场景）")
    args = ap.parse_args()

    prof = _load_site_profile(args.site)
    _SITE_CODE = prof["code"]
    _LANG = prof.get("language", "de")
    max_st_bytes = int(prof.get("search_term_max_bytes", 249))
    LIMIT = max_st_bytes + 1
    default_min_cell, default_min_pool = _default_byte_thresholds(max_st_bytes)
    min_pool_bytes = default_min_pool if args.min_pool_bytes is None else args.min_pool_bytes
    if _SITE_CODE != "DE" and prof.get("stopwords"):
        ST_STOPWORDS = {str(x).lower() for x in prof["stopwords"]}
        STOPWORDS = set(ST_STOPWORDS)

    terms = load_terms(args.src)
    if not terms:
        raise SystemExit("词表为空: %s" % args.src)
    compliance_blocked = []
    if not args.no_compliance:
        check_fn = _load_compliance_check()
        if check_fn is not None:
            kept = []
            for it in terms:
                reason = check_fn(it["kw"], language=_LANG)
                if reason:
                    compliance_blocked.append([it["kw"], reason, int(it.get("vol") or 0), it.get("source") or ""])
                else:
                    kept.append(it)
            terms = kept
            if compliance_blocked:
                preview = " / ".join(f"{r[0]}({r[1]})" for r in compliance_blocked[:8])
                if len(compliance_blocked) > 8:
                    preview += f" 等共 {len(compliance_blocked)} 条"
                print(f"合规过滤：拦截 {len(compliance_blocked)} 条（{preview}）")
            if not terms:
                raise SystemExit("合规过滤后无可用词条（已拦截 %d 条），请检查词表或补充合规词" % len(compliance_blocked))
    # 词池归一化：严格保留 für / mit / for
    terms, audit = apply_normalize(terms)

    excl_tokens, excl_roots = set(), set()
    for val in args.exclude_text:
        et, er = _extract_tokens_for_exclude(val)
        excl_tokens |= et
        excl_roots |= er

    min_bytes = (args.min_bytes if args.min_bytes is not None
                 else (0 if (args.dedup_root or args.allow_short) else default_min_cell))
    extra_notes = []
    if args.no_compliance:
        extra_notes.append(("合规过滤", "已通过 --no-compliance 显式关闭"))
    else:
        extra_notes.append(("合规过滤", f"默认启用（compliance_rules.check，拦截 {len(compliance_blocked)} 条）"))
    if excl_roots:
        extra_notes.append(("排除词根数", "%d 个（来源 --exclude-text）" % len(excl_roots)))

    if args.dedup_root:
        mode_desc = f"高密度词根去重模式（--dedup-root）：格内零重复词、零重复词根、空隙回填逼近 {max_st_bytes} 字节。"
        cells, short_cells, stats = pack_dedup_root(
            terms, excl_roots=excl_roots, limit=LIMIT, min_cell_bytes=min_bytes,
            strip_colors_sizes=args.strip_colors_sizes,
        )
        leftover, dropped_anchors = [], []
        anchors = [c["anchor"] for c in cells]
        extra_notes.append(("词根去重统计", "保留唯一词根 %d 个；去重合并 %d 个重复词根；--exclude-text 剔除 %d 个词" % (
            stats["unique_roots"], stats["dup_root_dropped"], len(stats["excl_dropped"]))))
        if stats["excl_dropped"]:
            extra_notes.append(("被排除词样例", " / ".join(stats["excl_dropped"][:40])))
        tok_meta = {}
        for it in terms:
            st_kw = it.get("st_kw") or normalize_kw(it["kw"], strip_st_stopwords=True)[0]
            for raw_tok in re.split(r"[\s\-]+", st_kw.lower()):
                tok = re.sub(r"^[^\w]+|[^\w]+$", "", raw_tok, flags=re.UNICODE)
                if tok and tok not in tok_meta:
                    tok_meta[tok] = it
        term_lookup = tok_meta
    else:
        mode_desc = "整词多格 + 词级规范化模式（默认）：完整词组不拆，按锚词自适应成格；ST 剔除停用词省字节。"
        st_terms, excl_skipped = build_st_candidates(terms, excl_roots=excl_roots)
        if not st_terms:
            raise SystemExit("剔除停用词/--exclude-text 后无可用 ST 词条")
        if excl_skipped:
            extra_notes.append(("--exclude-text 剔除整词", "%d 条：%s" % (len(excl_skipped), " / ".join(excl_skipped[:20]))))
        req_anchors = [a.strip() for a in args.anchors.split(",") if a.strip()]
        if req_anchors:
            anchors = req_anchors
        else:
            anchors = default_anchors(st_terms)
        cells, short_cells, leftover, anchors, dropped_anchors = pack_with_adaptive_anchors(
            st_terms, anchors, limit=LIMIT, min_cell_bytes=min_bytes)
        term_lookup = {t["kw"]: t for t in st_terms}

    for no, c in enumerate(cells, 1):
        c["no"] = no
        c["bytes"] = _blen(c["text"])
        c["chars"] = len(c["text"])
        c["nwords"] = len(c["words"])
        c["util"] = "%.1f%%" % (c["bytes"] / (LIMIT - 1) * 100.0)

    # 词池字节闸（v2.22：按站点 max_st_bytes 动态联动）
    pool_bytes = sum(c["bytes"] for c in cells)
    if min_pool_bytes and pool_bytes < min_pool_bytes:
        eff_bytes = pool_bytes or (max(_blen(c["text"]) for c in short_cells) if short_cells else 0)
        gap = max(0, min_pool_bytes - eff_bytes)
        pool_toks = [t.get("st_kw") or t["kw"] for t in (terms if args.dedup_root else st_terms)]
        avg_w = (sum(_blen(x) for x in pool_toks) / len(pool_toks)) if pool_toks else 9.0
        need_words = max(1, math.ceil(gap / max(1.0, avg_w))) if gap else 0
        if not args.allow_short:
            print("词池字节闸未过：可入格 %d 字节 < 口径下限 %d 字节（每格目标满载 %d–%d）" % (
                pool_bytes, min_pool_bytes, min_pool_bytes, max_st_bytes))
            print("  词条 %d 个（平均 %.1f 字节/词）| 单格最多可填 %d 字节，差 %d 字节，约需再补 %d 个关键词" % (
                len(pool_toks), avg_w, eff_bytes, gap, need_words))
            if short_cells:
                print("  另：删短格 %d 格（每格 %s 字节），这些词仍在回填关键词/_gjc.txt，但进不了后台 Search Terms" % (
                    len(short_cells), [_blen(c["text"]) for c in short_cells]))
            print("  正确做法：按口径补词（长尾词 → 联想词 → 竞品反查词）到能撑满一格再打包；"
                  "不要下调 --min-bytes，那只会把合格格删掉、把 Search Terms 留空")
            print("  已确认接受短格（用户拍板）时加 --allow-short 放行")
            raise SystemExit(3)
        extra_notes.append(("词池字节闸", "人工放行：可入格 %d / 单格最多 %d 字节 < 口径下限 %d 字节"
                                          "（差 %d，约 %d 词），用户已拍板接受短格" % (
                                              pool_bytes, eff_bytes, min_pool_bytes, gap, need_words)))
    if not cells:
        print("0 格：250 词表为空，不得回填后台 Search Terms、不得作为上传件交付（词池必须先补到 ≥%d 字节）"
              % (min_pool_bytes or default_min_pool))
        raise SystemExit(4)
    thin = [c for c in cells if _blen(c["text"]) < default_min_cell]
    if thin and not (args.allow_short and len(cells) == 1):
        print("提示：末格偏短 %s 字节（<%d）——词池够但分布不均，补 3–5 个长尾词可把它填满" % (
            [_blen(c["text"]) for c in thin], default_min_cell))

    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "250词"
    for i, c in enumerate(cells, 1):
        a = ws0.cell(row=i, column=1, value=c["text"])
        a.alignment = Alignment(wrap_text=True, vertical="top")
        a.font = BFONT
    ws0.column_dimensions["A"].width = 120

    add_table_sheet(wb, "250词明细",
                    ["格号", "词串", "词数", "字符数", "UTF-8字节", "字节利用率", "锚词组"],
                    [[c["no"], c["text"], c["nwords"], c["chars"], c["bytes"], c["util"], c["anchor"]] for c in cells],
                    [6, 120, 7, 8, 10, 11, 30], wrap_cols=(2,))

    detail = []
    for c in cells:
        for j, w in enumerate(c["words"], 1):
            t = term_lookup.get(w, {})
            detail.append([c["no"], j, w, t.get("orig_kw") or t.get("kw") or w,
                           int(t.get("vol") or 0), t.get("share") or 0,
                           t.get("source") or "", c["anchor"]])
    add_table_sheet(wb, "打包明细",
                    ["格号", "词序", "ST词形", "来源关键词(含für/mit/for)", "月搜索量", "流量占比", "来源", "锚词组"],
                    detail, [6, 6, 40, 40, 10, 10, 12, 28], wrap_cols=(3, 4))

    add_table_sheet(wb, "回填关键词",
                    ["序号", "关键词（保留für/mit/for）", "原词形（规范化前）", "月搜索量", "流量占比", "来源"],
                    [[i, t["kw"], " / ".join(t.get("orig_forms") or [t["kw"]]), int(t.get("vol") or 0),
                      t.get("share") or 0, t.get("source") or ""]
                     for i, t in enumerate(terms, 1)],
                    [6, 46, 46, 10, 10, 12], wrap_cols=(2, 3))

    add_table_sheet(wb, "规范化", ["原词形", "规范后", "处理", "说明", "月搜索量"], audit,
                    [44, 40, 12, 40, 10], wrap_cols=(1, 2, 4))

    if compliance_blocked:
        add_table_sheet(wb, "合规剔除", ["原词", "剔除原因", "月搜索量", "来源"], compliance_blocked,
                        [46, 22, 10, 14], wrap_cols=(1,))

    if short_cells:
        add_table_sheet(wb, "删短格", ["格字节数", "词数", "被删格内的词（仍在回填关键词）"],
                        [[_blen(c["text"]), len(c["words"]), " / ".join(c["words"])] for c in short_cells],
                        [9, 7, 100], wrap_cols=(3,))

    add_note_sheet(wb, note_lines(len(terms), cells, short_cells, leftover, dropped_anchors, anchors, mode_desc, extra_notes))

    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    wb.save(args.out)
    gjc = args.gjc or os.path.join(os.path.dirname(os.path.abspath(args.out)),
                                   os.path.splitext(os.path.basename(args.out))[0].replace("_250词", "_gjc") + ".txt")
    os.makedirs(os.path.dirname(os.path.abspath(gjc)), exist_ok=True)
    with open(gjc, "w", encoding="utf-8") as fh:
        for t in terms:
            fh.write(t["kw"] + "\n")

    print("词条 %d → %d 格（每格 %s 字节），删短格 %d 格，覆盖 %d 项%s" % (
        len(terms), len(cells), [c["bytes"] for c in cells], len(short_cells),
        sum(len(c["words"]) for c in cells),
        " [dedup-root]" if args.dedup_root else ""))
    if dropped_anchors:
        print("未成格锚词:", dropped_anchors)
    if leftover:
        print("未入格词:", leftover)
    for c in cells:
        assert c["bytes"] < LIMIT and c["bytes"] >= min_bytes, "字节越界: %d" % c["bytes"]
        toks = c["text"].split(" ")
        assert "-" not in c["text"] and "–" not in c["text"], "残留连字符: %s" % c["text"]
        bad = [t for t in toks if t in ST_STOPWORDS]
        assert not bad, "ST 残留停用词: %s" % bad
        if args.dedup_root:
            assert len(toks) == len(set(toks)), "dedup-root 格内重复词: %s" % toks
            roots = [stem_de(t) for t in toks]
            assert len(roots) == len(set(roots)), "dedup-root 格内重复词根: %s" % toks
            assert not (set(roots) & excl_roots), "dedup-root 残留 --exclude-text 词根: %s" % (set(roots) & excl_roots)
    allw = [w for c in cells for w in c["words"]]
    assert len(allw) == len(set(allw)), "整词/词根全局重复"
    print("OK ->", args.out)


if __name__ == "__main__":
    main()
