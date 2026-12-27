# -*- coding: utf-8 -*-
"""参数化官方合规体检（标题 / 亮点 / 五点 / 关键词 / 250词），输出 _audit_result.json。

官方依据：
- 标题 GYTR6SYGFA5E3EQC：<=75字符、禁促销/禁特殊字符 !$?_{}^¬¦、同词<=2次、禁 FSA/HSA、禁全大写、数字用数字形式
- 亮点 Item Highlights GYYX9DD4VB6XKQRC：<=125字符、逗号分隔短语非完整句
- 五点 GX5L8BF8GLMML6CX：大写开头、header+冒号+描述、句末无标点、单条<255、不重复专用字段
- 搜索词 G23501/G10471：<=250字节（内部<=249）、全小写、空格分隔、禁品牌/ASIN/时效/主观词
分级：BLOCKER(硬性) / WARN(建议优化) / INFO(提示)

Usage:
  python audit_official.py --dir <产品表目录> --out <工作/_audit_result.json> \
      [--pattern "product_*_03_列.xlsx"] [--exclude "_备份_"] [--roots "hose,rock,bluse"] [--batch 261223DE]
"""
import os
import sys
import glob
import json
import argparse
import collections

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
from lib.copy_rules import (
    TITLE_MAX, TITLE_LO, HL_MAX, HL_LO, B250_MAX, B250_LO, TITLE_REPEAT_MAX,
    TIME_WORDS, SUBJ_WORDS, BRAND_WORDS, FUNC_WORDS, BAD_TITLE_CHARS, SIZE_SYSTEM_RE,
    BAD_HL_PUNCT, _TOKS_RE, _ja_ngrams, toks, read_table, header_map, collect_links, KW_COLS,
    find_abs_phrases, find_brand_phrases, find_eu_claim_issues, calc_kw_coverage,
    get_site_copy_spec,
)
from lib.copy_style import load_copy_style
from lib.site_profile import load_site_profile


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--style", default=None, help="可选：单批 Listing 风格覆盖 JSON 路径（传 DEFAULT 忽略本机 copy_style.local.json）")
    ap.add_argument("--dir", required=True)
    ap.add_argument("--out", required=True, help="_audit_result.json 输出路径")
    ap.add_argument("--pattern", default="product_*_03_列.xlsx")
    ap.add_argument("--exclude", default="_备份_", help="逗号分隔的文件名排除词")
    ap.add_argument("--roots", default="", help="逗号分隔的品类词根（用于单复数/变体择一 WARN，可不填）")
    ap.add_argument("--min-250-bytes", type=int, default=None, help="250词最低 UTF-8 字节满载告警阈值（默认随站点 DE=230/JP=400，0=关闭）")
    ap.add_argument("--batch", default="")
    a = ap.parse_args()

    spec = get_site_copy_spec(a.site)
    site_prof = load_site_profile(a.site)
    copy_style = load_copy_style(a.style, site_profile=site_prof)
    st_t = copy_style["title"]
    st_hl = copy_style["highlight"]
    st_b = copy_style["bullets"]
    st_lex = copy_style["lexicon"]
    ack_risks = set((copy_style.get("platform_overrides") or {}).get("acknowledged_risks") or [])
    allow_words = set(st_lex.get("allow_words") or [])
    allow_promo = "allow_promo_or_subjective" in ack_risks
    allow_amp = "allow_ampersand" in ack_risks
    allow_size_system = bool(st_t.get("allow_size_system", False))
    hl_format = str(st_hl.get("format") or "comma_phrases")
    header_style = str(st_b.get("header_style") or "colon")
    clause_style = str(st_b.get("clause_style") or "semicolon")
    title_repeat_max = int(st_t.get("max_word_repeat", TITLE_REPEAT_MAX))

    site_code = spec["code"]
    lang = spec["language"]
    is_ja = str(lang).lower().startswith("ja")
    official_t_max = spec["title_hi"]
    official_hl_max = spec["hl_hi"]
    t_lo, t_max = int(st_t["lo"]), int(st_t["hi"])
    hl_enabled = bool(st_hl["enabled"])
    hl_lo, hl_max = int(st_hl["lo"]), int(st_hl["hi"])
    b_lo, b_hi = int(st_b["item_min"]), int(st_b["item_max"])
    b250_max = spec["b250_max"]
    min_250_bytes = spec["b250_lo"] if a.min_250_bytes is None else a.min_250_bytes
    stopwords = spec["stopwords"]

    excl = [x.strip() for x in a.exclude.split(",") if x.strip()]
    files = [p for p in sorted(glob.glob(os.path.join(a.dir, a.pattern)))
             if not any(x in os.path.basename(p) for x in excl)]
    if not files:
        raise SystemExit(f"没有匹配的产品表：{a.dir} / {a.pattern}")

    links = {}
    for f in files:
        header, rows = read_table(f)
        idx = header_map(header)
        part = collect_links(rows, idx, kw=True, site=site_code)
        for key, d in part.items():
            d["tab"] = os.path.basename(f)
            links[key] = d
    print(f"site: {site_code} | links: {len(links)}")

    issues = []
    def add(lv, sku, field, rule, detail):
        issues.append(dict(level=lv, sku=sku, field=field, rule=rule, detail=detail))

    # ---------- 1. 标题 ----------
    for s, d in links.items():
        t = d["title"]
        L = len(t)
        if L > t_max:
            add("BLOCKER", s, "标题", f"<={t_max}字符", f"实际 {L}: {t}")
        elif L > official_t_max and "title_max_exceeded" in ack_risks:
            add("WARN", s, "标题", f"[用户确认风险降级] 超出官方上限{official_t_max}字符", f"实际 {L}: {t}")
        if L < t_lo:
            add("WARN", s, "标题", f"我方口径{t_lo}-{t_max}字符", f"实际 {L}: {t}")
        bad = [c for c in t if c in BAD_TITLE_CHARS and not (allow_amp and c == "&")]
        if bad:
            add("BLOCKER", s, "标题", f"禁特殊字符 {''.join(sorted(BAD_TITLE_CHARS))}", f"含 {bad}: {t}")
        elif allow_amp and "&" in t:
            add("WARN", s, "标题", "[用户确认风险降级] 含 & 符号", t)
        if "FSA" in t or "HSA" in t:
            add("BLOCKER", s, "标题", "禁 FSA/HSA 短语", t)
        if not allow_size_system:
            m_sz = SIZE_SYSTEM_RE.search(t)
            if m_sz:
                add("BLOCKER", s, "标题", "标题不写尺码体系词(大码/Plus Size 归亮点与关键词)", f'"{m_sz.group(0)}": {t}')
        raw_cnt_toks = _TOKS_RE.findall(t.lower()) if is_ja else toks(t, language=lang)
        cnt = collections.Counter(raw_cnt_toks)
        for w, n in cnt.items():
            if n > title_repeat_max and w not in stopwords:
                add("BLOCKER", s, "标题", f"同一词<={title_repeat_max}次", f'"{w}" 出现 {n} 次: {t}')
        if not is_ja and t.isupper():
            add("BLOCKER", s, "标题", "禁全大写", t)
        for w in toks(t, language=lang):
            if w in TIME_WORDS:
                if allow_promo and w in allow_words:
                    add("WARN", s, "标题", "[用户确认风险降级] 豁免时效词", f'"{w}": {t}')
                else:
                    add("BLOCKER", s, "标题", "禁时效词", f'"{w}": {t}')
            if w in SUBJ_WORDS:
                if allow_promo and w in allow_words:
                    add("WARN", s, "标题", "[用户确认风险降级] 豁免主观词", f'"{w}": {t}')
                else:
                    add("BLOCKER", s, "标题", "禁主观词", f'"{w}": {t}')
            if w in BRAND_WORDS and w not in allow_words:
                add("BLOCKER", s, "标题", "禁品牌词", f'"{w}": {t}')
        for ph in find_abs_phrases(t):
            if allow_promo and ph.lower() in allow_words:
                add("WARN", s, "标题", "[用户确认风险降级] 豁免绝对化用语", f'"{ph}": {t}')
            else:
                add("BLOCKER", s, "标题", "禁绝对化用语(口径)", f'"{ph}": {t}')
        for bp in find_brand_phrases(t):
            add("BLOCKER", s, "标题", "禁品牌词", f'"{bp}": {t}')
        for lv, rule, hit in find_eu_claim_issues(t, language=lang):
            add(lv, s, "标题", rule, f'"{hit}": {t}')

    # ---------- 2. 亮点 ----------
    for s, d in links.items():
        hl = d["hl"]
        if not hl_enabled and not hl.strip():
            continue
        L = len(hl)
        if hl_enabled and L > hl_max:
            add("BLOCKER", s, "亮点", f"<={hl_max}字符", f"实际 {L}: {hl}")
        elif hl_enabled and L > official_hl_max and "highlight_max_exceeded" in ack_risks:
            add("WARN", s, "亮点", f"[用户确认风险降级] 超出官方上限{official_hl_max}字符", f"实际 {L}: {hl}")
        if hl_enabled and L < hl_lo:
            add("INFO", s, "亮点", f"口径一般{hl_lo}-{hl_max}字符", f"实际 {L}")
        if hl_format != "sentence":
            if "," not in hl:
                add("WARN", s, "亮点", "官方逗号分隔短语", hl)
            if hl.rstrip().endswith("."):
                add("WARN", s, "亮点", "短语式非完整句(句末无句号)", hl)
            badp = [c for c in hl if c in BAD_HL_PUNCT]
            if badp:
                add("WARN", s, "亮点", "避免装饰标点", f"{badp}: {hl}")
        for w in toks(hl, language=lang):
            if w in TIME_WORDS:
                if allow_promo and w in allow_words:
                    add("WARN", s, "亮点", "[用户确认风险降级] 豁免时效词", f'"{w}": {hl}')
                else:
                    add("BLOCKER", s, "亮点", "禁时效词", f'"{w}": {hl}')
            if w in SUBJ_WORDS:
                if allow_promo and w in allow_words:
                    add("WARN", s, "亮点", "[用户确认风险降级] 豁免主观词", f'"{w}": {hl}')
                else:
                    add("BLOCKER", s, "亮点", "禁主观词", f'"{w}": {hl}')
            if w in BRAND_WORDS and w not in allow_words:
                add("BLOCKER", s, "亮点", "禁品牌词", f'"{w}": {hl}')
        for ph in find_abs_phrases(hl):
            if allow_promo and ph.lower() in allow_words:
                add("WARN", s, "亮点", "[用户确认风险降级] 豁免绝对化用语", f'"{ph}": {hl}')
            else:
                add("BLOCKER", s, "亮点", "禁绝对化用语(口径)", f'"{ph}": {hl}')
        for bp in find_brand_phrases(hl):
            add("BLOCKER", s, "亮点", "禁品牌词", f'"{bp}": {hl}')
        for lv, rule, hit in find_eu_claim_issues(hl, language=lang):
            add(lv, s, "亮点", rule, f'"{hit}": {hl}')

    # ---------- 3. 五点 ----------
    for s, d in links.items():
        for i, b in enumerate(d["b"], 1):
            if not b:
                add("BLOCKER", s, f"五点{i}", "必填", "空")
            if b and not is_ja and not b[0].isupper() and header_style != "bracket":
                add("WARN", s, f"五点{i}", "以大写字母开头", b[:60])
            if b and header_style == "colon" and ": " not in b and (not is_ja or "：" not in b):
                add("WARN", s, f"五点{i}", "header+冒号+描述", b[:60])
            if b and clause_style != "sentence" and b.rstrip().endswith("."):
                add("WARN", s, f"五点{i}", "句末无标点", b[-40:])
            if b and not (b_lo <= len(b) <= b_hi):
                add("INFO", s, f"五点{i}", f"我方口径{b_lo}-{b_hi}字符", f"实际 {len(b)}")
            for w in toks(b, language=lang):
                if w in TIME_WORDS:
                    if allow_promo and w in allow_words:
                        add("WARN", s, f"五点{i}", "[用户确认风险降级] 豁免时效词", f'"{w}"')
                    else:
                        add("BLOCKER", s, f"五点{i}", "禁时效词", f'"{w}"')
                if w in BRAND_WORDS and w not in allow_words:
                    add("BLOCKER", s, f"五点{i}", "禁品牌词", f'"{w}"')
            if "&" in b:
                if allow_amp:
                    add("WARN", s, f"五点{i}", "[用户确认风险降级] 含 &", b[:60])
                else:
                    add("BLOCKER", s, f"五点{i}", "禁 &", b[:60])
            if b:
                for ph in find_abs_phrases(b):
                    if allow_promo and ph.lower() in allow_words:
                        add("WARN", s, f"五点{i}", "[用户确认风险降级] 豁免绝对化用语", f'"{ph}": {b[:60]}')
                    else:
                        add("BLOCKER", s, f"五点{i}", "禁绝对化用语(口径)", f'"{ph}": {b[:60]}')
                for bp in find_brand_phrases(b):
                    add("BLOCKER", s, f"五点{i}", "禁品牌词", f'"{bp}": {b[:60]}')
                for lv, rule, hit in find_eu_claim_issues(b, language=lang):
                    add(lv, s, f"五点{i}", rule, f'"{hit}": {b[:60]}')

    # ---------- 4. 搜索词 ----------
    ROOTS = [x.strip().lower() for x in a.roots.split(",") if x.strip()]
    ST_ALL = set(stopwords)
    if str(lang).lower().startswith("de"):
        ST_ALL |= {"der", "die", "das", "und", "mit", "für", "fur", "von", "zu", "im", "in", "am", "an", "bei"}
    # 关键词表口径（config/口径.yaml）：für / mit / for 必须保留，仅在 250词 列提示停用词冗余
    ST_KW_KEEP = {"für", "mit", "for"}

    def check_search(s, field, text):
        b = len(text.encode("utf-8"))
        lv = "BLOCKER" if field == "250词" else "WARN"
        if b > b250_max:
            add(lv, s, field, f"<={b250_max}字节", f"{b}字节: {text[:60]}")
        elif field == "250词" and min_250_bytes > 0 and b < min_250_bytes:
            add("WARN", s, field, f"250词满载度(>={min_250_bytes}字节)", f"仅 {b} 字节({len(text)}字符): {text[:60]}")
        up = [c for c in text if c.isupper()]
        if up:
            add("WARN", s, field, "全部小写", f"含大写 {set(up)}: {text[:60]}")
        badp = [c for c in text if c in ";:|~#<>*!?"]
        if badp:
            add("WARN", s, field, "避免标点 ; : 等", f"{set(badp)}: {text[:60]}")
        if "-" in text:
            add("WARN", s, field, "避免连字符 -", text[:60])
        words = text.split()
        raw_ja_toks = _TOKS_RE.findall(text.lower()) if is_ja else []
        cnt = collections.Counter(words)
        dups = {w: n for w, n in cnt.items() if n > 1}
        if dups:
            add("WARN", s, field, "避免重复词", f"{len(dups)} 个词重复: {dict(list(dups.items())[:8])}")
        for root in ROOTS:
            forms = [w for w in set(words) if w.startswith(root) and w != root]
            if root in words and forms:
                add("WARN", s, field, "单复数/变体择一", f'同时含 "{root}" 与 {forms[:4]}')
        check_toks = set(raw_ja_toks) | {w.lower() for w in words} if is_ja else {w.lower() for w in words}
        for wl in check_toks:
            if wl in BRAND_WORDS:
                add("BLOCKER", s, field, "禁品牌词", f'"{wl}"')
            if wl in TIME_WORDS:
                add("BLOCKER", s, field, "禁时效词", f'"{wl}"')
            if wl in SUBJ_WORDS:
                add("BLOCKER", s, field, "禁主观词", f'"{wl}"')
        for bp in find_brand_phrases(text):
            add("BLOCKER", s, field, "禁品牌词", f'"{bp}": {text[:60]}')
        for lv_c, rule_c, hit_c in find_eu_claim_issues(text, language=lang):
            add(lv_c, s, field, rule_c, f'"{hit_c}": {text[:60]}')
        st_check = ST_ALL if field == "250词" else (ST_ALL - ST_KW_KEEP)
        st = [w for w in words if w.lower() in st_check]
        if st:
            add("WARN", s, field, "避免冠词/介词/短词", str(sorted(set(st))))
        if is_ja:
            title_ns = links[s]["title"].lower().replace(" ", "")
            ja_cand_toks = set(w.lower() for w in words) | set(raw_ja_toks)
            ov = sorted(w for w in ja_cand_toks if len(w) >= 2 and w not in stopwords and w in title_ns)
            if not ov:
                t_grams = {g for tk in _TOKS_RE.findall(title_ns) if len(tk) >= 3 for g in _ja_ngrams(tk, 2)}
                s_grams = {g for tk in raw_ja_toks if len(tk) >= 3 for g in _ja_ngrams(tk, 2)}
                common_g = sorted(t_grams & s_grams)
                if len(common_g) >= 2:
                    ov = common_g[:6]
        else:
            tw = set(toks(links[s]["title"], language=lang))
            ov = sorted(set(w.lower() for w in words) & tw)
        if ov:
            add("INFO", s, field, "与标题重复(不新增曝光)", str(ov))

    kw_cov_map = {}
    st_bytes_all = []
    for s, d in links.items():
        for kw in sorted(d["kw"]):
            check_search(s, "关键词", kw)
        for c in sorted(d["c250"]):
            check_search(s, "250词", c)
            st_bytes_all.append(len(c.encode("utf-8")))
        cov = calc_kw_coverage(d, site=site_code)
        if cov:
            kw_cov_map[s] = cov

    lvl = collections.Counter(x["level"] for x in issues)
    rule = collections.Counter((x["level"], x["rule"]) for x in issues)
    print("TOTAL ISSUES", len(issues), dict(lvl))
    for (lv, r), n in sorted(rule.items()):
        print(f"[{lv}] {r}: {n}")
    st_bytes_summary = {}
    if st_bytes_all:
        under_lo = sum(1 for x in st_bytes_all if min_250_bytes > 0 and x < min_250_bytes)
        st_bytes_summary = {
            "count": len(st_bytes_all),
            "min": min(st_bytes_all),
            "avg": round(sum(st_bytes_all) / len(st_bytes_all), 1),
            "max": max(st_bytes_all),
            "under_min": under_lo,
            "threshold": min_250_bytes,
        }
        print(f"250词 BYTE STATS: min={st_bytes_summary['min']} avg={st_bytes_summary['avg']} "
              f"max={st_bytes_summary['max']} (<{min_250_bytes}B: {under_lo})")
    kw_cov_summary = {}
    if kw_cov_map:
        vals = list(kw_cov_map.values())
        kw_cov_summary = {
            "links": len(vals),
            "title_cov_avg": round(sum(v["title_cov"] for v in vals) / len(vals), 4),
            "hl_cov_avg": round(sum(v["hl_cov"] for v in vals) / len(vals), 4),
            "bullets_cov_avg": round(sum(v["bullets_cov"] for v in vals) / len(vals), 4),
            "front_cov_avg": round(sum(v["front_cov"] for v in vals) / len(vals), 4),
            "total_cov_avg": round(sum(v["total_cov"] for v in vals) / len(vals), 4),
        }
        print(f"KW COVERAGE ({len(vals)} links): title={kw_cov_summary['title_cov_avg']*100:.1f}% "
              f"front={kw_cov_summary['front_cov_avg']*100:.1f}% total={kw_cov_summary['total_cov_avg']*100:.1f}%")
    copy_style_meta = copy_style.get("_meta") or {}
    out = {"batch": a.batch, "site": site_code, "issues": issues,
           "copy_style_summary": {
               "source_label": copy_style_meta.get("source_label", "出厂默认"),
               "custom_diffs": copy_style_meta.get("custom_diffs", []),
               "acknowledged_risks": copy_style_meta.get("acknowledged_risks", []),
           },
           "st_bytes_summary": st_bytes_summary,
           "kw_coverage_summary": kw_cov_summary,
           "kw_coverage": kw_cov_map,
           "data": {s: {"cls": d["cls"], "tab": d["tab"], "title": d["title"], "hl": d["hl"],
                        "b": d["b"], "kw": sorted(d["kw"]), "c250": sorted(d["c250"])} for s, d in links.items()}}
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=1)
    print("saved", a.out, "| links:", len(links))


if __name__ == "__main__":
    main()
