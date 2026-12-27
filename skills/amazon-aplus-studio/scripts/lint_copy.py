#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""A+ 图内文案机检（德国站合规增强版：禁用词 / 绝对化 / 环保医疗无证宣称 / 促销价格 / CJK / emoji）。

用法：
    python lint_copy.py campaign.json              # 报告写 stdout；有命中 exit 1
    python lint_copy.py campaign.json --out <dir>  # 另存 <dir>/_copy_lint.txt
    python lint_copy.py campaign.json --strict     # aplus_studio.py 里默认已调用（非阻断）

规则来源：references/de-copy.md「禁用」节 + 欧盟反漂绿(EmpCo)/医疗广告(HWG/MDR)/亚马逊促销规范。
只扫 campaign 里的可见文字（跳过 bg/bg_image/image/file/out/plates 等路径键）。
「100 % / 100%」若紧跟材质词（100% Polyester / 100 % Baumwolle 等）视为成分表述，放行；
同句中若同时出现多个 100%，逐处独立判定，防止前一个材质豁免掩盖后一个绝对化宣称。
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SKIP_KEYS = {"bg", "bg_image", "image", "file", "out", "plates", "type", "accent", "path"}

# (正则, 说明) —— 词边界匹配，避免 besteht / bestickt / angebotsfrei 等误伤
BANNED = [
    # 绝对化 / 比较 / 夸大
    (r"\bbeste(?:r|n|s)?\b", "绝对化用语：beste"),
    (r"\bnr\.?\s*1\b|\bnummer\s+(?:1|eins)\b|#\s*1\b", "绝对化用语：Nr. 1 / #1"),
    (r"\bweltweit\s+führend\b|\bmarktführer\b|\bspitzenreiter\b", "绝对化用语：市场领导地位"),
    (r"\b(?:unübertroffen|unschlagbar|ultimativ(?:e|er|es|en)?|perfekt(?:e|er|es|en)?)\b", "绝对化/主观夸大用语"),
    # 承诺 / 保证
    (r"\b(?:garantiert|garantie|lebenslang|geld-?zurück|zufriedenheitsgarantie)\b", "承诺/保证用语"),
    # 医疗 / 抗菌 / 健康功效无证宣称（HWG / MDR）
    (r"\b(?:heilt|heilend(?:e|er|es|en)?|heilwirkung|therapie|therapeutisch(?:e|er|es|en)?|"
     r"schmerzfrei|schmerzlindernd|entzündungshemmend|orthopädisch(?:e|er|es|en)?|"
     r"medizinisch(?:e|er|es|en)?|gesundheitsfördernd|antibakteriell|antiviral|"
     r"keimfrei|desinfizierend|hypoallergen|klinisch\s+getestet|arzt(?:geprüft|empfohlen))\b",
     "医疗/抗菌/健康无证宣称"),
    # 环保 / 可持续无证宣称（EU EmpCo 反漂绿）
    (r"\b(?:klimaneutral|co2-?neutral|umweltfreundlich(?:e|er|es|en)?|nachhaltig(?:e|er|es|en)?|"
     r"öko(?:logisch(?:e|er|es|en)?)?|eco-?friendly|biologisch\s+abbaubar|plastikfrei|"
     r"emissionsfrei|zero\s+waste|bio-?baumwolle|recycelt(?:e|er|es|en)?)\b",
     "环保/可持续无证宣称（须第三方证明，防欧盟反漂绿拦截）"),
    # 价格 / 折扣 / 促销 / 紧迫感
    (r"\b(?:gratis|kostenlos(?:e|er|es|en)?|versandkostenfrei|rabatt|sonderangebot|angebot|"
     r"ausverkauf|schnäppchen|aktionspreis|preisvorteil|sparpreis|sparen|günstig(?:er|ste|sten)?|"
     r"billig(?:er|ste|sten)?|sale|black\s+friday|cyber\s+monday|prime\s+day|uvp|"
     r"nur\s+heute|letzte\s+chance|limitiert(?:e|er|es|en)?|mega-?deal|top-?preis)\b",
     "价格/折扣/促销/紧迫感用语"),
    (r"-\s*\d+\s*%|%\s*rabatt|\bstatt\s+\d+", "折扣/划线价促销表述"),
    # 认证 / 奖项 / 平台与竞品
    (r"\b(?:bestseller|testsieger|amazon'?s?\s*choice|öko-?tex|oeko-?tex|tüv|gots|"
     r"fsc|blauer\s+engel|eu\s*ecolabel|grüner\s+knopf|bluesign|grs|fairtrade|"
     r"cradle\s+to\s+cradle|ce-?geprüft|dermatologisch\s+getestet)\b",
     "认证/奖项/平台标识（无有效证书编号严禁写）"),
    (r"\b(?:amazon|ebay|temu|shein|aliexpress)\b", "平台/竞品名"),
    # 货币符号 / 币种 / 星级
    (r"€|£|\b(?:eur|usd|gbp)\b", "价格货币符号/币种"),
    (r"★|⭐", "星级符号"),
    # 多语种（EN / FR / IT / ES / JA）违禁宣称
    (r"(?<![a-zà-öø-ÿœšžÿß])(?:best\s*sellers?|meilleur\s+vendeur|miglior\s+venditore|m[aá]s\s+vendido)(?![a-zà-öø-ÿœšžÿß])|最安値",
     "多语种绝对化/排名宣称"),
    (r"(?<![a-zà-öø-ÿœšžÿß])(?:free\s+shipping|free\s+delivery|livraison\s+gratuite|spedizione\s+gratuita|env[ií]o\s+gratis)(?![a-zà-öø-ÿœšžÿß])|送料無料",
     "多语种免费配送/促销宣称"),
    (r"(?<![a-zà-öø-ÿœšžÿß])(?:100\s*%\s*guarantee[d]?|100\s*%\s*garantie|garanzia\s+100\s*%|garant[ií]a\s+100\s*%)(?![a-zà-öø-ÿœšžÿß])|100\s*%\s*保証|１００％保証",
     "多语种100%保证宣称"),
    (r"(?<![a-zà-öø-ÿœšžÿß])(?:cure[sd]?|curing|back\s+pain|fda[\s\-]?approved|antibacterial|antimicrobial|"
     r"antibact[eé]rien(?:ne|s)?|antibatterico|antibacteriano)(?![a-zà-öø-ÿœšžÿß])|医療用|肩こり解消|腰痛解消|抗菌|殺菌|除菌",
     "多语种医疗/抗菌/杀菌无证宣称"),
    (r"(?<![a-zà-öø-ÿœšžÿß])(?:eco[\s\-]?friendly|organic|[eé]cologique(?:s)?|ecologico|ecol[oó]gico)(?![a-zà-öø-ÿœšžÿß])|エコフレンドリー|オーガニック",
     "多语种环保/有机无证宣称"),
]
_SITE_TO_LANG = {
    "DE": "de", "US": "en", "UK": "en", "GB": "en", "CA": "en", "AU": "en",
    "FR": "fr", "IT": "it", "ES": "es", "JP": "ja",
}
CJK = re.compile(r"[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]")
EMOJI = re.compile(r"[\U0001F300-\U0001FAFF\u2700-\u27BF]")
MATERIAL_OK = re.compile(
    r"^\s*(?:(?:polyester|baumwolle|cotton|viskose|viscose|elastan|elasthan|elastane|"
    r"nylon|acryl|polyacryl|wolle|wool|kaschmir|cashmere|leinen|linen|modal|spandex|"
    r"polyamid|polyamide|seide|silk|fleece|lyocell|tencel|bambus|polyurethan|"
    r"leder|wildleder|samt|cord|denim|merino|alpaka|hanf|jute|silikon|edelstahl|"
    r"holz|glas|keramik|aluminium|alu)\b|"
    r"ポリエステル|綿|コットン|ナイロン|レーヨン|ウール|シルク|リネン|麻|"
    r"ポリウレタン|スパンデックス|アクリル|カシミヤ|モダール|テンセル|シリコン|ステンレス)",
    re.I,
)


def collect_text(obj, out, path=""):
    """递归收集可见文案字符串（跳过路径键/文件名字段）。"""
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in SKIP_KEYS:
                continue
            if k == "name" and str(v).lower().endswith((".jpg", ".png", ".jpeg", ".webp")):
                continue
            collect_text(v, out, f"{path}.{k}" if path else k)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            collect_text(v, out, f"{path}[{i}]")
    elif isinstance(obj, str):
        s = obj.strip()
        if not s or re.search(r"\.(?:jpg|jpeg|png|webp)\s*$", s, re.I):
            return
        out.append((path, s))


def lint_campaign(cfg: dict, lang: str = "de"):
    is_ja = str(lang or "de").strip().lower().startswith("ja")
    texts = []
    collect_text({k: v for k, v in cfg.items() if k != "modules"}, texts)
    collect_text(cfg.get("modules", []), texts)
    hits = []
    for path, s in texts:
        low = s.lower()
        for pat, why in BANNED:
            for m in re.finditer(pat, low):
                hits.append((path, s, why, m.group(0)))
        # 100% 逐处独立处理：仅紧跟材质词时豁免，防止前一个豁免遮蔽后一个绝对化
        for hm in re.finditer(r"100\s*%", s):
            if not MATERIAL_OK.match(s[hm.end():]):
                hits.append((
                    path,
                    s,
                    "绝对化用语：100%（需检测报告；材质成分如 100% Polyester/Baumwolle 不受限）",
                    hm.group(0),
                ))
        if not is_ja:
            mcjk = CJK.search(s)
            if mcjk:
                hits.append((path, s, "含中日韩字符", mcjk.group(0)))
        em = EMOJI.search(s)
        if em:
            hits.append((path, s, "含 emoji/符号", em.group(0)))
    # 去重
    seen, uniq = set(), []
    for h in hits:
        if h not in seen:
            seen.add(h)
            uniq.append(h)
    return texts, uniq


def report(cfg: dict, lang: str = "de"):
    texts, hits = lint_campaign(cfg, lang=lang)
    lines = [f"# A+ 图内文案机检（lang={lang}）· {len(texts)} 条文案 · 命中 {len(hits)} 条"]
    if not hits:
        lines.append("RESULT: PASS（无禁用词/绝对化/环保医疗无证宣称/促销/非法字符/emoji）")
        lines.append("注：机检只拦硬性违规，不能替代人工逐字核对拼写与事实（references/qa.md 第 5、8 项）。")
    else:
        for path, s, why, tok in hits:
            lines.append(f"  [HIT] {path or 'root'}: {why}  ← {tok!r}  原文：{s[:80]}")
        lines.append("RESULT: FAIL —— 按对应站点文案规范改写后重跑")
    return "\n".join(lines), len(hits)


def main(argv=None):
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            try:
                _s.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass
    ap = argparse.ArgumentParser(description="A+ 图内多站点合规文案机检（默认 DE）")
    ap.add_argument("campaign")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU）")
    ap.add_argument("--lang", default=None, help="语言代码（de/en/fr/it/es/ja，覆盖 --site 推导）")
    ap.add_argument("--out", default=None, help="另存报告的目录")
    a = ap.parse_args(argv)
    eff_lang = (a.lang or (_SITE_TO_LANG.get(a.site.strip().upper(), "de") if a.site else "de")).lower()
    cfg = json.loads(Path(a.campaign).read_text(encoding="utf-8-sig"))
    text, n = report(cfg, lang=eff_lang)
    print(text)
    if a.out:
        p = Path(a.out)
        p.mkdir(parents=True, exist_ok=True)
        (p / "_copy_lint.txt").write_text(text, encoding="utf-8")
    return 1 if n else 0


if __name__ == "__main__":
    sys.exit(main())
