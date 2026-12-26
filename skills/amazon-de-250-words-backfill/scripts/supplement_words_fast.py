# -*- coding: utf-8 -*-
"""快速补词：amazon.de 搜索联想 -> 合规过滤 -> 与反查词池合并 -> 重打包 250 词（按 UTF-8 字节 <= 249）。"""
import argparse
import csv
import json
import os
import re
import sys
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor

import openpyxl

# 默认值（支持 CLI 参数 --base / --src / --out / --plan / --limit 覆盖）
BASE = os.environ.get("DE_PIPELINE_BASE") or ""
SRC = os.path.join(BASE, "250词_合规版") if BASE else ""
OUT = os.path.join(BASE, "250词_合规版_补词") if BASE else ""
LIMIT = 249
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0 Safari/537.36"

EN_BAN = ["for ", "kids", "suitcase", "luggage", "jacket", "vest", "sequin", "pump for", " with "]

PLAN = {
    "儿童亮片马甲": {
        "must": ["weste"],
        "must_any": ["pailletten", "glitzer"],
        "ban": ["damen", "herren", "männer", "erwachsene", "umhang", "cape", "led", "licht", "anzug",
                "krawatte", "fliege", "ärmel", "kids"],
        "seeds": ["paillettenweste", "pailletten weste", "glitzer weste kinder", "weste pailletten kinder",
                  "kinder weste glitzer", "jungen weste pailletten", "mädchen weste glitzer",
                  "karneval weste kinder", "tanz weste kinder", "hip hop weste kinder",
                  "paillettenweste jungen", "paillettenweste mädchen", "weste glitzer kinder",
                  "disco weste kinder", "weste pailletten", "glitzer weste"],
    },
    "收纳袋手泵": {
        "must": ["vakuum", "vacuum"],
        "must_any": ["pumpe", "pump"],
        "ban": ["elektrisch", "akku", "fahrrad", "luftpumpe", "automatisch", "usb", "benzin", "diesel",
                "öl", "milch", "baby", "wasser", "abfluss", "klimaanlage", "filament", "schröpf",
                "destillation", "kfz", "bremse", "zwilling", "fröhle", "saugnapf", "gläser"],
        "seeds": ["handpumpe", "handpumpe vakuum", "vakuum pumpe", "vakuumbeutel pumpe",
                  "pumpe vakuumbeutel", "vakuumpumpe", "vakuum pump", "kompressionsbeutel pumpe",
                  "handpumpe vakuumbeutel", "pumpe für vakuumbeutel", "vakuumbeutel handpumpe",
                  "reisevakuumpumpe", "vakuumpumpe hand"],
    },
    "女童灯笼袖连帽外套": {
        "must": ["jacke", "jacken"],
        "must_any": ["mädchen", "kinder", "kind"],
        "ban": ["damen", "herren", "erwachsene", "jahre", "jahren", "gefüttert", "winterjacke",
                "wellensteyn", "jako", "ski", "softshell", "regenjacke", "wintermantel", "jungen"],
        "seeds": ["kapuzenjacke kinder", "kapuzenjacke mädchen", "mädchen jacke", "kinderjacke mädchen",
                  "jacke mädchen kapuze", "mädchen kapuzenjacke", "rüschen jacke mädchen",
                  "puffärmel jacke", "sweatjacke mädchen", "jacke kinder mädchen",
                  "mädchen jacke rüschen", "kapuzenjacke mädchen rüschen", "jacke mädchen herbst"],
    },
}


def suggest(prefix):
    url = ("https://completion.amazon.de/api/2017/suggestions?session-id=1&customer-id=&request-id="
           "&page-type=Gateway&lop=de_DE&site-variant=desktop&client-info=amazon-search-ui"
           "&mid=A1PA6795UKMFR9&alias=aps&b2b=0&fresh=0&ks=71&prefix=" + urllib.parse.quote(prefix) +
           "&event=onKeyPress&limit=11&fb=1&suggestion-type=KEYWORD")
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent": UA}), timeout=8) as r:
            d = json.loads(r.read().decode("utf-8", "ignore"))
        return [s["value"] for s in d.get("suggestions", []) if s.get("value")]
    except Exception:
        return []


def pack(words, limit=LIMIT):
    """按 UTF-8 字节数整词打包，确保每格 <= limit 字节（德语 ä/ö/ü/ß 各占 2 字节）。"""
    rows, cur = [], ""
    for w in words:
        w = (w or "").strip()
        if not w:
            continue
        if not cur:
            if len(w.encode("utf-8")) <= limit:
                cur = w
        elif len((cur + " " + w).encode("utf-8")) <= limit:
            cur += " " + w
        else:
            rows.append(cur)
            cur = w if len(w.encode("utf-8")) <= limit else ""
    if cur:
        rows.append(cur)
    return rows


def main():
    ap = argparse.ArgumentParser(description="amazon.de 联想补词并按 UTF-8 字节重打包 250 词")
    ap.add_argument("--base", default=BASE, help="批次根目录（可选，未传 --src/--out 时拼接子目录）")
    ap.add_argument("--src", default=SRC, help="原词池目录（含 <品类>_gjc.txt）")
    ap.add_argument("--out", default=OUT, help="输出目录")
    ap.add_argument("--plan", default="", help="外部 JSON 计划文件（不传则使用内置 PLAN 示例）")
    ap.add_argument("--limit", type=int, default=LIMIT, help="单格 UTF-8 字节上限（默认 249）")
    args = ap.parse_args()

    src_dir = args.src or (os.path.join(args.base, "250词_合规版") if args.base else "")
    out_dir = args.out or (os.path.join(args.base, "250词_合规版_补词") if args.base else "")
    if not src_dir or not out_dir:
        raise SystemExit("请通过 --src / --out 或 --base 指定输入输出目录")
    if args.plan:
        with open(args.plan, encoding="utf-8-sig") as fh:
            plan = json.load(fh)
    else:
        plan = PLAN

    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from compliance_rules import check
    os.makedirs(out_dir, exist_ok=True)
    summary, dropped_all, sheets = [], [], {}

    for label, cfg in plan.items():
        with open(os.path.join(src_dir, f"{label}_gjc.txt"), encoding="utf-8-sig") as fh:
            raw_base = [l.strip() for l in fh if l.strip()]

        def passes(w):
            low = w.lower()
            if not any(m in low for m in cfg["must"]):
                return "品类不匹配"
            if any(b in low for b in cfg.get("ban", [])):
                return "品类不匹配"
            if any(b in low for b in EN_BAN):
                return "非德语英文词"
            if cfg.get("must_any") and not any(m in low for m in cfg["must_any"]):
                return "品类不匹配"
            if len(w) > 60:
                return "超长堆砌"
            if re.search(r"\b\d{2,3}\b", low) or re.search(r"(x|×)\s?\d{2,3}", low):
                return "单一尺码/尺寸限定"
            return check(w)

        base = []
        for b in raw_base:
            why = passes(b)
            if why:
                dropped_all.append((label, b, "原词池剔除:" + why))
            else:
                base.append(b)
        seen = {b.lower() for b in base}
        total_seeds = cfg["seeds"] + [s + " " + m for s in cfg["seeds"][:8] for m in ("kinder", "mädchen", "jungen")]
        with ThreadPoolExecutor(max_workers=10) as ex:
            res = list(ex.map(suggest, total_seeds))
        cand = {re.sub(r"\s+", " ", x).strip() for rs in res for x in rs}
        kept = []
        for w in sorted(cand, key=lambda x: (-len(x.split()), x)):
            low = w.lower()
            if low in seen:
                continue
            why = passes(w)
            if why:
                dropped_all.append((label, w, why))
                continue
            kept.append(w)
            seen.add(low)
        words = base + kept
        rows = pack(words, limit=args.limit)
        sheets[label] = rows
        with open(os.path.join(out_dir, f"{label}_gjc.txt"), "w", encoding="utf-8") as fh:
            fh.write("\n".join(words) + "\n")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "250词"
        ws.column_dimensions["A"].width = 120
        for i, t in enumerate(rows, 1):
            ws.cell(row=i, column=1, value=t)
        wb.save(os.path.join(out_dir, f"{label}_250词.xlsx"))
        max_b = max((len(t.encode("utf-8")) for t in rows), default=0)
        summary.append([label, len(base), len(kept), len(words), len(rows), max_b])
        print(f"[ok] {label}: 原{len(base)} + 联想{len(kept)} = {len(words)} 词 / {len(rows)} 格 (max={max_b}B)", flush=True)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for label, rows in sheets.items():
        ws = wb.create_sheet(label[:31])
        ws.column_dimensions["A"].width = 120
        for i, t in enumerate(rows, 1):
            ws.cell(row=i, column=1, value=t)
    wb.save(os.path.join(out_dir, "补词_汇总.xlsx"))
    with open(os.path.join(out_dir, "补词汇总.csv"), "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["品类", "原词数", "新增联想词", "合计词数", "格数", "最长格字节"])
        w.writerows(summary)
    with open(os.path.join(out_dir, "补词剔除清单.csv"), "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["品类", "词组", "剔除原因"])
        w.writerows(dropped_all)
    print("done ->", out_dir)


if __name__ == "__main__":
    main()
