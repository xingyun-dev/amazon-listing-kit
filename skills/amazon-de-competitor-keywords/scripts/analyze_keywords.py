# -*- coding: utf-8 -*-
"""竞品语料词频统计（德语）：单词 / 双词 / 三词长尾，按「覆盖竞品家数」排序。

用法：
    python analyze_keywords.py --corpus 竞品语料.json --out 关键词表.csv
        [--top 200] [--min-docs 2] [--max-gram 3] [--brands nike,adidas] [--keep-umlauts]

语料 JSON 结构：
    {"items": [{"asin": "...", "title": "...", "bullets": ["...", "...", ...]}, ...]}

输出列：类型 / 关键词 / 出现竞品数 / 总次数 / 建议位置 / 备注
排序按「出现竞品数」降序——不按总次数，因为同一条五点里堆砌同一个词会让总次数虚高。
"""
import argparse
import csv
import json
import os
import re
import sys
from collections import Counter, defaultdict

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

STOP = set("""der die das den dem des ein eine einer eines einem einen und oder aber
fuer für mit ohne aus bei von zu im in am an auf ueber über unter vor nach durch
ist sind war wird werden kann koennen können sich ihre ihren ihrem ihr auch sehr mehr nur schon
sowie als wie dass sie er es wir this the and with for from your you our
dein deine unser unsere
""".split())

# 常见德国站品牌词，默认当禁用词（后台 ST 写竞品品牌有侵权风险）
DEFAULT_BRANDS = (
    "nike", "adidas", "puma", "tommy", "hilfiger", "marco", "nameit",
    "zara", "oliver", "engelbert", "strap", "bmate", "jako", "erima", "hml",
    "esprit", "mango", "uniqlo", "primark", "bonprix", "superdry", "carhartt",
    "dickies", "boss", "wrangler", "diesel", "lacoste", "reebok", "asics",
    "converse", "vans", "disney", "marvel", "pokemon", "lego", "barbie",
)


_CJK_RE = re.compile(r"[\u3040-\u30ff\u4e00-\u9fff]")


def de_tokens(s, keep_umlauts=False):
    s = str(s or "").lower()
    if keep_umlauts:
        s = re.sub(r"[^a-zà-öø-ÿœšžß0-9\u3040-\u30ff\u4e00-\u9fffー]+", " ", s)
    else:
        for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("ß", "ss")):
            s = s.replace(a, b)
        s = re.sub(r"[^a-zà-öø-ÿœšž0-9\u3040-\u30ff\u4e00-\u9fffー]+", " ", s)
    out = []
    for w in s.split():
        if w in STOP or w.isdigit():
            continue
        if _CJK_RE.search(w):
            if len(w) >= 2:
                out.append(w)
        elif len(w) > 2:
            out.append(w)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--corpus", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--top", type=int, default=200)
    ap.add_argument("--min-docs", type=int, default=1)
    ap.add_argument("--max-gram", type=int, default=3)
    ap.add_argument("--brands", default=",".join(DEFAULT_BRANDS))
    ap.add_argument("--keep-umlauts", action="store_true", help="保留德语变音符号 ä/ö/ü/ß（默认转写 ae/oe/ue/ss）")
    a = ap.parse_args()

    brands = {b.strip().lower() for b in a.brands.split(",") if b.strip()}
    with open(a.corpus, encoding="utf-8-sig") as fh:
        data = json.load(fh)
    if isinstance(data, list):
        items = data
    elif isinstance(data, dict):
        items = data.get("items") or []
    else:
        sys.exit("语料 JSON 格式错误（需为 {\"items\": [...]} 或 [...]）：%s" % a.corpus)
    if not items:
        sys.exit("语料为空：%s" % a.corpus)

    docs = defaultdict(set)      # ngram -> set(asin)
    cnt = Counter()              # ngram -> 总次数
    grams = {}                   # ngram -> n

    for it in items:
        asin = it.get("asin") or it.get("id") or "?"
        bullets = it.get("bullets") or []
        if isinstance(bullets, str):
            bullets = [bullets]
        fields = [it.get("title") or ""] + list(bullets)
        seen = set()
        for f in fields:
            t = de_tokens(f, keep_umlauts=a.keep_umlauts)
            for n in range(1, a.max_gram + 1):
                for i in range(len(t) - n + 1):
                    g = " ".join(t[i:i + n])
                    grams[g] = n
                    cnt[g] += 1
                    seen.add(g)
        for g in seen:
            docs[g].add(asin)

    label = {1: "单词", 2: "双词", 3: "三词"}
    rows = []
    for g, d in docs.items():
        if len(d) < a.min_docs:
            continue
        n = grams[g]
        toks = g.split()
        brand = "品牌词·禁用" if any(t in brands for t in toks) else ""
        place = "标题/亮点" if n <= 2 else "五点/后台ST"
        rows.append([label.get(n, "%d词" % n), g, len(d), cnt[g], place, brand])

    rows.sort(key=lambda r: (r[5] != "", -r[2], -r[3], r[1]))
    rows = rows[: a.top]

    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["类型", "关键词", "出现竞品数", "总次数", "建议位置", "备注"])
        w.writerows(rows)

    print("语料 %d 条，输出 %d 行 -> %s" % (len(items), len(rows), a.out))
    print("TOP10：")
    for r in rows[:10]:
        print("  %-4s %-34s %2d 家 %3d 次 %s" % (r[0], r[1], r[2], r[3], r[5]))


if __name__ == "__main__":
    main()
