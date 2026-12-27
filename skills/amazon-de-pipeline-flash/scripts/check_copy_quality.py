# -*- coding: utf-8 -*-
"""参数化文案达标核验（标题 / 亮点 / 五点1–5 与整串），口径读 config/口径.yaml。

Usage:
  python check_copy_quality.py --dir <产品表目录> --out <工作/文案达标核验报告.md> \
      [--pattern "product_*_03_列.xlsx"] [--exclude "_备份_,_KW扩词版"] [--json-out <x.json>] [--batch 261223DE]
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
    CFG, TITLE_LO, TITLE_MAX, HL_LO, HL_MAX, BULLET_LO, B250_LO, B250_MAX,
    check_title, check_hl, check_bullets, collect_links, read_table, header_map,
    calc_kw_coverage, score_listing_batch, get_site_copy_spec,
)
from lib.copy_style import load_copy_style
from lib.site_profile import load_site_profile


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--style", default=None, help="可选：单批 Listing 风格覆盖 JSON 路径（传 DEFAULT 忽略本机 copy_style.local.json）")
    ap.add_argument("--dir", required=True, help="产品表所在目录")
    ap.add_argument("--out", required=True, help="输出 Markdown 报告路径")
    ap.add_argument("--json-out", default="", help="可选：输出 issues/stats JSON 路径")
    ap.add_argument("--pattern", default="product_*_03_列.xlsx")
    ap.add_argument("--exclude", default="_备份_", help="逗号分隔的文件名排除词")
    ap.add_argument("--batch", default="", help="批次标签（报告标题用）")
    ap.add_argument("--min-links", type=int, default=0, help="期望最少链接数（0=不校验）")
    a = ap.parse_args()

    spec = get_site_copy_spec(a.site)
    copy_style = load_copy_style(a.style, site_profile=load_site_profile(a.site))
    site_code = spec["code"]
    t_lo, t_max = int(copy_style["title"]["lo"]), int(copy_style["title"]["hi"])
    hl_enabled = bool(copy_style["highlight"]["enabled"])
    hl_lo, hl_max = int(copy_style["highlight"]["lo"]), int(copy_style["highlight"]["hi"])
    b_lo, b_hi = int(copy_style["bullets"]["item_min"]), int(copy_style["bullets"]["item_max"])
    b250_lo, b250_max = spec["b250_lo"], spec["b250_max"]
    color_cands = spec["color_cands"]
    title_col_lbl = spec["copy_cols"][0]
    hl_col_lbl = spec["copy_cols"][1]

    excl = [x.strip() for x in a.exclude.split(",") if x.strip()]
    files = [p for p in sorted(glob.glob(os.path.join(a.dir, a.pattern)))
             if not any(x in os.path.basename(p) for x in excl)]
    if not files:
        raise SystemExit(f"没有匹配的产品表：{a.dir} / {a.pattern}")

    issues, stats = [], collections.defaultdict(list)
    kw_cov_map = {}
    all_links = {}
    total_links = 0
    for f in files:
        header, rows = read_table(f)
        idx = header_map(header)
        has_kw = "关键词" in idx
        color_col = next((c for c in color_cands if c in idx), None)
        links = collect_links(rows, idx, kw=has_kw, site=site_code)
        if color_col:
            # 识别父体行是否多色（含逗号），用于多色串色泄露校验
            for r in rows[1:]:
                s = str(r[idx["SKU"]] or "").strip()
                p = str(r[idx["父SKU"]] or "").strip()
                if not p and s in links:
                    cv = str(r[idx[color_col]] or "").strip()
                    links[s]["multi_color"] = ("," in cv or "，" in cv)
        total_links += len(links)
        for key, d in links.items():
            d["tab"] = os.path.basename(f)
            all_links[key] = d
        for sku, d in links.items():
            t, hl, b = d["title"], d["hl"], d["b"]
            stats["title_len"].append(len(t))
            check_title(issues, sku, t, parent=True, site=site_code, style=copy_style)
            if hl_enabled or hl.strip():
                stats["hl_len"].append(len(hl))
                stats["hl_parts"].append(len([x for x in hl.split(",") if x.strip()]))
                check_hl(issues, sku, hl, title=t, site=site_code, style=copy_style)
            stats["b_len"].extend(len(x) for x in b)
            check_bullets(issues, sku, b, full=d["bullets_full"], title=t, site=site_code, style=copy_style)
            if has_kw:
                for c in sorted(d.get("c250") or []):
                    cb = len(str(c).encode("utf-8"))
                    stats["b250_bytes"].append(cb)
                    if cb > b250_max:
                        issues.append({"level": "BLOCKER", "sku": sku, "field": "250词",
                                       "rule": f"<={b250_max}字节", "detail": f"实际 {cb} 字节"})
                    elif cb < b250_lo:
                        issues.append({"level": "WARN", "sku": sku, "field": "250词",
                                       "rule": f"250词偏短(<{b250_lo}字节)",
                                       "detail": f"仅 {cb} 字节，建议补充高相关长尾词根至 {b250_lo}-{b250_max}B"})
                cov = calc_kw_coverage(d, site=site_code)
                if cov:
                    kw_cov_map[sku] = cov
                    stats["front_cov"].append(cov["front_cov"])
                    stats["title_cov"].append(cov["title_cov"])
                    stats["total_cov"].append(cov["total_cov"])

    if a.min_links and total_links < a.min_links:
        raise SystemExit(f"链接数 {total_links} < 期望 {a.min_links}")

    lvl = collections.Counter(x["level"] for x in issues)
    rule_cnt = collections.Counter((x["level"], x["field"], x["rule"]) for x in issues)
    by_field = collections.Counter(x["field"] for x in issues)

    title = f"{a.batch} " if a.batch else ""
    ver = str(CFG.get("_版本", "v2.17")).split()[0]
    md = [f"# {title}标题 / 亮点 / 五点达标核验报告（{spec['name_zh']} / {site_code}）\n",
          f"检查对象：`{a.dir}` 下 {len(files)} 张表；依据亚马逊官方 GYTR6SYGFA5E3EQC（标题）、"
          f"GYYX9DD4VB6XKQRC（Item highlights）、GX5L8BF8GLMML6CX（Bullet points）及 `config/口径.yaml` {ver}。\n",
          "## 一、总结论\n",
          f"- **BLOCKER（官方硬性违规）：{lvl['BLOCKER']}**\n- **WARN（我方口径/建议优化）：{lvl['WARN']}**\n"
          f"- **INFO（提示）：{lvl['INFO']}**\n",
          f"\n按字段分布：{dict(by_field)}\n",
          "\n## 二、量化指标\n",
          "| 字段 | 条数 | 长度范围 | 均值 | 达标情况 |\n|---|---|---|---|---|\n"]
    tl, hls, bl = stats["title_len"], stats["hl_len"], stats["b_len"]
    md.append(f"| {title_col_lbl} | {len(tl)} | {min(tl)}–{max(tl)} | {sum(tl)/len(tl):.1f} | "
              f"官方≤{t_max}：{sum(1 for x in tl if x<=t_max)}/{len(tl)}；口径{t_lo}–{t_max}：{sum(1 for x in tl if t_lo<=x<=t_max)}/{len(tl)} |\n")
    if hls:
        md.append(f"| {hl_col_lbl} | {len(hls)} | {min(hls)}–{max(hls)} | {sum(hls)/len(hls):.1f} | "
                  f"官方≤{hl_max}：{sum(1 for x in hls if x<=hl_max)}/{len(hls)}；逗号短语数 {min(stats['hl_parts'])}–{max(stats['hl_parts'])} 个 |\n")
    else:
        md.append(f"| {hl_col_lbl} | 0 | — | — | 该站点未启用亮点 |\n")
    md.append(f"| 五点1–5 | {len(bl)} | {min(bl)}–{max(bl)} | {sum(bl)/len(bl):.1f} | "
              f"官方≤{b_hi}：{sum(1 for x in bl if x<=b_hi)}/{len(bl)}；口径≥{b_lo}：{sum(1 for x in bl if x>=b_lo)}/{len(bl)} |\n")
    if stats["b250_bytes"]:
        b250l = stats["b250_bytes"]
        md.append(f"| 250词 (UTF-8字节) | {len(b250l)} | {min(b250l)}–{max(b250l)} | {sum(b250l)/len(b250l):.1f} | "
                  f"≤{b250_max}B：{sum(1 for x in b250l if x<=b250_max)}/{len(b250l)}；"
                  f"{b250_lo}–{b250_max}B：{sum(1 for x in b250l if b250_lo<=x<=b250_max)}/{len(b250l)} |\n")
    md.append("\n## 三、逐规则命中\n| 等级 | 字段 | 规则 | 命中数 |\n|---|---|---|---|\n")
    for (lv, field, rule), n in sorted(rule_cnt.items(), key=lambda x: ({"BLOCKER": 0, "WARN": 1, "INFO": 2}[x[0][0]], -x[1])):
        md.append(f"| {lv} | {field} | {rule} | {n} |\n")
    if issues:
        md.append("\n## 四、明细（前 80 条）\n")
        for x in issues[:80]:
            md.append(f'- [{x["level"]}] `{x["sku"]}` {x["field"]} / {x["rule"]}：{x["detail"][:140]}\n')
    else:
        md.append("\n## 四、明细\n\n无命中项。\n")
    if kw_cov_map:
        fc = stats["front_cov"]
        tc = stats["title_cov"]
        ac = stats["total_cov"]
        md.append("\n## 五、关键词核心词覆盖率\n\n")
        md.append(f"覆盖统计链接数：{len(kw_cov_map)}/{total_links} ｜ "
                  f"标题均值：{sum(tc)/len(tc)*100:.1f}% ｜ "
                  f"前台（标题+亮点+五点）均值：{sum(fc)/len(fc)*100:.1f}% ｜ "
                  f"全链（含250词）均值：{sum(ac)/len(ac)*100:.1f}%\n\n")
        md.append("| SKU | 核心词根数 | 标题 | 亮点 | 五点 | 前台合计 | 含250词 | 前台未覆盖高频词 |\n"
                  "|---|---|---|---|---|---|---|---|\n")
        for sku in sorted(kw_cov_map):
            c = kw_cov_map[sku]
            miss = ", ".join(c["missing_top"]) if c["missing_top"] else "—"
            md.append(f"| {sku} | {c['core_roots']} | {c['title_cov']*100:.1f}% | "
                      f"{c['hl_cov']*100:.1f}% | {c['bullets_cov']*100:.1f}% | "
                      f"{c['front_cov']*100:.1f}% | {c['total_cov']*100:.1f}% | {miss} |\n")
    qres = score_listing_batch(all_links, kw_cov_map=kw_cov_map, site=site_code)
    md.append("\n## 六、高转化文案质量评分与优化建议（0–100 分）\n\n")
    md.append(f"整批均分：**{qres['batch_avg']}/100** ｜ 等级分布：{qres['grades']} ｜ "
              f"完全重复标题组：{len(qres['exact_dup_titles'])} ｜ 高相似标题对(≥0.70)：{len(qres['near_dup_pairs'])} ｜ "
              f"属性矛盾：{len(qres['contradictions'])} ｜ 多色串色：{len(qres['color_leaks'])} ｜ "
              f"负向劝退：{len(qres['negative_framings'])}\n\n")
    if qres["exact_dup_titles"]:
        md.append("### 完全重复标题（同店内耗，优先打散）\n")
        for tt, skus in qres["exact_dup_titles"].items():
            md.append(f"- `{', '.join(skus)}`：{tt}\n")
        md.append("\n")
    if qres["contradictions"]:
        md.append("### 属性自相矛盾\n")
        for sku, cs in sorted(qres["contradictions"].items()):
            md.append(f"- `{sku}`：{', '.join(f'{c[0]}({c[1]} vs {c[2]})' for c in cs)}\n")
        md.append("\n")
    if qres["color_leaks"]:
        md.append("### 多色父体串色泄露\n")
        for sku, ls in sorted(qres["color_leaks"].items()):
            md.append(f"- `{sku}`：{ls}\n")
        md.append("\n")
    if qres["negative_framings"]:
        md.append("### 负向劝退表述\n")
        for sku, ns in sorted(qres["negative_framings"].items()):
            md.append(f"- `{sku}`：{ns}\n")
        md.append("\n")
    if qres["repeated_headers"]:
        md.append(f"### 跨款高频雷同小标题（>25%）：{qres['repeated_headers']}\n\n")
    low_skus = sorted(qres["per_sku"].items(), key=lambda kv: kv[1]["total"])[:20]
    md.append("### 评分最低前 20 款明细与修改建议\n")
    md.append("| SKU | 总分 | 等级 | 标题-亮点重叠 | AI腔次数 | 优化建议 |\n|---|---:|---|---:|---:|---|\n")
    for sku, info in low_skus:
        sug = "；".join(info["suggestions"][:3]) if info["suggestions"] else "—"
        md.append(f"| {sku} | {info['total']} | {info['grade']} | {info['tl_hl_overlap']*100:.0f}% | {info['ai_cliches']} | {sug} |\n")
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as fh:
        fh.write("".join(md))
    if a.json_out:
        os.makedirs(os.path.dirname(os.path.abspath(a.json_out)), exist_ok=True)
        with open(a.json_out, "w", encoding="utf-8") as fh:
            json.dump({
                "issues": issues,
                "stats": {k: (min(v), max(v), sum(v)/len(v)) for k, v in stats.items() if v},
                "kw_coverage": kw_cov_map,
                "quality_score": qres,
            }, fh, ensure_ascii=False, indent=1)
    cov_msg = (f" | front_cov_avg {sum(stats['front_cov'])/len(stats['front_cov'])*100:.1f}%"
               if kw_cov_map else "")
    print(f"tables {len(files)} | levels {dict(lvl)} | by_field {dict(by_field)}{cov_msg} | quality_avg {qres['batch_avg']}/100")
    print("report:", a.out)


if __name__ == "__main__":
    main()
