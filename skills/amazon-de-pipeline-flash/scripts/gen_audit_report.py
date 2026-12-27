# -*- coding: utf-8 -*-
"""由 _audit_result.json 生成官方合规体检报告（Markdown + HTML），动态结论无批次硬编码。

Usage:
  python gen_audit_report.py --result <工作/_audit_result.json> \
      --out-md <合规体检报告.md> --out-html <合规体检报告.html> [--batch 261223DE] [--notes <备注文件>]
"""
import os
import sys
import json
import argparse
import collections
import datetime

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
from lib.copy_rules import TITLE_MAX, HL_MAX, B250_MAX, get_site_copy_spec

LEVEL_ORDER = {"BLOCKER": 0, "WARN": 1, "INFO": 2}
LEVEL_LABEL = {"BLOCKER": "硬性违规", "WARN": "建议优化", "INFO": "提示"}
LEVEL_COLOR = {"BLOCKER": "#c0392b", "WARN": "#b9770e", "INFO": "#5d6d7e"}


def _build_refs(spec):
    t_max = spec["title_hi"]
    hl_en = spec["highlight_enabled"]
    hl_max = spec["hl_hi"]
    b_hi = spec["bullet_hi"]
    b250_max = spec["b250_max"]
    b5_hdr = spec["bullet5_header"]
    lang = spec["language"]
    hl_desc = (f"标题≤{t_max}字符时可额外填≤{hl_max}字符的商品亮点，以逗号分隔的短语撰写（非完整句子）；无人群词开头要求。"
               if hl_en else "该站点未启用独立 Item Highlights 亮点字段。")
    byte_note = "多字节字符（如日文汉字/假名占3字节、拉丁重音字母占2字节）按 UTF-8 字节计" if lang != "de" else "德语变音符号如 ä 占2字节"
    return [
        ("商品名称要求 GYTR6SYGFA5E3EQC", f"标题≤{t_max}字符（含空格）；禁促销语；禁特殊字符 ! $ ? _ {{ }} ^ ¬ ¦；"
         "同一词不超过2次（介词/冠词/连词除外）；禁全大写；用数字；只用标准字母数字。"),
        ("Item Highlights / 商品亮点 GYYX9DD4VB6XKQRC + 卖家大学", hl_desc),
        ("商品要点 Bullet points GX5L8BF8GLMML6CX",
         f"以大写字母开头（日文除外）；采用标题+冒号+描述的格式；句末不加标点；单条≤{b_hi}字符；不重复面料成分/护理说明/原产国；第5条 {b5_hdr} 正面交付。"),
        ("有效使用搜索词 G23501 / G10471（通用关键词字段）",
         f"≤{b250_max}字节（{byte_note}）；全部小写；用空格分隔；避免分号/冒号/破折号等标点；"
         "避免重复；避免冠词/介词等短词；单复数择一；禁品牌名/其他品牌/ASIN/时效词/主观词/冒犯词。"),
    ]


def esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读结果 JSON 或 口径.yaml）")
    ap.add_argument("--result", required=True)
    ap.add_argument("--out-md", required=True)
    ap.add_argument("--out-html", required=True)
    ap.add_argument("--batch", default="")
    ap.add_argument("--notes", default="", help="可选：批次专属说明文件（逐行并入「说明」节）")
    a = ap.parse_args()

    with open(a.result, encoding="utf-8") as fh:
        R = json.load(fh)
    spec = get_site_copy_spec(a.site or R.get("site"))
    site_name = spec["name_zh"]
    t_max = spec["title_hi"]
    hl_en = spec["highlight_enabled"]
    hl_max = spec["hl_hi"]
    b_hi = spec["bullet_hi"]
    b250_max = spec["b250_max"]
    b5_hdr = spec["bullet5_header"].rstrip(":：")
    refs = _build_refs(spec)

    issues, data = R["issues"], R["data"]
    kw_cov_summary = R.get("kw_coverage_summary") or {}
    batch = a.batch or R.get("batch") or ""
    by_sku = collections.defaultdict(list)
    for x in issues:
        by_sku[x["sku"]].append(x)
    cnt = collections.Counter(x["level"] for x in issues)
    rule_cnt = collections.Counter((x["level"], x["rule"]) for x in issues)
    n_links = len(data)
    tabs = collections.Counter(v["tab"] for v in data.values())
    n_cells = sum(len(v["c250"]) for v in data.values())
    n_kws = sum(len(v["kw"]) for v in data.values())
    L_t = [len(v["title"]) for v in data.values()] or [0]
    L_h = [len(v["hl"]) for v in data.values()] or [0]
    L_b = [len(b) for v in data.values() for b in v["b"]] or [0]
    n_bl = sum(len(v["b"]) for v in data.values())
    ok = cnt.get("BLOCKER", 0) == 0
    search_ok = not any(x["level"] == "BLOCKER" and x["field"] in ("关键词", "250词") for x in issues)
    conclusion = ("通过官方硬性合规检查，可以上架。搜索词如存在重复词/单复数并存属效率优化，不是合规问题。"
                  if ok else f"存在 {cnt['BLOCKER']} 条硬性违规，必须回改后重跑体检，不得交付上架。")

    notes_lines = []
    if a.notes and os.path.exists(a.notes):
        with open(a.notes, encoding="utf-8") as fh:
            notes_lines = [l.rstrip("\n") for l in fh if l.strip()]

    hl_md_line = (f"### 亮点（{n_links} 条）— 字符 {min(L_h)}–{max(L_h)}，≤{hl_max} 达标 {sum(1 for x in L_h if x<=hl_max)}/{n_links}；逗号短语非完整句\n"
                  if hl_en else f"### 亮点 — 该站点（{spec['code']}）未启用独立亮点字段\n")
    md = [f"# {batch} 亚马逊{site_name}官方合规体检报告\n" if batch else f"# 亚马逊{site_name}官方合规体检报告\n",
          f"检查对象：{len(tabs)} 张产品表、{n_links} 条链接、{sum(tabs.values())} 行数据（标题 / 亮点 / 五点1–5 与整串 / 关键词 / 250词）。\n",
          f"检查时间：{datetime.date.today().isoformat()}　｜　依据亚马逊 Seller Central 帮助页（见文末出处）与 `config/口径.yaml`。\n",
          "## 一、总结论\n",
          "| 等级 | 数量 | 含义 |\n|---|---|---|\n",
          f"| 🔴 硬性违规 BLOCKER | **{cnt.get('BLOCKER', 0)}** | 官方明文禁止、可能导致 ASIN 被压制或账户风险 |\n",
          f"| 🟡 建议优化 WARN | **{cnt.get('WARN', 0)}** | 官方 'avoid' 最佳实践（搜索词重复词 {rule_cnt[('WARN', '避免重复词')]}、单复数并存 {rule_cnt[('WARN', '单复数/变体择一')]}），不影响过审 |\n",
          f"| ⚪ 提示 INFO | **{cnt.get('INFO', 0)}** | 搜索词与标题重复等提示，非违规 |\n",
          f"\n**结论：{conclusion}**\n",
          "## 二、逐字段核对\n",
          f"### 标题（{n_links} 条）— 字符 {min(L_t)}–{max(L_t)}，≤{t_max} 达标 {sum(1 for x in L_t if x<=t_max)}/{n_links}\n",
          hl_md_line,
          f"### 五点（{n_links}×5={n_bl} 条）— 单条 {min(L_b)}–{max(L_b)} 字符；≤{b_hi} 达标 {sum(1 for x in L_b if x<=b_hi)}/{n_bl}；不重复专用字段；第 5 条 {b5_hdr} 正面交付\n",
          f"### 搜索词（关键词列 {n_kws} 个唯一词条 + 250词列 {n_cells} 个唯一格）— ≤{b250_max} 字节，硬性项 {'通过' if search_ok else '未通过'}\n",
          (f"### 关键词核心词覆盖率 — 标题均值 {kw_cov_summary.get('title_cov_avg', 0)*100:.1f}% ｜ "
           f"前台（标题+亮点+五点）均值 {kw_cov_summary.get('front_cov_avg', 0)*100:.1f}% ｜ "
           f"全链（含250词）均值 {kw_cov_summary.get('total_cov_avg', 0)*100:.1f}%\n"
           if kw_cov_summary else ""),
          "## 三、按链接定位的问题明细\n",
          "> 只列 WARN 及以上；INFO 仅计数量。\n",
          "| SKU | 类别 | 等级 | 问题 | 明细 |\n|---|---|---|---|---|\n"]
    for s in sorted(by_sku):
        xs = by_sku[s]
        warns = [x for x in xs if x["level"] in ("BLOCKER", "WARN")]
        ninfo = sum(1 for x in xs if x["level"] == "INFO")
        if not warns:
            md.append(f"| {s} | {data[s]['cls']} | 🟢 仅提示 | 无违规 | 提示 {ninfo} 处 |\n")
        else:
            agg = collections.Counter(x["rule"] for x in warns)
            for rule, n in agg.items():
                lv = max((x["level"] for x in warns if x["rule"] == rule), key=lambda z: LEVEL_ORDER[z])
                detail = next(x["detail"] for x in warns if x["rule"] == rule)
                md.append(f"| {s} | {data[s]['cls']} | {LEVEL_LABEL[lv]} | {esc(rule)} ×{n} | {esc(str(detail)[:80])} |\n")
    md.append("\n## 四、修复建议（按优先级）\n")
    md.append("1. **硬性违规优先修复**：BLOCKER 逐条改到 0 后重跑体检。\n" if not ok
              else "1. **硬性项已通过**：WARN/INFO 均属官方最佳实践或效率优化，不影响过审与账户安全。\n")
    md.append("2. **去重（推荐）**：每个 250 词格内同一整词只留一次，腾出字节补未覆盖长尾词；需重跑 `pack_250_cells.py` 并重填关键词/250词两列。\n")
    md.append("3. **单复数择一**：同一词根的单复数只留一种。\n")
    md.append("4. **补标题未含词**：把与标题重复的搜索词位让给标题里没有的同义词/长尾词，提升索引覆盖。\n")
    md.append("\n## 五、官方出处（本次查证）\n")
    for name, desc in refs:
        md.append(f"- **{name}**：{desc}\n")
    md.append("\n## 六、说明\n")
    md.append("- 本报告只检查文案与搜索词列；ERP 原始数据列（尺码表、材质字段等）不在本次范围。\n")
    for line in notes_lines:
        md.append(f"- {line}\n")
    for p in (a.out_md,):
        os.makedirs(os.path.dirname(os.path.abspath(p)), exist_ok=True)
        with open(p, "w", encoding="utf-8") as fh:
            fh.write("".join(md))

    rows = []
    for s in sorted(by_sku):
        xs = by_sku[s]
        warns = [x for x in xs if x["level"] in ("BLOCKER", "WARN")]
        ninfo = sum(1 for x in xs if x["level"] == "INFO")
        if not warns:
            rows.append(f"<tr><td>{esc(s)}</td><td>{esc(data[s]['cls'])}</td><td style='color:#1e8449'>仅提示</td><td>无违规</td><td>提示 {ninfo} 处</td></tr>")
        else:
            agg = collections.Counter(x["rule"] for x in warns)
            for rule, n in agg.items():
                lv = max((x["level"] for x in warns if x["rule"] == rule), key=lambda z: LEVEL_ORDER[z])
                detail = next(x["detail"] for x in warns if x["rule"] == rule)
                rows.append(f"<tr><td>{esc(s)}</td><td>{esc(data[s]['cls'])}</td><td style='color:{LEVEL_COLOR[lv]}'>{LEVEL_LABEL[lv]}</td>"
                            f"<td>{esc(rule)} ×{n}</td><td>{esc(str(detail)[:80])}</td></tr>")
    refhtml = "".join(f"<li><b>{esc(n)}</b>：{esc(desc)}</li>" for n, desc in refs)
    noteshtml = "".join(f"<li>{esc(x)}</li>" for x in notes_lines)
    cov_row_html = ""
    if kw_cov_summary:
        cov_row_html = (
            f"<tr><td>关键词覆盖率（{kw_cov_summary.get('links', 0)} 条）</td>"
            f"<td>词池核心词根在文案各字段的覆盖占比</td>"
            f"<td>标题 {kw_cov_summary.get('title_cov_avg', 0)*100:.1f}% / "
            f"前台 {kw_cov_summary.get('front_cov_avg', 0)*100:.1f}% / "
            f"全链含250词 {kw_cov_summary.get('total_cov_avg', 0)*100:.1f}%</td></tr>"
        )
    hl_row_html = (f"<tr><td>亮点 {n_links} 条</td><td>≤{hl_max}字符、逗号短语非完整句、无违禁词</td><td>{min(L_h)}–{max(L_h)} 字符，达标 {sum(1 for x in L_h if x<=hl_max)}/{n_links}</td></tr>"
                   if hl_en else f"<tr><td>亮点</td><td>该站点（{esc(spec['code'])}）未启用独立亮点字段</td><td>已跳过</td></tr>")
    html = f"""<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><title>官方合规体检报告 {esc(batch)}</title>
<style>
body{{font-family:-apple-system,'Segoe UI',Arial,sans-serif;max-width:1000px;margin:32px auto;padding:0 20px;color:#222;line-height:1.65}}
h1{{font-size:24px}} h2{{font-size:18px;margin-top:32px;border-bottom:2px solid #eee;padding-bottom:6px}}
table{{border-collapse:collapse;width:100%;font-size:13px;margin:12px 0}} th,td{{border:1px solid #ddd;padding:6px 9px;text-align:left;vertical-align:top}} th{{background:#f6f6f6}}
.hero{{background:#{'eafaf1' if ok else 'fdedec'};border-left:5px solid #{'1e8449' if ok else 'c0392b'};padding:14px 18px;border-radius:6px}}
.tag{{display:inline-block;padding:2px 9px;border-radius:10px;font-size:12px;margin-right:6px}}
.t0{{background:#eafaf1;color:#1e8449}} .t1{{background:#fef5e7;color:#b9770e}} .t2{{background:#f2f4f7;color:#5d6d7e}}
code{{background:#f4f4f4;padding:1px 5px;border-radius:3px;font-size:12px}}
</style></head><body>
<h1>亚马逊{esc(site_name)}官方合规体检报告（{esc(batch)}）</h1>
<p>检查对象：{len(tabs)} 张表 × {n_links} 条链接、{sum(tabs.values())} 行。检查时间 {datetime.date.today().isoformat()}。</p>
<div class="hero"><b>结论：{conclusion}</b><br>
<span class="tag t0">硬性违规 {cnt.get('BLOCKER', 0)}</span><span class="tag t1">建议优化 {cnt.get('WARN', 0)}</span><span class="tag t2">提示 {cnt.get('INFO', 0)}</span></div>
<h2>一、逐字段核对</h2>
<table><tr><th>字段</th><th>官方硬性规则</th><th>结果</th></tr>
<tr><td>标题 {n_links} 条</td><td>≤{t_max}字符、禁特殊符号、同词≤2次、禁促销/主观/品牌/时效词、非全大写</td><td>{min(L_t)}–{max(L_t)} 字符，达标 {sum(1 for x in L_t if x<=t_max)}/{n_links}</td></tr>
{hl_row_html}
<tr><td>五点 {n_bl} 条</td><td>大写开头（日文除外）、Header+冒号、句末无标点、单条≤{b_hi}、不重复专用字段</td><td>{min(L_b)}–{max(L_b)} 字符，达标 {sum(1 for x in L_b if x<=b_hi)}/{n_bl}</td></tr>
<tr><td>搜索词（{n_cells} 个 250 词格）</td><td>≤{b250_max}字节、全小写、空格分隔、禁标点、禁品牌/ASIN/时效/主观词</td><td>硬性项 {'通过' if search_ok else '未通过'}；重复词 {rule_cnt[('WARN', '避免重复词')]}、单复数并存 {rule_cnt[('WARN', '单复数/变体择一')]}</td></tr>{cov_row_html}</table>
<h2>二、按链接定位的问题明细</h2>
<table><tr><th>SKU</th><th>类别</th><th>等级</th><th>问题</th><th>明细</th></tr>{''.join(rows)}</table>
<h2>三、修复建议（按优先级）</h2>
<ol><li>{'硬性项已通过；WARN/INFO 属最佳实践或效率优化，不影响过审。' if ok else 'BLOCKER 逐条改到 0 后重跑体检。'}</li>
<li><b>去重（推荐）</b>：每个 250 词格内同一整词只留一次，腾出字节补未覆盖长尾词。</li>
<li><b>单复数择一</b>：同一词根的单复数只留一种。</li>
<li><b>补标题未含词</b>：把与标题重复的词位让给标题里没有的同义词/长尾词。</li></ol>
<h2>四、官方出处（本次查证）</h2><ul>{refhtml}</ul>
<h2>五、说明</h2><ul><li>本报告只检查文案与搜索词列；ERP 原始数据列不在范围。</li>{noteshtml}</ul>
</body></html>"""
    os.makedirs(os.path.dirname(os.path.abspath(a.out_html)), exist_ok=True)
    with open(a.out_html, "w", encoding="utf-8") as fh:
        fh.write(html)
    print("report written; issues", len(issues), dict(cnt), "links", n_links)


if __name__ == "__main__":
    main()
