# -*- coding: utf-8 -*-
"""合并卖家精灵 ReverseASIN 导出表、去重并生成 250 词候选。

用法：
  python merge_reverse.py --files a.xlsx b.xlsx --label 衬衫 --out-dir 输出目录
  python merge_reverse.py --dir 反查表 --label 衬衫 --glob "ReverseASIN-DE-B0D9*.xlsx"

去重口径：按「流量词」归一化（小写、去多余空格、去标点首尾）去重，
同一关键词保留「流量占比」最高的一行（同占比或无占比时再比「月搜索量」最大），并记录来源 ASIN。
预算口径：默认按 UTF-8 字节累加（含词间空格字节）<= 250（亚马逊 DE 后台 search terms 上限），
          --mode count 时按 250 条计。
"""
import argparse
import collections
import csv
import glob
import os
import re
import sys

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    import openpyxl
except ImportError:
    sys.exit("缺少 openpyxl：python -m pip install openpyxl")

KW_ALIASES = ("流量词", "关键词", "Keyword", "Search Term")
VOL_ALIASES = ("月搜索量", "搜索量", "Search Volume")
BUY = "购买量"
DENS = "标题密度"
COMP = "商品数"
SHARE = "流量占比"


def norm(s):
    s = str(s or "").strip().lower()
    s = re.sub(r"[\s]+", " ", s)
    return s.strip(" ,.;:!?")


def _to_int(v):
    if v is None or v == "":
        return 0
    if isinstance(v, (int, float)):
        return int(round(v))
    s = str(v).strip().replace(" ", "")
    if not s or s in ("-", "--", "N/A", "n/a"):
        return 0
    if re.fullmatch(r"\d{1,3}(,\d{3})+(\.\d+)?", s):
        s = s.replace(",", "")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return int(round(float(s)))
    except ValueError:
        return 0


def _to_float_pct(v):
    """解析流量占比为百分数值（兼容 '12.3%'、'1,5%'、0.123、1.0→1.0、空值→-1.0）。"""
    if v is None or v == "":
        return -1.0
    if isinstance(v, (int, float)):
        val = float(v)
        return val * 100.0 if 0.0 < val < 1.0 else val
    s = str(v).strip().replace(" ", "")
    if not s or s in ("-", "--", "N/A", "n/a"):
        return -1.0
    has_pct = s.endswith("%")
    s = s.rstrip("%").replace(",", ".")
    try:
        val = float(s)
        return val if has_pct else (val * 100.0 if 0.0 < val < 1.0 else val)
    except ValueError:
        return -1.0


def read_sheet(path):
    asin = re.search(r"(B0[A-Z0-9]{8})", os.path.basename(path))
    asin = asin.group(1) if asin else os.path.basename(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        header = None
        kw_col = None
        vol_col = None
        rows = []
        for r in ws.iter_rows(values_only=True):
            if header is None:
                cand = [str(c).strip() if c is not None else "" for c in r]
                kw_col = next((c for c in cand if c in KW_ALIASES), None)
                if kw_col:
                    header = cand
                    vol_col = next((c for c in cand if c in VOL_ALIASES), None)
                continue
            if not r:
                continue
            d = dict(zip(header, r))
            kw_val = str(d.get(kw_col) or "").strip()
            if not kw_val:
                continue
            rows.append({
                "关键词": kw_val,
                "月搜索量": _to_int(d.get(vol_col) if vol_col else 0),
                "购买量": d.get(BUY) if d.get(BUY) is not None else "",
                "标题密度": d.get(DENS) if d.get(DENS) is not None else "",
                "商品数": d.get(COMP) if d.get(COMP) is not None else "",
                "流量占比": d.get(SHARE) if d.get(SHARE) is not None else "",
                "来源ASIN": asin,
            })
        return rows
    finally:
        wb.close()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--files", nargs="*", default=[])
    ap.add_argument("--dir")
    ap.add_argument("--glob", default="ReverseASIN*.xlsx")
    ap.add_argument("--label", required=True)
    ap.add_argument("--out-dir", default=".")
    ap.add_argument("--limit", type=int, default=249)
    ap.add_argument("--mode", choices=["bytes", "count"], default="bytes")
    ap.add_argument("--window", default="30天", help="反查时间窗标签，写进词表『反查窗口』列（默认 30天，季节款必须显式确认）")
    ap.add_argument("--min-vol", type=int, default=0,
                    help="月搜索量门槛（默认 0=关）：仅把低量词从『候选表』挪出，『合并词表』仍保留全量；不得用阈值替代补词")
    a = ap.parse_args()

    files = list(a.files)
    if a.dir:
        if not os.path.isdir(a.dir):
            sys.exit(f"目录不存在：{a.dir}")
        files += glob.glob(os.path.join(a.dir, a.glob))
    files = sorted({os.path.abspath(f) for f in files if not os.path.basename(f).startswith("~$")})
    if not files:
        sys.exit("没有找到反查表")

    best = {}
    hit_map = collections.defaultdict(set)
    for f in files:
        for row in read_sheet(f):
            k = norm(row["关键词"])
            if not k:
                continue
            hit_map[k].add(row["来源ASIN"])
            cur_key = (_to_float_pct(row["流量占比"]), row["月搜索量"])
            if k not in best or cur_key > (_to_float_pct(best[k]["流量占比"]), best[k]["月搜索量"]):
                best[k] = row

    merged = sorted(best.values(), key=lambda x: (-x["月搜索量"], -len(hit_map[norm(x["关键词"])])))
    if not merged:
        sys.exit("合并结果为空：请检查表头是否含 流量词 / 关键词 / Keyword")
    # 竞争密度（v2.22）：命中竞品数 = 有多少个反查 ASIN 覆盖该词；≥2 硬仗词，=1 空位词
    for row in merged:
        n_hit = len(hit_map[norm(row["关键词"])])
        row["命中竞品数"] = n_hit
        row["竞争密度"] = "硬仗词" if n_hit >= 2 else "空位词"
        row["反查窗口"] = a.window
    os.makedirs(a.out_dir, exist_ok=True)

    fieldnames = list(merged[0].keys())
    merged_path = os.path.join(a.out_dir, f"{a.label}_合并词表.csv")
    with open(merged_path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(merged)

    picked, used, dropped = [], 0, 0
    for row in merged:
        if a.min_vol > 0 and row["月搜索量"] < a.min_vol:
            dropped += 1
            continue
        kw = row["关键词"]
        # bytes 模式下计入词间空格字节（+1）
        cost = (len(kw.encode("utf-8")) + (1 if picked else 0)) if a.mode == "bytes" else 1
        if used + cost > a.limit:
            continue
        picked.append(row)
        used += cost

    top_path = os.path.join(a.out_dir, f"{a.label}_250词.csv")
    with open(top_path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(picked)

    print(f"输入 {len(files)} 张表 -> 去重后 {len(merged)} 词（反查窗口 {a.window}）")
    hard = sum(1 for r in merged if r["竞争密度"] == "硬仗词")
    print(f"竞争密度：硬仗词 {hard} 条 / 空位词 {len(merged) - hard} 条")
    if dropped:
        print(f"月搜索量 < {a.min_vol} 已从候选表挪出 {dropped} 条（合并表仍保留全量）")
    print(f"合并表：{merged_path}")
    print(f"候选表：{top_path}（{len(picked)} 条 / {used} {a.mode}）")


if __name__ == "__main__":
    main()
