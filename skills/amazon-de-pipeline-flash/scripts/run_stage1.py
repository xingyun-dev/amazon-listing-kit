#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""第 0→3 步一站式编排入口（run_stage1.py）。

串联:
  Prep  : 识别 .xls 实为 .xlsx（PK 魔数），按字节复制至 <out-dir>/_in/*.xlsx（原输入目录严格只读）
  Step 0: erp-product-table-patch-log/scripts/audit_table.py（DE 运营前置风控体检）
  Step 1: amazon-variation-link-merging/scripts/merge_variation_links.py
          - --mode suggest (默认): 只读输出 Tier1/Tier2 合并建议 JSON，不改父SKU
          - --mode apply          : 按规则及 --extra-map 确认方案写出 01_合并/*_01_合并.xlsx
  Step 2: amazon-variation-color-numbering/scripts/color_variation_number.py（自动识别颜色列）
          - suggest 模式仅做 --dry-run 预览
          - apply   模式写出 02_编号/*_02_编号.xlsx
  Step 3: erp-columns-builder/scripts/build_erp_columns.py --drop-empty-sku-col
          - apply   模式写出 03_加列/*_03_列.xlsx（含锚点与样式零差异自检）

产出汇总报告: <out-dir>/<batch>_阶段1汇总报告.md

用法:
  # 预演（不写任何文件）
  python run_stage1.py --in-dir <待上架目录> --batch 261224DE --prefix SHOP261224 --dry-run
  # 推荐：先跑 suggest 模式出体检 + 合并建议报告（供人工确认后再 apply）
  python run_stage1.py --in-dir <待上架目录> --out-dir <工作目录> --batch 261224DE --mode suggest
  # 确认后跑 apply 模式一路产出到 03_加列
  python run_stage1.py --in-dir <待上架目录> --out-dir <工作目录> --batch 261224DE --prefix SHOP261224 --mode apply
"""
import argparse
from concurrent.futures import ThreadPoolExecutor
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

ZIP_MAGIC = b"PK\x03\x04"
OLE_MAGIC = b"\xd0\xcf\x11\xe0"
TABLE_EXTS = (".xls", ".xlsx")

SCRIPT_DIR = Path(__file__).resolve().parent
FLASH_DIR = SCRIPT_DIR.parent
SKILLS_ROOT = FLASH_DIR.parent
CFG_PATH = FLASH_DIR / "config" / "口径.yaml"
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))
try:
    from lib.site_profile import get_site_code, load_site_profile, _strip_json_comments
except Exception:
    get_site_code = None
    load_site_profile = None
    _strip_json_comments = None

AUDIT_SCRIPT = SKILLS_ROOT / "erp-product-table-patch-log" / "scripts" / "audit_table.py"
MERGE_SCRIPT = SKILLS_ROOT / "amazon-variation-link-merging" / "scripts" / "merge_variation_links.py"
NUMBER_SCRIPT = SKILLS_ROOT / "amazon-variation-color-numbering" / "scripts" / "color_variation_number.py"
BUILD_COL_SCRIPT = SKILLS_ROOT / "erp-columns-builder" / "scripts" / "build_erp_columns.py"


def load_pricing_defaults():
    defaults = {"ratio": 0.25, "multiplier": 0.19, "tail": 0.98, "freight": 0.0}
    if not CFG_PATH.is_file():
        return defaults
    try:
        with open(CFG_PATH, "r", encoding="utf-8-sig") as fh:
            raw = fh.read()
        try:
            cfg = json.loads(raw)
        except json.JSONDecodeError:
            cleaned = (
                _strip_json_comments(raw)
                if _strip_json_comments is not None
                else "\n".join(ln for ln in raw.splitlines() if not ln.lstrip().startswith("#"))
            )
            cfg = json.loads(cleaned)
        p = cfg.get("定价", {})
        if "比例" in p:
            defaults["ratio"] = float(p["比例"])
        if "倍率" in p:
            defaults["multiplier"] = float(p["倍率"])
        if "尾数" in p:
            defaults["tail"] = float(p["尾数"])
        if "运费" in p:
            defaults["freight"] = float(p["运费"])
    except Exception as exc:
        print(f"[警告] 解析 {CFG_PATH} 定价默认值失败（{exc}），将回退默认参数 {defaults}", file=sys.stderr)
    return defaults


def detect_kind(path: Path) -> str:
    with open(path, "rb") as fh:
        sig = fh.read(8)
    if sig.startswith(ZIP_MAGIC):
        return "xlsx_zip"
    if sig.startswith(OLE_MAGIC):
        return "ole_xls"
    return "unknown"


def run_py(cmd_args):
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONWARNINGS"] = "ignore"
    cmd = [sys.executable] + [str(x) for x in cmd_args]
    t0 = time.time()
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )
    return proc.returncode, proc.stdout, proc.stderr, round(time.time() - t0, 2)


def infer_batch(in_dir: Path, site_code: str = "DE") -> str:
    name = in_dir.name
    if name in ("待上架", "_in") and in_dir.parent.name:
        return in_dir.parent.name
    return name or dt.date.today().strftime(f"%y%m%d{site_code}")


def infer_out_dir(in_dir: Path) -> Path:
    if in_dir.name == "待上架":
        return in_dir.parent / "工作"
    return in_dir / "_stage1_out"


def load_extra_map(path_str):
    if not path_str:
        return {}
    with open(path_str, "r", encoding="utf-8-sig") as fh:
        data = json.load(fh)
    if not isinstance(data, dict):
        raise ValueError("--extra-map 必须是 JSON 对象：{表名或stem: [\"ROOT:SUB1,SUB2\", ...]}")
    return data


def lookup_extra(extra_map, src_path: Path):
    for key in (src_path.name, src_path.stem):
        if key in extra_map:
            val = extra_map[key]
            return val if isinstance(val, list) else [str(val)]
    return []


def fmt_risk_num(val):
    if val is None or val == -1:
        return "—"
    return f"{val}" if val == 0 else f"**{val}**"


def parse_number_summary(stdout: str):
    m = re.search(r"大链接数:\s*(\d+)\s*/\s*颜色块数:\s*(\d+)\s*/\s*需改写单元格:\s*(\d+)", stdout)
    col_m = re.search(r"列定位:\s*(.+)", stdout)
    img_m = re.search(r"\[images\]\s*(.+)", stdout)
    return {
        "families": int(m.group(1)) if m else None,
        "blocks": int(m.group(2)) if m else None,
        "changed": int(m.group(3)) if m else None,
        "col_info": col_m.group(1).strip() if col_m else "",
        "img_info": img_m.group(1).strip() if img_m else "",
    }


def parse_build_summary(stdout: str):
    col_m = re.search(r"列数\s*(\d+\s*→\s*\d+)", stdout)
    anc_m = re.search(r"图片\s*(\d+)\s*张，锚点校验\([^)]+\):\s*([^\s；]+)", stdout)
    diff_m = re.search(r"内容差异\(应0\)\s*(\d+)；样式差异\(应0\)\s*(\d+)；列宽异常\s*(\d+)", stdout)
    drop_m = re.search(r"已删空列:\s*(.+)", stdout)
    calc_m = re.search(r"计算行数\s*(\d+)；缺\s*[A-Z]{2}\s*价\s*(\d+)；运费未匹配\s*(\d+)", stdout)
    return {
        "cols": col_m.group(1) if col_m else "",
        "images": int(anc_m.group(1)) if anc_m else None,
        "anchor_status": anc_m.group(2) if anc_m else "",
        "val_diff": int(diff_m.group(1)) if diff_m else None,
        "style_diff": int(diff_m.group(2)) if diff_m else None,
        "width_bad": int(diff_m.group(3)) if diff_m else None,
        "dropped_col": drop_m.group(1).strip() if drop_m else "",
        "calc_rows": int(calc_m.group(1)) if calc_m else None,
        "missing_de": int(calc_m.group(2)) if calc_m else None,
        "unmatched_freight": int(calc_m.group(3)) if calc_m else None,
    }


def build_markdown_report(args, batch, out_dir, results, total_sec, site_code="DE"):
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines = [
        f"# {batch} 阶段 1（0→3 步）汇总报告",
        "",
        f"- **生成时间**: {now}",
        f"- **目标站点**: `{site_code}`",
        f"- **运行模式**: `{args.mode}`" + ("（`--dry-run` 预演，未写表）" if args.dry_run else ""),
        f"- **输入目录**: `{args.in_dir}`（只读）",
        f"- **输出目录**: `{out_dir}`",
        f"- **定价参数**: ratio=`{args.ratio}`, multiplier=`{args.multiplier}`, tail=`{args.tail}`, freight=`{args.freight}`"
        + (f", freight_table=`{args.freight_table}`" if args.freight_table else ""),
        f"- **SKU 前缀**: `{args.prefix or '（未指定）'}`",
        f"- **总耗时**: {total_sec:.1f}s",
        "",
        f"## 一、分表总览与 {site_code} 运营前置风控",
        "",
        f"| 表名 | 格式 | 行数 | 父/子 | 浮动图 | 缺重 | 缺尺寸 | 缺{site_code}价 | 缺图链 | 重SKU | 缺色 | 缺码 | VAR_DUP | 状态 |",
        "|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|",
    ]
    for r in results:
        dr = r.get("audit", {}).get("de_risks", {}) if r.get("audit") else {}
        pc = r.get("audit", {}).get("parent_cases", []) if r.get("audit") else []
        n_par = len(pc)
        n_kid = sum(x.get("children", 0) for x in pc)
        fmt = ".xls→.xlsx" if r.get("disguised_xls") else r.get("kind", "?")
        img_n = r.get("audit", {}).get("image_anchors", {}).get("total", "—") if r.get("audit") else "—"
        rows_n = r.get("audit", {}).get("rows", "—") if r.get("audit") else "—"
        st = r.get("status", "UNKNOWN")
        lines.append(
            f"| {r['name']} | {fmt} | {rows_n} | {n_par}/{n_kid} | {img_n} | "
            f"{fmt_risk_num(dr.get('missing_weight_count'))} | "
            f"{fmt_risk_num(dr.get('missing_dims_count'))} | "
            f"{fmt_risk_num(dr.get('missing_de_price_count'))} | "
            f"{fmt_risk_num(dr.get('missing_image_links_count'))} | "
            f"{fmt_risk_num(dr.get('duplicate_sku_count'))} | "
            f"{fmt_risk_num(dr.get('missing_color_count'))} | "
            f"{fmt_risk_num(dr.get('missing_size_count'))} | "
            f"{fmt_risk_num(dr.get('variant_conflict_count'))} | {st} |"
        )

    lines += ["", "## 二、Step 1 变体合并候选（建议先看图确认再 apply）", ""]
    any_sug = False
    for r in results:
        sug = r.get("suggest")
        if not sug:
            continue
        any_sug = True
        t1 = sug.get("tier1", [])
        t2 = sug.get("tier2", [])
        ex = sug.get("suggested_extra", [])
        lines.append(f"### {r['stem']}（父体 {sug.get('parent_count', '?')} | Tier1 高置信 {len(t1)} 对 | Tier2 相似 {len(t2)} 对）")
        if t1:
            lines.append("- **Tier 1 高置信**：")
            for p in t1[:15]:
                flag = "材质一致" if p.get("mat_ok") else f"⚠️ {p.get('mat_note')}"
                lines.append(f"  - `{p['a']}` ↔ `{p['b']}` | {p.get('reason')} | {flag}")
            if len(t1) > 15:
                lines.append(f"  - ... 共 {len(t1)} 对，详见对应 `*_suggest.json`")
        if t2:
            lines.append(f"- **Tier 2 相似候选**（前 10 对，共 {len(t2)} 对，需看图确认）：")
            for p in t2[:10]:
                flag = "材质一致" if p.get("mat_ok") else f"⚠️ {p.get('mat_note')}"
                lines.append(f"  - `{p['a']}` ↔ `{p['b']}` | en={p.get('en_sim')} zh={p.get('zh_sim')} | {flag}")
        if ex:
            lines.append("- **Tier 1 材质一致参考 `--extra`**：`" + " ".join(f'--extra "{h}"' for h in ex) + "`")
        if not t1 and not t2:
            lines.append("- 无合并候选。")
        lines.append("")
    if not any_sug:
        lines.append("（本次未生成 Step 1 建议数据）")
        lines.append("")

    lines += ["## 三、Step 2 颜色编号与 Step 3 建列结果", ""]
    lines.append(f"| 表名 | Step 2 颜色列定位 | 大链接/块/改写 | Step 2 图校验 | Step 3 列变化 | 锚点校验 | 差异(值/样式/宽) | {site_code} 缺价 | 状态 |")
    lines.append("|---|---|---|---|---|---|---|---:|---|")
    for r in results:
        s2 = r.get("step2") or {}
        s3 = r.get("step3") or {}
        blk_txt = f"{s2.get('families', '—')}/{s2.get('blocks', '—')}/{s2.get('changed', '—')}" if s2 else "—"
        diff_txt = f"{s3.get('val_diff', '—')}/{s3.get('style_diff', '—')}/{s3.get('width_bad', '—')}" if s3 else "—"
        lines.append(
            f"| {r['stem']} | {s2.get('col_info', '—')} | {blk_txt} | {s2.get('img_info', '—')} | "
            f"{s3.get('cols', '—')} | {s3.get('anchor_status', '—')} | {diff_txt} | "
            f"{s3.get('missing_de', '—') if s3 else '—'} | {r.get('status', '—')} |"
        )

    errs = [r for r in results if r.get("errors")]
    next_sec = "五" if errs else "四"
    if errs:
        lines += ["", "## 四、错误明细", ""]
        for r in errs:
            lines.append(f"- **{r['name']}**: " + "；".join(r["errors"]))

    lines += [
        "",
        f"## {next_sec}、下一步操作指引",
        "",
    ]
    if args.mode == "suggest":
        lines += [
            f"1. 复核上方 {site_code} 前置风控与 Step 1 `*_suggest.json` 候选对，按看图结果整理确认后的 `extra_map.json`。",
            "2. 确认无误后执行 `--mode apply --prefix <批次前缀>` 产出 `01_合并`、`02_编号`、`03_加列`。",
            f"3. 若表中存在缺重量/缺尺寸/缺 {site_code} 价/重 SKU/VAR_DUP，请先用 `patch_and_mark.py` + `build_change_log.py` 补齐并留痕。",
        ]
    else:
        lines += [
            "1. 检查 Step 3 全部表格状态为 `PASS` 且 `差异=0/0/0`、锚点校验=`通过`。",
            "2. 将 `03_加列/*_03_列.xlsx` 交由第 4 步（`batch_image_review.py` + 文案词池）继续。",
        ]
    return "\n".join(lines) + "\n"


def main():
    p_def = load_pricing_defaults()
    ap = argparse.ArgumentParser(description="亚马逊多站点上游 0→3 步一站式编排入口（默认 DE）")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml[\"站点\"]）")
    ap.add_argument("--in-dir", required=True, help="输入产品表目录（如 <批次>/待上架 或 <批次>/工作/_in）")
    ap.add_argument("--out-dir", default=None, help="工作输出目录（默认：<批次>/工作 或 <in-dir>/_stage1_out）")
    ap.add_argument("--batch", default=None, help="批次名（默认自动推断）")
    ap.add_argument("--prefix", default=None, help="自定义SKU 前缀（如 SHOP261224）；apply 模式必填（除非 --skip-step3）")
    ap.add_argument("--ratio", type=float, default=p_def["ratio"], help=f"成本占比（默认读口径 {p_def['ratio']}）")
    ap.add_argument("--multiplier", type=float, default=p_def["multiplier"], help=f"利润档位（默认读口径 {p_def['multiplier']}）")
    ap.add_argument("--tail", type=float, default=None, help=f"尾数（默认零小数币种取 0，其余读口径 {p_def['tail']}）")
    ap.add_argument("--freight", type=float, default=p_def["freight"], help=f"统一运费（默认读口径 {p_def['freight']}）")
    ap.add_argument("--freight-table", default=None, help="可选：按 SKU 运费表 (.xlsx)")
    ap.add_argument("--mode", choices=["suggest", "apply"], default="suggest", help="suggest=只读体检与合并建议（默认）；apply=一路执行至 03_加列")
    ap.add_argument("--extra-map", default=None, help="可选：确认后的合并方案 JSON（键=文件名或stem，值=[\"ROOT:SUB1,SUB2\"]）")
    ap.add_argument("--no-auto-merge", action="store_true", help="透传 --no-auto 给 merge_variation_links.py，禁用按中英文标题完全一致自动合并")
    ap.add_argument("--jobs", type=int, default=4, help="按表并行进程数（默认 4；传 1 串行）")
    ap.add_argument("--sim-threshold", type=float, default=0.45, help="Step 1 Tier2 相似度阈值")
    ap.add_argument("--sku-mode", choices=("strip", "keep"), default="strip",
                    help="透传给 Step 3 build_erp_columns.py：strip=去开头字母 / keep=保留语义原SKU(前缀-原SKU)")
    ap.add_argument("--no-drop-empty-sku-col", action="store_true", help="不在 Step 3 删除紧邻 父SKU 的空『自定义SKU』占位列")
    ap.add_argument("--skip-step3", action="store_true", help="跳过 Step 3 建列")
    ap.add_argument("--tables", default=None, help="可选：只处理文件名包含指定关键字的表（逗号分隔）")
    ap.add_argument("--report", default=None, help="可选：汇总 Markdown 报告路径")
    ap.add_argument("--dry-run", action="store_true", help="仅预演计划与输入检查，不写任何文件")
    args = ap.parse_args()

    in_dir = Path(args.in_dir).resolve()
    if not in_dir.is_dir():
        print(f"[错误] 输入目录不存在: {in_dir}", file=sys.stderr)
        return 2

    # 校验配套脚本齐全
    for sc in (AUDIT_SCRIPT, MERGE_SCRIPT, NUMBER_SCRIPT, BUILD_COL_SCRIPT):
        if not sc.is_file():
            print(f"[错误] 缺少配套脚本: {sc}", file=sys.stderr)
            return 2

    if args.mode == "apply" and not args.skip_step3 and not args.dry_run and not (args.prefix and args.prefix.strip()):
        print("[错误] apply 模式执行 Step 3 必须提供 --prefix（如 SHOP261224），或加 --skip-step3", file=sys.stderr)
        return 2

    site_code = (get_site_code(args.site, cfg_path=str(CFG_PATH)) if get_site_code else (str(args.site or "DE").strip().upper()))
    site_prof = load_site_profile(site_code, cfg_path=str(CFG_PATH)) if load_site_profile else {"code": site_code, "name_zh": site_code}
    if args.tail is None:
        _cur = str(site_prof.get("currency", "EUR")).upper()
        _dec = int(site_prof.get("currency_decimals", 0 if _cur == "JPY" else 2))
        if _dec == 0:
            args.tail = float(site_prof.get("default_tail", 0))
            print(f"[提示] 目标站点 {site_code}（{_cur}）为零小数币种，未显式传 --tail，已自动采用默认尾数 {args.tail:g}。")
        else:
            args.tail = p_def["tail"]
    batch = args.batch or infer_batch(in_dir, site_code)
    out_dir = Path(args.out_dir).resolve() if args.out_dir else infer_out_dir(in_dir).resolve()
    report_path = Path(args.report).resolve() if args.report else (out_dir / f"{batch}_阶段1汇总报告.md")

    filters = [x.strip() for x in args.tables.split(",") if x.strip()] if args.tables else []
    files = sorted(
        f for f in in_dir.iterdir()
        if f.is_file() and f.suffix.lower() in TABLE_EXTS and not f.name.startswith("~$")
        and (not filters or any(k in f.name for k in filters))
    )
    if not files:
        print(f"[错误] 目录中未找到产品表 (.xls/.xlsx): {in_dir}", file=sys.stderr)
        return 2

    # 检测重复 stem（如 prod.xls 与 prod.xlsx 共存会导致 _in/prod.xlsx 路径碰撞覆盖）
    by_stem = {}
    for f in files:
        by_stem.setdefault(f.stem.lower(), []).append(f.name)
    dup_stems = {s: names for s, names in by_stem.items() if len(names) > 1}
    if dup_stems:
        print("[错误] 检测到同名不同扩展名的产品表（输出路径会碰撞覆盖），请先重命名后再运行：", file=sys.stderr)
        for names in dup_stems.values():
            print(f"  - {', '.join(names)}", file=sys.stderr)
        return 2

    extra_map = load_extra_map(args.extra_map) if args.extra_map else {}

    t_start = time.time()
    print(f"=== run_stage1 | site={site_code}({site_prof.get('name_zh', site_code)}) | batch={batch} | mode={args.mode} | dry_run={args.dry_run} | 表数={len(files)} ===")
    print(f"输入: {in_dir}")
    print(f"输出: {out_dir}")
    print(f"定价: ratio={args.ratio} multiplier={args.multiplier} tail={args.tail} freight={args.freight} | prefix={args.prefix or '(未指定)'}")

    if args.dry_run:
        bad = 0
        for f in files:
            kind = detect_kind(f)
            disg = (f.suffix.lower() == ".xls" and kind == "xlsx_zip")
            tag = " (.xls实为.xlsx→将按字节复制)" if disg else (" (真OLE2 .xls⚠️)" if kind == "ole_xls" else "")
            if kind == "ole_xls":
                bad += 1
            print(f"\n[PLAN] {f.name}{tag}")
            print(f"  0. Prep  : copy -> {out_dir / '_in' / (f.stem + '.xlsx')}")
            print(f"  1. Step 0: audit_table.py --site {site_code} -> {out_dir / '00_体检' / (f.stem + '_audit.{json,md}')}")
            if args.mode == "suggest":
                print(f"  2. Step 1: merge_variation_links.py --suggest -> {out_dir / '01_合并' / (f.stem + '_suggest.json')}")
                print(f"  3. Step 2: color_variation_number.py --site {site_code} --dry-run (自动识别颜色列)")
                print(f"  4. Step 3: （suggest 模式跳过建列，确认后加 --mode apply）")
            else:
                ex = lookup_extra(extra_map, f)
                ex_txt = f" extra={len(ex)}组" if ex else ""
                print(f"  2. Step 1: merge_variation_links.py{ex_txt} -> {out_dir / '01_合并' / (f.stem + '_01_合并.xlsx')}")
                print(f"  3. Step 2: color_variation_number.py --site {site_code} -> {out_dir / '02_编号' / (f.stem + '_02_编号.xlsx')}")
                if not args.skip_step3:
                    drop_flag = "" if args.no_drop_empty_sku_col else " --drop-empty-sku-col"
                    print(f"  4. Step 3: build_erp_columns.py --site {site_code} --sku-mode {args.sku_mode}{drop_flag} --prefix {args.prefix or '<REQUIRED>'} -> {out_dir / '03_加列' / (f.stem + '_03_列.xlsx')}")
        print(f"\n[PLAN] 汇总报告 -> {report_path}")
        print(f"[dry-run] 预演完成（未写入任何文件），异常格式表: {bad}")
        return 1 if bad else 0

    dir_in = out_dir / "_in"
    dir_s0 = out_dir / "00_体检"
    dir_s1 = out_dir / "01_合并"
    dir_s2 = out_dir / "02_编号"
    dir_s3 = out_dir / "03_加列"
    for d in (dir_in, dir_s0, dir_s1):
        d.mkdir(parents=True, exist_ok=True)
    if args.mode == "apply":
        dir_s2.mkdir(parents=True, exist_ok=True)
        if not args.skip_step3:
            dir_s3.mkdir(parents=True, exist_ok=True)

    results = []
    any_fail = False

    def _process_one(f):
        stem = f.stem
        kind = detect_kind(f)
        disg = (f.suffix.lower() == ".xls" and kind == "xlsx_zip")
        rec = {
            "name": f.name,
            "stem": stem,
            "kind": kind,
            "disguised_xls": disg,
            "audit": None,
            "suggest": None,
            "step2": None,
            "step3": None,
            "errors": [],
            "status": "PASS",
        }
        logs = [f"\n--- [{f.name}] ---"]
        if kind == "ole_xls":
            rec["errors"].append("真正的旧版二进制 .xls (OLE2)，环境无 xlrd，请先另存为 .xlsx")
            rec["status"] = "FAIL"
            logs.append("  [FAIL] 旧版 OLE2 .xls，跳过")
            return rec, logs

        # Prep: 按字节复制成 .xlsx（绝不改动输入目录）
        work_in = dir_in / f"{stem}.xlsx"
        if f.resolve() != work_in.resolve():
            shutil.copyfile(f, work_in)
        logs.append(f"  [Prep] {'(.xls实为.xlsx) ' if disg else ''}-> {work_in.name}")

        # Step 0: 体检
        audit_json = dir_s0 / f"{stem}_audit.json"
        audit_md = dir_s0 / f"{stem}_audit.md"
        rc, out, err, sec = run_py([AUDIT_SCRIPT, work_in, "--site", site_code, "--json", audit_json, "--out-md", audit_md])
        if rc != 0 or not audit_json.is_file():
            rec["errors"].append(f"Step 0 体检失败 (exit={rc}): {(err or out).strip()[:200]}")
            rec["status"] = "FAIL"
            logs.append(f"  [Step 0 FAIL] {rec['errors'][-1]}")
            return rec, logs
        with open(audit_json, "r", encoding="utf-8") as fh:
            rec["audit"] = json.load(fh)
        dr = rec["audit"].get("de_risks", {})
        logs.append(
            f"  [Step 0 OK {sec}s] 行={rec['audit'].get('rows')} 图={rec['audit'].get('image_anchors', {}).get('total', 0)} "
            f"缺重={dr.get('missing_weight_count')} 缺尺寸={dr.get('missing_dims_count')} "
            f"缺价={dr.get('missing_de_price_count')} 缺图链={dr.get('missing_image_links_count')} "
            f"重SKU={dr.get('duplicate_sku_count')} VAR_DUP={dr.get('variant_conflict_count')}"
        )

        # Step 1: 合并建议（两种模式都保存 suggest JSON 作为审计轨迹）
        sug_json = dir_s1 / f"{stem}_suggest.json"
        rc, out, err, sec = run_py([
            MERGE_SCRIPT, "--input", work_in, "--suggest",
            "--suggest-json", sug_json, "--sim-threshold", str(args.sim_threshold),
        ])
        if rc != 0 or not sug_json.is_file():
            rec["errors"].append(f"Step 1 --suggest 失败 (exit={rc}): {(err or out).strip()[:200]}")
            rec["status"] = "FAIL"
            logs.append(f"  [Step 1 FAIL] {rec['errors'][-1]}")
            return rec, logs
        with open(sug_json, "r", encoding="utf-8") as fh:
            rec["suggest"] = json.load(fh)
        logs.append(
            f"  [Step 1 suggest OK {sec}s] Tier1={len(rec['suggest'].get('tier1', []))} "
            f"Tier2={len(rec['suggest'].get('tier2', []))}"
        )

        if args.mode == "suggest":
            rc, out, err, sec = run_py([NUMBER_SCRIPT, "--input", work_in, "--site", site_code, "--dry-run"])
            if rc != 0:
                rec["errors"].append(f"Step 2 预览失败 (exit={rc}): {(err or out).strip()[:200]}")
                rec["status"] = "FAIL"
                logs.append(f"  [Step 2 preview FAIL] {rec['errors'][-1]}")
            else:
                rec["step2"] = parse_number_summary(out)
                logs.append(f"  [Step 2 preview OK {sec}s] {rec['step2']['col_info']} | 改写预览={rec['step2']['changed']}")
            return rec, logs

        # --- apply 模式 ---
        s1_out = dir_s1 / f"{stem}_01_合并.xlsx"
        merge_cmd = [MERGE_SCRIPT, "--input", work_in, "--output", s1_out]
        if args.no_auto_merge:
            merge_cmd.append("--no-auto")
        for ex in lookup_extra(extra_map, f):
            merge_cmd += ["--extra", ex]
        rc, out, err, sec = run_py(merge_cmd)
        if rc != 0 or not s1_out.is_file():
            rec["errors"].append(f"Step 1 合并失败 (exit={rc}): {(err or out).strip()[:200]}")
            rec["status"] = "FAIL"
            logs.append(f"  [Step 1 apply FAIL] {rec['errors'][-1]}")
            return rec, logs
        logs.append(f"  [Step 1 apply OK {sec}s] -> {s1_out.name}")

        # Step 2 编号
        s2_out = dir_s2 / f"{stem}_02_编号.xlsx"
        rc, out, err, sec = run_py([NUMBER_SCRIPT, "--input", s1_out, "--output", s2_out, "--site", site_code])
        if rc != 0 or not s2_out.is_file():
            rec["errors"].append(f"Step 2 编号失败 (exit={rc}): {(err or out).strip()[:200]}")
            rec["status"] = "FAIL"
            logs.append(f"  [Step 2 FAIL] {rec['errors'][-1]}")
            return rec, logs
        rec["step2"] = parse_number_summary(out)
        logs.append(f"  [Step 2 OK {sec}s] {rec['step2']['col_info']} | 改写={rec['step2']['changed']} | {rec['step2']['img_info']}")

        if args.skip_step3:
            return rec, logs

        # Step 3 建列（默认带 --drop-empty-sku-col）
        s3_out = dir_s3 / f"{stem}_03_列.xlsx"
        bcmd = [
            BUILD_COL_SCRIPT,
            "--input", s2_out,
            "--output", s3_out,
            "--site", site_code,
            "--sku-mode", args.sku_mode,
            "--prefix", args.prefix.strip(),
            "--ratio", str(args.ratio),
            "--multiplier", str(args.multiplier),
            "--tail", str(args.tail),
        ]
        if args.freight_table:
            bcmd += ["--freight-table", args.freight_table]
        else:
            bcmd += ["--freight", str(args.freight)]
        if not args.no_drop_empty_sku_col:
            bcmd += ["--drop-empty-sku-col"]
        rc, out, err, sec = run_py(bcmd)
        rec["step3"] = parse_build_summary(out)
        if rc != 0 or not s3_out.is_file():
            err_msg = (err or out).strip()[:240]
            if "父SKU" in (err or out):
                err_msg += "；建议：当前表可能为非标准 ERP 表头，请先运行 adapt_erp.py 转换为标准列后再执行 run_stage1.py"
            rec["errors"].append(f"Step 3 建列失败 (exit={rc}): {err_msg}")
            rec["status"] = "FAIL"
            logs.append(f"  [Step 3 FAIL] {rec['errors'][-1]}")
        else:
            logs.append(
                f"  [Step 3 OK {sec}s] 列={rec['step3']['cols']} 图={rec['step3']['images']} "
                f"锚点={rec['step3']['anchor_status']} 差异={rec['step3']['val_diff']}/{rec['step3']['style_diff']}/{rec['step3']['width_bad']}"
            )
        return rec, logs

    eff_jobs = max(1, min(args.jobs, len(files)))
    if eff_jobs > 1:
        print(f"启用按表并行调度: jobs={eff_jobs}")
        with ThreadPoolExecutor(max_workers=eff_jobs) as ex:
            outputs = list(ex.map(_process_one, files))
    else:
        outputs = [_process_one(f) for f in files]

    for rec, logs in outputs:
        for ln in logs:
            print(ln)
        if rec["status"] != "PASS":
            any_fail = True
        results.append(rec)

    total_sec = round(time.time() - t_start, 2)
    report_path.parent.mkdir(parents=True, exist_ok=True)
    md = build_markdown_report(args, batch, out_dir, results, total_sec, site_code=site_code)
    with open(report_path, "w", encoding="utf-8") as fh:
        fh.write(md)

    passed = sum(1 for r in results if r["status"] == "PASS")
    print(f"\n=== 完成 | PASS={passed}/{len(results)} | 总耗时={total_sec}s | 汇总报告={report_path} ===")
    return 1 if any_fail else 0


if __name__ == "__main__":
    sys.exit(main())
