# -*- coding: utf-8 -*-
"""把各品类关键词清单与 250 词分组，按行回填到产品表（按表头名定位 关键词 / 250词，无则追加表尾）。"""
import argparse
import csv
import importlib.util
import os
import re
import shutil
import sys
from pathlib import Path

import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

_SITE_TO_LANG = {
    "DE": "de", "US": "en", "UK": "en", "GB": "en", "CA": "en", "AU": "en",
    "FR": "fr", "IT": "it", "ES": "es", "JP": "ja",
}


def _resolve_lang(site=None, lang=None):
    if lang and str(lang).strip():
        return str(lang).strip().lower()
    if site and str(site).strip():
        code = str(site).strip().upper()
        return _SITE_TO_LANG.get(code, "de")
    here = Path(__file__).resolve()
    candidates = [here.parent / "lib" / "site_profile.py", here.parent.parent / "lib" / "site_profile.py"]
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / "amazon-de-pipeline-flash" / "scripts" / "lib" / "site_profile.py")
    for p in candidates:
        if p.is_file():
            try:
                spec = importlib.util.spec_from_file_location("_flash_site_profile", str(p))
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)
                return str(mod.load_site_profile(site=site).get("language", "de")).lower()
            except Exception:
                break
    return "de"

# 默认批次根目录：通过环境变量 DE_PIPELINE_BASE 或 CLI --base 指定
BASE = os.environ.get("DE_PIPELINE_BASE") or ""
CLEAN = os.path.join(BASE, "250词_合规版_字节版") if BASE else ""
SUPP = os.path.join(BASE, "250词_合规版_补词_字节版") if BASE else ""
BACKUP = os.environ.get("DE_BACKUP_DIR") or (os.path.join(BASE, "_backup_关键词回填") if BASE else "")

# 历史批次 SKU -> (品类名, 词源目录)（推荐用 --map-csv 或批次目录下的「关键词映射.csv」覆盖/补充）
MAP = {
    "CSL261116010": ("便携儿童飞机脚踏板", CLEAN),
    "HUH261113006": ("儿童动物爪形中筒袜", CLEAN),
    "YJN261102011": ("儿童亮片马甲", SUPP),
    "YXL261113006": ("儿童亮片礼帽", CLEAN),
    "YBZ261119022": ("女士蕾丝拼接上衣", CLEAN),
    "ZHF261109001": ("女士通勤衬衫", CLEAN),
    "YJN261015003": ("女童灯笼袖连帽外套", SUPP),
    "YJN261119001": ("女童连帽阔腿裤套装", CLEAN),
    "GBD261107013": ("收纳袋手泵", SUPP),
    "GBD261107010": ("真空压缩收纳袋", CLEAN),
    "ACP261110010": ("马桶清洁皂片", CLEAN),
    "SJJ261123023": ("按压式骰子卡片", CLEAN),
}

_CJK_RE = re.compile(r"[\u4e00-\u9fff]")


def load_map_csv(base, clean_dir, supp_dir, map_csv=""):
    """用指定 CSV 或批次目录下的「关键词映射.csv」覆盖/补充内置 MAP。"""
    p = map_csv or (os.path.join(base, "关键词映射.csv") if base else "")
    if not p or not os.path.isfile(p):
        return dict(MAP) if not map_csv else {}
    srcs = {"c": clean_dir, "clean": clean_dir, "s": supp_dir, "supp": supp_dir}
    mapping = {} if map_csv else dict(MAP)
    with open(p, encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            sku = (row.get("SKU") or "").strip()
            label = (row.get("品类") or "").strip()
            key = (row.get("词源") or "c").strip().lower()
            if sku and label:
                mapping[sku] = (label, srcs.get(key, clean_dir))
    return mapping


def load_words(label, folder, lang="de"):
    is_ja = str(lang or "de").strip().lower().startswith("ja")
    kw_path = os.path.join(folder, f"{label}_gjc.txt")
    with open(kw_path, encoding="utf-8-sig") as fh:
        words = [l.strip() for l in fh if l.strip()]
    xl_path = os.path.join(folder, f"{label}_250词.xlsx")
    xl = openpyxl.load_workbook(xl_path, read_only=True, data_only=True)
    try:
        ws = xl["250词"] if "250词" in xl.sheetnames else xl.worksheets[0]
        cells = []
        for row in ws.iter_rows(min_col=1, max_col=1, values_only=True):
            if not row or row[0] in (None, ""):
                continue
            s = str(row[0]).strip()
            sl = s.lower()
            if (not s or "250词" in s or "字节" in s or "关键词" in s
                    or "<=249" in sl or "<=500" in sl or "bytes" in sl
                    or (not is_ja and _CJK_RE.search(s))):
                continue
            cells.append(s)
    finally:
        xl.close()
    return words, cells


def main():
    ap = argparse.ArgumentParser(description="把各品类关键词与 250 词回填到产品表")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--lang", default=None, help="语言代码（覆盖 --site，JP/ja 保留日文汉字行）")
    ap.add_argument("--base", default=BASE, help="批次根目录（默认读 DE_PIPELINE_BASE）")
    ap.add_argument("--clean-dir", default="", help="合规版词池目录（默认 <base>/250词_合规版_字节版）")
    ap.add_argument("--supp-dir", default="", help="补词版词池目录（默认 <base>/250词_合规版_补词_字节版）")
    ap.add_argument("--backup-dir", default="", help="备份目录（默认 <base>/_backup_关键词回填）")
    ap.add_argument("--map-csv", default="", help="SKU->品类 映射 CSV（列：SKU,品类,词源）")
    args = ap.parse_args()
    lang = _resolve_lang(site=args.site, lang=args.lang)

    base = args.base
    if not base or not os.path.isdir(base):
        raise SystemExit("请通过 --base 或环境变量 DE_PIPELINE_BASE 指定有效的批次根目录")
    clean_dir = args.clean_dir or os.path.join(base, "250词_合规版_字节版")
    supp_dir = args.supp_dir or os.path.join(base, "250词_合规版_补词_字节版")
    backup_dir = args.backup_dir or os.environ.get("DE_BACKUP_DIR") or os.path.join(base, "_backup_关键词回填")
    mapping = load_map_csv(base, clean_dir, supp_dir, args.map_csv)
    if not mapping:
        raise SystemExit("映射表为空，请检查 --map-csv 或 关键词映射.csv")

    os.makedirs(backup_dir, exist_ok=True)
    report = []
    scan = []
    for d in (base, os.path.join(base, "待批量上架文件")):
        if os.path.isdir(d):
            scan += [
                os.path.join(d, n) for n in os.listdir(d)
                if n.lower().endswith(".xlsx") and not n.startswith("~")
                and not n.startswith(".") and "_备份_" not in n
            ]
    for f in sorted(scan):
        name = os.path.basename(f)
        sku = next((k for k in mapping if k in name), None)
        if not sku:
            continue
        label, folder = mapping[sku]
        if not folder or not os.path.isdir(folder):
            print(f"[SKIP] {name}（词源目录不存在：{folder}）", flush=True)
            continue
        words, cells = load_words(label, folder, lang=lang)
        if not words or not cells:
            print(f"[SKIP] {name}（{label} 词池或 250词 为空：words={len(words)}, cells={len(cells)}）", flush=True)
            continue

        bk = os.path.join(backup_dir, name)
        if not os.path.exists(bk):
            shutil.copy2(f, bk)
        wb = openpyxl.load_workbook(f)
        ws = wb.active
        hdr = {
            str(ws.cell(1, c).value).strip(): c
            for c in range(1, ws.max_column + 1)
            if ws.cell(1, c).value is not None
        }
        col_kw = hdr.get("关键词")
        col_250 = hdr.get("250词")
        next_c = ws.max_column + 1
        if col_kw is None:
            col_kw = next_c
            next_c += 1
        if col_250 is None:
            col_250 = next_c
        ws.cell(1, col_kw, "关键词")
        ws.cell(1, col_250, "250词")
        col_sku = hdr.get("SKU", 1)

        rows = 0
        for r in range(2, ws.max_row + 1):
            if not ws.cell(r, col_sku).value:
                continue
            i = rows
            ws.cell(r, col_kw, words[i % len(words)])
            ws.cell(r, col_250, cells[i % len(cells)])
            rows += 1
            ws.cell(r, col_250).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
            ws.cell(r, col_kw).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")

        ws.column_dimensions[openpyxl.utils.get_column_letter(col_kw)].width = 28
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_250)].width = 60
        try:
            wb.save(f)
        except PermissionError:
            print(f"[LOCKED] {name}（文件正被 Excel/WPS 打开，已跳过）", flush=True)
            wb.close()
            continue
        wb.close()
        report.append((name, label, rows, len(words), len(cells)))
        print(f"[ok] {name} | {label} | 行{rows} | 关键词{len(words)} | 250词{len(cells)}格", flush=True)

    print(f"\n合计写入表格: {len(report)}")


if __name__ == "__main__":
    main()
