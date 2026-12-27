# -*- coding: utf-8 -*-
"""校验 250 词表的字符数与 UTF-8 字节数（后台 Suchbegriffe 限 250 字节）。"""
import argparse
import glob
import importlib.util
import os
import sys
from pathlib import Path

import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

LIMIT_CHARS = 249
LIMIT_BYTES = 249
_FALLBACK_LIMITS = {"DE": 249, "US": 249, "UK": 249, "GB": 249, "FR": 249, "IT": 249, "ES": 249, "CA": 249, "AU": 249, "JP": 500}


def _resolve_limit_bytes(site=None, explicit_limit=None):
    if explicit_limit is not None:
        return int(explicit_limit)
    if site and str(site).strip():
        code = str(site).strip().upper()
        code = "UK" if code == "GB" else code
        if code in _FALLBACK_LIMITS:
            return _FALLBACK_LIMITS[code]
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
                prof = mod.load_site_profile(site=site)
                return int(prof.get("search_term_max_bytes", LIMIT_BYTES))
            except Exception:
                break
    return LIMIT_BYTES


def main():
    ap = argparse.ArgumentParser(description="校验 250 词表的字符数与 UTF-8 字节数（JP 默认 500B，其余默认 249B）")
    ap.add_argument("folder", nargs="?", default=os.environ.get("DE_250_DIR", ""),
                    help="含 *_250词.xlsx 的目录（也可通过环境变量 DE_250_DIR 指定）")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU）")
    ap.add_argument("--limit", type=int, default=None, help="最大允许 UTF-8 字节数（覆盖 --site 默认上限）")
    args = ap.parse_args()
    folder = args.folder
    if not folder or not os.path.isdir(folder):
        raise SystemExit("请提供有效的 250 词目录路径：python check_250_bytes.py <目录>")
    limit_bytes = _resolve_limit_bytes(site=args.site, explicit_limit=args.limit)
    limit_chars = limit_bytes
    files = [
        f for f in sorted(glob.glob(os.path.join(folder, "*_250词.xlsx")))
        if not os.path.basename(f).startswith("~") and "_备份_" not in os.path.basename(f)
    ]
    if not files:
        print(f"目录下未找到 *_250词.xlsx：{folder}")
        return
    bad = 0
    for f in files:
        name = os.path.basename(f)
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        try:
            ws = wb["250词"] if "250词" in wb.sheetnames else wb.worksheets[0]
            cells = [str(r[0]) for r in ws.iter_rows(min_col=1, max_col=1, values_only=True) if r and r[0]]
        finally:
            wb.close()
        if not cells:
            print(f"{name:32s} 格  0 （空表，已跳过）")
            continue
        chars = [len(c) for c in cells]
        bytes_ = [len(c.encode("utf-8")) for c in cells]
        over_c = sum(1 for n in chars if n > limit_chars)
        over_b = sum(1 for n in bytes_ if n > limit_bytes)
        bad += over_b
        flag = "  <-- 字节超限" if over_b else ""
        print(f"{name:32s} 格{len(cells):3d} 字符max {max(chars):3d} 字节max {max(bytes_):3d} "
              f"超字符{over_c} 超字节{over_b} (上限{limit_bytes}B){flag}")
    print(f"\n字节超限合计: {bad}")
    if bad:
        sys.exit(1)


if __name__ == "__main__":
    main()
