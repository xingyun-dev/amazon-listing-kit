# -*- coding: utf-8 -*-
"""校验 250 词表的字符数与 UTF-8 字节数（后台 Suchbegriffe 限 250 字节）。"""
import argparse
import glob
import os
import sys

import openpyxl

LIMIT_CHARS = 250
LIMIT_BYTES = 250


def main():
    ap = argparse.ArgumentParser(description="校验 250 词表的字符数与 UTF-8 字节数（上限 250 字节）")
    ap.add_argument("folder", nargs="?", default=os.environ.get("DE_250_DIR", ""),
                    help="含 *_250词.xlsx 的目录（也可通过环境变量 DE_250_DIR 指定）")
    args = ap.parse_args()
    folder = args.folder
    if not folder or not os.path.isdir(folder):
        raise SystemExit("请提供有效的 250 词目录路径：python check_250_bytes.py <目录>")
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
        over_c = sum(1 for n in chars if n >= LIMIT_CHARS)
        over_b = sum(1 for n in bytes_ if n >= LIMIT_BYTES)
        bad += over_b
        flag = "  <-- 字节超限" if over_b else ""
        print(f"{name:32s} 格{len(cells):3d} 字符max {max(chars):3d} 字节max {max(bytes_):3d} "
              f"超字符{over_c} 超字节{over_b}{flag}")
    print(f"\n字节超限合计: {bad}")
    if bad:
        sys.exit(1)


if __name__ == "__main__":
    main()
