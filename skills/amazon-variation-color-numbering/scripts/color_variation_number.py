#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""给亚马逊变体表「颜色」列批量加 01# / 02# 前缀，防止合并变体（大链接）上架后散掉。

典型输入表结构（自动按表头识别，也兼容无表头回退 A/B/C）：
    SKU / 父SKU / 亚马逊德国站颜色（或 颜色 / Color / Farbe）
    父/大链接根：父SKU 为空，SKU 单元格黄色底纹
    子父行（红行）：SKU 单元格黄色底纹，父SKU 为红色字体，指向所属大链接根 SKU
    叶子行（子 ASIN）：父SKU 指向大链接根，颜色为单色

编号规则（用户已确认的样式）：
    一个大链接 = 同一个根 SKU 下的所有行（根行 + 红行 + 叶子行）。
    在大链接内按行序切「颜色块」：连续的相同颜色为一整块；遇到黄色行（父行/红行）或逗号汇总行即断块。
    每种颜色第 1 块保持原样；第 2 块起依次 `01# Blau`、`02# Blau`、`03# Blau` …（两位数 + '#' + 空格）。
    同一块内所有尺寸行使用同一编号；编号在每个大链接内独立重排。
    父行 / 红行的颜色列表（如 `Schwarz,Blau,Rot`）保持原样，只做断块标记。

用法：
    python3 color_variation_number.py --input in.xlsx --output out.xlsx
    python3 color_variation_number.py --input in.xlsx --verify ACY240806003
    python3 color_variation_number.py --input in.xlsx --dry-run
"""
import argparse
import io
import os
import sys
import warnings
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

warnings.filterwarnings("ignore")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

try:
    from openpyxl import load_workbook
except ImportError:
    sys.exit("需要 openpyxl：pip install openpyxl")

# 安全加载多站点配置层（兼容便携包与独立 skill 安装两种布局）
_SITE_PROFILE_MOD = None
_HERE_DIR = Path(__file__).resolve().parent
for _cand_lib in (
    _HERE_DIR.parent / "lib",
    _HERE_DIR.parents[1] / "amazon-de-pipeline-flash" / "scripts" / "lib",
):
    if (_cand_lib / "site_profile.py").is_file():
        _cand_parent = str(_cand_lib.parent)
        if _cand_parent not in sys.path:
            sys.path.insert(0, _cand_parent)
        try:
            from lib import site_profile as _SITE_PROFILE_MOD  # noqa: E402
            break
        except Exception:
            _SITE_PROFILE_MOD = None

SKU_CANDS = ("SKU", "sku", "Seller SKU", "MSKU", "商品编码")
PARENT_CANDS = ("父SKU", "父 SKU", "Parent SKU", "父体SKU")
COLOR_CANDS = (
    "亚马逊德国站颜色",
    "亚马逊美国站颜色",
    "亚马逊英国站颜色",
    "亚马逊日本站颜色",
    "亚马逊法国站颜色",
    "亚马逊意大利站颜色",
    "亚马逊西班牙站颜色",
    "亚马逊加拿大站颜色",
    "亚马逊澳洲站颜色",
    "Colour",
    "カラー",
    "色",
    "Couleur",
    "Colore",
    "Color",
    "Farbe",
    "颜色",
)


def col_idx(ref: str) -> int:
    ref = str(ref).strip().upper()
    if ref.isdigit():
        return int(ref)
    n = 0
    for ch in ref:
        n = n * 26 + (ord(ch) - 64)
    return n


def is_yellow(cell) -> bool:
    f = cell.fill
    if f is None or f.patternType != "solid":
        return False
    fc = f.fgColor
    if fc is None:
        return False
    if getattr(fc, "indexed", None) == 13:
        return True
    rgb = getattr(fc, "rgb", None)
    if isinstance(rgb, str):
        ru = rgb.upper()
        return ru in ("FFFFFF00", "00FFFF00") or ru[-6:] == "FFFF00"
    return False


def is_red_font(cell) -> bool:
    if cell.font is None:
        return False
    c = cell.font.color
    if c is None:
        return False
    rgb = getattr(c, "rgb", None)
    return isinstance(rgb, str) and rgb.upper() == "FFFF0000"


def base_color(v: str) -> str:
    """去掉已有的 `NN# ` 前缀，得到原始颜色名。"""
    s = (v or "").strip()
    if "#" in s:
        head, tail = s.split("#", 1)
        if head.strip().isdigit():
            return tail.strip()
    return s


def find_header_col(header, cands):
    """按候选优先级匹配表头列（返回 1-based 列号或 None）。"""
    names = [("" if v is None else str(v).strip()) for v in header]
    for c in cands:
        for i, h in enumerate(names):
            if h == c:
                return i + 1
    for c in cands:
        cl = c.lower()
        for i, h in enumerate(names):
            if h and cl in h.lower():
                return i + 1
    return None


def is_summary_color(v: str) -> bool:
    """含逗号的颜色字符串视为父行/空壳汇总行，跳过编号并断块。"""
    s = (v or "").strip()
    return ("," in s) or ("，" in s)


def count_zip_images(raw_bytes):
    ns_xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    total = 0
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            for name in zf.namelist():
                if name.startswith("xl/drawings/drawing") and name.endswith(".xml"):
                    root = ET.fromstring(zf.read(name))
                    for tag in ("twoCellAnchor", "oneCellAnchor"):
                        total += len(root.findall(f"{{{ns_xdr}}}{tag}"))
    except Exception:
        return -1
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", default=None, help="正式写盘必填；--dry-run/--verify 可省")
    ap.add_argument("--sheet", default=None, help="工作表名，默认取活动表")
    ap.add_argument("--sku-col", default=None, help="默认按表头自动识别（回退 A）")
    ap.add_argument("--parent-col", default=None, help="默认按表头自动识别（回退 B）")
    ap.add_argument("--color-col", default=None, help="默认按站点配置与表头自动识别（回退 C）")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--first-row", type=int, default=2, help="数据起始行（默认 2，跳过表头）")
    ap.add_argument("--width", type=int, default=2, help="编号位数，默认 2 -> 01#")
    ap.add_argument("--verify", default=None, help="指定一个已人工改好的根 SKU，输出逐行对比（不写文件）")
    ap.add_argument("--no-break-at-parent", action="store_true", help="父行不断块（默认断块，一般不要开）")
    ap.add_argument("--dry-run", action="store_true", help="只统计不写文件")
    a = ap.parse_args()

    if not a.dry_run and not a.verify and not a.output:
        sys.exit("正式写出必须提供 --output（只读检查请加 --dry-run 或 --verify）")

    with open(a.input, "rb") as fh:
        raw_bytes = fh.read()
    if raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        sys.exit("检测到真正的旧版二进制 .xls (OLE2)，当前环境未安装 xlrd，请先另存为 .xlsx")

    wb = load_workbook(io.BytesIO(raw_bytes))
    try:
        if a.sheet and a.sheet not in wb.sheetnames:
            sys.exit(f"找不到工作表: {a.sheet}（可选: {wb.sheetnames}）")
        ws = wb[a.sheet] if a.sheet else wb.active
        last = ws.max_row

        hdr_row = max(1, a.first_row - 1)
        header = [ws.cell(hdr_row, c).value for c in range(1, ws.max_column + 1)]

        def resolve_col(explicit, cands, fallback):
            if explicit:
                return col_idx(explicit), "显式"
            found = find_header_col(header, cands)
            if found is not None:
                return found, f"表头({str(header[found - 1]).strip()})"
            return col_idx(fallback), f"回退({fallback})"

        color_cands = []
        if _SITE_PROFILE_MOD is not None:
            try:
                color_cands.extend(_SITE_PROFILE_MOD.get_color_cands(site=a.site or None))
            except Exception as exc:
                if a.site:
                    print(f"[warn] 读取站点 {a.site} 颜色列配置失败（{exc}），回退默认候选列", file=sys.stderr)
        for c in COLOR_CANDS:
            if c not in color_cands:
                color_cands.append(c)

        sku_c, sku_src = resolve_col(a.sku_col, SKU_CANDS, "A")
        par_c, par_src = resolve_col(a.parent_col, PARENT_CANDS, "B")
        col_c, col_src = resolve_col(a.color_col, tuple(color_cands), "C")
        print(f"列定位: SKU={sku_c}[{sku_src}] / 父SKU={par_c}[{par_src}] / 颜色={col_c}[{col_src}]")

        # 1) 按大链接根分组（父SKU 为空的行即根）
        families = {}
        for r in range(a.first_row, last + 1):
            sku = str(ws.cell(r, sku_c).value or "").strip()
            par = str(ws.cell(r, par_c).value or "").strip()
            if not sku:
                continue
            families.setdefault(par if par else sku, []).append(r)

        # 2) 先计算编号方案（不修改单元格，便于 --verify 对比原始现值）
        report, changed, blocks_total = [], 0, 0
        pending_writes = []
        for key, rows in families.items():
            blocks, cur = [], None
            for r in rows:
                if is_yellow(ws.cell(r, sku_c)):
                    if not a.no_break_at_parent:
                        cur = None
                    continue
                c = str(ws.cell(r, col_c).value or "").strip()
                if not c:
                    continue
                if is_summary_color(c):
                    if not a.no_break_at_parent:
                        cur = None
                    continue
                b = base_color(c)
                if cur == b and blocks:
                    blocks[-1][1].append(r)
                else:
                    blocks.append([b, [r]])
                    cur = b
            blocks_total += len(blocks)
            seen, fam_plan = {}, []
            for b, rs in blocks:
                n = seen.get(b, 0)
                seen[b] = n + 1
                new = b if n == 0 else f"{n:0{a.width}d}# {b}"
                fam_plan.append((b, new, len(rs)))
                for r in rs:
                    act = str(ws.cell(r, col_c).value or "").strip()
                    if act != new:
                        changed += 1
                        pending_writes.append((r, act, new))
            report.append((key, len(rows), len(blocks), fam_plan))

        # 3) 可选：与人工参考样例逐行核对（基于未改写的原始值）
        if a.verify:
            ref_rows = families.get(a.verify)
            if not ref_rows:
                print(f"[warn] 未找到大链接 {a.verify}")
                return 1
            ref_set = set(ref_rows)
            mismatches = [(r, act, new) for r, act, new in pending_writes if r in ref_set]
            print(f"[verify] 大链接 {a.verify} 共 {len(ref_rows)} 行，按规则与表内原始值逐行对比：")
            for r, act, expect in mismatches[:20]:
                print(f"  row {r} {ws.cell(r, sku_c).value}: 现={act!r} 规则={expect!r}")
            print(f"[verify] 差异行数 = {len(mismatches)}")
            print(f"大链接数: {len(families)} / 颜色块数: {blocks_total} / 需改写单元格: {changed}")
            return 0 if len(mismatches) == 0 else 1

        # 4) 报告
        print(f"大链接数: {len(families)} / 颜色块数: {blocks_total} / 需改写单元格: {changed}")
        for key, nrows, nblk, plan in report[:8]:
            sample = ", ".join(f"{new}" for _, new, _ in plan[:5])
            print(f"  {key}: {nrows} 行, {nblk} 块 -> {sample} …")

        if a.dry_run:
            print("[dry-run] 未写文件")
            return 0

        img_before = count_zip_images(raw_bytes)
        for r, _, new in pending_writes:
            ws.cell(r, col_c).value = new

        out_dir = os.path.dirname(os.path.abspath(a.output))
        os.makedirs(out_dir, exist_ok=True)
        wb.save(a.output)
        with open(a.output, "rb") as fh:
            img_after = count_zip_images(fh.read())
        if img_before >= 0 and img_after >= 0 and img_before != img_after:
            print(f"[warn] 浮动图片数量变化: {img_before} -> {img_after}，请核查！")
            return 1
        elif img_before >= 0:
            print(f"[images] 浮动图片保持: {img_before} -> {img_after}")
        print(f"已写出: {a.output}")
        return 0
    finally:
        wb.close()


if __name__ == "__main__":
    sys.exit(main())
