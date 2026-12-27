# -*- coding: utf-8 -*-
"""参数化 SKU 绑定表：扫描整个待上架/交付目录全部主表（排除备份与报告），一批一份。
SKU=原SKU / 平台SKU=自定义SKU（按表头名取）。与模板 SKU 列交叉校验到 0 未命中。

可独立运行（不强依赖 amazon-de-pipeline-flash/scripts/lib），与
amazon-de-sku-binding-map/scripts/gen_sku_map.py 保持字节级一致。
"""
import argparse
import glob
import os
import sys
from pathlib import Path
import openpyxl

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

try:
    from lib.common import ensure_no_lock
except ImportError:
    def ensure_no_lock(directory):
        """检查 ~$ 锁文件，有则抛错（文件被 Excel/WPS 占用）。"""
        locks = list(Path(directory).glob("~$*"))
        if locks:
            raise RuntimeError(
                "文件被占用（存在锁文件），请先关闭 Excel/WPS: "
                + ", ".join(str(x) for x in locks)
            )
        return True


try:
    from lib.site_profile import resolve_sheet_name
except ImportError:
    print(
        "[WARN] 未找到 lib/site_profile.py，独立模式默认退回内置工作表匹配规则（不读取 口径.yaml）。",
        file=sys.stderr,
    )
    def resolve_sheet_name(sheetnames, kind, site=None):
        cands = ("Vorlage", "Template", "Modèle", "Modele", "Modello", "Plantilla", "テンプレート")
        for c in cands:
            if c in sheetnames:
                return c
        low = {str(n).strip().lower(): n for n in sheetnames}
        for c in cands:
            hit = low.get(c.strip().lower())
            if hit:
                return hit
        for n in sheetnames:
            nl = str(n).strip().lower()
            if any(c.lower() in nl for c in cands):
                return n
        return None


SKIP_NAME_TOKENS = ("_备份_", "ImportSkuMap", "预检报告", "错误汇总", "交付门禁")


def _should_skip(path):
    base = os.path.basename(path)
    if base.startswith("~$"):
        return True
    return any(tok in base for tok in SKIP_NAME_TOKENS)


def tpl_contribution_skus(path, site=None):
    """模板主表（Vorlage/Template/Modèle/Modello/Plantilla/テンプレート）的贡献SKU 集合。
    前 10 行动态定位含 contribution_sku 的 API 行，read_only 下顺序 iter_rows。"""
    out = set()
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sname = resolve_sheet_name(wb.sheetnames, "template", site=site)
    if not sname:
        wb.close()
        raise KeyError(f"模板里找不到主工作表（site={site}，实际表名={wb.sheetnames}）")
    ws = wb[sname]
    col = None
    data_start = 7
    for i, row in enumerate(ws.iter_rows(values_only=True), 1):
        if i <= 10 and col is None:
            for c, v in enumerate(row, 1):
                if "contribution_sku" in str(v or ""):
                    col = c
                    data_start = max(7, i + 2)
                    break
            continue
        if i >= data_start and col and col <= len(row):
            v = row[col - 1]
            if v is not None and str(v).strip():
                out.add(str(v).strip())
    wb.close()
    return out


def main():
    ap = argparse.ArgumentParser(description="生成 ERP SKU ↔ 亚马逊平台SKU 绑定表并交叉校验模板")
    ap.add_argument("--waitdir", required=True, help="待上架或交付产品表目录")
    ap.add_argument("--tpl", action="append", required=True,
                    help="成品上架模板（取 SKU 列做交叉校验），可多次给：一批多份模板合并校验")
    ap.add_argument("--out", required=True, help="输出 ImportSkuMap_*.xlsx 路径")
    ap.add_argument("--batch", default="", help="批次名，用于报告")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认自动识别模板工作表）")
    args = ap.parse_args()

    ensure_no_lock(args.waitdir)
    out_abs = os.path.normcase(os.path.abspath(args.out))
    # 只扫 .xlsx 主表，排除备份、锁文件、绑定表/预检报告自身
    files = [
        f for f in sorted(glob.glob(os.path.join(args.waitdir, "*.xlsx")))
        if not _should_skip(f) and os.path.normcase(os.path.abspath(f)) != out_abs
    ]

    mapping = {}   # 原SKU -> 自定义SKU
    for f in files:
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows:
            continue
        hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
        ix = {h: i for i, h in enumerate(hdr)}
        if "SKU" not in ix or "自定义SKU" not in ix:
            print(f"[map] 跳过无目标列: {os.path.basename(f)}")
            continue
        i_sku, i_csku = ix["SKU"], ix["自定义SKU"]
        for r in rows[1:]:
            if r is None:
                continue
            sku = r[i_sku] if i_sku < len(r) else None
            csku = r[i_csku] if i_csku < len(r) else None
            if sku not in (None, "") and csku not in (None, ""):
                s, cs = str(sku).strip(), str(csku).strip()
                if s and cs:
                    mapping[s] = cs

    # 模板 SKU 集合（自动识别多站点工作表名，前 10 行定位 contribution_sku）—— 一份或多份模板取并集
    tpl_skus = set()
    site_arg = (args.site or "").strip() or None
    for tp in args.tpl:
        tpl_skus |= tpl_contribution_skus(tp, site=site_arg)

    # 只保留模板实际用到的 SKU（对齐贡献SKU列；空壳行不进模板也不进绑定表）
    plat_by_csku = {v: k for k, v in mapping.items()}   # 自定义SKU -> 原SKU
    tpl_csku = set(tpl_skus)

    # 写绑定表：只写模板用到的原SKU（空壳行剔除）
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "ImportSkuMap"
    ws.append(["SKU", "平台SKU"])
    kept = sorted({plat_by_csku[c] for c in tpl_csku if c in plat_by_csku})
    for sku in kept:
        ws.append([sku, mapping[sku]])
    wb.save(out)

    # 交叉校验：模板 SKU 是否都在绑定表
    plat_vals = {mapping[s] for s in kept}
    miss = sorted(s for s in tpl_skus if s not in plat_vals)
    print(f"[map] 文件 {len(files)} 张 / 映射 {len(mapping)} 行 / 模板SKU {len(tpl_skus)} / 保留 {len(kept)} / 未命中 {len(miss)}")
    if miss:
        print("[map] 未命中样例:", miss[:10])
        return 1
    print("[map] 交叉校验通过：0 未命中")
    return 0


if __name__ == "__main__":
    sys.exit(main())
