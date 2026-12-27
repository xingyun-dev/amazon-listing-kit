# -*- coding: utf-8 -*-
"""第 4 步前置一站式准备脚本（prep_copy_stage.py）。

收口原本需现场手写临时脚本的四项重复动作：
  1) --class-map     : 按父SKU把 `分类` 列写入全部产品表（写前备份、写后浮动图锚点零变化断言）
  2) --seeds-json    : 路线 B 并发采集亚马逊对应站点搜索联想词并经合规过滤，合并进 <cls>_gjc.txt
  3) --pack          : 并行调用 vendor/pack_250_cells.py (--site --dedup-root --strip-colors-sizes；仅显式传 --min-pool-bytes 时透传)
  4) --export-shards : 导出全部独立父体元数据 JSON，并按 --shard-size（默认 7）切分均衡分片供并行写稿

用法示例：
  python prep_copy_stage.py --site DE --dir <交付目录> --class-map _sku_class_map.json \\
      --pool-dir <词池目录> --seeds-json seeds.json --pack \\
      --export-shards <文案/shards目录> --shard-size 7 --jobs 4
"""
import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
SKILLS_ROOT = SCRIPT_DIR.parent.parent
sys.path.insert(0, str(SCRIPT_DIR))
from lib.copy_rules import img_sig  # noqa: E402
from lib.site_profile import load_site_profile  # noqa: E402

PACK_SCRIPT = SCRIPT_DIR / "vendor" / "pack_250_cells.py"
COMP_DIR = SKILLS_ROOT / "amazon-de-250-words-backfill" / "scripts"
if COMP_DIR.is_dir():
    sys.path.insert(0, str(COMP_DIR))
try:
    import compliance_rules  # type: ignore
except Exception:
    compliance_rules = None

# 德语复合词词干走前缀匹配，短词（如 sale/gratis/rabatt/ostern）走词边界匹配以避免误杀 wholesale/salerno/sales
BANNED_STEMS = ("geburtstag", "weihnacht", "geschenk", "gutschein")
BANNED_SUBSTR = (
    "geburtstag", "weihnacht", "geschenk", "ostern", "gutschein",
    "unzerstörbar", "bestseller", "testsieger", "garantiert", "gratis", "rabatt", "sale",
)
_BANNED_RE = re.compile(
    "|".join(
        (r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])" + re.escape(b)
         if b in BANNED_STEMS
         else r"(?<![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])" + re.escape(b) + r"(?![A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß0-9])")
        for b in BANNED_SUBSTR
    ),
    re.I,
)
COLOR_RE = re.compile(
    r"\b(schwarz|weiß|weiss|rot|blau|grün|grau|braun|gelb|rosa|pink|lila|beige|khaki|"
    r"silber|gold|marine|navy|bordeaux|türkis|orange|dunkelblau|hellblau|oliv|weinrot)\b",
    re.I,
)
SIZE_NUM_RE = re.compile(
    r"\b(80|86|92|98|104|110|116|122|128|134|140|146|152|158|164|170|176|"
    r"xxs|xs|s|m|l|xl|xxl|xxxl|2xl|3xl|4xl|5xl|\d+/\d+)\b",
    re.I,
)


def _list_tables(data_dir: Path, pattern: str, exclude: str):
    excl = [x.strip() for x in exclude.split(",") if x.strip()]
    return [
        Path(p) for p in sorted(glob.glob(str(data_dir / pattern)))
        if not Path(p).name.startswith("~$") and not any(x in Path(p).name for x in excl)
    ]


def write_class_column(files, class_map: dict, class_col: str, backup_dir: Path):
    backup_dir.mkdir(parents=True, exist_ok=True)
    active = set()
    for fp in files:
        bk = backup_dir / fp.name
        if not bk.exists():
            shutil.copy2(fp, bk)
        sig0 = img_sig(str(bk))
        wb = openpyxl.load_workbook(fp)
        ws = wb.active
        hdr = {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1)
               if ws.cell(1, c).value is not None}
        if "SKU" not in hdr or "父SKU" not in hdr:
            wb.close()
            raise SystemExit(f"{fp.name}: 缺少 SKU 或 父SKU 列")
        if class_col not in hdr:
            nc = ws.max_column + 1
            ws.cell(1, nc, class_col)
            hdr[class_col] = nc
        c_sku, c_psku, c_cls = hdr["SKU"], hdr["父SKU"], hdr[class_col]
        p_lookup = {}
        for r in range(2, ws.max_row + 1):
            sku = str(ws.cell(r, c_sku).value or "").strip()
            psku = str(ws.cell(r, c_psku).value or "").strip()
            if sku and not psku:
                if sku not in class_map:
                    wb.close()
                    raise SystemExit(f"{fp.name}: 缺少父体 {sku} 的分类映射")
                p_lookup[sku] = class_map[sku]
                active.add(sku)
        for r in range(2, ws.max_row + 1):
            sku = str(ws.cell(r, c_sku).value or "").strip()
            psku = str(ws.cell(r, c_psku).value or "").strip()
            if not sku:
                continue
            cls = p_lookup.get(sku) if not psku else p_lookup.get(psku)
            if not cls:
                wb.close()
                raise SystemExit(f"{fp.name} row {r}: 无法归属分类 SKU={sku} 父SKU={psku}")
            ws.cell(r, c_cls, cls)
        wb.save(fp)
        wb.close()
        sig1 = img_sig(str(fp))
        if sig0 != sig1:
            raise SystemExit(f"{fp.name}: 浮动图锚点发生变化 ({sig0[1]} -> {sig1[1]})")
        print(f"  [分类 OK] {fp.name} | anchors={sig1[1]} equal=True")
    print(f"[prep] 分类写入完成：覆盖 {len(active)} 个独立父体")


def _fetch_suggestions(prefix: str, site_prof: dict = None, timeout: int = 8):
    prof = site_prof or load_site_profile("DE")
    domain = prof.get("domain", "amazon.de")
    mid = prof.get("marketplace_id", "A1PA6795UKMFR9")
    locale = prof.get("locale", "de_DE")
    lang = prof.get("language", "de")
    accept_lang = f"{locale.replace('_', '-')},{lang};q=0.9"
    url = (
        f"https://completion.{domain}/api/2017/suggestions"
        f"?mid={mid}&alias=aps&prefix=" + urllib.parse.quote(prefix)
    )
    req = urllib.request.Request(
        url, headers={"User-Agent": "Mozilla/5.0", "Accept-Language": accept_lang}
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8", "replace"))
            return [s.get("value", "").strip().lower() for s in data.get("suggestions", []) if s.get("value")]
    except Exception:
        return []


def _clean_kw(words, extra_ban=(), site_prof: dict = None):
    prof = site_prof or load_site_profile("DE")
    lang = prof.get("language", "de")
    min_len = 2 if lang == "ja" else 4
    out, seen = [], set()
    for w in words:
        s = re.sub(r"\s+", " ", str(w or "").strip().lower())
        if not s or len(s) < min_len or len(s) > 60:
            continue
        if _BANNED_RE.search(s) or any(b in s for b in extra_ban):
            continue
        if lang == "de" and (COLOR_RE.search(s) or SIZE_NUM_RE.search(s)):
            continue
        if lang == "de" and compliance_rules is not None and compliance_rules.check(s) is not None:
            continue
        if s not in seen:
            seen.add(s)
            out.append(s)
    return out


def fetch_and_merge_seeds(seeds_json: Path, pool_dir: Path, jobs: int, site_prof: dict = None):
    prof = site_prof or load_site_profile("DE")
    pool_dir.mkdir(parents=True, exist_ok=True)
    cfg = json.loads(seeds_json.read_text(encoding="utf-8-sig"))
    if not isinstance(cfg, dict):
        raise SystemExit("--seeds-json 必须为 JSON 对象：{品类: [种子词...] 或 {seeds:[...], ban:[...]}}")
    for cls, spec in cfg.items():
        if isinstance(spec, dict):
            seeds = list(spec.get("seeds") or [])
            extra_ban = tuple(str(x).lower().strip() for x in (spec.get("ban") or []))
            curated = list(spec.get("curated") or [])
        else:
            seeds, extra_ban, curated = list(spec), (), []
        fetched = []
        with ThreadPoolExecutor(max_workers=max(1, min(jobs, 6))) as ex:
            for res in ex.map(lambda s: _fetch_suggestions(s, site_prof=prof), seeds):
                fetched.extend(res)
        gjc = pool_dir / f"{cls}_gjc.txt"
        existing = [ln.strip() for ln in gjc.read_text(encoding="utf-8-sig").splitlines() if ln.strip()] if gjc.is_file() else []
        merged = _clean_kw(existing + curated + fetched, extra_ban=extra_ban, site_prof=prof)
        gjc.write_text("\n".join(merged) + ("\n" if merged else ""), encoding="utf-8")
        print(f"  [词池:{prof['code']}] {cls:20s} | 已有 {len(existing)} + 抓取 {len(fetched)} -> 合规保留 {len(merged)}w")
        time.sleep(0.15)


def pack_pools(pool_dir: Path, min_pool_bytes, jobs: int, site_code: str = "DE"):
    gjcs = sorted(pool_dir.glob("*_gjc.txt"))
    if not gjcs:
        print("[pack] 未找到 *_gjc.txt，跳过")
        return

    def _pack_one(gjc: Path):
        cls = gjc.name.replace("_gjc.txt", "")
        out_x = pool_dir / f"{cls}_250词.xlsx"
        env = dict(os.environ)
        env["PYTHONUTF8"] = "1"
        env.setdefault("PYTHONWARNINGS", "ignore")
        cmd = [
            sys.executable, str(PACK_SCRIPT), "--site", site_code,
            "--xlsx", str(gjc), "--out", str(out_x),
            "--gjc", str(gjc), "--dedup-root", "--strip-colors-sizes",
        ]
        if min_pool_bytes is not None:
            cmd.extend(["--min-pool-bytes", str(min_pool_bytes)])
        p = subprocess.run(
            cmd,
            capture_output=True, text=True, encoding="utf-8", errors="replace", env=env,
        )
        return cls, p.returncode, (p.stdout + p.stderr).strip()

    fails = 0
    with ThreadPoolExecutor(max_workers=max(1, min(jobs, len(gjcs)))) as ex:
        for cls, rc, msg in ex.map(_pack_one, gjcs):
            if rc != 0:
                fails += 1
                print(f"  [FAIL rc={rc}] {cls:20s}: {msg[:240]}")
            else:
                last = [ln.strip() for ln in msg.splitlines() if ln.strip()][-2:]
                print(f"  [OK]   {cls:20s} | {' ; '.join(last)[:120]}")
    if fails:
        gate_desc = f"{min_pool_bytes}B" if min_pool_bytes is not None else "站点默认字节闸"
        raise SystemExit(f"打包未通过：{fails}/{len(gjcs)} 个词池低于字节闸（{gate_desc}）")


def export_shards(files, class_col: str, out_dir: Path, shard_size: int, site_prof: dict = None):
    prof = site_prof or load_site_profile("DE")
    color_cands = list(prof.get("color_column_cands") or ["亚马逊德国站颜色", "颜色", "Color"])
    out_dir.mkdir(parents=True, exist_ok=True)
    meta = []
    for fp in files:
        wb = openpyxl.load_workbook(fp, read_only=True, data_only=True)
        ws = wb.active
        it = ws.iter_rows(values_only=True)
        try:
            hdr = [str(c).strip() if c is not None else "" for c in next(it)]
        except StopIteration:
            wb.close()
            continue
        ix = {h: i for i, h in enumerate(hdr) if h}
        color_col = next((c for c in color_cands if c in ix), None)
        for r in it:
            if not r:
                continue
            def gv(k):
                i = ix.get(k)
                return str(r[i] or "").strip() if (i is not None and i < len(r)) else ""
            sku = gv("SKU")
            if not sku or gv("父SKU"):
                continue
            cv = gv(color_col) if color_col else ""
            meta.append({
                "sku": sku,
                "file": fp.name,
                "class": gv(class_col),
                "multi_color": ("," in cv or "，" in cv),
                "name_cn": gv("产品名称"),
                "title_en": gv("产品标题"),
                "desc": gv("纯文字描述")[:600],
                "material": gv("材质品名"),
                "material_eu": gv("材质大类(EU Material)"),
                "fabric": gv("纤维成分(EU Fabric)"),
                "colors": cv,
                "sizes": gv("尺寸"),
                "weight_g": gv("重量(g)"),
                "dims": f"{gv('长')}x{gv('宽')}x{gv('高')}",
            })
        wb.close()
    (out_dir.parent / "parents_meta.json").write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    sz = max(1, shard_size)
    n_shards = (len(meta) + sz - 1) // sz if meta else 0
    for i in range(n_shards):
        chunk = meta[i * sz:(i + 1) * sz]
        (out_dir / f"shard{i + 1}_meta.json").write_text(
            json.dumps(chunk, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    print(f"[shards] 导出 {len(meta)} 个父体 -> {n_shards} 个分片（每片≤{sz}款）: {out_dir}")


def main():
    ap = argparse.ArgumentParser(description="第 4 步前置一站式准备：分类回写 / 路线B采词 / 并行后台搜索词打包 / 均衡切分片")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--dir", required=True, help="产品表目录（如 <批次>/交付）")
    ap.add_argument("--pattern", default="product_*_03_列.xlsx")
    ap.add_argument("--exclude", default="_备份_")
    ap.add_argument("--class-col", default="分类")
    ap.add_argument("--class-map", default="", help="可选：SKU->分类 JSON，给出即写分类列并校验锚点")
    ap.add_argument("--backup-dir", default="", help="写分类列前的备份目录（默认 <dir>/../工作/_备份_写分类前）")
    ap.add_argument("--pool-dir", default="", help="词池输出/打包目录")
    ap.add_argument("--seeds-json", default="", help="可选：路线 B 种子词 JSON")
    ap.add_argument("--pack", action="store_true", help="对 --pool-dir 下全部 *_gjc.txt 并行执行 250 词打包")
    ap.add_argument("--min-pool-bytes", type=int, default=None,
                    help="可选：显式覆盖词池字节闸（默认交由 pack_250_cells.py 按站点动态计算，DE=230 / JP=420）")
    ap.add_argument("--export-shards", default="", help="可选：输出分片目录（按 --shard-size 切分）")
    ap.add_argument("--shard-size", type=int, default=7, help="每片款数（默认 7，推荐 6-8 降低写稿木桶效应）")
    ap.add_argument("--jobs", type=int, default=4, help="并发线程/进程数（默认 4）")
    a = ap.parse_args()

    site_prof = load_site_profile(a.site)
    site_code = site_prof["code"]
    data_dir = Path(a.dir).resolve()
    files = _list_tables(data_dir, a.pattern, a.exclude)
    if not files:
        raise SystemExit(f"目录未找到匹配产品表: {data_dir} / {a.pattern}")

    if a.class_map:
        cmap = json.loads(Path(a.class_map).read_text(encoding="utf-8-sig"))
        bk = Path(a.backup_dir) if a.backup_dir else (data_dir.parent / "工作" / "_备份_写分类前")
        write_class_column(files, cmap, a.class_col, bk)

    if a.seeds_json:
        if not a.pool_dir:
            raise SystemExit("使用 --seeds-json 必须同时提供 --pool-dir")
        fetch_and_merge_seeds(Path(a.seeds_json), Path(a.pool_dir), a.jobs, site_prof=site_prof)

    if a.pack:
        if not a.pool_dir:
            raise SystemExit("使用 --pack 必须同时提供 --pool-dir")
        pack_pools(Path(a.pool_dir), a.min_pool_bytes, a.jobs, site_code=site_code)

    if a.export_shards:
        export_shards(files, a.class_col, Path(a.export_shards), a.shard_size, site_prof=site_prof)


if __name__ == "__main__":
    main()
