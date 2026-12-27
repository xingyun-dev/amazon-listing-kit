# -*- coding: utf-8 -*-
"""参数化回填文案列 + 关键词/250词列（按表头名追加，写前备份，写后逐列 hash 与锚点签名比对）。

合并自 261223DE 批次 fill_copy_and_kw.py 与 new_copy.py，全部路径/列/词池走参数，
口径数值读 config/口径.yaml。文件被 WPS 占用时立刻报错，不静默另存。

Usage:
  python fill_copy.py --dir <待上架目录> --copy-json <copy_out.json> --bullets-json <bullet_out.json> \
      --pool-dir <词池目录> [--class-col 分类] [--pattern "product_*_03_列.xlsx"] [--exclude "_备份_"] \
      [--backup-dir <备份目录>] [--out-dir <输出目录>] [--strict]
"""
import os
import sys
import glob
import json
import shutil
import argparse
import collections

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
import openpyxl
from lib.copy_rules import (
    COPY_COLS, KW_COLS, TITLE_LO, TITLE_MAX, HL_LO, HL_MAX, BULLET_LO,
    B250_MAX, B250_LO, img_sig, read_table, header_map, is_clean_model_kw, clean_st_tokens,
    get_site_copy_spec, resolve_copy_columns,
)


def load_pool(pool_dir, language="de"):
    """<cls>_gjc.txt + <cls>_250词.xlsx → {cls: (words, cells)}
    优先按表名读取 '250词' Sheet，并跳过表头行（避免多 Sheet 词池把表头/关键词误填进后台搜索词）。
    当 language == "ja" 时保留合法日文汉字，仅跳过明确中文表头关键词与首行明显表头。"""
    import re
    import openpyxl as ox
    cjk_re = re.compile(r"[\u4e00-\u9fff]")
    is_ja = str(language or "de").strip().lower().startswith("ja")
    pools = {}
    for p in sorted(glob.glob(os.path.join(pool_dir, "*_gjc.txt"))):
        cls = os.path.basename(p).replace("_gjc.txt", "")
        with open(p, encoding="utf-8-sig") as fh:
            words = [l.strip() for l in fh if l.strip()]
        x = os.path.join(pool_dir, f"{cls}_250词.xlsx")
        cells = []
        if os.path.exists(x):
            wb = ox.load_workbook(x, read_only=True)
            ws = wb["250词"] if "250词" in wb.sheetnames else wb[wb.sheetnames[0]]
            for row_idx, r in enumerate(ws.iter_rows(min_col=1, max_col=1, values_only=True)):
                if r[0] in (None, ""):
                    continue
                s = str(r[0]).strip()
                sl = s.lower()
                if (not s or "250词" in s or "字节" in s or "关键词" in s
                        or "<=249" in sl or "<=500" in sl or "bytes" in sl):
                    continue
                if row_idx == 0 and sl in ("search terms", "search_terms", "st", "keyword", "keywords", "词串", "検索キーワード"):
                    continue
                if not is_ja and cjk_re.search(s):
                    continue
                cells.append(s)
            wb.close()
        pools[cls] = (words, cells)
    return pools


def load_extra_st(pool_dir, extra_json=""):
    """加载同品类后台 250词 扩展长尾词库（JSON 或 <cls>_st_extra.txt）。"""
    extra = {}
    jpath = extra_json or (os.path.join(pool_dir, "_st_extra.json") if pool_dir else "")
    if jpath and os.path.exists(jpath):
        with open(jpath, encoding="utf-8-sig") as fh:
            raw = json.load(fh)
        if isinstance(raw, dict):
            for k, v in raw.items():
                if isinstance(v, list):
                    extra[str(k).strip()] = [str(x).strip() for x in v if str(x).strip()]
    if pool_dir and os.path.isdir(pool_dir):
        for p in sorted(glob.glob(os.path.join(pool_dir, "*_st_extra.txt"))):
            cls = os.path.basename(p).replace("_st_extra.txt", "")
            with open(p, encoding="utf-8-sig") as fh:
                lines = [l.strip() for l in fh if l.strip()]
            if lines:
                extra.setdefault(cls, []).extend(lines)
    return extra


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--dir", required=True, help="产品表目录")
    ap.add_argument("--copy-json", required=True, help="标题/亮点 JSON（list of {sku,title,highlight}）")
    ap.add_argument("--bullets-json", required=True, help="五点 JSON（list of {sku,bullets,b1..b5}）")
    ap.add_argument("--pool-dir", default="", help="词池目录；给了才回填 关键词/250词")
    ap.add_argument("--extra-st-json", default="", help="可选：高相关后台 250词 扩展词库 JSON（默认自动读词池下 _st_extra.json）")
    ap.add_argument("--min-st-bytes", type=int, default=None, help="可选：强制断言每款 250词 UTF-8 字节 >= 此值（--strict 时按站点动态默认 DE=230 / JP=400，传 0 关闭）")
    ap.add_argument("--class-col", default="分类", help="分类列名")
    ap.add_argument("--pattern", default="product_*_03_列.xlsx")
    ap.add_argument("--exclude", default="_备份_")
    ap.add_argument("--backup-dir", default="", help="备份目录；默认在源表同目录 _备份_回填前/")
    ap.add_argument("--out-dir", default="", help="输出目录；默认原地写回")
    ap.add_argument("--legacy-pool-st", action="store_true", help="退回旧版整类轮询 250词（默认按单 SKU 动态去重打包）")
    ap.add_argument("--strict", action="store_true", help="按 口径.yaml 断言文案长度与 250 词字节")
    ap.add_argument("--jobs", type=int, default=0, help="按表并行进程数（0=自动 min(4, CPU)，1=串行）")
    a = ap.parse_args()

    spec = get_site_copy_spec(a.site)
    site_code = spec["code"]
    lang = spec["language"]
    title_lo, title_max = spec["title_lo"], spec["title_hi"]
    hl_enabled = spec["highlight_enabled"]
    hl_lo, hl_max = spec["hl_lo"], spec["hl_hi"]
    bullet_lo, bullet_hi = spec["bullet_lo"], spec["bullet_hi"]
    b250_max, b250_lo = spec["b250_max"], spec["b250_lo"]
    color_cands = spec["color_cands"]

    with open(a.copy_json, encoding="utf-8-sig") as fh:
        copy_out = {x["sku"]: x for x in json.load(fh)}
    with open(a.bullets_json, encoding="utf-8-sig") as fh:
        bul_out = {x["sku"]: x for x in json.load(fh)}
    if set(copy_out) != set(bul_out):
        raise SystemExit("copy-json 与 bullets-json 的 SKU 集合不一致")
    pools = load_pool(a.pool_dir, language=lang) if a.pool_dir else {}
    extra_st = load_extra_st(a.pool_dir, a.extra_st_json) if pools else {}
    default_copy_cols = spec["copy_cols"]
    target_cols = default_copy_cols + (KW_COLS if pools else [])
    excl = [x.strip() for x in a.exclude.split(",") if x.strip()]
    files = [p for p in sorted(glob.glob(os.path.join(a.dir, a.pattern)))
             if not any(x in os.path.basename(p) for x in excl)]
    if not files:
        raise SystemExit(f"没有匹配的产品表：{a.dir} / {a.pattern}")

    eff_jobs = min(4, max(1, os.cpu_count() or 2)) if a.jobs <= 0 else a.jobs
    if eff_jobs > 1 and len(files) >= 2:
        import subprocess, sys
        from concurrent.futures import ThreadPoolExecutor
        backup_dir = a.backup_dir or os.path.join(a.dir, "_备份_回填前")
        os.makedirs(backup_dir, exist_ok=True)
        if a.out_dir:
            os.makedirs(a.out_dir, exist_ok=True)

        def _run_one(src_path):
            cmd = [
                sys.executable, os.path.abspath(__file__),
                "--site", site_code,
                "--dir", a.dir, "--copy-json", a.copy_json, "--bullets-json", a.bullets_json,
                "--class-col", a.class_col, "--pattern", os.path.basename(src_path),
                "--exclude", a.exclude, "--backup-dir", backup_dir, "--jobs", "1",
            ]
            if a.pool_dir:
                cmd += ["--pool-dir", a.pool_dir]
            if a.extra_st_json:
                cmd += ["--extra-st-json", a.extra_st_json]
            if a.min_st_bytes is not None:
                cmd += ["--min-st-bytes", str(a.min_st_bytes)]
            if a.out_dir:
                cmd += ["--out-dir", a.out_dir]
            if a.legacy_pool_st:
                cmd.append("--legacy-pool-st")
            if a.strict:
                cmd.append("--strict")
            env = dict(os.environ)
            env["PYTHONUTF8"] = "1"
            env.setdefault("PYTHONWARNINGS", "ignore")
            p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
            return os.path.basename(src_path), p.returncode, p.stdout, p.stderr

        print(f"[fill_copy] 并行回填 {len(files)} 张表 (jobs={min(eff_jobs, len(files))})")
        failed = []
        with ThreadPoolExecutor(max_workers=min(eff_jobs, len(files))) as ex:
            for nm, rc, out, err in ex.map(_run_one, files):
                for ln in (out or "").splitlines():
                    if ln.startswith("== "):
                        print(ln)
                if rc != 0:
                    failed.append((nm, rc, (err or out).strip()[:300]))
        if failed:
            for nm, rc, msg in failed:
                print(f"[FAIL] {nm} (exit={rc}): {msg}")
            raise SystemExit(1)
        print("ALL TABLES OK")
        return

    backup_dir = a.backup_dir or os.path.join(a.dir, "_备份_回填前")
    os.makedirs(backup_dir, exist_ok=True)
    report = []
    for src in files:
        name = os.path.basename(src)
        bk = os.path.join(backup_dir, name)
        if not os.path.exists(bk):
            shutil.copy2(src, bk)
        # 锁检测：立刻上报，不静默另存
        try:
            with open(src, "r+b"):
                pass
        except PermissionError:
            raise SystemExit(f"文件被占用，请先关闭 WPS/Excel：{src}")
        if a.out_dir:
            os.makedirs(a.out_dir, exist_ok=True)
        dst = os.path.join(a.out_dir, name) if a.out_dir else src
        if os.path.abspath(dst) != os.path.abspath(bk):
            shutil.copy2(bk, dst)

        h0, rows0 = read_table(bk)
        a0 = img_sig(bk)
        wb = openpyxl.load_workbook(dst)
        ws = wb.active
        hdr = {str(ws.cell(1, c).value).strip(): c for c in range(1, ws.max_column + 1)
               if ws.cell(1, c).value is not None}
        copy_cols = resolve_copy_columns(hdr, site=site_code)
        table_target_cols = copy_cols + (KW_COLS if pools else [])
        nextc = ws.max_column + 1
        for n in table_target_cols:
            if n in hdr:
                continue
            ws.cell(1, nextc, n)
            hdr[n] = nextc
            nextc += 1
        for n in table_target_cols:
            assert n in hdr, (name, n)
        assert len(rows0) == ws.max_row, (name, "row count changed")

        links = set(copy_out)
        if "SKU" not in hdr or "父SKU" not in hdr:
            raise SystemExit(f"{name}: 缺少 SKU 或 父SKU 列")
        sku_col, psku_col = hdr["SKU"], hdr["父SKU"]
        link_rows = collections.OrderedDict()
        for r in range(2, ws.max_row + 1):
            sku = str(ws.cell(r, sku_col).value or "").strip()
            psk = str(ws.cell(r, psku_col).value or "").strip()
            link = sku if sku in links else (psk if psk in links else None)
            if link is None:
                raise SystemExit(f"{name} row {r}: 无法映射 SKU={sku} 父SKU={psk}")
            link_rows.setdefault(link, []).append(r)

        cls_counter = collections.Counter()
        exp = {}
        for link, rows in link_rows.items():
            cp, bl = copy_out[link], bul_out[link]
            hl_val = cp.get("highlight") or ""
            vals = [cp["title"], hl_val, bl["bullets"]] + [bl[f"b{i}"] for i in range(1, 6)]
            # 识别该大链接是否为多色父体（防止 Modellname 写入具体颜色词）
            is_multi_color = False
            color_col = next((c for c in color_cands if c in hdr), None)
            if color_col:
                for rr in rows:
                    if not str(ws.cell(rr, psku_col).value or "").strip():
                        cv = str(ws.cell(rr, hdr[color_col]).value or "").strip()
                        is_multi_color = ("," in cv or "，" in cv)
                        break
            # 按父体 SKU 动态生成洁净后台搜索词（仅排除本款自己标题+亮点已覆盖词根）
            sku_st = None
            clean_words_by_cls = {}
            if pools and not a.legacy_pool_st:
                if a.class_col not in hdr:
                    raise SystemExit(f"{name}: 缺少分类列 {a.class_col!r}")
                p_cls = str(ws.cell(rows[0], hdr[a.class_col]).value or "").strip()
                if p_cls not in pools:
                    raise SystemExit(f"{name} row {rows[0]}: 未知分类 {p_cls!r}")
                p_words, _ = pools[p_cls]
                extra_words = list(extra_st.get(p_cls, [])) + list(extra_st.get("_default", []))
                # 后台 Search Terms 无论单色/多色均剔除具体颜色词与裸尺码，防误匹配
                sku_st = clean_st_tokens(
                    p_words,
                    exclude_text=cp["title"] + (" " + hl_val if hl_val else ""),
                    max_bytes=b250_max,
                    strip_colors_sizes=True,
                    extra_words=extra_words,
                    target_min_bytes=(b250_lo if a.min_st_bytes is None else a.min_st_bytes),
                    language=lang,
                )
            for r in rows:
                kw = c250 = None
                if pools:
                    if a.class_col not in hdr:
                        raise SystemExit(f"{name}: 缺少分类列 {a.class_col!r}")
                    cls = str(ws.cell(r, hdr[a.class_col]).value or "").strip()
                    if cls not in pools:
                        raise SystemExit(f"{name} row {r}: 未知分类 {cls!r}")
                    words, cells = pools[cls]
                    if cls not in clean_words_by_cls:
                        cw = [w for w in words if is_clean_model_kw(w, multi_color=is_multi_color, language=lang)]
                        clean_words_by_cls[cls] = cw or words
                    kw_pool = clean_words_by_cls[cls]
                    i = cls_counter[cls]
                    cls_counter[cls] += 1
                    kw = kw_pool[i % len(kw_pool)] if kw_pool else None
                    if not a.legacy_pool_st and sku_st is not None:
                        c250 = sku_st
                    else:
                        c250 = cells[i % len(cells)] if cells else None
                exp[r] = (vals, kw, c250)
                for n, v in zip(copy_cols, vals):
                    ws.cell(r, hdr[n], v)
                if pools:
                    ws.cell(r, hdr["关键词"], kw)
                    ws.cell(r, hdr["250词"], c250)
        # ---------- 写前严格断言（先检再落盘，避免校验失败覆写污染目标表） ----------
        if a.strict:
            pre_t = [len(exp[r][0][0]) for r in exp]
            pre_h = [len(exp[r][0][1]) for r in exp]
            pre_b = [len(x) for r in exp for x in exp[r][0][3:8]]
            assert min(pre_t) >= title_lo and max(pre_t) <= title_max, (name, f"标题越界 ({title_lo}..{title_max})")
            if hl_enabled:
                assert min(pre_h) >= hl_lo and max(pre_h) <= hl_max, (name, f"亮点越界 ({hl_lo}..{hl_max})")
            assert min(pre_b) >= bullet_lo and max(pre_b) <= bullet_hi, (name, f"五点越界 ({bullet_lo}..{bullet_hi})")
            if pools:
                pre_st = [len(str(exp[r][2] or "").encode("utf-8")) for r in exp]
                assert max(pre_st) <= b250_max, (name, f"250词超字节: {max(pre_st)} > {b250_max}")
                eff_min_st = b250_lo if a.min_st_bytes is None else a.min_st_bytes
                if eff_min_st > 0:
                    assert min(pre_st) >= eff_min_st, (name, f"250词低于下限: {min(pre_st)}B < {eff_min_st}B")
        wb.save(dst)
        wb.close()

        # ---------- 写后校验 ----------
        h2, rows2 = read_table(dst)
        idx2 = header_map(h2)
        assert h2[:len(h0)] == h0, (name, "原表头变化")
        assert len(rows2) == len(rows0), (name, "行数变化")
        i0 = header_map(h0)
        diff_old = diff_copy = diff_kw = 0
        lens_t, lens_h, lens_b, b250 = [], [], [], []
        for i in range(1, len(rows2)):
            r0, r2 = rows0[i], rows2[i]
            for n in i0:
                if n not in table_target_cols and r0[i0[n]] != r2[idx2[n]]:
                    diff_old += 1
            vals, kw, c250 = exp[i + 1]
            got = [r2[idx2[n]] if r2[idx2[n]] is not None else "" for n in copy_cols]
            if got != vals:
                diff_copy += 1
            if pools and (r2[idx2["关键词"]] != kw or r2[idx2["250词"]] != c250):
                diff_kw += 1
            lens_t.append(len(got[0])); lens_h.append(len(got[1])); lens_b += [len(x) for x in got[3:8]]
            if pools:
                b250.append(len(str(r2[idx2["250词"]] or "").encode("utf-8")))
        a1 = img_sig(dst)
        assert diff_old == 0 and diff_copy == 0 and diff_kw == 0, (name, diff_old, diff_copy, diff_kw)
        assert a0 == a1, (name, "浮动图片锚点变化", a0[1], a1[1])
        if a.strict:
            assert min(lens_t) >= title_lo and max(lens_t) <= title_max, (name, f"标题越界 ({title_lo}..{title_max})")
            if hl_enabled:
                assert min(lens_h) >= hl_lo and max(lens_h) <= hl_max, (name, f"亮点越界 ({hl_lo}..{hl_max})")
            assert min(lens_b) >= bullet_lo and max(lens_b) <= bullet_hi, (name, f"五点越界 ({bullet_lo}..{bullet_hi})")
            if pools:
                assert max(b250) <= b250_max, (name, f"250词超字节: {max(b250)} > {b250_max}")
                if a.min_st_bytes is None:
                    eff_min_st = b250_lo if a.strict else 0
                else:
                    eff_min_st = a.min_st_bytes
                if eff_min_st > 0:
                    assert min(b250) >= eff_min_st, (name, f"250词低于下限: {min(b250)}B < {eff_min_st}B")
        st_info = f" | st_bytes={min(b250)}..{max(b250)}(avg {sum(b250)/len(b250):.1f})" if b250 else ""
        report.append((name, len(rows2) - 1, len(link_rows), a1[1], max(b250) if b250 else 0))
        print(f"== {name}: rows={len(rows2)-1} links={len(link_rows)} | old_diff={diff_old} "
              f"copy_diff={diff_copy} kw_diff={diff_kw} | anchors={a1[1]} equal={a0==a1}{st_info}")
    print("ALL TABLES OK")
    for x in report:
        print(" ", x)


if __name__ == "__main__":
    main()
