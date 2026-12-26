#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""交付门禁 gate.py（flash v2.18 并行加速版）：一份命令跑完「模板 → 可上传交付」全部硬检查。

把原先靠人肉按顺序敲的六件事收拢成一个入口，逐模板出 PASS/FAIL 矩阵：
  1) 写后静态断言      lib/assert_filled.py（列定位/价格/双邮箱/SKU/99022/90193/R02b/划线价/URL/variation_theme/枚举/VAR_DUP）
  2) 父子结构硬断言    assert_parents_match.py（模板父子集合 ↔ 产品表大链接）
  3) 本地预检          vendor/precheck_flatfile.py --fail-on-blocker（BLOCKER=0）
  4) 红框批量公式终检  red_frame_fast.py --positive-control（REDCOUNT=0 且阳性对照 PASS）
  5) SKU 绑定表        gen_sku_map.py（扫全交付目录，与全部模板交叉校验 0 未命中）
  6) 交付占用体检      check_locks.py（文件可独占打开、无 ~$ 锁文件）

并行加速策略：
  - quick/standard/full 档下，互不冲突的纯 Python 检查（写后断言、父子结构、本地预检、
    SKU 绑定表、占用体检）通过线程池并行启动独立子进程并发执行，大幅压缩端到端墙钟耗时。
  - 单模板仅读 1 次即同时完成写后断言与贡献 SKU 集合提取（避免重复解压读盘）。
  - 失败时自动附带可执行的修复建议。

源表自动识别：按模板 Vorlage 的贡献SKU ↔ 交付目录各产品表 `自定义SKU` 求交集，
覆盖模板全部 SKU 的候选表即为该模板的源表（可用 --map 显式覆盖）。
只读模板与产品表；报告/绑定表写到 --out-dir（默认与模板同目录），不改模板本体。

档位：
  quick     1)+2)+6)（仅预览，不可直接上传）
  standard  1)+2)+3)+5)+6)（默认，5 项纯 Python 全平台通用，可交付上传；建议人工抽查红框）
  full      全部（可选增强，仅在用户明确要求时运行；含 Windows COM 红框 + 阳性对照）

退出码：0 = 全部 PASS 且可交付上传（standard/full 档）；1 = 有 FAIL；2 = 其余 PASS 但有跳过项
（仅在显式请求 full 档且非 Windows 上缺少 Excel/WPS COM 时触发，矩阵标 SKIP）。
"""
import argparse
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

HERE = Path(__file__).resolve().parent
VENDOR = HERE / "vendor"
PY = sys.executable
IS_WIN = os.name == "nt"
sys.path.insert(0, str(HERE))

import openpyxl  # noqa: E402
from lib.site_profile import get_site_code, get_color_cands  # noqa: E402

FIX_HINTS = {
    "写后断言": "检查填表器输出与映射：若为 99022 清空父体 *_size#1.*；若为 R02b 将 Monate 子体年龄组改 Kleinkind/Baby；若为划线价倒挂调高 list_price；若为 GPSR/URL/variation_theme 补齐并重跑 fill_template*.py。",
    "父子结构": "核对源表『父SKU / 自定义父SKU』与模板 Eltern/Kind 关系：禁止擅自拆大链接，确认 --src-dir 指向最新交付目录，必要时用 --map 显式指定源表。",
    "本地预检": "打开 <out-dir>/<模板>_预检报告.xlsx「明细」页，逐条修复 BLOCKER（或上传后参考 fix_flatfile_errors.py 修复 90193/99022），再重跑 gate.py。",
    "红框终检(含阳性对照)": "检查 <out-dir>/红框复核日志.txt 的 REDCOL/CELL 列表，按模板条件格式补齐子体必填列（父体骨架尺码组禁乱填防 99022）。",
    "SKU绑定表": "确认 --waitdir 指向含最终『自定义SKU』的产品表目录（默认 --src-dir，不要混入旧版待上架副本），确保模板每个贡献 SKU 均在产品表中存在。",
    "占用体检": "关闭报告中列出的 WPS/Excel 窗口或移除确认已关闭后的 ~$ 锁文件（严禁强杀用户常驻 WPS 进程），再重跑 gate.py。",
}

# 单次打开模板 simultaneously 跑写后断言 + 提取贡献 SKU 集合（供源表自动识别，省掉二次读盘）
_ASSERT_AND_SKUS_CODE = r"""
import json, sys, pathlib
sys.path.insert(0, sys.argv[1])
from lib.assert_filled import (
    assert_filled, FilledTemplateError
)
from lib.site_profile import resolve_sheet_name
from openpyxl import load_workbook

p = sys.argv[2]
out_json = sys.argv[3]
site_code = sys.argv[4] if len(sys.argv) > 4 and sys.argv[4] else None
res = {"ok": False, "info": None, "errors": [], "skus": []}
try:
    info = assert_filled(p, include_skus=True, site=site_code)
    res["skus"] = info.pop("skus", [])
    res["ok"] = True
    res["info"] = info
except FilledTemplateError as e:
    res["errors"] = [str(x) for x in e.errors]
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
        sname = resolve_sheet_name(wb.sheetnames, "template", site=site_code)
        ws = wb[sname] if sname else wb.worksheets[0]
        col = None
        skus = set()
        for i, row in enumerate(ws.iter_rows(values_only=True), 1):
            if i <= 10 and col is None:
                for c, v in enumerate(row, 1):
                    if "contribution_sku" in str(v or ""):
                        col = c
                        break
                continue
            if i >= 7 and col and col <= len(row) and row[col - 1]:
                skus.add(str(row[col - 1]).strip())
        wb.close()
        res["skus"] = sorted(skus)
    except Exception:
        pass
except Exception as e:
    res["errors"] = [f"异常: {e}"]
pathlib.Path(out_json).write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
"""


def short(name):
    s = re.sub(r"^上架模板_", "", name)
    s = re.sub(r"\.xlsm$", "", s)
    s = re.sub(r"_[0-9]+父体$", "", s)
    return s


def index_sources(src_dir, site=None):
    """交付目录产品表 -> 自定义SKU 集合（剔除被合并的逗号空壳汇总行）。只要 product_*.xlsx，排除备份/锁文件。"""
    color_cands = list(get_color_cands(site=site)) + ["亚马逊德国站颜色", "颜色"]
    idx = {}
    for p in sorted(glob.glob(os.path.join(src_dir, "product_*.xlsx"))):
        b = os.path.basename(p)
        if b.startswith("~$") or "_备份_" in b:
            continue
        wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = ws.iter_rows(values_only=True)
        try:
            hdr = [str(h).strip() if h is not None else "" for h in next(rows)]
        except StopIteration:
            wb.close()
            continue
        if "自定义SKU" not in hdr:
            wb.close()
            continue
        ci = hdr.index("自定义SKU")
        pi = hdr.index("父SKU") if "父SKU" in hdr else -1
        col_i = next((hdr.index(k) for k in color_cands if k in hdr), -1)
        sz_i = hdr.index("尺寸") if "尺寸" in hdr else -1
        s = set()
        for r in rows:
            if r is None or ci >= len(r) or r[ci] in (None, ""):
                continue
            par = str(r[pi]).strip() if (0 <= pi < len(r) and r[pi] not in (None, "")) else ""
            if par:
                cv = str(r[col_i]).strip() if (0 <= col_i < len(r) and r[col_i] not in (None, "")) else ""
                sv = str(r[sz_i]).strip() if (0 <= sz_i < len(r) and r[sz_i] not in (None, "")) else ""
                if ("," in cv or "，" in cv or "," in sv or "，" in sv):
                    continue
            s.add(str(r[ci]).strip())
        wb.close()
        if s:
            idx[p] = s
    return idx


def resolve_sources(skus, idx, override, src_dir):
    """返回 (源表路径列表, 覆盖情况说明, ok)。无 override 时用最小贪心集合覆盖，防跨表偶然撞车 SKU 拉入无关大表。"""
    if override:
        paths = [f if os.path.isabs(f) else os.path.join(src_dir, f) for f in override]
        if not all(os.path.exists(p) for p in paths):
            return [], "override 里有找不到的源表: %s" % override, False
    else:
        uncovered = set(skus)
        remaining = dict(idx)
        paths = []
        while uncovered and remaining:
            best_p, best_hit = None, 0
            for p, s in sorted(remaining.items()):
                hit = len(s & uncovered)
                if hit > best_hit:
                    best_p, best_hit = p, hit
                elif hit == best_hit and hit > 0 and best_p is not None:
                    # 同命中数时优先选自身冗余最少（更贴合）的表
                    if len(s) < len(remaining[best_p]):
                        best_p = p
            if best_hit == 0:
                break
            paths.append(best_p)
            uncovered -= remaining.pop(best_p)
        paths.sort()
    union = set()
    for p in paths:
        union |= idx.get(p, set())
    missing = skus - union
    if not paths:
        return [], "找不到任何源表（交付目录里没有与模板 SKU 有交集的产品表）", False
    if missing:
        return paths, "源表未覆盖 %d 个模板SKU: %s" % (len(missing), sorted(missing)[:6]), False
    note = " + ".join(os.path.basename(p) for p in paths)
    return paths, note, True


def run_cmd(cmd, cwd=None, timeout=900):
    t0 = time.perf_counter()
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env.setdefault("PYTHONWARNINGS", "ignore")
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", cwd=cwd, env=env, timeout=timeout)
    return p.returncode, (p.stdout or "") + ("\n" + p.stderr if p.stderr else ""), time.perf_counter() - t0


def _safe_tag(name):
    return re.sub(r"[^A-Za-z0-9_]+", "_", name)[:40]


def main():
    ap = argparse.ArgumentParser(description="交付门禁：一键并行跑完交付前全部硬检查")
    ap.add_argument("--tpl-dir", required=True, help="上架模板目录（*.xlsm）")
    ap.add_argument("--src-dir", required=True, help="交付产品表目录（product_*_03_列.xlsx）")
    ap.add_argument("--waitdir", default="", help="绑定表扫描目录（默认 = --src-dir 交付目录；待上架目录常有旧版副本，要扫它须显式给）")
    ap.add_argument("--out-dir", default="", help="报告/预检/绑定表输出目录（默认与模板同目录）")
    ap.add_argument("--batch", default="", help="批次名（默认取 src-dir 上一级目录名）")
    ap.add_argument("--tier", choices=("quick", "standard", "full"), default="standard",
                    help="检查档位：quick=预览 / standard=默认5项纯Python可上传 / full=可选含Windows红框终检")
    ap.add_argument("--map", default="", help="显式指定 模板->源表 映射 JSON：{\"模板文件名或前缀\": [\"源表名\", ...]}")
    ap.add_argument("--workers", type=int, default=4, help="红框终检并发（默认 4）")
    ap.add_argument("--jobs", type=int, default=0, help="纯 Python 检查并发数（默认自动 min(8, max(2, CPU))）")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml[\"站点\"]）")
    ap.add_argument("--skip-red-frame", action="store_true", help="仅调试：full 档下跳过红框")
    a = ap.parse_args()

    site_code = get_site_code(explicit=a.site or None)
    wall_start = time.perf_counter()
    tpl_dir = os.path.abspath(a.tpl_dir)
    src_dir = os.path.abspath(a.src_dir)
    out_dir = os.path.abspath(a.out_dir) if a.out_dir else tpl_dir
    batch = a.batch or Path(src_dir).parent.name or "batch"
    waitdir = os.path.abspath(a.waitdir) if a.waitdir else src_dir
    os.makedirs(out_dir, exist_ok=True)

    tpls = sorted(p for p in glob.glob(os.path.join(tpl_dir, "*.xlsm"))
                  if not os.path.basename(p).startswith("~$")
                  and "POSITIVE_CONTROL" not in os.path.basename(p))
    if not tpls:
        raise SystemExit("模板目录里没有 .xlsm: %s" % tpl_dir)
    names = [os.path.basename(p) for p in tpls]
    sh = {n: short(n) for n in names}
    jobs = a.jobs if a.jobs > 0 else min(4, max(2, os.cpu_count() or 4))

    print(f"[gate] 批次 {batch} | 站点 {site_code} | 档位 {a.tier} | 模板 {len(tpls)} 份 | 并行度 {jobs} | 待上架 {waitdir}")
    print("[gate] 模板: " + " | ".join(sh[n] for n in names))

    override_all = json.loads(Path(a.map).read_text(encoding="utf-8")) if a.map else {}
    tmpd = tempfile.mkdtemp(prefix="gate_")

    r_filled = {}
    tpl_sku_map = {}
    r_parents = {}
    src_used = {}
    r_pre = {}
    res_smap = None
    res_locks = None

    sec_filled = sec_parents = sec_pre = sec_smap = sec_locks = 0.0
    t_filled_start = t_parents_start = t_pre_start = 0.0
    t_filled_end = t_parents_end = t_pre_end = 0.0

    def task_filled(n, p):
        jf = os.path.join(tmpd, f"filled_{_safe_tag(n)}.json")
        cmd = [PY, "-c", _ASSERT_AND_SKUS_CODE, str(HERE), p, jf, site_code]
        rc, out, secs = run_cmd(cmd)
        if not os.path.exists(jf):
            return n, {"ok": False, "detail": f"写后断言子进程异常 rc={rc}: {out.strip()[-200:]}"}, set(), secs
        data = json.loads(Path(jf).read_text(encoding="utf-8"))
        skus = set(data.get("skus", []))
        if data.get("ok"):
            info = data["info"]
            sg = (" / 单品 %d" % info["singles"]) if info.get("singles") else ""
            w_cnt = len(info.get("warnings") or [])
            w_tag = f" [WARN {w_cnt}]" if w_cnt else ""
            det = "%d 行（父 %d / 子 %d%s | GPSR %s / %s）%s" % (
                info["rows"], info["parents"], info["children"], sg,
                info.get("gpsr_dsa_coverage", "-"), info.get("gpsr_maker_coverage", "-"), w_tag)
            return n, {"ok": True, "detail": det, "warnings": info.get("warnings") or []}, skus, secs
        errs = data.get("errors") or ["未知错误"]
        return n, {"ok": False, "detail": "; ".join(str(x) for x in errs[:4])}, skus, secs

    def task_precheck(n, p):
        rep = os.path.join(out_dir, Path(p).stem + "_预检报告.xlsx")
        cmd = [PY, str(VENDOR / "precheck_flatfile.py"), "--tpl", p,
               "--site", site_code, "--report", rep, "--fail-on-blocker"]
        rc, out, secs = run_cmd(cmd)
        m = re.search(r"BLOCKER\s+(\d+)\s*/\s*WARN\s+(\d+)\s*/\s*INFO\s+(\d+)", out)
        if m:
            b, w, i = int(m.group(1)), int(m.group(2)), int(m.group(3))
            return n, {"ok": rc == 0 and b == 0, "detail": f"BLOCKER {b} / WARN {w} / INFO {i}"}, secs
        return n, {"ok": False, "detail": f"预检无摘要输出 rc={rc}: {out.strip()[-160:]}"}, secs

    def task_parents(n, p, paths):
        jf = os.path.join(tmpd, f"parents_{_safe_tag(n)}.json")
        cmd = [PY, str(HERE / "assert_parents_match.py"), "--tpl", p, "--site", site_code, "--json", jf]
        for s in paths:
            cmd += ["--src", s]
        rc, out, secs = run_cmd(cmd)
        try:
            res = json.loads(Path(jf).read_text(encoding="utf-8"))
            det = "模板 %d父/%d子 ↔ 源表 %d父/%d子（空壳行 %d 豁免）" % (
                res["tpl_parents"], res["tpl_children"], res["exp_parents"],
                res["exp_children"], res.get("skipped_summary_rows", 0))
            if not res["ok"]:
                det = " | ".join((res["problems"] + res["diffs"])[:4])
            return n, {"ok": res["ok"] and rc == 0, "detail": det}, secs
        except Exception:  # noqa: BLE01
            return n, {"ok": False, "detail": f"断言脚本异常 rc={rc}: {out.strip()[-200:]}"}, secs

    def task_skumap():
        smap = os.path.join(out_dir, "ImportSkuMap_%s_全部_已填.xlsx" % batch)
        cmd = [PY, str(HERE / "gen_sku_map.py"), "--waitdir", waitdir,
               "--out", smap, "--batch", batch]
        for p in tpls:
            cmd += ["--tpl", p]
        rc, out, secs = run_cmd(cmd)
        m = re.search(r"未命中\s*(\d+)", out)
        miss = int(m.group(1)) if m else -1
        kept = re.search(r"保留\s*(\d+)", out)
        ok = (rc == 0 and miss == 0)
        det = ("保留 %s 行，未命中 %d" % (kept.group(1) if kept else "?", miss if miss >= 0 else -1)
               if m else f"绑定表脚本异常 rc={rc}: {out.strip()[-200:]}")
        return {"ok": ok, "detail": det, "secs": secs}

    def task_locks():
        jf = os.path.join(tmpd, "locks.json")
        cmd = [PY, str(HERE / "check_locks.py"), "--dir", tpl_dir, "--json", jf]
        if os.path.normcase(out_dir) != os.path.normcase(tpl_dir):
            cmd += ["--dir", out_dir]
        rc, out, secs = run_cmd(cmd)
        try:
            lk = json.loads(Path(jf).read_text(encoding="utf-8"))
            bad = [r["file"] for r in lk["rows"] if r["state"] != "FREE"]
            ok = (lk["bad"] == 0 and rc == 0)
            det = "文件 %d / 可读写 %d / 占用 %d / 锁文件 %d%s" % (
                lk["total"], lk["free"], lk["total"] - lk["free"],
                len([r for r in lk["rows"] if r["kind"] == "lock"]),
                ("；问题: " + ", ".join(bad[:4])) if bad else "")
            return {"ok": ok, "detail": det, "secs": secs}
        except Exception:  # noqa: BLE01
            return {"ok": False, "detail": f"体检脚本异常 rc={rc}: {out.strip()[-200:]}", "secs": secs}

    try:
        # ---------- 纯 Python 检查全并行调度 ----------
        with ThreadPoolExecutor(max_workers=jobs) as ex:
            fut_idx = ex.submit(index_sources, src_dir, site_code)
            t_filled_start = time.perf_counter()
            futs_filled = {ex.submit(task_filled, n, p): n for n, p in zip(names, tpls)}
            futs_pre = {}
            if a.tier in ("standard", "full"):
                t_pre_start = time.perf_counter()
                futs_pre = {ex.submit(task_precheck, n, p): n for n, p in zip(names, tpls)}
            fut_smap = ex.submit(task_skumap) if a.tier in ("standard", "full") else None
            # 占用体检使用 CreateFileW(FILE_SHARE_NONE) 独占打开探测，不可与读模板线程并发，统一在波次结束后运行
            fut_locks = None

            # 先收齐写后断言与源表索引，立即动态提交对应模板的父子结构断言
            idx = None
            futs_parents = {}
            pending = set(futs_filled) | set(futs_pre) | {fut_idx}
            if fut_smap:
                pending.add(fut_smap)
            if fut_locks:
                pending.add(fut_locks)

            def maybe_submit_parents():
                if idx is None:
                    return
                for n, p in zip(names, tpls):
                    if n in futs_parents or n in r_parents or n not in tpl_sku_map:
                        continue
                    ov = override_all.get(n) or override_all.get(Path(n).stem)
                    paths, note, ok = resolve_sources(tpl_sku_map[n], idx, ov, src_dir)
                    src_used[n] = note
                    if not ok:
                        r_parents[n] = {"ok": False, "detail": note}
                        continue
                    nonlocal t_parents_start
                    if t_parents_start == 0.0:
                        t_parents_start = time.perf_counter()
                    fp = ex.submit(task_parents, n, p, paths)
                    futs_parents[n] = fp
                    pending.add(fp)

            while pending:
                done_set = next(iter(as_completed(pending)))
                pending.remove(done_set)
                if done_set is fut_idx:
                    idx = fut_idx.result()
                    maybe_submit_parents()
                elif done_set in futs_filled:
                    n, info, skus, _ = done_set.result()
                    r_filled[n] = info
                    tpl_sku_map[n] = skus
                    t_filled_end = time.perf_counter()
                    maybe_submit_parents()
                elif done_set in futs_pre:
                    n, info, _ = done_set.result()
                    r_pre[n] = info
                    t_pre_end = time.perf_counter()
                elif done_set is fut_smap:
                    res_smap = done_set.result()
                    sec_smap = res_smap["secs"]
                elif done_set is fut_locks:
                    res_locks = done_set.result()
                    sec_locks = res_locks["secs"]
                else:
                    n, info, _ = done_set.result()
                    r_parents[n] = info
                    t_parents_end = time.perf_counter()

        sec_filled = max(0.0, t_filled_end - t_filled_start)
        sec_parents = max(0.0, t_parents_end - t_parents_start) if t_parents_start else 0.0
        sec_pre = max(0.0, t_pre_end - t_pre_start) if t_pre_start else 0.0

        checks = [
            {"name": "写后断言", "scope": "per", "rows": r_filled, "secs": sec_filled,
             "ok": all(r_filled[n]["ok"] for n in names)},
            {"name": "父子结构", "scope": "per", "rows": r_parents, "secs": sec_parents,
             "ok": all(r_parents[n]["ok"] for n in names)},
        ]
        if a.tier in ("standard", "full"):
            checks.append({"name": "本地预检", "scope": "per", "rows": r_pre,
                           "secs": sec_pre, "ok": all(r_pre[n]["ok"] for n in names)})

        # ---------- 4) 红框批量公式终检（整批一次，含阳性对照） ----------
        if a.tier == "full" and not a.skip_red_frame and not IS_WIN:
            r_red = {n: {"ok": True, "detail": "SKIP（非 Windows，红框依赖 Excel/WPS COM，须在 Windows 上补跑 full）"}
                     for n in names}
            checks.append({"name": "红框终检(含阳性对照)", "scope": "per", "rows": r_red, "secs": 0.0,
                           "ok": True, "skipped": True, "batch_detail": f"SKIPPED（当前系统 {sys.platform}）"})
        elif a.tier == "full" and not a.skip_red_frame:
            t0 = time.perf_counter()
            log = os.path.join(out_dir, "红框复核日志.txt")
            cmd = [PY, str(HERE / "red_frame_fast.py")]
            for p in tpls:
                cmd += ["--path", p]
            cmd += ["--site", site_code, "--workers", str(a.workers), "--positive-control", "--out", log]
            rc, out, _ = run_cmd(cmd, timeout=1800)
            r_red = {}
            blocks = re.split(r"(?m)^=== ", out)
            for blk in blocks[1:]:
                first = blk.splitlines()[0].strip()
                m = re.search(r"CHECKED_ROWS=(\d+)\s+REDCOUNT=(\d+)", blk)
                if m and first in names:
                    r_red[first] = {"ok": int(m.group(2)) == 0,
                                    "detail": f"REDCOUNT={m.group(2)} / 检查 {m.group(1)} 行"}
            for n in names:
                r_red.setdefault(n, {"ok": False, "detail": f"日志里没找到该模板段（rc={rc}）"})
            ms = re.search(r"RED_FRAME_SUMMARY files=(\d+) checked_rows=(\d+) total_red=(\d+) wall=([\d.]+)s", out)
            mpc = re.search(r"POSITIVE_CONTROL col=(\S+) rows=(\[.*?\]) expect=2 got=(\d+) (PASS|FAIL)",
                            out.replace("\n", " "))
            pc_ok = bool(mpc and mpc.group(4) == "PASS")
            total_ok = (rc == 0 and pc_ok and all(v["ok"] for v in r_red.values()))
            if ms:
                detail = f"总 {ms.group(2)} 行 / REDCOUNT={ms.group(3)}；阳性对照 " + (
                    f"PASS got={mpc.group(3)}" if mpc else "未产出")
            else:
                detail = f"红框脚本异常 rc={rc}: {out.strip()[-200:]}"
            checks.append({"name": "红框终检(含阳性对照)", "scope": "per", "rows": r_red,
                           "secs": time.perf_counter() - t0, "ok": total_ok,
                           "batch_detail": detail, "pc_ok": pc_ok})

        if a.tier in ("standard", "full"):
            checks.append({"name": "SKU绑定表", "scope": "batch",
                           "ok": res_smap["ok"], "secs": sec_smap, "detail": res_smap["detail"]})

        # standard/full 下最后跑占用体检，覆盖新生成的预检报告与绑定表
        if res_locks is None:
            res_locks = task_locks()
            sec_locks = res_locks["secs"]
        checks.append({"name": "占用体检", "scope": "batch",
                       "ok": res_locks["ok"], "secs": sec_locks, "detail": res_locks["detail"]})

        # ---------- 汇总输出 ----------
        all_ok = all(c["ok"] for c in checks)
        skipped_names = [c["name"] for c in checks if c.get("skipped")]
        wall_secs = time.perf_counter() - wall_start
        sum_secs = sum(c["secs"] for c in checks)

        print(f"\n[gate] ===== 交付门禁矩阵（档位 {a.tier}） =====")
        for c in checks:
            if c["scope"] == "per":
                cells = [f"{sh[n]}={'SKIP' if c.get('skipped') else ('PASS' if c['rows'][n]['ok'] else 'FAIL')}" for n in names]
                print(f"  {c['name']:<16} {c['secs']:5.1f}s  " + "  ".join(cells))
                for n in names:
                    print(f"      - {sh[n]:<22} {c['rows'][n]['detail']}")
                if c.get("batch_detail"):
                    print(f"      - 汇总: {c['batch_detail']}")
            else:
                print(f"  {c['name']:<16} {c['secs']:5.1f}s  {'PASS' if c['ok'] else 'FAIL'}  {c.get('detail', '')}")

        deliverable = bool(all_ok and not skipped_names and a.tier in ("standard", "full"))
        if all_ok and skipped_names:
            print(f"[gate] 结论: 其余全部 PASS，但有跳过项 {'、'.join(skipped_names)}（墙钟 {wall_secs:.1f}s / 分项累计 {sum_secs:.1f}s）")
            print("[gate] ⚠ 你显式请求了红框终检，但当前非 Windows 系统无法执行 COM 检查（退出码 2）；可改用 standard 档交付或在 Windows 补跑 full")
        elif all_ok and a.tier == "quick":
            print(f"[gate] 结论: quick 档全部 PASS（仅供预览，上传前请补跑 standard 档；墙钟 {wall_secs:.1f}s / 分项累计 {sum_secs:.1f}s）")
        elif all_ok and a.tier == "standard":
            print(f"[gate] 结论: 5 项标准门禁全部 PASS，可交付上传（墙钟 {wall_secs:.1f}s / 分项累计 {sum_secs:.1f}s）")
            print("[gate] 提示: 默认已跳过红框终检；建议用 Excel/WPS 打开抽查有无红框（大表或首次新品类/新站点可显式加 --tier full 补跑红框）")
        else:
            print(f"[gate] 结论: {'全部 PASS，可交付上传' if all_ok else '有 FAIL，不可交付'}（墙钟 {wall_secs:.1f}s / 分项累计 {sum_secs:.1f}s）")

        fail_fixes = []
        if not all_ok:
            print("[gate] 失败项与修复建议：")
            for c in checks:
                if c["ok"]:
                    continue
                hint = FIX_HINTS.get(c["name"], "查看对应日志或报告定位并修复。")
                fail_fixes.append({"check": c["name"], "hint": hint})
                if c["scope"] == "per":
                    for n in names:
                        if not c["rows"][n]["ok"]:
                            print(f"   - {c['name']} / {sh[n]}: {c['rows'][n]['detail']}")
                    if all(c["rows"][n]["ok"] for n in names):
                        print(f"   - {c['name']}: {c.get('batch_detail', '整批级判定未过')}")
                else:
                    print(f"   - {c['name']}: {c.get('detail', '')}")
                print(f"     建议: {hint}")

        jchecks = []
        for c in checks:
            jc = {"name": c["name"], "ok": c["ok"], "secs": round(c["secs"], 2)}
            if c["scope"] == "per":
                jc["rows"] = {sh[n]: c["rows"][n] for n in names}
                if c.get("batch_detail"):
                    jc["batch_detail"] = c["batch_detail"]
            else:
                jc["detail"] = c.get("detail", "")
            jchecks.append(jc)
        rep = {
            "batch": batch, "site": site_code, "tier": a.tier, "when": time.strftime("%Y-%m-%d %H:%M:%S"),
            "tpl_dir": tpl_dir, "src_dir": src_dir, "waitdir": waitdir, "out_dir": out_dir,
            "templates": {n: {"short": sh[n], "sources": src_used.get(n, "")} for n in names},
            "all_pass": all_ok, "skipped": skipped_names,
            "deliverable": deliverable,
            "total_secs": round(wall_secs, 2),
            "sum_secs": round(sum_secs, 2),
            "jobs": jobs,
            "checks": jchecks,
            "fix_hints": fail_fixes,
        }
        jpath = os.path.join(out_dir, f"交付门禁_{batch}.json")
        Path(jpath).write_text(json.dumps(rep, ensure_ascii=False, indent=1), encoding="utf-8")

        if all_ok:
            if skipped_names:
                verdict = "除跳过项外全部 PASS（显式请求红框终检但非 Windows 无法运行；可改用 standard 交付或在 Windows 补跑 full）"
            elif a.tier == "quick":
                verdict = "quick 档全部 PASS（仅供预览，上传前请补跑 standard 档）"
            elif a.tier == "standard":
                verdict = "5 项标准门禁全部 PASS，可交付上传（建议人工打开抽查红框；如需自动红框终检请显式跑 full 档）"
            else:
                verdict = "全部 PASS，可交付上传"
        else:
            verdict = "有 FAIL，不可交付"
        md = [f"# {batch} 交付门禁报告（站点 {site_code} / 档位 {a.tier}）", "",
              f"- 时间：{rep['when']}",
              f"- 模板目录：`{tpl_dir}`",
              f"- 源表目录：`{src_dir}`",
              f"- 绑定表扫描目录：`{waitdir}`",
              f"- 并行度：`jobs={jobs}`",
              f"- 结论：**{verdict}**（墙钟 **{wall_secs:.1f}s** / 分项累计 {sum_secs:.1f}s）", ""]
        if skipped_names:
            md += [f"- ⚠ 跳过项：{'、'.join(skipped_names)}（非 Windows 无法跑红框 COM 终检；可改用 standard 档交付或在 Windows 机器上补跑 full 档）", ""]
        elif all_ok and a.tier == "standard":
            md += ["- 提示：默认跳过红框终检（按需可选）；建议在 Excel/WPS 中打开抽查有无红框，大表或首次新品类/新站点可显式要求补跑 `full` 档。", ""]
        md += ["## 矩阵", "",
               "| 检查 | " + " | ".join(sh[n] for n in names) + " | 跨度用时 |",
               "|---|" + "---|" * len(names) + "---|"]
        for c in checks:
            if c["scope"] == "per":
                cells = (["⏭ SKIP"] * len(names)) if c.get("skipped") else [
                    ("✅ PASS" if c["rows"][n]["ok"] else "❌ FAIL") for n in names]
                md.append(f"| {c['name']} | " + " | ".join(cells) + f" | {c['secs']:.1f}s |")
            else:
                cells = [("✅ PASS（整批）" if c["ok"] else "❌ FAIL（整批）")] + [""] * (len(names) - 1)
                md.append(f"| {c['name']} | " + " | ".join(cells) + f" | {c['secs']:.1f}s |")
        if fail_fixes:
            md += ["", "## 修复建议", ""]
            for ff in fail_fixes:
                md.append(f"- **{ff['check']}**：{ff['hint']}")
        md += ["", "## 明细", ""]
        for c in checks:
            if c["scope"] == "per":
                md.append(f"### {c['name']} — {'PASS' if c['ok'] else 'FAIL'}")
                for n in names:
                    md.append(f"- `{sh[n]}`：{c['rows'][n]['detail']}")
                if c.get("batch_detail"):
                    md.append(f"- 汇总：{c['batch_detail']}")
            else:
                md.append(f"### {c['name']} — {'PASS' if c['ok'] else 'FAIL'}")
                md.append(f"- {c.get('detail', '')}")
            md.append("")
        md += ["## 源表识别", ""]
        for n in names:
            md.append(f"- `{sh[n]}` ← {src_used.get(n, '（未解析）')}")
        mpath = os.path.join(out_dir, f"交付门禁_{batch}.md")
        Path(mpath).write_text("\n".join(md) + "\n", encoding="utf-8")
        print(f"[gate] 报告: {mpath} / {jpath}")
    finally:
        shutil.rmtree(tmpd, ignore_errors=True)

    sys.exit(0 if (all_ok and not skipped_names) else (2 if all_ok else 1))


if __name__ == "__main__":
    main()
