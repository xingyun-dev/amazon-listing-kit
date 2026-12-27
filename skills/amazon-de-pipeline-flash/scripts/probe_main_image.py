# -*- coding: utf-8 -*-
"""主图一次探测：单次下载同时算白底指标(edge/bg/near)与肤色占比(skin)。

口径数值唯一权威：config/口径.yaml「主图 > 参数」。
两档模式（--mode）：
  apparel（默认，服装类）：两阶段调度，一次下载算全指标、不重复下载同一张图
    A 轮次发现白底：按图位 1..9 推进，未命中白底的行才下载下一图位；
    B 平铺行补扫：仅对 A 阶段主图为平铺白底的行，补扫其余图位找带模特白底。
  general（非服装类）：不强制纯白底、不按 skin 排序；按产品表原图位顺序取主图
    （默认图位 1，--start-pos 可改），只下载起始图位并输出「需人工确认」清单，
    共同禁止项（文字/尺寸标注/角标/尺码表/微距特写）交人工逐图确认，不自行拍板。
结果兼容旧 white_bg_rows.json 结构，供填表器 --mainpos 使用。

用法：
  python probe_main_image.py --dir <产品表目录> --work <批次工作目录>
  python probe_main_image.py --dir <产品表目录> --work <批次工作目录> --mode general
  python probe_main_image.py --dir <产品表目录> --work <批次工作目录> --no-cache
"""
import argparse
import atexit
import concurrent.futures
import http.client
import io
import json
import os
import random
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter, defaultdict
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

import numpy as np
from PIL import Image, UnidentifiedImageError
from scipy import ndimage

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lib.common import load_cfg  # noqa: E402

SKILL_DIR = Path(__file__).resolve().parents[1]


def get_params():
    cfg = load_cfg()
    p = dict(cfg["主图"]["参数"])
    # 文字口径与结构化参数一致性断言
    text = cfg["主图"]["服装类"]
    for token in (f"edge>={p['edge']:.2f}", f"bg>={p['bg']:.2f}", f"near>={p['near']:.2f}",
                  f"skin>={p['skin']:.3f}"):
        if token not in text:
            raise RuntimeError("口径.yaml 主图参数与文字口径不一致，缺少 " + token)
    gen = cfg["主图"]["非服装类"]
    for token in ("不强制纯白底", "不按 skin 排序", "原图位顺序", "需人工确认"):
        if token not in gen:
            raise RuntimeError("口径.yaml 非服装类文字口径不一致，缺少 " + token)
    if p["mode"] not in ("apparel", "general"):
        raise RuntimeError("口径.yaml 主图参数 mode 只能是 apparel/general")
    sv = p.get("sibling_verify", "sample")
    if sv not in ("sample", "full", "trust"):
        raise RuntimeError("口径.yaml 主图参数 sibling_verify 只能是 sample/full/trust")
    return p


_TLS = threading.local()
_ALL_POOLS = []
_POOLS_LOCK = threading.Lock()
_REDIRECT_CODES = {301, 302, 303, 307, 308}
_RETRY_HTTP_CODES = {408, 425, 429, 500, 502, 503, 504}


def _get_conn_pool():
    pool = getattr(_TLS, "conns", None)
    if pool is None:
        pool = {}
        _TLS.conns = pool
        with _POOLS_LOCK:
            _ALL_POOLS.append(pool)
    return pool


def _close_pool(pool):
    if not pool:
        return
    for key in list(pool.keys()):
        conn = pool.pop(key, None)
        if conn is not None:
            try:
                conn.close()
            except Exception:
                pass


def _close_all_conns():
    with _POOLS_LOCK:
        pools = list(_ALL_POOLS)
        _ALL_POOLS.clear()
    for pool in pools:
        _close_pool(pool)


atexit.register(_close_all_conns)


def _should_use_keepalive(u):
    sp = urllib.parse.urlsplit(u)
    scheme = sp.scheme.lower()
    if scheme not in ("http", "https") or not sp.hostname:
        return False
    if urllib.request.proxy_bypass(sp.hostname):
        return True
    proxies = urllib.request.getproxies()
    return not proxies.get(scheme) and not proxies.get("all")


def _fetch_keepalive(u, timeout):
    """线程本地 HTTP/HTTPS Keep-Alive 复用连接，自动跟随最多 3 次重定向。"""
    cur = u
    pool = _get_conn_pool()
    for _ in range(4):
        sp = urllib.parse.urlsplit(cur)
        scheme = sp.scheme.lower()
        if scheme not in ("http", "https") or not sp.hostname:
            raise ValueError(f"unsupported url: {cur}")
        port = sp.port or (443 if scheme == "https" else 80)
        key = (scheme, sp.hostname, port)
        path = sp.path or "/"
        if sp.query:
            path = f"{path}?{sp.query}"
        headers = {
            "User-Agent": "Mozilla/5.0",
            "Connection": "keep-alive",
        }
        resp = None
        body = None
        status = None
        # 首次尝试复用，若连接被服务端断开则重连一次
        for attempt in range(2):
            conn = pool.get(key)
            if conn is None:
                cls = http.client.HTTPSConnection if scheme == "https" else http.client.HTTPConnection
                conn = cls(sp.hostname, port=port, timeout=timeout)
                pool[key] = conn
            try:
                conn.request("GET", path, headers=headers)
                resp = conn.getresponse()
                body = resp.read()
                status = resp.status
                if (resp.getheader("Connection") or "").lower() == "close" or resp.will_close:
                    pool.pop(key, None)
                    try:
                        conn.close()
                    except Exception:
                        pass
                break
            except (http.client.HTTPException, OSError):
                try:
                    conn.close()
                except Exception:
                    pass
                pool.pop(key, None)
                if attempt == 1:
                    raise
        if status in _REDIRECT_CODES:
            loc = resp.getheader("Location") if resp is not None else None
            if not loc:
                raise http.client.HTTPException(f"redirect {status} without Location")
            cur = urllib.parse.urljoin(cur, loc)
            continue
        if status != 200:
            raise urllib.error.HTTPError(
                cur, status, resp.reason if resp else "", resp.headers if resp else None, None
            )
        return body
    raise http.client.HTTPException("too many redirects")


def fetch(u, timeout, retries):
    use_keepalive = _should_use_keepalive(u)
    last = None
    for idx in range(max(1, retries)):
        try:
            if use_keepalive and idx < max(1, retries - 1):
                return _fetch_keepalive(u, timeout)
            req = urllib.request.Request(u, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read()
        except urllib.error.HTTPError as e:
            last = e
            if e.code not in _RETRY_HTTP_CODES:
                break
        except Exception as e:
            last = e
        if idx < retries - 1:
            time.sleep(0.3 * (2 ** idx) + random.uniform(0.0, 0.1))
    raise last


def _atomic_write_text(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".{path.name}.{os.getpid()}.tmp")
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, path)


def analyze(data, P):
    """一份图片字节同时算白底与肤色指标（容忍坏图并及时释放句柄）。"""
    if not data:
        raise ValueError("empty image bytes")
    try:
        with Image.open(io.BytesIO(data)) as raw:
            im0 = raw.convert("RGB")
    except (UnidentifiedImageError, OSError, SyntaxError, Image.DecompressionBombError) as e:
        raise ValueError(f"bad image bytes: {type(e).__name__}") from e
    if im0.width <= 0 or im0.height <= 0:
        raise ValueError("degenerate image dimensions")
    size = [im0.width, im0.height]

    # 1) 白底指标：外圈 3% 纯白占比 + 与四边连通纯白区域占比
    im = im0.copy()
    im.thumbnail((P["thumb_wb"], P["thumb_wb"]))
    a = np.asarray(im).astype(np.int16)
    mx, mn = a.max(2), a.min(2)
    white = (mn >= P["white_min"]) & ((mx - mn) <= P["white_maxdiff"])
    h, w = white.shape
    b = max(3, int(min(h, w) * P["border_ratio"]))
    border = np.zeros((h, w), bool)
    border[:b, :] = True
    border[-b:, :] = True
    border[:, :b] = True
    border[:, -b:] = True
    edge = float(white[border].mean())
    lab, _ = ndimage.label(white)
    edge_labels = np.unique(lab[border])
    edge_labels = edge_labels[edge_labels > 0]
    bg = float(np.isin(lab, edge_labels).mean()) if len(edge_labels) else 0.0
    near = float((mn >= 235).mean())

    # 2) 肤色指标：≤400px 缩略图
    im0.thumbnail((P["thumb_skin"], P["thumb_skin"]))
    s = np.asarray(im0).astype(np.int16)
    r, g, bl = s[:, :, 0], s[:, :, 1], s[:, :, 2]
    skin_mask = ((r > 110) & (r < 240) & (g > 50) & (g < 200) & (bl > 25) & (bl < 175)
                 & (r > g + 15) & (g > bl + 5) & (r - bl > 25))
    skin = float(skin_mask.mean())

    return {
        "edge": round(edge, 3), "bg": round(bg, 3), "near": round(near, 3),
        "skin": round(skin, 5), "size": size,
    }


def score_of(v, P):
    return v["edge"] * P["w_edge"] + v["bg"] * P["w_bg"]


def is_wb(v, P):
    """白底判据（fail-closed）：主判 bg/edge，near 作交叉印证门槛（缺 near 一律判 False）。"""
    return isinstance(v, dict) and "edge" in v and "bg" in v and "near" in v \
        and v["edge"] >= P["edge"] and v["bg"] >= P["bg"] \
        and v["near"] >= P["near"]


def load_rows(src_dir, pattern):
    out = []
    for f in sorted(Path(src_dir).glob(pattern)):
        if "_备份_" in f.name:
            continue
        import openpyxl
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
        rows = list(wb.active.iter_rows(values_only=True))
        wb.close()
        if not rows:
            continue
        h = [str(x).strip() if x is not None else "" for x in rows[0]]
        ix = {n: i for i, n in enumerate(h) if n}
        if "SKU" not in ix:
            continue
        for r in rows[1:]:
            sku = str(r[ix["SKU"]] or "").strip()
            if not sku:
                continue
            urls = {}
            for k in range(1, 10):
                key = f"代理链接 {k}"
                if key in ix and r[ix[key]]:
                    urls[k] = str(r[ix[key]]).strip()
            out.append({
                "tab": f.name, "SKU": sku,
                "父SKU": str(r[ix.get("父SKU", 0)] or "").strip(),
                "自定义SKU": str(r[ix.get("自定义SKU", 0)] or "").strip(),
                "颜色": str(r[ix["亚马逊德国站颜色"]] or "").strip() if "亚马逊德国站颜色" in ix else "",
                "urls": urls,
            })
    return out


def init_cache(cache_path, work_dir, no_cache, legacy_dir=None):
    """加载并吸收旧 white_bg_cache.json / skin_cache.json（同目录及批次 _tmp）。"""
    cache = {}
    if no_cache:
        return cache
    if cache_path.exists():
        cache = json.loads(cache_path.read_text(encoding="utf-8"))
    dirs = [Path(work_dir) / "_tmp", Path(work_dir), cache_path.parent]
    if legacy_dir:
        dirs.append(Path(legacy_dir))
    for d in dirs:
        for old in (d / "white_bg_cache.json", d / "skin_cache.json"):
            if not old.exists():
                continue
            try:
                for u, v in json.loads(old.read_text(encoding="utf-8")).items():
                    if not isinstance(v, dict) or "err" in v:
                        continue
                    cur = cache.setdefault(u, {})
                    for key in ("edge", "bg", "near", "skin", "size"):
                        if key in v and key not in cur:
                            cur[key] = v[key]
            except Exception:
                pass
    return cache


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True, help="产品表目录（product_*.xlsx 所在）")
    ap.add_argument("--work", required=True, help="批次工作目录（缓存与结果输出）")
    ap.add_argument("--pattern", default="product_*_03_列.xlsx")
    ap.add_argument("--cache", default=None, help="URL 指标缓存路径，默认 <work>/_tmp/image_metrics.json")
    ap.add_argument("--out", default=None, help="主图选择 JSON，默认 <work>/_tmp/white_bg_rows.json")
    ap.add_argument("--report", default=None, help="报告 md，默认 <out 同目录>/主图选择报告.md")
    ap.add_argument("--workers", type=int, default=None)
    ap.add_argument("--timeout", type=int, default=None)
    ap.add_argument("--no-cache", action="store_true", help="忽略缓存强制重探")
    ap.add_argument("--legacy", default=None, help="旧缓存 white_bg_cache.json / skin_cache.json 所在目录")
    ap.add_argument("--mode", choices=("apparel", "general"), default=None,
                    help="apparel=服装类纯白底+带模特优先；general=非服装类按原图位顺序；默认读口径.yaml")
    ap.add_argument("--start-pos", type=int, default=None,
                    help="general 模式起始图位，默认读口径.yaml general_start_pos")
    ap.add_argument("--no-group-guide", action="store_true",
                    help="关闭 apparel 模式的同色代表 1-Shot 引导（默认开启，仍 100%% 逐行实测）")
    ap.add_argument("--sibling-verify", choices=("sample", "full", "trust"), default=None,
                    help="同色同图数非代表行核验策略：sample=每组抽1行校验(失败整组回退full)，"
                         "full=逐行1-Shot实测，trust=直接继承代表图位不下载；默认读口径.yaml")
    args = ap.parse_args()

    P = get_params()
    mode = args.mode or P["mode"]
    start_pos = args.start_pos or P["general_start_pos"]
    workers = args.workers or P["workers"]
    timeout = args.timeout or P["timeout"]
    sibling_verify = args.sibling_verify or P.get("sibling_verify", "sample")
    work = Path(args.work)
    tmp = work / "_tmp"
    tmp.mkdir(parents=True, exist_ok=True)
    cache_path = Path(args.cache) if args.cache else tmp / "image_metrics.json"
    out_path = Path(args.out) if args.out else tmp / "white_bg_rows.json"
    report_path = Path(args.report) if args.report else out_path.parent / "主图选择报告.md"

    rows = load_rows(args.dir, args.pattern)
    by_sku = {r["SKU"]: r for r in rows}
    all_urls = sorted({u for r in rows for u in r["urls"].values()})
    cache = init_cache(cache_path, work, args.no_cache, args.legacy)
    print(f"行数 {len(rows)} | 全表唯一URL {len(all_urls)} | 已有指标 {len(cache)} "
          f"| 线程 {workers} / 超时 {timeout}s / sibling_verify={sibling_verify}", flush=True)

    def need_wb(u):
        # near 是判据的一部分（交叉印证门槛）：旧缓存缺 near 时重探一次，避免 fail-open
        v = cache.get(u)
        return not (isinstance(v, dict) and "edge" in v and "bg" in v and "near" in v)

    def need_skin(u):
        v = cache.get(u)
        return not (isinstance(v, dict) and "skin" in v)

    t0 = time.time()
    newly = [0]

    def batch(todo, tag):
        """并发下载，一次下载同时算白底+肤色，定期落盘。"""
        if not todo:
            return
        print(f"  {tag} 待下载 {len(todo)}", flush=True)

        def work_one(u):
            try:
                return u, analyze(fetch(u, timeout, P["retries"]), P)
            except Exception as e:
                return u, {"err": type(e).__name__}

        done = 0
        try:
            with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as ex:
                for u, res in ex.map(work_one, todo):
                    cache[u] = res
                    done += 1
                    newly[0] += 1
                    if done % 300 == 0:
                        _atomic_write_text(cache_path, json.dumps(cache, ensure_ascii=False))
                        print(f"  {tag} PROG {done}/{len(todo)} elapsed={time.time()-t0:.0f}s", flush=True)
        finally:
            _close_all_conns()
        _atomic_write_text(cache_path, json.dumps(cache, ensure_ascii=False))
        print(f"  {tag} DONE elapsed={time.time()-t0:.0f}s", flush=True)

    if mode == "general":
        # 非服装类：不强制白底/不按 skin 排序，按原图位顺序取主图，交人工确认共同禁止项
        pick = {}
        for r in rows:
            pick[r["SKU"]] = (start_pos if start_pos in r["urls"]
                              else (min(r["urls"]) if r["urls"] else None))
        todo = sorted({r["urls"][pick[r["SKU"]]] for r in rows
                       if pick[r["SKU"]] and need_wb(r["urls"][pick[r["SKU"]]])})
        batch(todo, "G-起始图位")
        res = {}
        cnt = Counter()
        for r in rows:
            s, k = r["SKU"], pick[r["SKU"]]
            u = r["urls"].get(k) if k else None
            v = cache.get(u, {}) if u else {}
            ok = bool(u) and "edge" in v and "err" not in v
            if ok:
                cnt["原图位顺序(非服装,待人工确认)"] += 1
            else:
                cnt["无可用起始图位"] += 1
            res[s] = {
                "tab": r["tab"], "父SKU": r["父SKU"], "自定义SKU": r["自定义SKU"],
                "main": k if ok else None,
                "main_url": u if ok else None,
                "scores": ({k: [v["edge"], v["bg"], round(score_of(v, P), 3), v.get("skin", 0), v.get("near", 0)]}
                           if ok else {}),
                "white_cands": [],
                "skin": None,
                "kind": "原图位顺序(非服装)" if ok else "无可用起始图位",
                "review_needed": True,
                "note": "非服装类按原图位顺序取主图；需人工确认无叠加文字/尺寸标注/角标/尺码表/微距特写",
            }
        elapsed = time.time() - t0
        out_path.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
        errs = sum(1 for v in cache.values() if isinstance(v, dict) and "err" in v)
        report = [
            "# 主图探测报告（非服装类 general 模式）", "",
            f"- 口径来源：`config/口径.yaml`「主图 > 非服装类 / 参数」；不强制纯白底、不按 skin 排序",
            f"- 起始图位：{start_pos}（某行无该图位时回退该行最小图位）",
            f"- 数据规模：{len(rows)} 行 / {len(all_urls)} 唯一 URL；本次下载 {newly[0]} 张，缓存 {len(cache)} 项，失败 {errs}",
            f"- 耗时：**{elapsed:.1f}s**（{elapsed/60:.2f} 分钟）",
            "", "## 选图构成", "",
        ]
        report += [f"- {k}：{v} 行" for k, v in cnt.most_common()]
        report += [
            "", "## 需人工确认（共同禁止项）", "",
            "逐行核对所选主图是否含：叠加介绍文字 / 尺寸标注 / 角标 / 面料微距 / 特写 / 尺码表拼图。",
            "脚本不自行用像素启发式判定文字或拼图；若主图不合适，直接改 `white_bg_rows.json` 中该行的",
            "`main` 与 `main_url` 为该行其它图位，再跑填表器。", "",
            "| 行号 | SKU | 产品表 | 所选图位 | 直达链接 |", "|---:|---|---|---:|---|",
        ]
        for i, r in enumerate(rows):
            info = res[r["SKU"]]
            mk = info["main"]
            mu = info.get("main_url")
            link_md = f"[图位{mk}]({mu})" if (mk and mu) else "-"
            report.append(f"| {i+1} | {r['SKU']} | {r['tab']} | {mk or '-'} | {link_md} |")
        report_path.write_text("\n".join(report) + "\n", encoding="utf-8")
        print(f"ALL DONE mode=general rows={len(res)} 构成={dict(cnt)} elapsed={elapsed:.1f}s err={errs}",
              flush=True)
        print(f"OUT {out_path} | REPORT {report_path} | CACHE {cache_path}", flush=True)
        return

    # 阶段 A/B（apparel）：支持同色同图数代表行 1-Shot 引导，仍 100% 逐行像素实测
    guide_on = not args.no_group_guide
    groups = defaultdict(list)
    for r in rows:
        if not guide_on or not r["父SKU"] or "," in r["颜色"] or not r["颜色"]:
            groups[("SOLO", r["tab"], r["SKU"])].append(r)
        else:
            groups[(r["tab"], r["父SKU"], r["颜色"], len(r["urls"]))].append(r)
    reps = [items[0] for items in groups.values()]
    rep_sku_by_group = {gk: items[0]["SKU"] for gk, items in groups.items()}
    print(f"  分组 {len(groups)} (代表行 {len(reps)}, 非代表行 {len(rows)-len(reps)}, guide={guide_on})", flush=True)

    def scan_subset(sub_rows, tag_pfx):
        """对指定行集跑阶段 A（图位 1..9 命中即停）+ 阶段 B（平铺补扫带模特白底）。"""
        sub_hits = {r["SKU"]: [] for r in sub_rows}
        for k in range(1, 10):
            todo = sorted({r["urls"][k] for r in sub_rows
                           if k in r["urls"] and not sub_hits[r["SKU"]] and need_wb(r["urls"][k])})
            batch(todo, f"{tag_pfx}-A-图位{k}")
            for r in sub_rows:
                if not sub_hits[r["SKU"]] and k in r["urls"] and is_wb(cache.get(r["urls"][k]), P):
                    sub_hits[r["SKU"]].append(k)
            print(f"  {tag_pfx}-A-图位{k} 命中 {sum(1 for v in sub_hits.values() if v)}/{len(sub_rows)} elapsed={time.time()-t0:.0f}s",
                  flush=True)
            if all(sub_hits.values()):
                break
        sub_flat = []
        for r in sub_rows:
            hs = sub_hits[r["SKU"]]
            if not hs:
                continue
            cands = [(k, r["urls"][k], cache[r["urls"][k]]) for k in hs if is_wb(cache.get(r["urls"][k]), P)]
            if cands:
                best_k, best_u, best_v = max(cands, key=lambda x: score_of(x[2], P))
                if best_v.get("skin", 1) < P["skin"]:
                    sub_flat.append(r)
        print(f"  {tag_pfx}-阶段B 纯平铺主图行 {len(sub_flat)}", flush=True)
        if sub_flat:
            todo_b = sorted({u for r in sub_flat for u in r["urls"].values() if need_wb(u)})
            batch(todo_b, f"{tag_pfx}-B-补扫白底")
            skin_cands = sorted({u for r in sub_flat for u in r["urls"].values()
                                 if is_wb(cache.get(u), P) and need_skin(u)})
        # B2 全量补算肤色：凡「白底判合格但缓存条目缺 skin」的候选一律补算，防老缓存模特图被当 0 降级为平铺。
        skin_all = sorted({r["urls"][k] for r in sub_rows for k in sub_hits[r["SKU"]]
                           if is_wb(cache.get(r["urls"][k]), P) and need_skin(r["urls"][k])})
        if skin_all:
            batch(skin_all, f"{tag_pfx}-B2-补算肤色(全量)")

    scan_subset(reps, "P1" if guide_on else "ALL")

    one_shot_ok = one_shot_fb = nonwb_skip = 0
    sampled_groups = sampled_pass = sampled_fb = trust_mapped = 0
    # 仅在 sample/trust 且目标 URL 未在缓存中时，记录非代表行继承元数据（不污染 image_metrics.json）
    sampled_pick = {}
    if guide_on and len(reps) < len(rows):
        rep_pref = {}
        rep_all_ok_nonwb = set()
        for r in reps:
            sku = r["SKU"]
            wb_ks = [k for k in sorted(r["urls"]) if is_wb(cache.get(r["urls"][k]), P)]
            if wb_ks:
                model_ks = [k for k in wb_ks if cache[r["urls"][k]].get("skin", 0) >= P["skin"]]
                cand_ks = model_ks if model_ks else wb_ks
                cand_ks.sort(key=lambda k: (-score_of(cache[r["urls"][k]], P), k))
                rep_pref[sku] = (cand_ks[0], bool(model_ks))
            else:
                rep_pref[sku] = (None, False)
                if r["urls"] and all(isinstance(cache.get(u), dict) and "edge" in cache[u] and "near" in cache[u] and "err" not in cache[u]
                                     for u in r["urls"].values()):
                    rep_all_ok_nonwb.add(sku)

        fb_rows = []
        if sibling_verify == "full":
            one_shot_tasks = []
            nonwb_check_rows = []
            for gk, items in groups.items():
                if len(items) <= 1:
                    continue
                r0_sku = rep_sku_by_group[gk]
                pref_k, want_model = rep_pref[r0_sku]
                if pref_k is not None:
                    for r in items[1:]:
                        if pref_k in r["urls"]:
                            one_shot_tasks.append((r, pref_k, want_model))
                        else:
                            fb_rows.append(r)
                elif r0_sku in rep_all_ok_nonwb:
                    nonwb_check_rows.extend(items[1:])
                else:
                    fb_rows.extend(items[1:])

            todo_os = sorted({r["urls"][k] for r, k, _ in one_shot_tasks if need_wb(r["urls"][k])})
            batch(todo_os, "P2-1Shot验证")
            todo_nw = sorted({r["urls"][1] for r in nonwb_check_rows if 1 in r["urls"] and need_wb(r["urls"][1])})
            batch(todo_nw, "P2-无白底组校验图1")

            for r, k, want_model in one_shot_tasks:
                v = cache.get(r["urls"][k])
                if is_wb(v, P) and (not want_model or v.get("skin", 0) >= P["skin"]):
                    one_shot_ok += 1
                else:
                    one_shot_fb += 1
                    fb_rows.append(r)
            for r in nonwb_check_rows:
                if 1 in r["urls"] and is_wb(cache.get(r["urls"][1]), P):
                    fb_rows.append(r)
                else:
                    nonwb_skip += 1
            print(f"  P2[full] 1Shot命中={one_shot_ok} 回退全扫={len(fb_rows)} 代表确无白底跳过全扫={nonwb_skip}", flush=True)
        elif sibling_verify == "sample":
            sample_tasks = []
            nonwb_sample_tasks = []
            for gk, items in groups.items():
                if len(items) <= 1:
                    continue
                r0 = items[0]
                r0_sku = r0["SKU"]
                pref_k, want_model = rep_pref[r0_sku]
                if pref_k is not None:
                    elig = [r for r in items[1:] if pref_k in r["urls"]]
                    miss = [r for r in items[1:] if pref_k not in r["urls"]]
                    fb_rows.extend(miss)
                    if elig:
                        sample_tasks.append((gk, r0, elig, pref_k, want_model))
                        sampled_groups += 1
                elif r0_sku in rep_all_ok_nonwb:
                    nonwb_sample_tasks.append((gk, items[1:]))
                else:
                    fb_rows.extend(items[1:])

            todo_sm = sorted({elig[-1]["urls"][k] for _, _, elig, k, _ in sample_tasks if need_wb(elig[-1]["urls"][k])})
            batch(todo_sm, "P2-抽样校验")
            todo_sm_skin = sorted({elig[-1]["urls"][k] for _, _, elig, k, want_m in sample_tasks
                                   if want_m and is_wb(cache.get(elig[-1]["urls"][k]), P) and need_skin(elig[-1]["urls"][k])})
            if todo_sm_skin:
                batch(todo_sm_skin, "P2-抽样补算肤色")
            todo_nw = sorted({sibs[-1]["urls"][1] for _, sibs in nonwb_sample_tasks
                              if sibs and 1 in sibs[-1]["urls"] and need_wb(sibs[-1]["urls"][1])})
            batch(todo_nw, "P2-无白底组抽样图1")

            for gk, r0, elig, k, want_model in sample_tasks:
                sr = elig[-1]
                sv = cache.get(sr["urls"][k])
                if is_wb(sv, P) and (not want_model or sv.get("skin", 0) >= P["skin"]):
                    one_shot_ok += 1
                    for r in elig[:-1]:
                        sampled_pass += 1
                        sampled_pick[r["SKU"]] = (k, sv, sr["SKU"], want_model, False)
                else:
                    sampled_fb += len(elig)
                    one_shot_fb += len(elig)
                    fb_rows.extend(elig)
            for gk, sibs in nonwb_sample_tasks:
                sr = sibs[-1]
                if 1 in sr["urls"] and is_wb(cache.get(sr["urls"][1]), P):
                    fb_rows.extend(sibs)
                else:
                    nonwb_skip += len(sibs)
            print(f"  P2[sample] 抽样组={sampled_groups} 抽样行通过={one_shot_ok} "
                  f"直通同组={sampled_pass} 回退全扫={len(fb_rows)} 无白底跳过={nonwb_skip}", flush=True)
        else:
            # trust 模式：同色同图数非代表行直接继承代表行图位，不下载
            for gk, items in groups.items():
                if len(items) <= 1:
                    continue
                r0 = items[0]
                r0_sku = r0["SKU"]
                pref_k, want_model = rep_pref[r0_sku]
                if pref_k is not None:
                    rv = cache.get(r0["urls"][pref_k])
                    for r in items[1:]:
                        if pref_k in r["urls"]:
                            trust_mapped += 1
                            sampled_pick[r["SKU"]] = (pref_k, rv, r0_sku, want_model, True)
                        else:
                            fb_rows.append(r)
                elif r0_sku in rep_all_ok_nonwb:
                    nonwb_skip += len(items) - 1
                else:
                    fb_rows.extend(items[1:])
            print(f"  P2[trust] 直映射={trust_mapped} 回退全扫={len(fb_rows)} 无白底跳过={nonwb_skip}", flush=True)

        if fb_rows:
            scan_subset(fb_rows, "P2-回退")

    # 末轮补算肤色：分类前最后一道闸（覆盖老缓存缺 skin 及 1-Shot 直通行独立 URL 副本）。
    late_urls = set()
    for r in rows:
        wb_ks = [k for k in r["urls"] if is_wb(cache.get(r["urls"][k]), P)]
        if not wb_ks:
            continue
        have_model = any(isinstance(cache.get(r["urls"][k]), dict)
                         and cache[r["urls"][k]].get("skin", 0) >= P["skin"] for k in wb_ks)
        missing = [r["urls"][k] for k in wb_ks if need_skin(r["urls"][k])]
        if not have_model and missing:
            late_urls.update(missing)
    if late_urls:
        batch(sorted(late_urls), "末轮-补算肤色")

    res = {}
    no_model = []
    cnt = Counter()
    for r in rows:
        s = r["SKU"]
        scored = []
        for k in sorted(r["urls"]):
            u = r["urls"][k]
            v = cache.get(u, {})
            if isinstance(v, dict) and "edge" in v and "err" not in v:
                scored.append((k, u, v, score_of(v, P)))
        whites = sorted([x for x in scored if is_wb(x[2], P)], key=lambda x: (-x[3], x[0]))
        sp = sampled_pick.get(s)
        sampled_flag = False
        if whites:
            models = [x for x in whites if x[2].get("skin", 0) >= P["skin"]]
            if models:
                best = max(models, key=lambda x: (x[2]["skin"], x[3], -x[0]))
                kind = "带模特纯白底"
            else:
                best = whites[0]
                kind = "平铺纯白底"
                no_model.append(s)
        elif sp is not None and sp[0] in r["urls"] and is_wb(sp[1], P):
            pk, pv, ref_sku, want_model, is_trust = sp
            best = (pk, r["urls"][pk], pv, score_of(pv, P))
            if want_model and pv.get("skin", 0) >= P["skin"]:
                kind = "带模特纯白底"
            else:
                kind = "平铺纯白底"
                no_model.append(s)
            sampled_flag = True
        else:
            best, kind = None, "无纯白底"
        fb_item = max(scored, key=lambda x: (x[3], -x[0])) if (best is None and scored) else None
        fb_k = fb_item[0] if fb_item else (min(r["urls"]) if (best is None and r["urls"]) else None)
        cnt[kind] += 1
        skin_val = best[2].get("skin") if (best and isinstance(best[2], dict)) else None
        res[s] = {
            "tab": r["tab"], "父SKU": r["父SKU"], "自定义SKU": r["自定义SKU"],
            "main": best[0] if best else None,
            "main_url": best[1] if best else None,
            "fallback": fb_k if best is None else None,
            "fallback_url": r["urls"].get(fb_k) if (best is None and fb_k) else None,
            "scores": {k: [v["edge"], v["bg"], round(sc, 3), v.get("skin", 0), v.get("near", 0)] for k, _, v, sc in scored},
            "white_cands": [k for k, _, _, _ in whites] or ([best[0]] if sampled_flag else []),
            "skin": skin_val,
            "kind": kind,
        }
        if sampled_flag:
            res[s]["sampled_from_group"] = True
            res[s]["sampled_ref_sku"] = sp[2]
            if sp[4]:
                res[s]["trust_mode"] = True
        if kind == "带模特纯白底":
            res[s]["model_preferred"] = f"肤色占比 {res[s]['skin']}（带模特白底优先于平铺白底）"
    no_white = [s for s, v in res.items() if v["kind"] == "无纯白底"]
    elapsed = time.time() - t0

    out_path.write_text(json.dumps(res, ensure_ascii=False, indent=1), encoding="utf-8")
    errs = sum(1 for v in cache.values() if isinstance(v, dict) and "err" in v)
    report = [
        "# 主图一次探测报告（服装类 apparel 模式）", "",
        f"- 参数来源：`config/口径.yaml`「主图 > 参数」（edge>={P['edge']}, bg>={P['bg']}, near>={P['near']}（交叉印证，低于此值不进自动档）, skin>={P['skin']}, "
        f"score={P['w_edge']}*edge+{P['w_bg']}*bg, workers={workers}, timeout={timeout}s, guide={guide_on}, sibling_verify={sibling_verify}）",
        f"- 数据规模：{len(rows)} 行 / {len(all_urls)} 唯一 URL；本次下载 {newly[0]} 张，缓存 {len(cache)} 项，失败 {errs}",
        f"- 同色代表引导({sibling_verify})：实测命中 {one_shot_ok} 行，抽样直通 {sampled_pass} 行（{sampled_groups} 组），trust 直映射 {trust_mapped} 行，回退全扫 {one_shot_fb} 行，无白底跳过 {nonwb_skip} 行",
        f"- 耗时：**{elapsed:.1f}s**（{elapsed/60:.2f} 分钟）",
        "", "## 主图构成", "",
    ]
    for k, v in cnt.most_common():
        report.append(f"- {k}：{v} 行")
    report += ["", "## 无纯白底候选（需人工确认，附最高分候选图位与直达链接）", ""]
    if no_white:
        report += [
            "| SKU | 产品表 | 父SKU | 最高分候选 | edge | bg | near | score | skin | 直达链接 |",
            "|---|---|---|---:|---:|---:|---:|---:|---:|---|",
        ]
        for s in no_white[:100]:
            info = res[s]
            src_row = by_sku.get(s)
            sc_map = info.get("scores") or {}
            if sc_map:
                bk, bv = max(sc_map.items(), key=lambda kv: (kv[1][2], -int(kv[0])))
                b_edge, b_bg, b_sc, b_skin = bv[:4]
                b_near = bv[4] if len(bv) > 4 else "-"
                b_url = (src_row["urls"].get(bk) if src_row else None) or info.get("fallback_url")
                link_md = f"[图位{bk}]({b_url})" if b_url else "-"
            else:
                bk = info.get("fallback") or "-"
                b_edge = b_bg = b_near = b_sc = b_skin = "-"
                b_url = info.get("fallback_url")
                link_md = f"[图位{bk}]({b_url})" if b_url else "-"
            report.append(
                f"| {s} | {info['tab']} | {info.get('父SKU') or '-'} | {bk} "
                f"| {b_edge} | {b_bg} | {b_near} | {b_sc} | {b_skin} | {link_md} |"
            )
        if len(no_white) > 100:
            report.append(f"\n- ... 其余 {len(no_white)-100} 行见 {out_path.name}")
    else:
        report.append("- 无")

    report += ["", "## 平铺纯白底候选（可 10 秒复核是否有漏判带模特图）", ""]
    if no_model:
        report += [
            "| SKU | 产品表 | 当前图位 | edge | bg | score | skin | 直达链接 | 最高分/最高肤色其它候选 |",
            "|---|---|---:|---:|---:|---:|---:|---|---|",
        ]
        for s in no_model[:100]:
            info = res[s]
            src_row = by_sku.get(s)
            mk = info.get("main")
            mu = info.get("main_url")
            sc_map = info.get("scores") or {}
            mv = sc_map.get(mk)
            if mv:
                m_edge, m_bg, m_sc, m_skin = mv[:4]
            else:
                m_edge = m_bg = m_sc = "-"
                m_skin = info.get("skin") if info.get("skin") is not None else "-"
            cur_link = f"[图位{mk}]({mu})" if mu else "-"
            others = [(k, v) for k, v in sc_map.items() if k != mk]
            if others:
                ak, av = max(others, key=lambda kv: (kv[1][3], kv[1][2], -int(kv[0])))
                au = src_row["urls"].get(ak) if src_row else None
                alt_md = (
                    f"[图位{ak}]({au}) (score={av[2]}, skin={av[3]})"
                    if au else f"图位{ak} (score={av[2]}, skin={av[3]})"
                )
            else:
                alt_md = "-"
            report.append(
                f"| {s} | {info['tab']} | {mk or '-'} | {m_edge} | {m_bg} | {m_sc} | {m_skin} "
                f"| {cur_link} | {alt_md} |"
            )
        if len(no_model) > 100:
            report.append(f"\n- ... 其余 {len(no_model)-100} 行见 {out_path.name}")
    else:
        report.append("- 无")
    report_path.write_text("\n".join(report) + "\n", encoding="utf-8")
    print(f"ALL DONE rows={len(res)} 构成={dict(cnt)} elapsed={elapsed:.1f}s err={errs}", flush=True)
    print(f"OUT {out_path} | REPORT {report_path} | CACHE {cache_path}", flush=True)


if __name__ == "__main__":
    main()
