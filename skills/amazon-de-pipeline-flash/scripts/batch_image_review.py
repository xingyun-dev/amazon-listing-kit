#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""看图分类批量化：一次并发下载高清原图 + 生成联系表、多图位条与特写裁图。

用途（第 4 步分类 / 实物核对前置）：
  把「逐款逐张打开 1600×1600 原图」变成「一次集中判读联系表 + 局部特写」。
  - 联系表：每页 12 个父体的图位 1 缩略图（带 SKU 标签），快速过外观/版型；
  - 多图位条：每个父体图位 1..N 并排（看正反面/细节/配件/内里）；
  - 特写裁图：从高清原图裁中心区域放大到 600×600：
    * apparel（服装类）：裁中心衣身区域，辨认细条灯芯绒竖纹/细绒面/内里绒毛（`面料特写/`）；
    * general（非服装类）：裁更宽的主体区域，辨认材质/做工/接口/配件细节（`细节特写/`）；
    * auto（默认）：按产品表分类/文件名自动识别，非服装类不强行依赖服装特征。

特性（v2）：
  - 线程本地 HTTP/HTTPS Keep-Alive 连接复用（无代理直连生效，自动跟随重定向、退出统一关闭 socket）；
  - 失败指数退避重试 + 原子写入断点缓存（跳过已存在且非空的有效图片，避免重复下载与半截文件污染）；
  - 跨平台标签字体自动回退（Windows Arial/Segoe UI/微软雅黑 → macOS → Linux → Pillow 默认）；
  - 跨品类支持（--category-mode auto|apparel|general，--closeup-mode auto|fabric|detail|none）。

边界（用户长期红线）：
  本脚本只做下载、联系表与特写裁图，**不自动给分类结论**；
  分类与实物核对由人或 agent 看高清/特写后判定，存疑必须附原图问用户，禁止凭缩略图拍板。

用法：
  python batch_image_review.py --dir <交付目录> --out <工作目录>/_img_review
  python batch_image_review.py --file a.xlsx --positions 3 --workers 24 --category-mode auto
"""
import argparse
import atexit
import concurrent.futures
import glob
import hashlib
import http.client
import io
import json
import os
import random
import re
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

from PIL import Image, ImageDraw, ImageFont, ImageOps

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lib.copy_rules import read_table, header_map  # noqa: E402

URL_RE = re.compile(r'^代理链接\s*(\d+)')
_REDIRECT_CODES = {301, 302, 303, 307, 308}
_RETRY_HTTP_CODES = {408, 425, 429, 500, 502, 503, 504}
_BAD_FN_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')

APPAREL_HINTS = (
    '衣', '裤', '裙', '衫', '外套', '背心', '卫衣', '连衣裙', '毛衣', '针织', '牛仔', '羽绒',
    '棉服', '夹克', '风衣', '开衫', '打底', '童装', '男装', '女装', '内衣', '袜', '泳装',
    '睡衣', '服装', '穿搭', 'shirt', 'hose', 'kleid', 'jacke', 'pullover', 'hoodie', 'rock',
    'bluse', 'jeans', 'sweater', 'cardigan', 'pants', 'dress', 'skirt', 'vest', 'apparel',
    't-shirt', 'top', 'coat', 'sock',
)

_LABEL_FONT_CANDIDATES = (
    r'C:\Windows\Fonts\segoeui.ttf',
    r'C:\Windows\Fonts\arial.ttf',
    r'C:\Windows\Fonts\msyh.ttc',
    '/System/Library/Fonts/Supplemental/Arial.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
    '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf',
)

_TLS = threading.local()
_ALL_POOLS = []
_POOLS_LOCK = threading.Lock()


def _get_conn_pool():
    pool = getattr(_TLS, 'conns', None)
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


def close_thread_conns():
    pool = getattr(_TLS, 'conns', None)
    if pool:
        _close_pool(pool)


def close_all_conns():
    with _POOLS_LOCK:
        pools = list(_ALL_POOLS)
        _ALL_POOLS.clear()
    for pool in pools:
        _close_pool(pool)


atexit.register(close_all_conns)


def _should_use_keepalive(url):
    sp = urllib.parse.urlsplit(url)
    scheme = sp.scheme.lower()
    if scheme not in ('http', 'https') or not sp.hostname:
        return False
    if urllib.request.proxy_bypass(sp.hostname):
        return True
    proxies = urllib.request.getproxies()
    return not proxies.get(scheme) and not proxies.get('all')


def _fetch_keepalive(url, timeout=8, max_redirects=4):
    """线程本地 HTTP/HTTPS Keep-Alive 连接复用，自动跟随重定向。"""
    cur = url
    pool = _get_conn_pool()
    for _ in range(max_redirects + 1):
        sp = urllib.parse.urlsplit(cur)
        scheme = sp.scheme.lower()
        if scheme not in ('http', 'https') or not sp.hostname:
            raise ValueError(f'unsupported url: {cur}')
        port = sp.port or (443 if scheme == 'https' else 80)
        key = (scheme, sp.hostname, port)
        path = sp.path or '/'
        if sp.query:
            path = f'{path}?{sp.query}'
        headers = {
            'User-Agent': 'Mozilla/5.0',
            'Connection': 'keep-alive',
            'Accept': 'image/*,*/*;q=0.8',
        }
        resp = None
        body = None
        status = None
        for attempt in range(2):
            conn = pool.get(key)
            if conn is None:
                cls = http.client.HTTPSConnection if scheme == 'https' else http.client.HTTPConnection
                conn = cls(sp.hostname, port=port, timeout=timeout)
                pool[key] = conn
            try:
                conn.request('GET', path, headers=headers)
                resp = conn.getresponse()
                body = resp.read()
                status = resp.status
                # 若服务端要求关闭连接，立即摘除并关闭 socket
                if (resp.getheader('Connection') or '').lower() == 'close' or resp.will_close:
                    pool.pop(key, None)
                    try:
                        conn.close()
                    except Exception:
                        pass
                break
            except (http.client.HTTPException, OSError):
                pool.pop(key, None)
                try:
                    conn.close()
                except Exception:
                    pass
                if attempt == 1:
                    raise
        if status in _REDIRECT_CODES:
            loc = resp.getheader('Location') if resp is not None else None
            if not loc:
                raise http.client.HTTPException(f'redirect {status} without Location')
            cur = urllib.parse.urljoin(cur, loc)
            continue
        if status != 200:
            raise urllib.error.HTTPError(
                cur, status, resp.reason if resp else '', resp.headers if resp else None, None
            )
        return body
    raise http.client.HTTPException('too many redirects')


def _safe_name(name):
    cleaned = _BAD_FN_RE.sub('_', str(name or '').strip()).strip(' .')
    return cleaned or 'item'


def _load_label_font(size=15):
    for p in _LABEL_FONT_CANDIDATES:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _is_valid_image_bytes(data, min_bytes=1000):
    if not data or len(data) < min_bytes:
        return False
    try:
        with Image.open(io.BytesIO(data)) as im:
            im.verify()
        return True
    except Exception:
        return False


def _detect_category_mode(items, requested='auto'):
    if requested in ('apparel', 'general'):
        return requested
    sample_text = ' '.join(
        f'{it.get("category", "")} {it.get("file", "")}' for it in items[:100]
    ).lower()
    if any(tok in sample_text for tok in APPAREL_HINTS):
        return 'apparel'
    return 'general'


def find_url_cols(headers):
    return {int(m.group(1)): i for i, h in enumerate(headers)
            if (m := URL_RE.match(str(h or '').strip()))}


def parent_rows(headers, rows):
    """按父体行锚点返回 [(idx, row, parent_key)]；父体行 = SKU == 父SKU 或 父SKU 为空。"""
    h = header_map(headers)
    sku_c = h.get('SKU')
    psku_c = h.get('父SKU')
    if sku_c is None or psku_c is None:
        raise SystemExit('找不到 SKU / 父SKU 列')
    out = []
    seen = set()
    for i, r in enumerate(rows):
        if i == 0:
            # read_table 返回的 rows 含表头行，跳过以免把表头当数据
            if sku_c < len(r) and str(r[sku_c] or '').strip() == 'SKU':
                continue
        sku = str(r[sku_c] or '').strip() if sku_c < len(r) else ''
        psku = str(r[psku_c] or '').strip() if psku_c < len(r) else ''
        if not sku:
            continue
        key = psku or sku
        is_parent = (not psku) or (psku == sku)
        if is_parent and key not in seen:
            seen.add(key)
            out.append((i, r, key))
    return out


def collect_tasks(files, positions):
    """返回 [{sku, file, category, urls:{pos:url}}]，每个父体一组。"""
    items = []
    seen_skus = set()
    for f in files:
        headers, rows = read_table(f)
        ucols = find_url_cols(headers)
        h = header_map(headers)
        sku_c = h.get('SKU')
        psku_c = h.get('父SKU')
        cat_c = h.get('分类')
        if not ucols:
            continue
        parents = parent_rows(headers, rows)
        by_parent = {}
        for i, r in enumerate(rows):
            if i == 0 and sku_c is not None and sku_c < len(r) and str(r[sku_c] or '').strip() == 'SKU':
                continue
            sku = str(r[sku_c] or '').strip() if sku_c is not None and sku_c < len(r) else ''
            psku = str(r[psku_c] or '').strip() if psku_c is not None and psku_c < len(r) else ''
            if sku:
                by_parent.setdefault(psku or sku, []).append(i)
        for _, r, psku in parents:
            if psku in seen_skus:
                continue
            seen_skus.add(psku)
            urls = {}
            for pos in sorted(ucols):
                if len(urls) >= positions:
                    break
                ci = ucols[pos]
                u = str(r[ci] or '').strip() if ci < len(r) else ''
                if u.startswith('http'):
                    urls[pos] = u
            if not urls:
                for i in by_parent.get(psku, []):
                    for pos in sorted(ucols):
                        if len(urls) >= positions:
                            break
                        ci = ucols[pos]
                        u = str(rows[i][ci] or '').strip() if ci < len(rows[i]) else ''
                        if u.startswith('http'):
                            urls[pos] = u
                    if urls:
                        break
            items.append({
                'sku': psku,
                'file': os.path.basename(f),
                'category': str(r[cat_c] or '').strip() if cat_c is not None and cat_c < len(r) else '',
                'urls': urls,
            })
    return items


def _cache_path_for(url, cache_dir):
    key = hashlib.md5(url.encode('utf-8')).hexdigest()
    return os.path.join(cache_dir, key + '.img')


def fetch(url, cache_dir, timeout=8, retries=2, min_bytes=1000, verify_cache=False):
    """下载单张图片到断点缓存目录。返回 (path, err, from_cache)。"""
    path = _cache_path_for(url, cache_dir)
    if os.path.isfile(path) and os.path.getsize(path) >= min_bytes:
        if not verify_cache:
            return path, None, True
        try:
            with open(path, 'rb') as fh:
                if _is_valid_image_bytes(fh.read(), min_bytes=min_bytes):
                    return path, None, True
        except OSError:
            pass

    use_keepalive = _should_use_keepalive(url)
    err = None
    for attempt in range(retries + 1):
        try:
            if use_keepalive and attempt < max(1, retries):
                data = _fetch_keepalive(url, timeout=timeout)
            else:
                req = urllib.request.Request(
                    url, headers={'User-Agent': 'Mozilla/5.0', 'Accept': 'image/*,*/*;q=0.8'}
                )
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    data = resp.read()
            if len(data) < min_bytes:
                raise ValueError(f'too small ({len(data)} bytes < {min_bytes})')
            if not _is_valid_image_bytes(data, min_bytes=min_bytes):
                raise ValueError('invalid image bytes')
            tmp_path = f'{path}.{threading.get_ident()}.part'
            with open(tmp_path, 'wb') as f:
                f.write(data)
            os.replace(tmp_path, path)
            return path, None, False
        except urllib.error.HTTPError as e:
            err = f'HTTP {e.code}'
            if e.code not in _RETRY_HTTP_CODES:
                break
        except Exception as e:
            err = f'{type(e).__name__}: {e}'
        if attempt < retries:
            time.sleep(0.35 * (2 ** attempt) + random.uniform(0.0, 0.15))
    return None, err, False


def _open_rgb(path):
    with Image.open(path) as raw:
        if raw.mode in ('RGBA', 'LA') or (raw.mode == 'P' and 'transparency' in raw.info):
            rgba = raw.convert('RGBA')
            bg = Image.new('RGB', rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.split()[-1])
            return bg
        return raw.convert('RGB')


def make_sheet(tiles, out_path, cols=4, cell=380, label_h=34):
    """tiles = [(label, image_path)] -> 联系表 JPG。"""
    if not tiles:
        return
    rows = (len(tiles) + cols - 1) // cols
    canvas = Image.new('RGB', (cols * cell, rows * (cell + label_h)), (245, 245, 245))
    draw = ImageDraw.Draw(canvas)
    font = _load_label_font(15)
    for idx, (label, path) in enumerate(tiles):
        rr, cc = divmod(idx, cols)
        x, y = cc * cell, rr * (cell + label_h)
        try:
            im = _open_rgb(path)
            im.thumbnail((cell - 8, cell - 8), Image.Resampling.LANCZOS)
            canvas.paste(im, (x + (cell - im.width) // 2, y + (cell - im.height) // 2))
        except Exception:
            draw.rectangle([x + 4, y + 4, x + cell - 4, y + cell - 4], outline=(220, 60, 60), width=2)
        draw.text((x + 6, y + cell + 8), label[:48], fill=(20, 20, 20), font=font)
    canvas.save(out_path, 'JPEG', quality=88, optimize=True)


def make_strip(tiles, out_path, cell=300, label_h=28):
    """单个父体的多图位并排条。"""
    if not tiles:
        return
    canvas = Image.new('RGB', (len(tiles) * cell, cell + label_h), (245, 245, 245))
    draw = ImageDraw.Draw(canvas)
    font = _load_label_font(14)
    for idx, (label, path) in enumerate(tiles):
        x = idx * cell
        try:
            im = _open_rgb(path)
            im.thumbnail((cell - 8, cell - 8), Image.Resampling.LANCZOS)
            canvas.paste(im, (x + (cell - im.width) // 2, (cell - im.height) // 2))
        except Exception:
            draw.rectangle([x + 4, 4, x + cell - 4, cell - 4], outline=(220, 60, 60), width=2)
        draw.text((x + 6, cell + 5), label, fill=(20, 20, 20), font=font)
    canvas.save(out_path, 'JPEG', quality=88, optimize=True)


def make_closeup(src_path, out_path, size=600, box_ratio=(0.28, 0.22, 0.72, 0.78)):
    """高清原图按比例裁中心区域并等比适配放大（不拉伸变形）。"""
    try:
        im = _open_rgb(src_path)
        w, h = im.size
        x0, y0, x1, y1 = box_ratio
        box = (int(w * x0), int(h * y0), max(int(w * x0) + 1, int(w * x1)), max(int(h * y0) + 1, int(h * y1)))
        crop = im.crop(box)
        crop = ImageOps.fit(crop, (size, size), method=Image.Resampling.LANCZOS)
        crop.save(out_path, 'JPEG', quality=92, optimize=True)
        return True
    except Exception:
        return False


def main():
    ap = argparse.ArgumentParser(description='批量下载高清原图并生成联系表、多图位条与特写裁图（不自动分类）')
    ap.add_argument('--dir', default='', help='产品表目录（扫描 product_*.xlsx）')
    ap.add_argument('--file', action='append', default=[], help='单个产品表路径（可多次传入）')
    ap.add_argument('--out', required=True, help='输出工作目录')
    ap.add_argument('--cache-dir', default='', help='图片断点缓存目录，默认 <out>/_imgs')
    ap.add_argument('--workers', type=int, default=24)
    ap.add_argument('--positions', type=int, default=3, help='每父体下载前 N 个图位')
    ap.add_argument('--per-sheet', type=int, default=12)
    ap.add_argument('--timeout', type=int, default=8)
    ap.add_argument('--retries', type=int, default=2)
    ap.add_argument('--min-bytes', type=int, default=1000, help='有效图片最小字节数')
    ap.add_argument('--verify-cache', action='store_true', help='对已缓存文件也校验图片头完整性')
    ap.add_argument('--category-mode', choices=('auto', 'apparel', 'general'), default='auto',
                    help='品类模式：auto=自动判断，apparel=服装面料特写，general=通用主体细节特写')
    ap.add_argument('--closeup-mode', choices=('auto', 'fabric', 'detail', 'none'), default='auto',
                    help='特写模式：auto 跟随 category-mode，none 跳过特写裁图以提速')
    a = ap.parse_args()

    files = list(a.file)
    if a.dir:
        files += sorted(glob.glob(os.path.join(a.dir, 'product_*.xlsx')))
    files = [os.path.abspath(f) for f in files if '_备份_' not in os.path.basename(f)]
    if not files:
        raise SystemExit('没有产品表')

    t0 = time.perf_counter()
    items = collect_tasks(files, a.positions)
    cat_mode = _detect_category_mode(items, a.category_mode)
    if a.closeup_mode == 'auto':
        closeup_mode = 'fabric' if cat_mode == 'apparel' else 'detail'
    else:
        closeup_mode = a.closeup_mode

    out = Path(a.out)
    cache = Path(a.cache_dir) if a.cache_dir else out / '_imgs'
    strips = out / '多图位条'
    closeup_dir_name = '面料特写' if closeup_mode == 'fabric' else '细节特写'
    closeups = out / closeup_dir_name
    for d in (out, cache, strips):
        d.mkdir(parents=True, exist_ok=True)
    if closeup_mode != 'none':
        closeups.mkdir(parents=True, exist_ok=True)

    all_urls = sorted({u for it in items for u in it['urls'].values()})
    results = {}
    todo_urls = []
    cached_hits = 0
    for u in all_urls:
        p = _cache_path_for(u, str(cache))
        if not a.verify_cache and os.path.isfile(p) and os.path.getsize(p) >= a.min_bytes:
            results[u] = (p, None)
            cached_hits += 1
        else:
            todo_urls.append(u)

    print(
        f'IMAGES_PLAN parents={len(items)} urls={len(all_urls)} cached={cached_hits} '
        f'todo={len(todo_urls)} workers={a.workers} category={cat_mode} closeup={closeup_mode}',
        flush=True,
    )

    # 并发下载未命中缓存的 URL（线程本地 Keep-Alive 连接复用）
    dl_fails = 0
    if todo_urls:
        try:
            with concurrent.futures.ThreadPoolExecutor(max_workers=a.workers) as ex:
                futs = {
                    ex.submit(
                        fetch, u, str(cache), a.timeout, a.retries, a.min_bytes, a.verify_cache
                    ): u
                    for u in todo_urls
                }
                done = 0
                for fut in concurrent.futures.as_completed(futs):
                    u = futs[fut]
                    try:
                        path, err, from_cache = fut.result()
                    except Exception as e:
                        path, err, from_cache = None, f'{type(e).__name__}: {e}', False
                    if from_cache:
                        cached_hits += 1
                    results[u] = (path, err)
                    if err:
                        dl_fails += 1
                    done += 1
                    if done % 200 == 0 or done == len(todo_urls):
                        print(f'  downloaded {done}/{len(todo_urls)} {time.perf_counter()-t0:.1f}s', flush=True)
        finally:
            close_all_conns()

    dl_sec = time.perf_counter() - t0
    print(
        f'DOWNLOAD done={len(all_urls)} cached={cached_hits} fetched={len(todo_urls)} '
        f'fails={dl_fails} elapsed={dl_sec:.1f}s',
        flush=True,
    )

    # 生成联系表、多图位条与特写
    crop_box = (0.28, 0.22, 0.72, 0.78) if closeup_mode == 'fabric' else (0.20, 0.20, 0.80, 0.80)
    overview_tiles, index, warnings = [], [], []
    sheet_no = 0
    for it in items:
        tiles = []
        for pos, u in sorted(it['urls'].items()):
            path, err = results.get(u, (None, '未下载'))
            if path:
                tiles.append((f'P{pos}', path))
            else:
                warnings.append({'sku': it['sku'], 'pos': pos, 'error': err})
        if not tiles:
            warnings.append({'sku': it['sku'], 'pos': 0, 'error': '无可用图片'})
            continue
        safe_sku = _safe_name(it['sku'])
        strip_path = strips / f'{safe_sku}_strip.jpg'
        make_strip(tiles, str(strip_path))
        cu_paths = []
        if closeup_mode != 'none':
            for pos_i, (_, p) in enumerate(tiles[:2]):
                cu = closeups / f'{safe_sku}_p{pos_i+1}_closeup.jpg'
                if make_closeup(p, str(cu), box_ratio=crop_box):
                    cu_paths.append(str(cu))
        cur_sheet = (len(index) // a.per_sheet) + 1
        overview_tiles.append((it['sku'], tiles[0][1]))
        index.append({
            **it,
            'strip': str(strip_path),
            'closeups': cu_paths,
            'sheet': cur_sheet,
            'closeup_mode': closeup_mode,
            'review_needed': len(tiles) < a.positions or (closeup_mode != 'none' and not cu_paths),
        })
        if len(overview_tiles) >= a.per_sheet:
            sheet_no = cur_sheet
            make_sheet(overview_tiles, str(out / f'联系表_{sheet_no:02d}.jpg'))
            overview_tiles = []
    if overview_tiles:
        sheet_no = (len(index) - 1) // a.per_sheet + 1
        make_sheet(overview_tiles, str(out / f'联系表_{sheet_no:02d}.jpg'))

    with open(out / '_index.json', 'w', encoding='utf-8') as f:
        json.dump({
            'parents': len(items),
            'urls': len(all_urls),
            'cached_hits': cached_hits,
            'category_mode': cat_mode,
            'closeup_mode': closeup_mode,
            'download_sec': round(dl_sec, 1),
            'items': index,
            'warnings': warnings,
        }, f, ensure_ascii=False, indent=1)

    closeup_tip = (
        '再逐款看 `面料特写/*.jpg` 判面料（细条灯芯绒/绒面必须看特写），'
        if closeup_mode == 'fabric'
        else (
            '再逐款看 `细节特写/*.jpg` 核对材质/做工/接口等主体细节，'
            if closeup_mode == 'detail'
            else '当前已跳过特写裁图，如需细节核验请重跑并去掉 `--closeup-mode none`，'
        )
    )
    lines = [
        '# 看图分类集中判读清单', '',
        f'- 品类模式：`{cat_mode}`；特写模式：`{closeup_mode}`',
        f'- 父体数：{len(items)}；去重高清图：{len(all_urls)}（命中缓存 {cached_hits}）；下载耗时：{dl_sec:.1f}s；失败/缺图：{len(warnings)}',
        f'- 用法：先看 `联系表_*.jpg` 过外观/版型，{closeup_tip}',
        '  必要时看 `多图位条/*.jpg` 与 `_imgs/` 原图；**脚本不给分类结论，存疑附原图问用户**。', '',
        '| SKU | 分类(原表) | 图位 | 联系表 | 特写 | 备注 |', '|---|---|---|---|---|---|',
    ]
    for it in index:
        cu_names = ', '.join(Path(p).name for p in it['closeups']) if it['closeups'] else '-'
        lines.append(
            f'| {it["sku"]} | {it["category"]} | {",".join(str(p) for p in it["urls"])} '
            f'| 联系表_{it["sheet"]:02d}.jpg | {cu_names} '
            f'| {"需人工核对" if it["review_needed"] else ""} |'
        )
    if warnings:
        lines += ['', '## 下载/缺图清单', ''] + [f'- {w["sku"]} P{w["pos"]}: {w["error"]}' for w in warnings]
    with open(out / '看图判读清单.md', 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines) + '\n')

    print(
        f'REVIEW_READY parents={len(items)} sheets={sheet_no} '
        f'closeups={sum(len(i["closeups"]) for i in index)} warnings={len(warnings)} '
        f'total={time.perf_counter()-t0:.1f}s -> {out}',
        flush=True,
    )


if __name__ == '__main__':
    main()
