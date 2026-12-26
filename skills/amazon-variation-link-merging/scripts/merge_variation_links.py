#!/usr/bin/env python3
"""把同一款产品的多条链接合并成一条大链接（亚马逊变体合并前处理，跨品类通用版）。

改进点：
    1) 表头名自动定位列（SKU / 父SKU / 产品标题 / 产品名称 / 颜色 / 材质品名 / 纤维成分 / 产品缩略图），
       换 ERP 导出表或非服装表都不会读错列；仍支持手动传列字母/数字覆盖。
    2) 增强归一化：扩展常见颜色词（按长度降序）+ 剥离无材质含义的括号注释（保留加绒/加厚/薄款等差异词）。
    3) 新增 --suggest 两级候选召回模式（只读，不改原表）：
       - Tier 1（高置信）：规范化英文标题一致 OR 规范化中文品名一致（哪怕仅一边一致也强制召回），
         并自动标出两款材质品名/纤维成分是否一致。
       - Tier 2（相似）：英文实词 Jaccard >= --sim-threshold 或中文品名 bigram Jaccard >= 0.50。
       配合看图环节 + 人工确认闸门，避免死板文本比对漏合并，也避免盲并跨材质/跨结构款。

用法：
    python merge_variation_links.py --input 表.xlsx --suggest [--suggest-json out.json]
    python merge_variation_links.py --input 表.xlsx --output 结果.xlsx --thumbs /tmp/thumbs.png
    python merge_variation_links.py --input 表.xlsx --dry-run
    python merge_variation_links.py --input 表.xlsx --output 结果.xlsx --extra "根SKU:子SKU1,子SKU2"
"""
import argparse
import copy
import io
import json
import os
import posixpath
import re
import sys
import unicodedata
import warnings
import xml.etree.ElementTree as ET
import zipfile

warnings.filterwarnings("ignore")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Font
    from openpyxl.styles.colors import Color
except ImportError:
    sys.exit("需要 openpyxl：pip install openpyxl")

# 按长度降序匹配，避免短词截断长色词
COLOR_WORDS = sorted([
    "香槟金色", "玫瑰金色", "香槟金", "玫瑰金", "西瓜红", "酒红色", "深蓝色", "浅蓝色",
    "天蓝色", "宝蓝色", "藏青色", "湖蓝色", "深灰色", "浅灰色", "炭灰色", "军绿色",
    "墨绿色", "薄荷绿", "果绿色", "卡其色", "咖啡色", "焦糖色", "杏白色", "米白色",
    "米黄色", "玫红色", "深紫色", "浅紫色", "紫红色", "橘红色", "橘黄色",
    "黑色", "白色", "灰色", "红色", "蓝色", "绿色", "黄色", "粉色", "紫色",
    "棕色", "橙色", "米色", "杏色", "驼色", "金色", "银色", "酒红", "藏青",
    "宝蓝", "深灰", "浅灰", "墨绿", "军绿", "玫红", "纯色",
], key=len, reverse=True)

# 仅剥离无材质/结构差异意义的括号备注（严禁剥离 加绒/加厚/薄款/不加绒 等材质词）
NOISE_BRACKETS_RE = re.compile(
    r"[（(]\s*(?:印花|纯色|有里布|无里布|带内衬|带胸垫|有内衬|新款|升级款|常规款|热卖|爆款|均码|多色)\s*[）)]"
)

EN_STOP = {
    "women", "womens", "women's", "woman", "ladies", "lady", "female", "girls", "girl",
    "men", "mens", "men's", "boys", "boy", "kids", "unisex", "adult",
    "solid", "color", "colored", "coloured", "fashion", "fashionable", "casual",
    "new", "style", "trendy", "chic", "elegant", "sexy", "cute", "lovely",
    "for", "with", "and", "or", "in", "of", "the", "a", "an", "to", "on", "by", "from",
    "spring", "summer", "fall", "autumn", "winter", "daily", "party", "evening", "club",
    "holiday", "festival", "festive", "wedding", "dinner", "ball", "prom", "night", "out",
    "sparkly", "sparkling", "glitter", "glittery", "shiny", "shimmer", "bling", "sequin", "sequined", "sequins",
    "size", "plus", "loose", "slim", "comfortable", "soft", "lightweight",
    "tops", "top", "shirt", "shirts", "blouse", "blouses", "pants", "trousers", "skirt", "skirts",
}

HEADER_ALIASES = {
    "sku": (["SKU", "Seller SKU", "MSKU", "商品编码"], "A"),
    "parent": (["父SKU", "父 SKU", "Parent SKU", "父体SKU"], "B"),
    "title": (["产品标题", "英文标题", "标题", "Title"], "J"),
    "name": (["产品名称", "中文品名", "品名", "名称", "Name"], "K"),
    "color": (["亚马逊德国站颜色", "颜色", "Color", "Colour"], "L"),
    "thumb": (["产品缩略图", "缩略图", "主图缩略图"], "H"),
    "material": (["材质品名", "材质", "面料", "Material"], None),
    "fabric": (["纤维成分(EU Fabric)", "纤维成分", "面料成分", "成分"], None),
}


def col_idx(ref: str) -> int:
    ref = str(ref).strip().upper()
    if ref.isdigit():
        return int(ref)
    n = 0
    for ch in ref:
        n = n * 26 + (ord(ch) - 64)
    return n


def resolve_col(headers, key, explicit):
    if explicit:
        return col_idx(explicit)
    aliases, fallback = HEADER_ALIASES[key]
    for a in aliases:
        al = a.lower()
        for idx, h in enumerate(headers, 1):
            if h == a or h.lower() == al:
                return idx
    for a in aliases:
        al = a.lower()
        for idx, h in enumerate(headers, 1):
            hl = h.lower()
            if al not in hl:
                continue
            if "自定义" in h and "自定义" not in a:
                continue
            if "父" in h and "父" not in a:
                continue
            if key == "thumb" and "代理链接" in h:
                continue
            return idx
    return col_idx(fallback) if fallback else None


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


def norm_title(t) -> str:
    t = unicodedata.normalize("NFKC", str(t or "")).lower()
    t = re.sub(r"[’‘`´]", "'", t)
    return re.sub(r"[\s\u3000]+", " ", t).strip()


def norm_name(n) -> str:
    s = unicodedata.normalize("NFKC", str(n or "")).strip()
    s = NOISE_BRACKETS_RE.sub("", s)
    for w in COLOR_WORDS:
        s = s.replace(w, "")
    s = re.sub(r"[，,、/\\；;。\-\s\u3000]+", "", s)
    return s.strip()


def en_tokens(t: str) -> set:
    toks = re.findall(r"[a-z0-9]+(?:'[a-z]+)?", norm_title(t))
    out = set()
    for w in toks:
        wl = w.replace("'s", "")
        if len(wl) <= 1 or wl in EN_STOP:
            continue
        out.add(wl)
    return out


def zh_bigrams(s: str) -> set:
    s = norm_name(s)
    # 去掉过于宽泛的前缀词再做 bigram
    for noise in ("女士", "女式", "男式", "男士", "女童", "男童", "儿童", "新款", "时尚", "休闲", "秋冬", "春夏", "春季", "夏季", "冬季", "秋季"):
        s = s.replace(noise, "")
    if len(s) < 2:
        return {s} if s else set()
    return {s[i:i + 2] for i in range(len(s) - 1)}


def jaccard(a: set, b: set) -> float:
    if not a or not b:
        return 0.0
    return len(a & b) / len(a | b)


def mat_label(x):
    m = x.get("material", "")
    f = x.get("fabric", "")
    if m and f:
        return f"{m} ({f})"
    return m or f or "未标"


def check_mat_same(x, y):
    mx, my = x.get("material", "").strip().lower(), y.get("material", "").strip().lower()
    fx, fy = x.get("fabric", "").strip().lower(), y.get("fabric", "").strip().lower()
    # 名称中显式加绒/不加绒/薄款差异直接告警（先剥离“不加绒/无绒/非加绒”等否定词，避免子串误判）
    def _has_fleece(name):
        s = re.sub(r"(?:不|非|无|未)(?:加绒|加厚|带绒|起绒)", "", str(name or ""))
        return ("加绒" in s or "加厚" in s or "带绒" in s)
    fl_x = _has_fleece(x["name_raw"])
    fl_y = _has_fleece(y["name_raw"])
    if fl_x != fl_y:
        return False, "加绒/厚度标识不同"
    if mx and my and mx != my:
        return False, f"材质品名不同: {x['material']} vs {y['material']}"
    if fx and fy and fx != fy:
        return False, f"成分不同: {x['fabric']} vs {y['fabric']}"
    if not mx and not my and not fx and not fy:
        return True, "未标材质(需看图核)"
    return True, "材质一致"


class DSU:
    def __init__(self, items):
        self.p = {x: x for x in items}

    def find(self, x):
        while self.p[x] != x:
            self.p[x] = self.p[self.p[x]]
            x = self.p[x]
        return x

    def union(self, a, b):
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.p[rb] = ra


def build_thumbs(raw_bytes, ws, out_png, thumb_col, label_col, max_px=150, cols=6):
    """把每一行的产品缩略图拼成联系表，便于人工核对是否同款。"""
    if not thumb_col:
        print("[thumbs] 未识别到缩略图列，跳过")
        return
    try:
        from PIL import Image, ImageDraw
    except ImportError:
        print("[thumbs] 缺少 Pillow，跳过")
        return
    imgs = {}
    for img in getattr(ws, "_images", []):
        try:
            f = img.anchor._from
        except Exception:
            continue
        if f.col + 1 == thumb_col:
            imgs[f.row + 1] = img
    if not imgs:
        print("[thumbs] 未找到该列的嵌入图片")
        return
    n = len(imgs)
    cell_w, cell_h = max_px + 8, max_px + 26
    W, H = cols * cell_w, ((n + cols - 1) // cols) * cell_h
    canvas = Image.new("RGB", (W, H), "white")
    dr = ImageDraw.Draw(canvas)
    drawn = 0
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
        znames = set(zf.namelist())
        for i, r in enumerate(sorted(imgs)):
            try:
                p = imgs[r].path.lstrip("/")
                if p not in znames:
                    p = posixpath.normpath(p)
                raw = zf.read(p)
                im = Image.open(io.BytesIO(raw)).convert("RGB")
            except Exception:
                continue
            im.thumbnail((max_px, max_px))
            x = (i % cols) * cell_w + 4
            y = (i // cols) * cell_h + 4
            canvas.paste(im, (x + (max_px - im.width) // 2, y))
            dr.text((x, y + max_px + 4), f"r{r} {str(ws.cell(r, label_col).value)[:14]}", fill="black")
            drawn += 1
    out_dir = os.path.dirname(os.path.abspath(out_png))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    canvas.save(out_png)
    print(f"[thumbs] 已输出 {out_png}（{n} 行 → {drawn} 张图）")


def run_suggest(rows, sim_th, json_out, src_path):
    roots = [x for x in rows if x["par"] == ""]
    tier1_pairs = []
    tier2_pairs = []
    t1_keys = set()

    for i in range(len(roots)):
        for j in range(i + 1, len(roots)):
            a, b = roots[i], roots[j]
            en_eq = bool(a["title"] and a["title"] == b["title"])
            zh_eq = bool(a["name"] and a["name"] == b["name"])
            mat_ok, mat_note = check_mat_same(a, b)
            if en_eq or zh_eq:
                reason = "中英文均一致" if (en_eq and zh_eq) else ("英文标题一致" if en_eq else "中文品名一致")
                tier1_pairs.append({
                    "a": a["sku"], "b": b["sku"], "reason": reason,
                    "mat_ok": mat_ok, "mat_note": mat_note,
                    "name_a": a["name_raw"], "name_b": b["name_raw"],
                    "title_a": a["title_raw"], "title_b": b["title_raw"],
                    "mat_a": mat_label(a), "mat_b": mat_label(b),
                })
                t1_keys.add((a["sku"], b["sku"]))
            else:
                je = jaccard(en_tokens(a["title_raw"]), en_tokens(b["title_raw"]))
                jz = jaccard(zh_bigrams(a["name_raw"]), zh_bigrams(b["name_raw"]))
                if je >= sim_th or jz >= 0.50:
                    tier2_pairs.append({
                        "a": a["sku"], "b": b["sku"],
                        "en_sim": round(je, 2), "zh_sim": round(jz, 2),
                        "mat_ok": mat_ok, "mat_note": mat_note,
                        "name_a": a["name_raw"], "name_b": b["name_raw"],
                        "title_a": a["title_raw"], "title_b": b["title_raw"],
                        "mat_a": mat_label(a), "mat_b": mat_label(b),
                    })

    tier2_pairs.sort(key=lambda p: (-max(p["en_sim"], p["zh_sim"]), p["a"], p["b"]))

    # 将 Tier 1 且材质一致的配对聚成推荐 --extra 连通组（根取行号最靠前者）
    row_order = {x["sku"]: x["row"] for x in roots}
    dsu = DSU([x["sku"] for x in roots])
    for p in tier1_pairs:
        if p["mat_ok"]:
            dsu.union(p["a"], p["b"])
    comp = {}
    for x in roots:
        comp.setdefault(dsu.find(x["sku"]), []).append(x["sku"])
    extra_hints = []
    for members in comp.values():
        if len(members) >= 2:
            members.sort(key=lambda s: row_order[s])
            extra_hints.append(f"{members[0]}:{','.join(members[1:])}")

    print(f"[suggest] {os.path.basename(src_path)} | 父体 {len(roots)} 个 | Tier1 高置信 {len(tier1_pairs)} 对 | Tier2 相似 {len(tier2_pairs)} 对")
    if tier1_pairs:
        print("  --- Tier 1 高置信候选（标题一致 OR 品名一致，仍须看图确认大版型）---")
        for p in tier1_pairs:
            flag = "材质一致" if p["mat_ok"] else f"⚠ {p['mat_note']}"
            print(f"    {p['a']} <-> {p['b']} | {p['reason']} | [{flag}]")
            if p["reason"] != "中英文均一致":
                print(f"      A: {p['name_a'][:36]} | {p['title_a'][:55]}")
                print(f"      B: {p['name_b'][:36]} | {p['title_b'][:55]}")
    if tier2_pairs:
        print("  --- Tier 2 相似候选（重点交看图环节核验大版型/结构）---")
        for p in tier2_pairs[:20]:
            flag = "材质一致" if p["mat_ok"] else f"⚠ {p['mat_note']}"
            print(f"    {p['a']} <-> {p['b']} | en={p['en_sim']:.2f} zh={p['zh_sim']:.2f} | [{flag}]")
            print(f"      A: {p['name_a'][:36]} | {p['title_a'][:55]}")
            print(f"      B: {p['name_b'][:36]} | {p['title_b'][:55]}")
        if len(tier2_pairs) > 20:
            print(f"    ... 其余 {len(tier2_pairs) - 20} 对见 --suggest-json")
    if extra_hints:
        print("  --- Tier 1 且材质一致 --extra 参考（确认后传入）---")
        print("    " + " ".join(f'--extra "{h}"' for h in extra_hints))

    if json_out:
        os.makedirs(os.path.dirname(os.path.abspath(json_out)), exist_ok=True)
        with open(json_out, "w", encoding="utf-8") as fh:
            json.dump({
                "file": os.path.basename(src_path),
                "parent_count": len(roots),
                "tier1": tier1_pairs,
                "tier2": tier2_pairs,
                "suggested_extra": extra_hints,
            }, fh, ensure_ascii=False, indent=2)
        print(f"  [suggest-json] {json_out}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", default=None, help="正式回写必填；--suggest/--dry-run 可省")
    ap.add_argument("--sheet", default=None)
    ap.add_argument("--sku-col", default=None)
    ap.add_argument("--parent-col", default=None)
    ap.add_argument("--title-col", default=None)
    ap.add_argument("--name-col", default=None)
    ap.add_argument("--color-col", default=None, help="颜色列（仅用于报告展示）")
    ap.add_argument("--thumb-col", default=None, help="产品缩略图列（用于 --thumbs）")
    ap.add_argument("--material-col", default=None, help="材质品名列（用于候选差异提示）")
    ap.add_argument("--fabric-col", default=None, help="纤维成分列（用于候选差异提示）")
    ap.add_argument("--first-row", type=int, default=2)
    ap.add_argument("--thumbs", default=None, help="输出缩略图联系表的路径")
    ap.add_argument("--extra", action="append", default=[], help='强制合并：--extra "根SKU:子SKU1,子SKU2"')
    ap.add_argument("--no-auto", action="store_true", help="禁用按中英文标题完全一致自动合并，仅执行 --extra 指定组")
    ap.add_argument("--suggest", action="store_true", help="只读输出两级候选合并对（Tier1 高置信 / Tier2 相似）")
    ap.add_argument("--suggest-json", default=None, help="可选：把 --suggest 结果写入 JSON")
    ap.add_argument("--sim-threshold", type=float, default=0.45, help="Tier2 英文标题实词 Jaccard 阈值")
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    if not a.suggest and not a.dry_run and not a.output:
        sys.exit("正式回写必须提供 --output（只读勘察请加 --suggest 或 --dry-run）")

    with open(a.input, "rb") as fh:
        raw_bytes = fh.read()
    if raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
        sys.exit("检测到真正的旧版二进制 .xls (OLE2)，当前环境未安装 xlrd，请先另存为 .xlsx")

    wb = load_workbook(io.BytesIO(raw_bytes), read_only=bool(a.suggest and not a.thumbs), data_only=bool(a.suggest))
    try:
        if a.sheet and a.sheet not in wb.sheetnames:
            sys.exit(f"找不到工作表: {a.sheet}（可选: {wb.sheetnames}）")
        ws = wb[a.sheet] if a.sheet else wb.active

        if a.suggest and not a.thumbs:
            all_rows = list(ws.iter_rows(values_only=True))
            if not all_rows:
                sys.exit("空工作表")
            headers = [str(v or "").strip() for v in all_rows[0]]
            sku_c = resolve_col(headers, "sku", a.sku_col)
            par_c = resolve_col(headers, "parent", a.parent_col)
            ti_c = resolve_col(headers, "title", a.title_col)
            nm_c = resolve_col(headers, "name", a.name_col)
            color_c = resolve_col(headers, "color", a.color_col)
            mat_c = resolve_col(headers, "material", a.material_col)
            fab_c = resolve_col(headers, "fabric", a.fabric_col)
            print(f"[cols] sku={sku_c} parent={par_c} title={ti_c} name={nm_c} color={color_c} mat={mat_c} fab={fab_c}")
            if not all((sku_c, par_c, ti_c, nm_c)):
                sys.exit(f"缺少必要列（sku={sku_c}, parent={par_c}, title={ti_c}, name={nm_c}），请用参数显式指定")

            def cell_v(row_tup, c):
                return row_tup[c - 1] if (c and c - 1 < len(row_tup)) else None

            rows = []
            for idx, rt in enumerate(all_rows[a.first_row - 1:], start=a.first_row):
                sku = str(cell_v(rt, sku_c) or "").strip()
                if not sku:
                    continue
                par = str(cell_v(rt, par_c) or "").strip()
                ti_raw = str(cell_v(rt, ti_c) or "").strip()
                nm_raw = str(cell_v(rt, nm_c) or "").strip()
                rows.append(dict(
                    row=idx, sku=sku, par=par,
                    title_raw=ti_raw, title=norm_title(ti_raw),
                    name_raw=nm_raw, name=norm_name(nm_raw),
                    color=str(cell_v(rt, color_c) or "").strip(),
                    material=str(cell_v(rt, mat_c) or "").strip(),
                    fabric=str(cell_v(rt, fab_c) or "").strip(),
                ))
            run_suggest(rows, a.sim_threshold, a.suggest_json, a.input)
            return

        headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        sku_c = resolve_col(headers, "sku", a.sku_col)
        par_c = resolve_col(headers, "parent", a.parent_col)
        ti_c = resolve_col(headers, "title", a.title_col)
        nm_c = resolve_col(headers, "name", a.name_col)
        color_c = resolve_col(headers, "color", a.color_col)
        thumb_c = resolve_col(headers, "thumb", a.thumb_col)
        mat_c = resolve_col(headers, "material", a.material_col)
        fab_c = resolve_col(headers, "fabric", a.fabric_col)
        print(f"[cols] sku={sku_c} parent={par_c} title={ti_c} name={nm_c} color={color_c} thumb={thumb_c} mat={mat_c} fab={fab_c}")
        if not all((sku_c, par_c, ti_c, nm_c)):
            sys.exit(f"缺少必要列（sku={sku_c}, parent={par_c}, title={ti_c}, name={nm_c}），请用参数显式指定")

        last = ws.max_row
        rows = []
        for r in range(a.first_row, last + 1):
            sku = str(ws.cell(r, sku_c).value or "").strip()
            par = str(ws.cell(r, par_c).value or "").strip()
            if not sku:
                continue
            ti_raw = str(ws.cell(r, ti_c).value or "").strip()
            nm_raw = str(ws.cell(r, nm_c).value or "").strip()
            rows.append(dict(
                row=r, sku=sku, par=par,
                title_raw=ti_raw, title=norm_title(ti_raw),
                name_raw=nm_raw, name=norm_name(nm_raw),
                color=str(ws.cell(r, color_c).value or "").strip() if color_c else "",
                material=str(ws.cell(r, mat_c).value or "").strip() if mat_c else "",
                fabric=str(ws.cell(r, fab_c).value or "").strip() if fab_c else "",
            ))

        if a.thumbs:
            build_thumbs(raw_bytes, ws, a.thumbs, thumb_c, sku_c)
        if a.suggest:
            run_suggest(rows, a.sim_threshold, a.suggest_json, a.input)
            return

        sku_set = {m["sku"] for m in rows}
        # 先解析 --extra（人工指定的跨标题同款组）
        extra_specs = []
        extra_skus = set()
        for item in a.extra:
            root, _, children = item.partition(":")
            root = root.strip()
            children = [c.strip() for c in children.split(",") if c.strip()]
            if not root or not children:
                print(f"[warn] 忽略格式无效的 --extra: {item!r}（应为 根SKU:子SKU1,子SKU2）")
                continue
            missing_refs = [x for x in [root] + children if x not in sku_set]
            if missing_refs:
                print(f"[warn] --extra {item!r} 中有 SKU 不在表内: {missing_refs}")
            extra_specs.append((root, children))
            extra_skus.add(root)
            extra_skus.update(children)

        groups = {}
        for x in rows:
            groups.setdefault((x["title"], x["name"]), []).append(x)

        plans, report = [], []
        if not a.no_auto:
            for (title, name), members in groups.items():
                roots = [m for m in members if m["par"] == ""]
                if len(roots) < 2:
                    continue
                if any(m["sku"] in extra_skus or m["par"] in extra_skus for m in members):
                    print(f"[skip-auto] 与 --extra 重叠，跳过自动组: {[r['sku'] for r in roots]}")
                    continue
                root = roots[0]["sku"]
                sub_skus = {r["sku"] for r in roots[1:]}
                all_members = [m for m in rows if m["sku"] == root or m["sku"] in sub_skus or m["par"] in sub_skus]
                plans.append((root, [r["sku"] for r in roots], all_members))
        else:
            print("[no-auto] 已禁用自动合并，仅执行 --extra 指定组")

        # 强制合并（跨标题同款，人工指定）
        for root, children in extra_specs:
            members = [m for m in rows if m["sku"] == root or m["sku"] in children or (m["par"] in children)]
            if not members:
                continue
            plans.append((root, [root] + children, members))
            print(f"[extra] 强制合并进 {root}: {children}")

        plans.sort(key=lambda p: min(m["row"] for m in p[2]))

        plan_cells, red_cells = {}, 0
        for root, subroots, members in plans:
            for m in members:
                if m["sku"] == root:
                    continue
                is_subparent = m["par"] == ""
                plan_cells[m["row"]] = (root, is_subparent)
                if is_subparent:
                    red_cells += 1
            report.append((root, subroots, members))

        img_before = count_zip_images(raw_bytes)
        if not a.dry_run:
            for r, (new_b, is_red) in plan_cells.items():
                cell = ws.cell(r, par_c)
                cell.value = new_b
                if is_red:
                    f = copy.copy(cell.font) if cell.font else Font()
                    f.color = Color(rgb="FFFF0000")
                    cell.font = f
            os.makedirs(os.path.dirname(os.path.abspath(a.output)), exist_ok=True)
            wb.save(a.output)
            with open(a.output, "rb") as fh:
                img_after = count_zip_images(fh.read())
            if img_before >= 0 and img_after >= 0 and img_before != img_after:
                print(f"[warn] 浮动图片数量变化: {img_before} -> {img_after}，请立即核查锚点！")
            elif img_before >= 0:
                print(f"[images] 浮动图片保持: {img_before} -> {img_after}")

        print(f"可合并大链接: {len(plans)} / 改写单元格: {len(plan_cells)}（其中红字子父行 {red_cells}）")
        for root, subroots, members in report:
            colors = [m["color"] for m in members if m["color"]]
            print(f"  {root} <- {[s for s in subroots if s != root]} | {len(members)} 行 | 颜色: {colors[:12]}{' ...' if len(colors) > 12 else ''}")
        if a.dry_run:
            print("[dry-run] 未写文件")
        else:
            print(f"已写出: {a.output}")
    finally:
        wb.close()


if __name__ == "__main__":
    main()
