# -*- coding: utf-8 -*-
"""flash 版公共库：配置加载 / 探查缓存 / 表头名定位 / 单次读取 / zip 级写。
所有脚本共用，杜绝每批重写。零第三方依赖（口径.yaml 用 JSON 兼容写法）。"""
import os, re, json, hashlib, zipfile, shutil
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parents[2]          # .../amazon-de-pipeline-flash
CFG_PATH = SKILL_DIR / "config" / "口径.yaml"
CACHE_DIR = SKILL_DIR / "cache"


# ---------- 配置：唯一权威 ----------
def load_cfg(path=None):
    """加载口径.yaml。JSON 兼容写法，跳过 # 注释行与行尾注释。"""
    p = Path(path) if path else CFG_PATH
    raw = p.read_text(encoding="utf-8")
    # 去 # 注释（简单状态机，尊重引号内的 #）
    out, in_str, esc = [], False, False
    for line in raw.splitlines():
        buf, i = [], 0
        while i < len(line):
            ch = line[i]
            if esc:
                buf.append(ch); esc = False
            elif ch == "\\" and in_str:
                buf.append(ch); esc = True
            elif ch == '"':
                in_str = not in_str; buf.append(ch)
            elif ch == "#" and not in_str:
                break
            else:
                buf.append(ch)
            i += 1
        out.append("".join(buf))
    return json.loads("\n".join(out))


# ---------- 探查缓存：按 product type + 模板指纹复用 ----------
def tpl_fingerprint(tpl_path):
    """模板指纹：文件名 + 大小 + mtime，足够判定同模板。"""
    p = Path(tpl_path)
    st = p.stat()
    return hashlib.md5(f"{p.name}|{st.st_size}|{int(st.st_mtime)}".encode()).hexdigest()[:12]


def cache_path(kind, key):
    """kind: tpl / valid / nodes / color / tree；key: 指纹或 product type。"""
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    safe = re.sub(r"[^A-Za-z0-9_\-]", "_", str(key))
    return CACHE_DIR / f"{kind}_{safe}.json"


def cache_get(kind, key, max_age_days=None):
    p = cache_path(kind, key)
    if not p.exists():
        return None
    if max_age_days is not None:
        import time
        if time.time() - p.stat().st_mtime > max_age_days * 86400:
            return None
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return None


def cache_set(kind, key, data):
    p = cache_path(kind, key)
    p.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    return p


# ---------- 表头名定位：不写死列号 ----------
def norm_api(api):
    """去掉 marketplace 参数：[marketplace_id=...] / [language=...] 等。"""
    return re.sub(r"\[[^\]]*\]", "", str(api or "")).strip()


def build_header_map(ws, header_row=5):
    """第5行 API 名 -> 列号。返回 {(norm_api, raw): col} 与首个匹配优先。"""
    m = {}
    for c in range(1, ws.max_column + 1):
        raw = ws.cell(header_row, c).value
        if raw:
            k = norm_api(raw)
            m.setdefault(k, c)
    return m


def find_col(header_map, key_substr):
    """按 API 名子串找列号（先精确后包含）。"""
    for k, c in header_map.items():
        if k == key_substr:
            return c
    for k, c in header_map.items():
        if key_substr.lower() in k.lower():
            return c
    return None


# ---------- 颜色双槽：Farbe 原值透传，色系映射兜底 ----------
def color_family_of(color, fam_map):
    """按原值查法定色系；有任意前缀时再按 '#' 后内容兜底。

    只用于 color#1.standardized_values#1（Farbzuordnung）查表，
    绝不改写写进 color#1.value（Farbe）的原值——一切以原产品表为准。
    """
    c = str(color or "").strip()
    if c in fam_map:
        return fam_map[c]
    if "#" in c:
        tail = c.split("#", 1)[1].strip()
        if tail in fam_map:
            return fam_map[tail]
    return None


# ---------- 单次读取：一次读成 list，杜绝逐格随机访问 ----------
def read_rows(ws, values_only=True):
    return list(ws.iter_rows(values_only=values_only))


def rows_to_dicts(rows, header_row_index=0):
    hdr = [str(h) if h is not None else "" for h in rows[header_row_index]]
    ix = {h: i for i, h in enumerate(hdr)}
    return hdr, ix, rows[header_row_index + 1:]


# ---------- zip 级写：只换目标 sheet 的 xml，其余部件逐字节复制 ----------
def zip_replace_sheet(src, dst, sheet_xml_path, new_xml_bytes):
    """src/dst 均为 .xlsm。只替换 sheet_xml_path 的内容。"""
    src, dst = Path(src), Path(dst)
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_xml_path:
                data = new_xml_bytes
            zout.writestr(item, data)
    return dst


def zip_diff_parts(a, b):
    """返回两 xlsm 之间内容不同的 zip 部件名列表。"""
    with zipfile.ZipFile(a) as za, zipfile.ZipFile(b) as zb:
        na, nb = set(za.namelist()), set(zb.namelist())
        changed = sorted(n for n in na & nb if za.read(n) != zb.read(n))
        return {"missing": sorted(na - nb), "extra": sorted(nb - na), "changed": changed}


def ensure_no_lock(directory):
    """检查 ~$ 锁文件，有则抛错（文件被 Excel/WPS 占用）。"""
    locks = list(Path(directory).glob("~$*"))
    if locks:
        raise RuntimeError("文件被占用（存在锁文件），请先关闭 Excel/WPS: " + ", ".join(str(x) for x in locks))
    return True
