# -*- coding: utf-8 -*-
"""多站点配置加载层（纯标准库，零第三方依赖）。

支持站点：DE / US / UK / FR / IT / ES / JP / CA / AU（默认 DE，100% 向下兼容）。
站点配置文件路径：skills/amazon-de-pipeline-flash/config/sites/<CODE>.json
"""
import copy
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple

SKILL_DIR = Path(__file__).resolve().parents[2]  # .../amazon-de-pipeline-flash
CFG_PATH = SKILL_DIR / "config" / "口径.yaml"
SITES_DIR = SKILL_DIR / "config" / "sites"
DEFAULT_SITE = "DE"
SITE_ORDER: Tuple[str, ...] = ("DE", "US", "UK", "FR", "IT", "ES", "JP", "CA", "AU")
SITE_ALIASES: Dict[str, str] = {"GB": "UK"}
VALID_SHEET_KINDS: Tuple[str, ...] = ("template", "valid_values", "browse_data")

REQUIRED_SITE_FIELDS: Tuple[str, ...] = (
    "code",
    "name_zh",
    "domain",
    "marketplace_id",
    "locale",
    "language",
    "currency",
    "currency_symbols",
    "gpsr_required",
    "price_regex",
    "color_column_cands",
    "copy_columns",
    "title_range",
    "highlight_enabled",
    "highlight_range",
    "bullet_range",
    "bullet5_header",
    "search_term_max_bytes",
    "crowd_words",
    "stopwords",
    "template_sheets",
    "parentage",
    "units",
    "default_action",
    "default_condition",
    "default_fulfillment",
    "default_dg_hz",
    "variation_theme_tokens",
    "size_system_default",
)

_PROFILE_CACHE: Dict[str, dict] = {}


def _strip_json_comments(raw: str) -> str:
    """去掉 JSON 兼容配置里的 # 注释（尊重引号内 #）。"""
    out: List[str] = []
    for line in raw.splitlines():
        buf: List[str] = []
        in_str = False
        esc = False
        for ch in line:
            if esc:
                buf.append(ch)
                esc = False
            elif ch == "\\" and in_str:
                buf.append(ch)
                esc = True
            elif ch == '"':
                in_str = not in_str
                buf.append(ch)
            elif ch == "#" and not in_str:
                break
            else:
                buf.append(ch)
        out.append("".join(buf))
    return "\n".join(out)


def _read_cfg_site(cfg_path: Optional[Path] = None) -> Optional[str]:
    p = Path(cfg_path) if cfg_path else CFG_PATH
    if not p.is_file():
        return None
    try:
        raw = p.read_text(encoding="utf-8-sig")
        try:
            cfg = json.loads(raw)
        except json.JSONDecodeError:
            cfg = json.loads(_strip_json_comments(raw))
    except Exception as exc:
        print(f"[site_profile] 警告：解析 {p} 失败（{exc}），将回退默认站点 {DEFAULT_SITE}", file=sys.stderr)
        return None
    if not isinstance(cfg, dict):
        print(f"[site_profile] 警告：{p} 内容不是 JSON 对象，将回退默认站点 {DEFAULT_SITE}", file=sys.stderr)
        return None
    val = cfg.get("站点")
    if val is not None and str(val).strip():
        return str(val).strip()
    return None


def _available_codes() -> List[str]:
    if not SITES_DIR.is_dir():
        return []
    found = {p.stem.upper() for p in SITES_DIR.glob("*.json") if p.is_file()}
    ordered = [c for c in SITE_ORDER if c in found]
    extras = sorted(found - set(ordered))
    return ordered + extras


def _normalize_code(code: str) -> str:
    norm = str(code or "").strip().upper()
    return SITE_ALIASES.get(norm, norm)


def _load_raw_profile(code: str) -> dict:
    norm = _normalize_code(code)
    path = SITES_DIR / f"{norm}.json"
    if not path.is_file():
        avail = ", ".join(_available_codes()) or "(无)"
        raise ValueError(f"不支持的站点代码: {code!r}（可选: {avail}）")
    cached = _PROFILE_CACHE.get(norm)
    mtime_ns = path.stat().st_mtime_ns
    if cached is not None and cached.get("_mtime_ns") == mtime_ns:
        return copy.deepcopy(cached["data"])
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError(f"站点配置必须为 JSON 对象: {path}")
    missing = [k for k in REQUIRED_SITE_FIELDS if k not in data]
    if missing:
        raise ValueError(f"站点配置 {path.name} 缺少必需字段: {', '.join(missing)}")
    _PROFILE_CACHE[norm] = {"_mtime_ns": mtime_ns, "data": data}
    return copy.deepcopy(data)


def get_site_code(explicit: Optional[str] = None, cfg_path: Optional[str] = None) -> str:
    """获取当前生效的站点大写代码（如 DE / US / UK / FR / IT / ES / JP / CA / AU）。

    优先级：explicit 参数 > 口径.yaml["站点"] > DEFAULT_SITE ("DE")。
    """
    raw = explicit if (explicit is not None and str(explicit).strip()) else _read_cfg_site(cfg_path)
    if not raw:
        raw = DEFAULT_SITE
    code = _normalize_code(raw)
    if not (SITES_DIR / f"{code}.json").is_file():
        avail = ", ".join(_available_codes()) or "(无)"
        raise ValueError(f"不支持的站点代码: {raw!r}（可选: {avail}）")
    return code


def load_site_profile(site: Optional[str] = None, cfg_path: Optional[str] = None) -> dict:
    """加载指定（或当前配置默认）站点的完整配置字典副本。"""
    code = get_site_code(explicit=site, cfg_path=cfg_path)
    return _load_raw_profile(code)


def list_sites() -> List[dict]:
    """按固定常用顺序返回全部已配置站点的配置字典列表。"""
    return [_load_raw_profile(code) for code in _available_codes()]


def _fold_text(text: str) -> str:
    s = str(text or "").strip().lower()
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"\s+", " ", s)
    return s


def _gather_sheet_candidates(kind: str, site: Optional[str] = None) -> Tuple[List[str], List[str]]:
    if kind not in VALID_SHEET_KINDS:
        raise ValueError(f"不支持的工作表类型 kind={kind!r}（可选: {', '.join(VALID_SHEET_KINDS)}）")
    primary: List[str] = []
    seen_p = set()
    try:
        prof = load_site_profile(site=site)
        for name in prof.get("template_sheets", {}).get(kind, []):
            ns = str(name).strip()
            if ns and ns not in seen_p:
                primary.append(ns)
                seen_p.add(ns)
    except Exception:
        pass

    fallback: List[str] = []
    seen_f = set(seen_p)
    for prof in list_sites():
        for name in prof.get("template_sheets", {}).get(kind, []):
            ns = str(name).strip()
            if ns and ns not in seen_f:
                fallback.append(ns)
                seen_f.add(ns)
    return primary, fallback


def resolve_sheet_name(
    sheetnames: Iterable[str],
    kind: str,
    site: Optional[str] = None,
) -> Optional[str]:
    """从工作簿 sheetnames 中自动识别本地化工作表名。

    kind 取值：'template' | 'valid_values' | 'browse_data'。
    先优先目标站点的候选名（精确→去空格忽略大小写），再扫描全部站点候选名，
    最后尝试去音标子串模糊匹配（兼容如 "Template-US" / "Vorlage (1)"）。
    未命中返回 None。
    """
    names = [str(n) for n in (sheetnames or ())]
    if not names:
        return None
    primary, fallback = _gather_sheet_candidates(kind, site=site)

    # 1. 目标站点候选：精确 / 忽略大小写与首尾空白
    for cand in primary:
        if cand in names:
            return cand
    lower_map = {n.strip().lower(): n for n in names}
    for cand in primary:
        hit = lower_map.get(cand.strip().lower())
        if hit is not None:
            return hit

    # 2. 全部站点候选：精确 / 忽略大小写与首尾空白
    for cand in fallback:
        if cand in names:
            return cand
    for cand in fallback:
        hit = lower_map.get(cand.strip().lower())
        if hit is not None:
            return hit

    # 3. 去音标归一化精确 / 包含匹配
    folded_names = [(n, _fold_text(n)) for n in names]
    all_cands = primary + fallback
    for cand in all_cands:
        fc = _fold_text(cand)
        if not fc:
            continue
        for raw_n, fn in folded_names:
            if fn == fc:
                return raw_n
    for cand in all_cands:
        fc = _fold_text(cand)
        if len(fc) < 3:
            continue
        for raw_n, fn in folded_names:
            if fc in fn:
                return raw_n
    return None


def get_price_regex(site: Optional[str] = None) -> str:
    """返回指定站点建议价提取正则字符串（group(1) 为价格数字）。"""
    return str(load_site_profile(site=site)["price_regex"])


def get_color_cands(site: Optional[str] = None) -> Tuple[str, ...]:
    """返回指定站点颜色列名候选元组（本站点优先，通用兜底在后）。"""
    cands = load_site_profile(site=site).get("color_column_cands", [])
    return tuple(str(c) for c in cands if str(c).strip())


def get_currency_strip_tokens(site: Optional[str] = None) -> Tuple[str, ...]:
    """返回指定站点用于价格清洗/剥离的币种与货币符号元组。"""
    prof = load_site_profile(site=site)
    seen = []
    for tok in list(prof.get("currency_symbols", [])) + [prof.get("currency", "")]:
        s = str(tok or "").strip()
        if s and s not in seen:
            seen.append(s)
    return tuple(seen)


def is_gpsr_required(site: Optional[str] = None) -> bool:
    """返回指定站点是否强制要求欧盟 GPSR 合规邮箱（DE/FR/IT/ES=True，其余=False）。"""
    return bool(load_site_profile(site=site)["gpsr_required"])
