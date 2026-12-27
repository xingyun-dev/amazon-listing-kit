# -*- coding: utf-8 -*-
"""可自定义 Listing 生成逻辑配置加载与两层红线校验（纯标准库，零第三方依赖）。

三层叠加顺序（低 -> 高）：
  1) config/copy_style.default.json   出厂默认（随版本维护，永不被单次对话改脏）
  2) config/copy_style.local.json     本机长期默认（用户改逻辑默认写入这里，升级自动保留）
  3) --style <override.json>          单批临时覆盖（仅用户明确声明「仅这一次」时使用）

两层合规边界：
  - 第二层（风格偏好）：字数内限、人群前置、品牌进标题、大码体系词、亮点格式、五点小标题/标点/第5条/成分洗护限制、自然语言指令 → 100% 放开自定义。
  - 第一层（亚马逊官方硬红线）：平台字符上限（EU 标题>75 / 亮点>125 / 五点>=255）、禁符 &、官方促销/主观词豁免 → 默认锁定；
    仅当用户显式确认风险后写入 platform_overrides.acknowledged_risks，校验层才降级为 WARN 放行。
"""
import copy
import json
import os
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

SKILL_DIR = Path(__file__).resolve().parents[2]  # .../amazon-de-pipeline-flash
DEFAULT_STYLE_PATH = SKILL_DIR / "config" / "copy_style.default.json"
LOCAL_STYLE_PATH = SKILL_DIR / "config" / "copy_style.local.json"

VALID_HEADER_STYLES = ("colon", "bracket", "none")
VALID_CLAUSE_STYLES = ("semicolon", "sentence")
VALID_HL_FORMATS = ("comma_phrases", "sentence")
VALID_BULLET5_MODES = ("lieferumfang", "custom", "free")

# 站点官方硬上限兜底表（与 config/sites/*.json 保持一致）
SITE_OFFICIAL_LIMITS: Dict[str, dict] = {
    "DE": {"title_max": 75, "hl_enabled": True, "hl_max": 125, "bullet_max": 254, "title_lo": 68, "hl_lo": 110, "bullet_lo": 200, "title_target": 72, "bullet_target": 228, "bullet5_header": "Lieferumfang:"},
    "US": {"title_max": 200, "hl_enabled": False, "hl_max": 125, "bullet_max": 499, "title_lo": 140, "hl_lo": 110, "bullet_lo": 150, "title_target": 170, "bullet_target": 324, "bullet5_header": "Package Includes:"},
    "UK": {"title_max": 75, "hl_enabled": True, "hl_max": 125, "bullet_max": 254, "title_lo": 68, "hl_lo": 110, "bullet_lo": 200, "title_target": 71, "bullet_target": 227, "bullet5_header": "Package Includes:"},
    "FR": {"title_max": 75, "hl_enabled": True, "hl_max": 125, "bullet_max": 254, "title_lo": 68, "hl_lo": 110, "bullet_lo": 200, "title_target": 71, "bullet_target": 227, "bullet5_header": "Contenu:"},
    "IT": {"title_max": 75, "hl_enabled": True, "hl_max": 125, "bullet_max": 254, "title_lo": 68, "hl_lo": 110, "bullet_lo": 200, "title_target": 71, "bullet_target": 227, "bullet5_header": "Contenuto:"},
    "ES": {"title_max": 75, "hl_enabled": True, "hl_max": 125, "bullet_max": 254, "title_lo": 68, "hl_lo": 110, "bullet_lo": 200, "title_target": 71, "bullet_target": 227, "bullet5_header": "Contenido:"},
    "JP": {"title_max": 120, "hl_enabled": False, "hl_max": 125, "bullet_max": 250, "title_lo": 60, "hl_lo": 110, "bullet_lo": 100, "title_target": 90, "bullet_target": 175, "bullet5_header": "セット内容:"},
    "CA": {"title_max": 200, "hl_enabled": False, "hl_max": 125, "bullet_max": 499, "title_lo": 140, "hl_lo": 110, "bullet_lo": 150, "title_target": 170, "bullet_target": 324, "bullet5_header": "Package Includes:"},
    "AU": {"title_max": 200, "hl_enabled": False, "hl_max": 125, "bullet_max": 499, "title_lo": 140, "hl_lo": 110, "bullet_lo": 150, "title_target": 170, "bullet_target": 324, "bullet5_header": "Package Includes:"},
}

PLATFORM_RISK_CATALOG: Dict[str, dict] = {
    "title_max_exceeded": {
        "title": "标题超出站点官方字符上限",
        "impact": "EU 站（DE/UK/FR/IT/ES）标题超过 75 字符会触发 100476（亮点不可用）或搜索截断/抑制风险",
    },
    "highlight_max_exceeded": {
        "title": "商品亮点超出官方 125 字符上限",
        "impact": "超过 125 字符可能被亚马逊截断或上传报错",
    },
    "bullet_max_exceeded": {
        "title": "单条五点达到或超过 EU 官方 255 字符上限",
        "impact": "Seller Central EU 指南建议单条 <255 字符，超长可能触发合规提示或截断",
    },
    "allow_ampersand": {
        "title": "允许在文案中使用 & 符号",
        "impact": "亚马逊官方标题规范建议用对应语种连词（如 und/and）替代 &，避免格式违规风险",
    },
    "allow_promo_or_subjective": {
        "title": "豁免官方促销/主观/绝对化用语",
        "impact": "含促销、绝对化或无法证实的主观词可能触发标题/五点审核抑制或欧盟合规风险",
    },
}

# 用于识别用户 allow_words 是否触碰官方促销/主观/绝对化词汇
OFFICIAL_PROMO_SUBJ_WORDS = {
    "kostenlos", "kostenlose", "kostenloser", "gratis", "rabatt", "sale", "angebot",
    "aktion", "günstig", "billig", "versandkostenfrei", "qualitätsgarantie",
    "bestseller", "best seller", "free shipping", "hot item", "testsieger",
    "nr. 1", "nr.1", "nummer 1", "top-qualität", "perfekt", "perfekte", "perfekter",
    "unschlagbar", "neuheit", "neues produkt", "neu angekommen", "exklusiv", "reduziert",
    "beste", "besten", "bester", "garantiert", "garantieren", "garantie",
    "maximal", "maximale", "maximalen", "maximaler",
    "hochwertig", "hochwertige", "hochwertiger", "hochwertiges",
    "langlebig", "langlebige", "langlebiger", "ideal", "ideale", "idealer",
    "stets", "absolut", "送料無料", "最安値",
}

BUILTIN_DEFAULT_STYLE: dict = {
    "schema_version": 1,
    "profile_name": "kit-default",
    "updated_at": "2026-12-27",
    "source_note": "内置默认 Listing 生成逻辑",
    "title": {
        "lo": None,
        "hi": None,
        "target": None,
        "crowd_first": True,
        "brand_in_title": False,
        "max_sell_points": 1,
        "allow_size_system": False,
        "max_word_repeat": 2,
        "allow_dup_titles": False,
    },
    "highlight": {
        "enabled": None,
        "lo": None,
        "hi": None,
        "min_parts": 4,
        "max_parts": 7,
        "format": "comma_phrases",
    },
    "bullets": {
        "count": 5,
        "item_min": None,
        "item_max": None,
        "target": None,
        "bulk_lo": None,
        "bulk_hi": None,
        "header_style": "colon",
        "clause_style": "semicolon",
        "bullet5_mode": "lieferumfang",
        "bullet5_custom_header": "",
        "bullet5_custom_topic": "",
        "forbid_dedicated_fields": True,
    },
    "lexicon": {
        "extra_banned_words": [],
        "allow_words": [],
    },
    "platform_overrides": {
        "acknowledged_risks": [],
    },
    "custom_instructions": [],
    "reference_examples": [],
}


class PlatformRedlineError(Exception):
    """用户配置触碰未显式确认的第一层平台硬红线时抛出。"""

    def __init__(self, conflicts: List[dict]):
        self.conflicts = conflicts
        ids = ", ".join(c["id"] for c in conflicts)
        super().__init__(f"触碰未确认的平台硬红线: {ids}")


def deep_merge(base: dict, override: dict) -> dict:
    res = copy.deepcopy(base)
    if not isinstance(override, dict):
        return res
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(res.get(k), dict):
            res[k] = deep_merge(res[k], v)
        else:
            res[k] = copy.deepcopy(v)
    return res


def _read_json(path: Path) -> dict:
    raw = path.read_text(encoding="utf-8-sig")
    data = json.loads(raw)
    if not isinstance(data, dict):
        raise ValueError(f"配置文件必须为 JSON 对象: {path}")
    return data


def _load_default_raw() -> dict:
    if DEFAULT_STYLE_PATH.is_file():
        return deep_merge(BUILTIN_DEFAULT_STYLE, _read_json(DEFAULT_STYLE_PATH))
    return copy.deepcopy(BUILTIN_DEFAULT_STYLE)


def _site_limits(site_profile: Optional[dict] = None) -> dict:
    if not site_profile:
        return dict(SITE_OFFICIAL_LIMITS["DE"], code="DE", language="de")
    code = str(site_profile.get("code") or "DE").strip().upper()
    code = "UK" if code == "GB" else code
    fb = SITE_OFFICIAL_LIMITS.get(code, SITE_OFFICIAL_LIMITS["DE"])
    t_rng = site_profile.get("title_range") or [fb["title_lo"], fb["title_max"]]
    hl_en = site_profile.get("highlight_enabled")
    hl_en = fb["hl_enabled"] if hl_en is None else bool(hl_en)
    hl_rng = site_profile.get("highlight_range")
    b_rng = site_profile.get("bullet_range") or [fb["bullet_lo"], fb["bullet_max"]]
    t_lo, t_max = int(t_rng[0]), int(t_rng[1])
    b_lo, b_max = int(b_rng[0]), int(b_rng[1])
    return {
        "code": code,
        "language": str(site_profile.get("language") or "de"),
        "title_lo": t_lo,
        "title_max": t_max,
        "title_target": fb["title_target"] if code == "DE" else (t_lo + t_max) // 2,
        "hl_enabled": hl_en,
        "hl_lo": int(hl_rng[0]) if hl_rng else fb["hl_lo"],
        "hl_max": int(hl_rng[1]) if hl_rng else fb["hl_max"],
        "bullet_lo": b_lo,
        "bullet_max": b_max,
        "bullet_target": fb["bullet_target"] if code == "DE" else (b_lo + b_max) // 2,
        "bullet5_header": str(site_profile.get("bullet5_header") or fb["bullet5_header"]),
    }


def _diff_keys(default_obj: dict, current_obj: dict, prefix: str = "") -> List[str]:
    diffs: List[str] = []
    ignore = {"schema_version", "profile_name", "updated_at", "source_note"}
    for k, cv in current_obj.items():
        if not prefix and k in ignore:
            continue
        full = f"{prefix}.{k}" if prefix else k
        dv = default_obj.get(k)
        if isinstance(cv, dict) and isinstance(dv, dict):
            diffs.extend(_diff_keys(dv, cv, full))
        elif cv != dv:
            diffs.append(full)
    return diffs


def load_copy_style(style_path=None, site_profile: Optional[dict] = None, ignore_local: bool = False) -> dict:
    """加载并合并三层配置，将 null 站点字段解析为站点默认值。"""
    default_raw = _load_default_raw()
    merged = copy.deepcopy(default_raw)
    sources = ["出厂默认"]
    use_default_only = isinstance(style_path, str) and style_path.strip().upper() == "DEFAULT"
    local_exists = LOCAL_STYLE_PATH.is_file()
    override_resolved = ""

    if not use_default_only and not ignore_local and local_exists:
        merged = deep_merge(merged, _read_json(LOCAL_STYLE_PATH))
        sources.append("本机长期默认 (copy_style.local.json)")

    if style_path and not use_default_only:
        op = Path(style_path)
        if not op.is_file():
            raise FileNotFoundError(f"指定的 Listing 风格配置文件不存在: {op}")
        merged = deep_merge(merged, _read_json(op))
        override_resolved = str(op)
        sources.append(f"单批覆盖 ({op.name})")

    diffs = _diff_keys(default_raw, merged)
    limits = _site_limits(site_profile)

    # 解析站点继承的 null 字段
    t = merged.setdefault("title", {})
    if t.get("lo") is None:
        t["lo"] = limits["title_lo"]
    if t.get("hi") is None:
        t["hi"] = limits["title_max"]
    if t.get("target") is None:
        t["target"] = min(max(limits["title_target"], int(t["lo"])), int(t["hi"]))
    t["lo"], t["hi"], t["target"] = int(t["lo"]), int(t["hi"]), int(t["target"])
    t["max_word_repeat"] = int(t.get("max_word_repeat", 2))
    t["max_sell_points"] = int(t.get("max_sell_points", 1))
    t["crowd_first"] = bool(t.get("crowd_first", True))
    t["brand_in_title"] = bool(t.get("brand_in_title", False))
    t["allow_size_system"] = bool(t.get("allow_size_system", False))
    t["allow_dup_titles"] = bool(t.get("allow_dup_titles", False))

    hl = merged.setdefault("highlight", {})
    if hl.get("enabled") is None:
        hl["enabled"] = limits["hl_enabled"]
    if hl.get("lo") is None:
        hl["lo"] = limits["hl_lo"]
    if hl.get("hi") is None:
        hl["hi"] = limits["hl_max"]
    hl["enabled"] = bool(hl["enabled"])
    hl["lo"], hl["hi"] = int(hl["lo"]), int(hl["hi"])
    hl["min_parts"] = int(hl.get("min_parts", 4))
    hl["max_parts"] = int(hl.get("max_parts", 7))
    hl["format"] = str(hl.get("format") or "comma_phrases").strip().lower()
    if hl["format"] not in VALID_HL_FORMATS:
        raise ValueError(f"highlight.format 非法: {hl['format']!r}（可选: {', '.join(VALID_HL_FORMATS)}）")

    b = merged.setdefault("bullets", {})
    b["count"] = int(b.get("count", 5))
    if b.get("item_min") is None:
        b["item_min"] = limits["bullet_lo"]
    if b.get("item_max") is None:
        b["item_max"] = limits["bullet_max"]
    if b.get("target") is None:
        b["target"] = min(max(limits["bullet_target"], int(b["item_min"])), int(b["item_max"]))
    b["item_min"], b["item_max"], b["target"] = int(b["item_min"]), int(b["item_max"]), int(b["target"])
    if b.get("bulk_lo") is None:
        b["bulk_lo"] = 1024 if limits["code"] == "DE" and b["item_min"] == 200 else (b["count"] * b["item_min"] + max(0, b["count"] - 1) * 8)
    if b.get("bulk_hi") is None:
        b["bulk_hi"] = 1294 if limits["code"] == "DE" and b["item_max"] == 254 else (b["count"] * b["item_max"] + max(0, b["count"] - 1) * 8)
    b["bulk_lo"], b["bulk_hi"] = int(b["bulk_lo"]), int(b["bulk_hi"])
    b["header_style"] = str(b.get("header_style") or "colon").strip().lower()
    if b["header_style"] not in VALID_HEADER_STYLES:
        raise ValueError(f"bullets.header_style 非法: {b['header_style']!r}（可选: {', '.join(VALID_HEADER_STYLES)}）")
    b["clause_style"] = str(b.get("clause_style") or "semicolon").strip().lower()
    if b["clause_style"] not in VALID_CLAUSE_STYLES:
        raise ValueError(f"bullets.clause_style 非法: {b['clause_style']!r}（可选: {', '.join(VALID_CLAUSE_STYLES)}）")
    b["bullet5_mode"] = str(b.get("bullet5_mode") or "lieferumfang").strip().lower()
    if b["bullet5_mode"] not in VALID_BULLET5_MODES:
        raise ValueError(f"bullets.bullet5_mode 非法: {b['bullet5_mode']!r}（可选: {', '.join(VALID_BULLET5_MODES)}）")
    b["forbid_dedicated_fields"] = bool(b.get("forbid_dedicated_fields", True))
    b["bullet5_custom_header"] = str(b.get("bullet5_custom_header") or "").strip()
    b["bullet5_custom_topic"] = str(b.get("bullet5_custom_topic") or "").strip()
    b["default_bullet5_header"] = limits["bullet5_header"]

    lex = merged.setdefault("lexicon", {})
    lex["extra_banned_words"] = [str(w).strip().lower() for w in (lex.get("extra_banned_words") or []) if str(w).strip()]
    lex["allow_words"] = [str(w).strip().lower() for w in (lex.get("allow_words") or []) if str(w).strip()]

    po = merged.setdefault("platform_overrides", {})
    ack = []
    for r in (po.get("acknowledged_risks") or []):
        rs = str(r).strip()
        if rs and rs not in ack:
            ack.append(rs)
    po["acknowledged_risks"] = ack

    merged["custom_instructions"] = [str(x).strip() for x in (merged.get("custom_instructions") or []) if str(x).strip()]
    merged["reference_examples"] = [str(x).strip() for x in (merged.get("reference_examples") or []) if str(x).strip()]

    merged["_meta"] = {
        "source_label": " → ".join(sources),
        "local_exists": local_exists,
        "local_path": str(LOCAL_STYLE_PATH),
        "default_path": str(DEFAULT_STYLE_PATH),
        "override_path": override_resolved,
        "custom_diffs": diffs,
        "acknowledged_risks": list(ack),
        "site_official_limits": limits,
    }
    return merged


def check_platform_conflicts(style: dict, site_profile: Optional[dict] = None) -> Tuple[List[dict], List[dict]]:
    """检查第一层平台红线冲突，返回 (unacknowledged, acknowledged)。"""
    limits = (style.get("_meta") or {}).get("site_official_limits") or _site_limits(site_profile)
    t = style.get("title") or {}
    hl = style.get("highlight") or {}
    b = style.get("bullets") or {}
    lex = style.get("lexicon") or {}
    ack = set((style.get("platform_overrides") or {}).get("acknowledged_risks") or [])

    found: List[dict] = []

    def _push(risk_id: str, detail: str):
        info = PLATFORM_RISK_CATALOG[risk_id]
        found.append({
            "id": risk_id,
            "title": info["title"],
            "detail": detail,
            "impact": info["impact"],
        })

    if t.get("hi") is not None and int(t["hi"]) > int(limits["title_max"]):
        _push("title_max_exceeded", f"当前设置 title.hi={t['hi']}，高于 {limits['code']} 站官方上限 {limits['title_max']}")
    if hl.get("enabled") and hl.get("hi") is not None and int(hl["hi"]) > 125:
        _push("highlight_max_exceeded", f"当前设置 highlight.hi={hl['hi']}，高于官方上限 125")
    if limits["code"] in ("DE", "UK", "FR", "IT", "ES") and b.get("item_max") is not None and int(b["item_max"]) >= 255:
        _push("bullet_max_exceeded", f"当前设置 bullets.item_max={b['item_max']}，达到或超过 EU 官方上限 255")

    allow_hits = [w for w in (lex.get("allow_words") or []) if str(w).strip().lower() in OFFICIAL_PROMO_SUBJ_WORDS]
    if allow_hits:
        _push("allow_promo_or_subjective", f"allow_words 包含官方促销/主观词: {', '.join(sorted(set(allow_hits)))}")

    unack = [c for c in found if c["id"] not in ack]
    acked = [c for c in found if c["id"] in ack]
    return unack, acked


def save_copy_style(
    patch: dict,
    scope: str = "local",
    override_path=None,
    acknowledge_risks: Optional[List[str]] = None,
    site_profile: Optional[dict] = None,
) -> Path:
    """合并补丁并校验平台硬红线后原子写入目标配置文件。"""
    if scope == "local":
        target = LOCAL_STYLE_PATH
    elif scope == "batch":
        if not override_path:
            raise ValueError("scope='batch' 时必须提供 override_path")
        target = Path(override_path)
    else:
        raise ValueError(f"不支持的 scope: {scope!r}（可选: local, batch）")

    existing = _read_json(target) if target.is_file() else {}
    updated = deep_merge(existing, patch or {})
    updated["updated_at"] = datetime.now().strftime("%Y-%m-%d")

    if acknowledge_risks:
        po = updated.setdefault("platform_overrides", {})
        cur_ack = [str(x).strip() for x in (po.get("acknowledged_risks") or []) if str(x).strip()]
        for rid in acknowledge_risks:
            rs = str(rid).strip()
            if not rs:
                continue
            if rs not in PLATFORM_RISK_CATALOG:
                raise ValueError(f"未知的风险确认 ID: {rs!r}（可选: {', '.join(PLATFORM_RISK_CATALOG)}）")
            if rs not in cur_ack:
                cur_ack.append(rs)
        po["acknowledged_risks"] = cur_ack

    # 用完整三层视角做红线与枚举校验
    default_raw = _load_default_raw()
    preview = copy.deepcopy(default_raw)
    if scope == "batch" and LOCAL_STYLE_PATH.is_file():
        preview = deep_merge(preview, _read_json(LOCAL_STYLE_PATH))
    preview = deep_merge(preview, updated)
    # 先校验枚举合法性
    if preview.get("highlight", {}).get("format", "comma_phrases") not in VALID_HL_FORMATS:
        raise ValueError(f"highlight.format 非法，可选: {', '.join(VALID_HL_FORMATS)}")
    if preview.get("bullets", {}).get("header_style", "colon") not in VALID_HEADER_STYLES:
        raise ValueError(f"bullets.header_style 非法，可选: {', '.join(VALID_HEADER_STYLES)}")
    if preview.get("bullets", {}).get("clause_style", "semicolon") not in VALID_CLAUSE_STYLES:
        raise ValueError(f"bullets.clause_style 非法，可选: {', '.join(VALID_CLAUSE_STYLES)}")
    if preview.get("bullets", {}).get("bullet5_mode", "lieferumfang") not in VALID_BULLET5_MODES:
        raise ValueError(f"bullets.bullet5_mode 非法，可选: {', '.join(VALID_BULLET5_MODES)}")

    # 校验站点解析后的红线
    limits = _site_limits(site_profile)
    check_obj = copy.deepcopy(preview)
    if check_obj.get("title", {}).get("hi") is None:
        check_obj.setdefault("title", {})["hi"] = limits["title_max"]
    if check_obj.get("highlight", {}).get("enabled") is None:
        check_obj.setdefault("highlight", {})["enabled"] = limits["hl_enabled"]
    if check_obj.get("highlight", {}).get("hi") is None:
        check_obj.setdefault("highlight", {})["hi"] = limits["hl_max"]
    if check_obj.get("bullets", {}).get("item_max") is None:
        check_obj.setdefault("bullets", {})["item_max"] = limits["bullet_max"]
    check_obj["_meta"] = {"site_official_limits": limits}

    unack, _ = check_platform_conflicts(check_obj, site_profile=site_profile)
    if unack:
        raise PlatformRedlineError(unack)

    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".copy_style.", suffix=".tmp", dir=str(target.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(updated, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
        os.replace(tmp_name, target)
    except Exception:
        if os.path.exists(tmp_name):
            try:
                os.unlink(tmp_name)
            except Exception:
                pass
        raise
    return target


def reset_local_style() -> bool:
    """删除本机长期默认配置 copy_style.local.json，恢复出厂默认。"""
    if LOCAL_STYLE_PATH.is_file():
        LOCAL_STYLE_PATH.unlink()
        return True
    return False


def format_style_summary_card(style: dict, site_profile: Optional[dict] = None) -> str:
    """渲染 Step 4 入口展示给用户的一屏精简中文摘要卡。"""
    meta = style.get("_meta") or {}
    limits = meta.get("site_official_limits") or _site_limits(site_profile)
    diffs = set(meta.get("custom_diffs") or [])
    ack = meta.get("acknowledged_risks") or []

    def mark(*keys) -> str:
        return " [已自定义]" if any(k in diffs for k in keys) else ""

    t = style["title"]
    hl = style["highlight"]
    b = style["bullets"]
    lex = style["lexicon"]
    hdr_lbl = {"colon": "Header: 正文", "bracket": "【Header】正文", "none": "无小标题纯正文"}[b["header_style"]]
    clause_lbl = {"semicolon": "分号 ; 分句、无句号", "sentence": "正常句号完整句"}[b["clause_style"]]
    hl_fmt_lbl = {"comma_phrases": "逗号短语、非完整句", "sentence": "允许完整句/句号"}[hl["format"]]
    if b["bullet5_mode"] == "lieferumfang":
        b5_lbl = f"固定 {b['default_bullet5_header']} 正面交付"
    elif b["bullet5_mode"] == "custom":
        b5_lbl = f"自定义（{b['bullet5_custom_header'] or '未填标题'} / {b['bullet5_custom_topic'] or '未填主题'}）"
    else:
        b5_lbl = "自由安排（不强制第 5 条主题）"

    lines = [
        f"## 当前 Listing 生成逻辑摘要（站点：{limits['code']}）",
        f"- **生效配置**：{meta.get('source_label', '出厂默认')}"
        + (f"（含 {len(diffs)} 项自定义）" if diffs else "（全部出厂默认）"),
        "",
        "### 第一层：亚马逊官方合规红线（默认锁定，确认风险后可单项降级 WARN）",
        f"- 官方上限：标题 ≤{limits['title_max']} 字符 / 亮点 ≤125 字符 / 五点单条 ≤{limits['bullet_max']} 字符 / 250词 ≤249B（DE）",
        "- 默认禁用：`&`、禁符 `! $ ? _ { } ^ ¬ ¦`、第三方品牌词、促销/绝对化/主观词、无证医疗宣称、父体颜色与尺码",
    ]
    if ack:
        ack_txt = ", ".join(f"{r}（{PLATFORM_RISK_CATALOG[r]['title']}）" if r in PLATFORM_RISK_CATALOG else r for r in ack)
        lines.append(f"- **已确认降级为 WARN 的风险项**：{ack_txt}")

    lines.extend([
        "",
        "### 第二层：Listing 风格偏好（100% 开放自定义，改动默认长期记住）",
        f"- **标题**：{t['lo']}–{t['hi']} 字符（目标 {t['target']}）{mark('title.lo', 'title.hi', 'title.target')}；"
        f"人群词前置={'开' if t['crowd_first'] else '关'}{mark('title.crowd_first')}；"
        f"品牌进标题={'开' if t['brand_in_title'] else '关'}{mark('title.brand_in_title')}；"
        f"最大卖点数={t['max_sell_points']}{mark('title.max_sell_points')}；"
        f"尺码体系词(大码)进标题={'允许' if t['allow_size_system'] else '禁止'}{mark('title.allow_size_system')}；"
        f"同词重复≤{t['max_word_repeat']}{mark('title.max_word_repeat')}；"
        f"允许重复标题={'是' if t['allow_dup_titles'] else '否'}{mark('title.allow_dup_titles')}",
        f"- **亮点**：{'启用' if hl['enabled'] else '关闭'}{mark('highlight.enabled')}；"
        f"{hl['lo']}–{hl['hi']} 字符，{hl['min_parts']}–{hl['max_parts']} 段，{hl_fmt_lbl}"
        f"{mark('highlight.lo', 'highlight.hi', 'highlight.min_parts', 'highlight.max_parts', 'highlight.format')}",
        f"- **五点**：{b['count']} 条，单条 {b['item_min']}–{b['item_max']}（目标 {b['target']}，整串 {b['bulk_lo']}–{b['bulk_hi']}）"
        f"{mark('bullets.count', 'bullets.item_min', 'bullets.item_max', 'bullets.target', 'bullets.bulk_lo', 'bullets.bulk_hi')}；"
        f"格式={hdr_lbl}{mark('bullets.header_style')}；"
        f"标点={clause_lbl}{mark('bullets.clause_style')}；"
        f"第5条={b5_lbl}{mark('bullets.bullet5_mode', 'bullets.bullet5_custom_header', 'bullets.bullet5_custom_topic')}；"
        f"禁重复成分/洗护/原产国={'是' if b['forbid_dedicated_fields'] else '否'}{mark('bullets.forbid_dedicated_fields')}",
        f"- **词库覆盖**：增补禁词={len(lex['extra_banned_words'])} 个"
        + (f"（{', '.join(lex['extra_banned_words'][:8])}）" if lex["extra_banned_words"] else "")
        + f"；豁免词={len(lex['allow_words'])} 个"
        + (f"（{', '.join(lex['allow_words'][:8])}）" if lex["allow_words"] else ""),
    ])
    ins = style.get("custom_instructions") or []
    if ins:
        lines.append(f"- **自定义写作指令**（{len(ins)} 条）：")
        for i, item in enumerate(ins, 1):
            lines.append(f"  {i}. {item}")
    else:
        lines.append("- **自定义写作指令**：无")

    lines.extend([
        "",
        "请选择下一步：",
        "1. **按当前逻辑直接写**",
        "2. **微调几项规则**（告诉我改哪些，默认存入本机长期配置 `copy_style.local.json`，说「仅这一次」则只对本批生效）",
        "3. **按我提供的模板/Prompt/参考样例重写逻辑**",
    ])
    return "\n".join(lines)
