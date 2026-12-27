#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""amazon-listing-kit 安装器与健康体检（跨平台，纯标准库）。

用法：
  python install.py --check                               # 环境自检（Python/依赖/平台能力）
  python install.py --doctor                              # 全包健康体检（py_compile/口径/JSON/文档断链/环境/跨平台/回退正则/legacy 残留）
  python install.py --list                                # 看包里有哪些 skill
  python install.py --target antigravity [--force]        # 整包安装到 ~/.gemini/config/skills/amazon-listing-kit
  python install.py --target workbuddy   [--force]        # 装到用户级 ~/.workbuddy/skills（WorkBuddy 直接可用）
  python install.py --target project     [--force]        # 装到当前目录 ./.workbuddy/skills（项目级）
  python install.py --target claude      [--force]        # 装到 ~/.claude/skills（Claude Code）
  python install.py --target codex       [--force]        # 装到 ~/.codex/skills（Codex CLI）
  python install.py --target cursor      [--force]        # 装到 ~/.cursor/skills（Cursor）
  python install.py --target agents      [--force]        # 装到 ~/.agents/skills（通用 Agent Skills 标准路径）
  python install.py --dest D:\\work\\my-repo [--force]    # 整包拷到指定工作区（豆包 / 通用仓库）
  python install.py --uninstall --target antigravity [--dry-run]  # 卸载已安装目录（支持 --dest）
  加 --reset-config 可在 --force 覆盖时重置已有 config/口径.yaml（默认保留用户配置）。
  加 --dry-run 只打印将要做的事，不落盘；--doctor 可加 --json 输出结构化结果。

说明：
  - antigravity 目标：将整个 kit 便携包复制到 ~/.gemini/config/skills/amazon-listing-kit（保留 AGENTS.md 与单入口路由）。
  - workbuddy / project / claude / codex / cursor / agents 目标：把 skills/ 下每个 skill 目录逐个复制到目标目录，已存在则跳过（--force 覆盖）。
  - dest 目标：把整个 kit（含 AGENTS.md / 使用指南 / examples）复制到 <dest>/amazon-listing-kit。
"""
import argparse
import ast
import hashlib
import json
import os
import platform
import py_compile
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

KIT = Path(__file__).resolve().parent
KIT_DIR_NAME = "amazon-listing-kit"
LEGACY_KIT_DIR_NAME = "amazon-de-pipeline-flash-kit"
SRC_SKILLS = KIT / "skills"
FLASH_ROOT = SRC_SKILLS / "amazon-de-pipeline-flash"
IGNORE_PATTERNS = (
    "__pycache__", "*.pyc", "*.pyo", ".DS_Store", "Thumbs.db",
    "*.bak", "*.zip", "~$*", ".git", ".venv", "venv", "dist",
)
_IGNORE_FN = shutil.ignore_patterns(*IGNORE_PATTERNS)


def _kit_copy_ignore(src_dir, names):
    """复制过滤函数：忽略缓存产物/垃圾文件，但保留 cache/README.txt。"""
    ignored = set(_IGNORE_FN(src_dir, names))
    if Path(src_dir).name == "cache":
        for n in names:
            if n != "README.txt":
                ignored.add(n)
    return ignored


IGNORE = _kit_copy_ignore
_SKIP_SCAN_DIRS = {"__pycache__", ".git", ".venv", "venv", "dist"}
SKIP_SUBSTRINGS = ("*", "<", ">", "...", "{", "}", "xxx", "示例")


def pkg_skills():
    if not SRC_SKILLS.is_dir():
        return []
    return sorted(p.name for p in SRC_SKILLS.iterdir() if (p / "SKILL.md").is_file())


def detect_powershell():
    """探测 PowerShell 可用性与版本（Windows 区分 5.1 与 7+）。"""
    exe = shutil.which("powershell") if os.name == "nt" else shutil.which("pwsh")
    if not exe:
        return {"available": False, "path": "", "version": ""}
    ver = ""
    try:
        r = subprocess.run(
            [exe, "-NoProfile", "-Command", "$PSVersionTable.PSVersion.ToString()"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=8,
        )
        if r.returncode == 0:
            ver = (r.stdout or "").strip()
    except Exception:
        pass
    return {"available": True, "path": exe, "version": ver}


def check_env():
    print("== 环境自检 ==")
    print("Python :", sys.version.split()[0], "|", sys.executable)
    print("         ↑ 这一行路径就是本包各处命令里的 PY（本包不写死任何解释器路径，换机器重跑本行即可）")
    print("系统   :", platform.system(), platform.release(), "|", sys.platform)
    ok = sys.version_info >= (3, 10)
    print("版本要求: 3.10+ ->", "OK" if ok else "太旧，请升级 Python")
    mods = [("openpyxl", "openpyxl"), ("PIL", "Pillow"), ("numpy", "numpy"),
            ("scipy", "scipy"), ("cv2", "opencv-python-headless")]
    missing = []
    for mod, pipname in mods:
        try:
            m = __import__(mod)
            print("依赖   : %-9s %s" % (mod, getattr(m, "__version__", "已安装")))
        except Exception:
            print("依赖   : %-9s 缺失（pip install %s）" % (mod, pipname))
            missing.append(pipname)
    if missing:
        print("修复   : python -m pip install -r requirements.txt")
    ps = detect_powershell()
    if ps["available"]:
        print("PS     : %s (%s)" % (ps["version"] or "已安装", ps["path"]))
    else:
        print("PS     : 未检测到（%s）" % ("部分 .ps1 功能不可用" if os.name == "nt" else "非 Windows 可忽略"))
    print("能力   :", "Windows 全功能（红框终检 / 独占占用体检 / 建目录 .ps1 可用）"
          if os.name == "nt" else
          "非 Windows（红框终检不可用，gate full 会标 SKIP 并返回退出码 2；其余纯 Python 步骤可用）")
    # 友好提示：若 口径.yaml 仍含占位值，引导运行 setup_config.py
    cfg_path = FLASH_ROOT / "config" / "口径.yaml"
    if cfg_path.is_file():
        try:
            cfg = json.loads(_strip_hash_comments(cfg_path.read_text(encoding="utf-8")))
            b = cfg.get("品牌与主体", {})
            brand = str(b.get("品牌", ""))
            emails = b.get("GPSR_邮箱", []) or []
            site_code = str(cfg.get("站点", "DE")).strip().upper() or "DE"
            if site_code == "GB":
                site_code = "UK"
            gpsr_req = True
            site_file = FLASH_ROOT / "config" / "sites" / f"{site_code}.json"
            if site_file.is_file():
                sdata = json.loads(site_file.read_text(encoding="utf-8"))
                gpsr_req = bool(sdata.get("gpsr_required", True))
            need_email_warn = gpsr_req and any("example.com" in str(e).lower() for e in emails)
            if brand in ("", "YOUR_BRAND") or need_email_warn:
                print(f"配置   : [提示] 当前站点={site_code}，口径.yaml 仍使用公开占位值（YOUR_BRAND{' / example.com' if gpsr_req else ''}）")
                print("         正式上架前请运行: python setup_config.py（1 分钟完成站点/品牌/定价配置）")
            else:
                print(f"配置   : 已自定义店铺配置（站点={site_code}，品牌={brand}，GPSR必需={gpsr_req}，邮箱={len(emails)} 个）")
        except Exception:
            pass
    return 0 if ok and not missing else 1


def _strip_hash_comments(text):
    return "\n".join(line for line in text.splitlines() if not line.lstrip().startswith("#"))


def _iter_kit_files(suffix=None):
    for p in sorted(KIT.rglob("*")):
        if not p.is_file():
            continue
        rel_parts = p.relative_to(KIT).parts[:-1]
        if any(part in _SKIP_SCAN_DIRS or part.startswith("_tmp") for part in rel_parts):
            continue
        if suffix and p.suffix.lower() != suffix.lower():
            continue
        yield p


def _check_py_compile():
    py_files = list(_iter_kit_files(".py"))
    errors = []
    with tempfile.TemporaryDirectory(prefix="flash_doctor_") as tmp:
        tmp_dir = Path(tmp)
        for i, pf in enumerate(py_files):
            cfile = tmp_dir / f"m_{i}.pyc"
            try:
                py_compile.compile(str(pf), cfile=str(cfile), doraise=True)
            except py_compile.PyCompileError as e:
                errors.append({"file": pf.relative_to(KIT).as_posix(), "error": str(e.msg)})
            except Exception as e:
                errors.append({"file": pf.relative_to(KIT).as_posix(), "error": str(e)})
    return {"total": len(py_files), "ok": len(py_files) - len(errors), "errors": errors}


def _check_json_and_config():
    errors = []
    warnings = []
    json_files = list(_iter_kit_files(".json"))
    for jf in json_files:
        try:
            json.loads(jf.read_text(encoding="utf-8"))
        except Exception as e:
            errors.append({"file": jf.relative_to(KIT).as_posix(), "error": f"JSON 解析失败: {e}"})

    # 校对 mappings/*.json 非空且为 dict
    mappings_dir = FLASH_ROOT / "config" / "mappings"
    mapping_count = 0
    if mappings_dir.is_dir():
        for mf in sorted(mappings_dir.glob("*.json")):
            mapping_count += 1
            try:
                data = json.loads(mf.read_text(encoding="utf-8"))
                if not isinstance(data, dict) or not data:
                    errors.append({"file": mf.relative_to(KIT).as_posix(), "error": "mapping 必须为非空 JSON 对象"})
            except Exception:
                pass  # 已在上一步报 JSON 错误

    # 校对 config/sites/*.json 合法性与必需字段
    sites_dir = FLASH_ROOT / "config" / "sites"
    site_profiles = {}
    site_count = 0
    required_site_fields = (
        "code", "name_zh", "domain", "marketplace_id", "locale", "language",
        "currency", "currency_symbols", "gpsr_required", "price_regex",
        "color_column_cands", "copy_columns", "title_range", "highlight_enabled",
        "highlight_range", "bullet_range", "bullet5_header", "search_term_max_bytes",
        "crowd_words", "stopwords", "template_sheets", "parentage", "units",
        "default_action", "default_condition", "default_fulfillment", "default_dg_hz",
        "variation_theme_tokens", "size_system_default",
    )
    if sites_dir.is_dir():
        for sf in sorted(sites_dir.glob("*.json")):
            site_count += 1
            try:
                sdata = json.loads(sf.read_text(encoding="utf-8"))
                if not isinstance(sdata, dict) or not sdata:
                    errors.append({"file": sf.relative_to(KIT).as_posix(), "error": "site JSON 必须为非空对象"})
                    continue
                missing_sf = [fk for fk in required_site_fields if fk not in sdata]
                if missing_sf:
                    errors.append({
                        "file": sf.relative_to(KIT).as_posix(),
                        "error": f"缺少必需字段: {', '.join(missing_sf)}",
                    })
                scode = str(sdata.get("code", "")).upper()
                if scode != sf.stem.upper():
                    errors.append({
                        "file": sf.relative_to(KIT).as_posix(),
                        "error": f"code={scode!r} 与文件名 {sf.stem!r} 不一致",
                    })
                prx = sdata.get("price_regex")
                if isinstance(prx, str) and prx:
                    try:
                        re.compile(prx)
                    except re.error as re_err:
                        errors.append({
                            "file": sf.relative_to(KIT).as_posix(),
                            "error": f"price_regex 正则非法: {re_err}",
                        })
                site_profiles[scode] = sdata
            except Exception:
                pass  # JSON 解析失败已在上一步记录
        for exp_code in ("DE", "US", "UK", "FR", "IT", "ES", "JP", "CA", "AU"):
            if exp_code not in site_profiles:
                errors.append({"file": f"config/sites/{exp_code}.json", "error": f"缺少核心站点配置 {exp_code}.json"})
    else:
        errors.append({"file": "skills/amazon-de-pipeline-flash/config/sites", "error": "站点配置目录缺失"})

    # 校验 口径.yaml
    cfg_path = FLASH_ROOT / "config" / "口径.yaml"
    cfg_version = ""
    if not cfg_path.is_file():
        errors.append({"file": "skills/amazon-de-pipeline-flash/config/口径.yaml", "error": "文件缺失"})
        return {"json_total": len(json_files), "mapping_count": mapping_count, "site_count": site_count,
                "cfg_version": "", "errors": errors, "warnings": warnings}

    cfg = None
    try:
        raw = cfg_path.read_text(encoding="utf-8")
        try:
            cfg = json.loads(raw)
        except json.JSONDecodeError:
            cfg = json.loads(_strip_hash_comments(raw))
            warnings.append("口径.yaml 含 # 注释行（建议保持纯 JSON 兼容写法）")
    except Exception as e:
        errors.append({"file": cfg_path.relative_to(KIT).as_posix(), "error": f"解析失败: {e}"})
        return {"json_total": len(json_files), "mapping_count": mapping_count, "site_count": site_count,
                "cfg_version": "", "errors": errors, "warnings": warnings}

    required_keys = (
        "_版本", "品牌与主体", "命名与目录", "定价", "表格结构", "文案约束",
        "取词", "Aplus六图", "模板填写", "主图", "红框终检", "分流与验收",
        "交付门禁", "_变更记录",
    )
    for k in required_keys:
        if k not in cfg:
            errors.append({"file": "口径.yaml", "error": f"缺少必需顶级键: {k}"})

    cfg_version = str(cfg.get("_版本", ""))
    cur_site = str(cfg.get("站点", "DE") or "DE").strip().upper()
    if cur_site == "GB":
        cur_site = "UK"
    if site_profiles and cur_site not in site_profiles:
        errors.append({"file": "口径.yaml", "error": f"站点={cur_site!r} 无对应 config/sites/{cur_site}.json"})
    gpsr_required = bool(site_profiles.get(cur_site, {}).get("gpsr_required", True))
    # 尝试使用 lib/site_profile.py 交叉校验 is_gpsr_required
    try:
        scripts_dir = str(FLASH_ROOT / "scripts")
        if scripts_dir not in sys.path:
            sys.path.insert(0, scripts_dir)
        from lib import site_profile as _sp
        gpsr_required = _sp.is_gpsr_required(site=cur_site)
    except Exception:
        pass

    # 关键字段一致性校验
    brand = cfg.get("品牌与主体", {})
    emails = brand.get("GPSR_邮箱", [])
    if gpsr_required:
        if not isinstance(emails, list) or len(emails) < 2 or not all(isinstance(x, str) and "@" in x for x in emails):
            errors.append({"file": "口径.yaml", "error": f"当前站点 {cur_site} 需 GPSR，品牌与主体.GPSR_邮箱 必须为>=2个有效邮箱的列表，当前: {emails!r}"})
    else:
        if emails is not None and not isinstance(emails, list):
            errors.append({"file": "口径.yaml", "error": f"品牌与主体.GPSR_邮箱 必须为列表（非 EU 站点可为空），当前: {emails!r}"})
        elif isinstance(emails, list) and any(str(x).strip() and "@" not in str(x) for x in emails):
            errors.append({"file": "口径.yaml", "error": f"品牌与主体.GPSR_邮箱 含无效邮箱格式: {emails!r}"})

    pricing = cfg.get("定价", {})
    for pk in ("比例", "倍率", "尾数", "运费"):
        val = pricing.get(pk)
        if not isinstance(val, (int, float)) or isinstance(val, bool):
            errors.append({"file": "口径.yaml", "error": f"定价.{pk} 必须为数值，当前: {val!r}"})

    tbl = cfg.get("表格结构", {})
    b250 = tbl.get("250词字节上限")
    if not isinstance(b250, int) or isinstance(b250, bool) or not (200 <= b250 <= 249):
        errors.append({"file": "口径.yaml", "error": f"表格结构.250词字节上限 必须在 200..249，当前: {b250!r}"})

    copy = cfg.get("文案约束", {})
    t_max = copy.get("标题", {}).get("上限字符")
    hl_max = copy.get("亮点", {}).get("上限字符")
    b_range = copy.get("五点", {}).get("每条字符")
    if t_max != 75:
        errors.append({"file": "口径.yaml", "error": f"文案约束.标题.上限字符 应为 75，当前: {t_max!r}"})
    if hl_max != 125:
        errors.append({"file": "口径.yaml", "error": f"文案约束.亮点.上限字符 应为 125，当前: {hl_max!r}"})
    if (not isinstance(b_range, list) or len(b_range) != 2
            or not all(isinstance(x, int) for x in b_range)
            or not (0 < b_range[0] <= b_range[1] <= 255)):
        errors.append({"file": "口径.yaml", "error": f"文案约束.五点.每条字符 异常: {b_range!r}"})

    mp = cfg.get("主图", {}).get("参数", {})
    if mp.get("mode") not in ("apparel", "general"):
        errors.append({"file": "口径.yaml", "error": f"主图.参数.mode 必须为 apparel/general，当前: {mp.get('mode')!r}"})
    w_edge = mp.get("w_edge")
    w_bg = mp.get("w_bg")
    if isinstance(w_edge, (int, float)) and isinstance(w_bg, (int, float)):
        if abs((w_edge + w_bg) - 1.0) > 1e-6:
            errors.append({"file": "口径.yaml", "error": f"主图.参数 w_edge+w_bg 应等于 1.0，当前: {w_edge + w_bg}"})
    else:
        errors.append({"file": "口径.yaml", "error": "主图.参数 缺少 w_edge 或 w_bg"})

    # 校验 BUILD_INFO.json 与实际 skill 数及版本一致
    bi_path = KIT / "BUILD_INFO.json"
    if bi_path.is_file():
        try:
            bi = json.loads(bi_path.read_text(encoding="utf-8"))
            actual_skills = pkg_skills()
            if bi.get("skill_count") != len(actual_skills):
                errors.append({
                    "file": "BUILD_INFO.json",
                    "error": f"skill_count={bi.get('skill_count')} 与实际 {len(actual_skills)} 不一致",
                })
            short_v = str(bi.get("short_version", "")).strip()
            if short_v and short_v not in cfg_version:
                errors.append({
                    "file": "BUILD_INFO.json",
                    "error": f"short_version={short_v!r} 与 口径.yaml _版本={cfg_version!r} 不一致",
                })
            # 校验 file_count 与各 skill 文件数差异（仅告警，避免作者新增文件期误阻断；打包同步后应一致）
            bi_skills = bi.get("skills", {})
            if isinstance(bi_skills, dict):
                drifted = []
                for sn in actual_skills:
                    sd = SRC_SKILLS / sn
                    cnt = sum(1 for p in sd.rglob("*") if p.is_file()
                              and "__pycache__" not in p.parts
                              and "cache" not in p.parts
                              and p.suffix.lower() not in (".pyc", ".pyo"))
                    if bi_skills.get(sn) != cnt:
                        drifted.append(f"{sn}:{bi_skills.get(sn)}->{cnt}")
                if drifted:
                    warnings.append("BUILD_INFO.json 技能文件数待刷新: " + ", ".join(drifted))
        except Exception:
            pass
    else:
        warnings.append("缺少 BUILD_INFO.json")

    return {"json_total": len(json_files), "mapping_count": mapping_count, "site_count": site_count,
            "cfg_version": cfg_version, "errors": errors, "warnings": warnings}


def _resolve_doc_ref(ref, doc_path):
    """将文档中的显式脚本/配置路径解析为真实文件路径；返回 None 表示跳过外部/占位引用。"""
    ref = ref.strip().strip("`'\"(),;:[]")
    if not ref or any(s in ref for s in SKIP_SUBSTRINGS):
        return None
    if ref.endswith("/") or ref.startswith(("http://", "https://")):
        return None
    for prefix in (f"{KIT_DIR_NAME}/", f"{LEGACY_KIT_DIR_NAME}/"):
        if ref.startswith(prefix):
            ref = ref[len(prefix):]
            break
    if ref.startswith("$S/"):
        return FLASH_ROOT / "scripts" / ref[3:]
    if ref.startswith("skills/"):
        return KIT / ref
    if ref.startswith("<kit>/"):
        return KIT / ref[6:]
    if ref.startswith("<skill根>/"):
        return SRC_SKILLS / ref[len("<skill根>/"):]
    # 跨 skill 显式引用：<skill-name>/scripts/...
    first_seg = ref.split("/", 1)[0]
    if first_seg and (SRC_SKILLS / first_seg).is_dir():
        return SRC_SKILLS / ref
    # 文档位于哪个 skill 目录？
    rel = doc_path.relative_to(KIT).as_posix()
    in_flash = rel.startswith("skills/amazon-de-pipeline-flash/")
    if ref.startswith(("scripts/", "config/")):
        if in_flash or doc_path.parent == KIT:
            return FLASH_ROOT / ref
        skill_dir = KIT / "skills" / Path(rel).parts[1]
        return skill_dir / ref
    if ref.startswith(("lib/", "vendor/")):
        return FLASH_ROOT / "scripts" / ref
    return None


def _check_doc_links():
    doc_candidates = [
        KIT / "AGENTS.md",
        KIT / "SKILL.md",
        KIT / "README.md",
        KIT / "README.en.md",
        KIT / "使用指南_小白版.md",
        KIT / "CONTRIBUTING.md",
        FLASH_ROOT / "SKILL.md",
        FLASH_ROOT / "README.md",
        SRC_SKILLS / "custom-sku-prefix-columns" / "SKILL.md",
        SRC_SKILLS / "erp-de-markup-pricing" / "SKILL.md",
    ]
    for sd in sorted(SRC_SKILLS.iterdir()) if SRC_SKILLS.is_dir() else []:
        sm = sd / "SKILL.md"
        if sm.is_file() and sm not in doc_candidates:
            doc_candidates.append(sm)

    ref_re = re.compile(
        r"(?:amazon-de-pipeline-flash-kit/|\$S/|<kit>/|<skill根>/)?"
        r"(?:skills/[A-Za-z0-9_.-]+/|[A-Za-z0-9_.-]+/scripts/|scripts/|config/|lib/|vendor/)"
        r"[A-Za-z0-9_./-]*\.(?:py|ps1|json|yaml|yml|md)"
    )
    retired_markers = ("已退役", "已删除", "已否决", "已移除", "归档", "backup", "retired", "legacy/")

    checked_docs = 0
    checked_refs = 0
    broken = []
    for doc in doc_candidates:
        if not doc.is_file():
            continue
        checked_docs += 1
        rel_doc = doc.relative_to(KIT).as_posix()
        for lineno, line in enumerate(doc.read_text(encoding="utf-8").splitlines(), 1):
            if any(m in line for m in retired_markers):
                continue
            for m in ref_re.finditer(line):
                raw_ref = m.group(0)
                target = _resolve_doc_ref(raw_ref, doc)
                if target is None:
                    continue
                checked_refs += 1
                if not target.exists():
                    alt = None
                    if raw_ref.startswith("scripts/") and not rel_doc.startswith("skills/amazon-de-pipeline-flash/"):
                        alt = FLASH_ROOT / raw_ref
                    if alt is not None and alt.exists():
                        continue
                    broken.append({
                        "doc": rel_doc,
                        "line": lineno,
                        "ref": raw_ref,
                        "resolved": target.relative_to(KIT).as_posix() if KIT in target.parents else str(target),
                    })

    # 同时检查 口径.yaml 中显式以 scripts/ 开头的当前有效脚本路径
    cfg_path = FLASH_ROOT / "config" / "口径.yaml"
    if cfg_path.is_file():
        cfg_rel = cfg_path.relative_to(KIT).as_posix()
        cfg_ref_re = re.compile(r"([A-Za-z0-9_.-]+/)?scripts/[A-Za-z0-9_./-]+\.(?:py|ps1)")
        in_aplus_section = False
        for lineno, line in enumerate(cfg_path.read_text(encoding="utf-8").splitlines(), 1):
            if line.startswith('  "Aplus六图"'):
                in_aplus_section = True
            elif re.match(r'^  "[^"]+":', line):
                in_aplus_section = False
            if any(m in line for m in retired_markers):
                continue
            for m in cfg_ref_re.finditer(line):
                raw_ref = m.group(0)
                prefix = (m.group(1) or "").rstrip("/")
                if prefix and (SRC_SKILLS / prefix).is_dir():
                    target = SRC_SKILLS / raw_ref
                elif in_aplus_section or "studio scripts/" in line:
                    target = SRC_SKILLS / "amazon-aplus-studio" / raw_ref
                else:
                    target = FLASH_ROOT / raw_ref
                if raw_ref == "scripts/flash.py":
                    continue
                checked_refs += 1
                if not target.exists():
                    broken.append({
                        "doc": cfg_rel,
                        "line": lineno,
                        "ref": raw_ref,
                        "resolved": target.relative_to(KIT).as_posix() if KIT in target.parents else str(target),
                    })
    return {"checked_docs": checked_docs, "checked_refs": checked_refs, "broken": broken}


ABS_PY_WIN_RE = re.compile(
    r"(?<![A-Za-z0-9_])[A-Za-z]:[\\/](?:[^\"'\s`<>$%|]+[\\/])*?(?:Program Files(?: \(x86\))?[\\/][^\"'`<>$%|]*?|[^\"'\s`<>$%|]*?)python(?:[\d.]+|w)?(?:\.exe)?",
    re.I,
)
ABS_PY_WIN_SPACE_RE = re.compile(
    r"(?:['\"`])([A-Za-z]:[\\/][^\"'`<>$%|]*?python(?:[\d.]+|w)?\.exe)(?:['\"`])",
    re.I,
)
ABS_PY_POSIX_RE = re.compile(
    r"(?:(?<![\w:/\\])(?:/(?:Users|home|opt|usr/local)|~)/[^\"'\s`<>$%|]*?python(?:\d+(?:\.\d+)*)?)(?![\w.-])",
    re.I,
)


def _check_abs_paths():
    """文档/脚本里写死的绝对解释器路径必须在本机存在（v2.22 强化：带空格 Windows/POSIX/批处理全覆盖，跳过 CHANGELOG.md）。"""
    missing, checked = [], 0
    exts = {".md", ".py", ".ps1", ".yaml", ".yml", ".json", ".txt", ".bat", ".cmd", ".sh"}
    skip_names = {"CHANGELOG.md"}
    for p in _iter_kit_files():
        if p.suffix.lower() not in exts or p.name in skip_names:
            continue
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            continue
        rel = p.relative_to(KIT).as_posix()
        for lineno, line in enumerate(text.splitlines(), 1):
            seen_spans = set()
            candidates = []
            for rx, grp in ((ABS_PY_WIN_SPACE_RE, 1), (ABS_PY_WIN_RE, 0), (ABS_PY_POSIX_RE, 0)):
                for m in rx.finditer(line):
                    raw = m.group(grp).rstrip(".,;:)]}`\"'")
                    if not raw or raw in seen_spans:
                        continue
                    if grp == 0 and any(raw != s and raw in s for s in seen_spans):
                        continue
                    seen_spans.add(raw)
                    candidates.append(raw)
            for raw in candidates:
                checked += 1
                chk = os.path.expanduser(raw) if raw.startswith("~") else raw
                if not Path(chk.replace("\\", "/")).exists():
                    missing.append({"doc": rel, "line": lineno, "ref": raw})
    return {"checked": checked, "missing": missing}


def _check_structure():
    issues = []
    skill_names = pkg_skills()
    for sn in skill_names:
        sm = SRC_SKILLS / sn / "SKILL.md"
        txt = sm.read_text(encoding="utf-8")
        if not txt.startswith("---") or "name:" not in txt[:500]:
            issues.append(f"{sn}/SKILL.md 缺少 YAML frontmatter name 字段")
    locks = [p.relative_to(KIT).as_posix() for p in _iter_kit_files() if p.name.startswith("~$")]
    if locks:
        issues.append("检测到残留锁文件: " + ", ".join(locks))
    # 检查是否有无 SKILL.md 的孤儿目录
    if SRC_SKILLS.is_dir():
        for sd in sorted(SRC_SKILLS.iterdir()):
            if sd.is_dir() and not (sd / "SKILL.md").is_file():
                issues.append(f"skills/{sd.name} 缺少 SKILL.md")
    # 检查是否存在残留 legacy/ 目录（应为 0）
    legacy_dirs = []
    for p in sorted(KIT.rglob("legacy")):
        if not p.is_dir():
            continue
        if any(part in (".git", "__pycache__") for part in p.parts):
            continue
        legacy_dirs.append(p.relative_to(KIT).as_posix())
    if legacy_dirs:
        issues.append("检测到残留 legacy/ 目录: " + ", ".join(legacy_dirs))
    return {"skill_count": len(skill_names), "legacy_dirs": legacy_dirs, "issues": issues}


FALLBACK_SPEC_TARGETS = (
    "skills/erp-columns-builder/scripts/build_erp_columns.py",
    "skills/erp-product-table-patch-log/scripts/audit_table.py",
    "skills/amazon-de-pipeline-flash/scripts/solve_title_hl.py",
    "skills/amazon-de-pipeline-flash/scripts/validate.py",
    "skills/amazon-de-pipeline-flash/scripts/vendor/pack_250_cells.py",
)
_PRICE_REGEX_REQUIRED_TARGETS = {
    "skills/erp-columns-builder/scripts/build_erp_columns.py",
    "skills/erp-product-table-patch-log/scripts/audit_table.py",
}


def _extract_fallback_site_specs(py_path):
    """只读 AST 解析脚本顶层 _FALLBACK_SITE_SPECS 字典，不执行目标脚本。"""
    tree = ast.parse(py_path.read_text(encoding="utf-8"), filename=str(py_path))
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for tgt in node.targets:
                if isinstance(tgt, ast.Name) and tgt.id == "_FALLBACK_SITE_SPECS":
                    val = ast.literal_eval(node.value)
                    if isinstance(val, dict):
                        return val
        elif isinstance(node, ast.AnnAssign):
            if isinstance(node.target, ast.Name) and node.target.id == "_FALLBACK_SITE_SPECS" and node.value is not None:
                val = ast.literal_eval(node.value)
                if isinstance(val, dict):
                    return val
    return None


def _check_fallback_site_specs():
    """校验 5 个内置回退脚本的 _FALLBACK_SITE_SPECS 字段是否与 config/sites/*.json 同步。"""
    sites_dir = FLASH_ROOT / "config" / "sites"
    expected_sites = {}
    if sites_dir.is_dir():
        for sf in sorted(sites_dir.glob("*.json")):
            try:
                sdata = json.loads(sf.read_text(encoding="utf-8"))
                code = str(sdata.get("code", sf.stem)).upper()
                expected_sites[code] = sdata
            except Exception:
                pass
    drifted = []
    checked = 0
    for rel in FALLBACK_SPEC_TARGETS:
        p = KIT / rel
        if not p.is_file():
            drifted.append({"file": rel, "site": "*", "error": "目标脚本缺失"})
            continue
        checked += 1
        try:
            specs = _extract_fallback_site_specs(p)
        except Exception as e:
            drifted.append({"file": rel, "site": "*", "error": f"AST 解析 _FALLBACK_SITE_SPECS 失败: {e}"})
            continue
        if not isinstance(specs, dict):
            drifted.append({"file": rel, "site": "*", "error": "未找到 _FALLBACK_SITE_SPECS 字典"})
            continue
        require_price_rx = rel in _PRICE_REGEX_REQUIRED_TARGETS
        for code, sdata in sorted(expected_sites.items()):
            entry = specs.get(code)
            if not isinstance(entry, dict):
                drifted.append({"file": rel, "site": code, "error": f"缺少站点 {code}"})
                continue
            if require_price_rx:
                got_rx = str(entry.get("price_regex", ""))
                exp_rx = str(sdata.get("price_regex", ""))
                if got_rx != exp_rx:
                    drifted.append({"file": rel, "site": code, "error": f"price_regex 与 config/sites/{code}.json 不一致"})
                    continue
            for k, got_val in entry.items():
                if k in sdata and got_val != sdata[k]:
                    drifted.append({"file": rel, "site": code, "error": f"{k} 与 config/sites/{code}.json 不一致"})
    return {"total": len(FALLBACK_SPEC_TARGETS), "checked": checked, "sites": len(expected_sites), "drifted": drifted}


MIRROR_PAIRS = (
    ("skills/amazon-de-pipeline-flash/scripts/solve_title_hl.py",
     "skills/amazon-de-listing-copy-v2/scripts/solve_copy.py"),
    ("skills/amazon-de-pipeline-flash/scripts/solve_bullets.py",
     "skills/amazon-de-listing-copy-v2/scripts/solve_bullets.py"),
    ("skills/amazon-de-pipeline-flash/scripts/validate.py",
     "skills/amazon-de-listing-copy-v2/scripts/validate.py"),
    ("skills/amazon-de-pipeline-flash/scripts/vendor/pack_250_cells.py",
     "skills/amazon-de-250-words-backfill/scripts/pack_250_cells.py"),
    ("skills/amazon-de-pipeline-flash/scripts/gen_sku_map.py",
     "skills/amazon-de-sku-binding-map/scripts/gen_sku_map.py"),
    ("skills/amazon-de-pipeline-flash/scripts/vendor/precheck_flatfile.py",
     "skills/amazon-flatfile-error-fix/scripts/precheck_flatfile.py"),
)


def _check_mirrors():
    import hashlib
    drifted = []
    for a_rel, b_rel in MIRROR_PAIRS:
        pa, pb = KIT / a_rel, KIT / b_rel
        if not pa.is_file() or not pb.is_file():
            drifted.append({"a": a_rel, "b": b_rel, "error": "镜像文件缺失"})
            continue
        ha = hashlib.sha256(pa.read_bytes()).hexdigest()[:12]
        hb = hashlib.sha256(pb.read_bytes()).hexdigest()[:12]
        if ha != hb:
            drifted.append({"a": a_rel, "b": b_rel, "error": f"SHA256 漂移 ({ha} != {hb})"})
    return {"total": len(MIRROR_PAIRS), "ok": len(MIRROR_PAIRS) - len(drifted), "drifted": drifted}


# 脱敏黑名单改为 SHA-256[:16] 哈希集合，避免在公开源码中保留明文敏感词
_FORBIDDEN_TOKEN_HASHES = frozenset({
    "7802d45458c05cab",
    "b8d1ffff9e44ad0b",
    "ef6e8fe70be24f93",
    "7067fd3cf647dcd3",
    "a2a64e384600164c",
    "ce6418ca4ce6d5bb",
    "c4ef0cee33f8218b",
})
_REAL_EMAIL_RE = re.compile(r"[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}")
_ALLOWED_EMAIL_DOMAINS = (
    "@example.com", "@example.org", "@example.net", "@yourdomain.com",
)
_PUBLIC_IP_URL_RE = re.compile(r"https?://(\d{1,3}(?:\.\d{1,3}){3})(?::\d+)?(?:/|\b)")
_SAFE_IP_PREFIXES = (
    "127.", "10.", "192.168.", "192.0.2.", "198.51.100.", "203.0.113.", "0.",
)
_TOKEN_RE = re.compile(r"[a-z0-9._-]{4,}")
TOP_LEVEL_DOCS = (
    "README.md",
    "README.en.md",
    "使用指南_小白版.md",
    "跨境电商名词速查手册_小白版.md",
    "CONTRIBUTING.md",
    "AGENTS.md",
    "SKILL.md",
    "examples/README.md",
)


def _check_sanitization_and_naming():
    """检查 examples/*.xlsx 与 templates/*.xlsx 原始 XML 脱敏残留，以及顶层文档是否意外出现旧包名。"""
    import hashlib
    xlsx_hits = []
    xlsx_checked = 0
    for sub in ("examples", "templates"):
        sdir = KIT / sub
        if not sdir.is_dir():
            continue
        for xp in sorted(sdir.glob("*.xlsx")):
            if xp.name.startswith("~$"):
                continue
            xlsx_checked += 1
            rel = xp.relative_to(KIT).as_posix()
            try:
                with zipfile.ZipFile(xp, "r") as zf:
                    for nm in zf.namelist():
                        if not nm.lower().endswith((".xml", ".rels")):
                            continue
                        txt = zf.read(nm).decode("utf-8", errors="ignore")
                        low = txt.lower()
                        hit_hashes = set()
                        for tok in _TOKEN_RE.findall(low):
                            cands = [tok]
                            if len(tok) > 5:
                                cands.append(tok[:5])
                            if "." in tok:
                                segs = tok.split(".")
                                for i in range(len(segs) - 1):
                                    cands.append(segs[i] + "." + segs[i + 1])
                            for c in cands:
                                h = hashlib.sha256(c.encode("utf-8")).hexdigest()[:16]
                                if h in _FORBIDDEN_TOKEN_HASHES and h not in hit_hashes:
                                    hit_hashes.add(h)
                                    xlsx_hits.append({"file": rel, "part": nm, "term": f"命中脱敏黑名单哈希({h})"})
                        for em in sorted(set(_REAL_EMAIL_RE.findall(low))):
                            if not em.endswith(_ALLOWED_EMAIL_DOMAINS):
                                xlsx_hits.append({"file": rel, "part": nm, "term": f"含疑似真实邮箱({em})"})
                        for ip in sorted(set(_PUBLIC_IP_URL_RE.findall(low))):
                            if not ip.startswith(_SAFE_IP_PREFIXES):
                                xlsx_hits.append({"file": rel, "part": nm, "term": f"含疑似公网IP链接({ip})"})
            except Exception as exc:
                xlsx_hits.append({"file": rel, "part": "<zip>", "term": f"读取失败: {exc}"})

    doc_hits = []
    docs_checked = 0
    for drel in TOP_LEVEL_DOCS:
        dp = KIT / drel
        if not dp.is_file():
            continue
        docs_checked += 1
        for lineno, line in enumerate(dp.read_text(encoding="utf-8", errors="ignore").splitlines(), 1):
            if LEGACY_KIT_DIR_NAME in line:
                # 允许 README.md 中的历史原名说明那一行
                if drel == "README.md" and "原名" in line:
                    continue
                doc_hits.append({"doc": drel, "line": lineno, "text": line.strip()[:120]})

    return {
        "xlsx_checked": xlsx_checked,
        "xlsx_hits": xlsx_hits,
        "docs_checked": docs_checked,
        "doc_hits": doc_hits,
    }


def run_doctor(as_json=False):
    py_ok = sys.version_info >= (3, 10)
    mods = [("openpyxl", "openpyxl"), ("PIL", "Pillow"), ("numpy", "numpy"),
            ("scipy", "scipy"), ("cv2", "opencv-python-headless")]
    dep_status = {}
    missing_deps = []
    for mod, pipname in mods:
        try:
            m = __import__(mod)
            dep_status[mod] = getattr(m, "__version__", "installed")
        except Exception:
            dep_status[mod] = None
            missing_deps.append(pipname)
    ps = detect_powershell()
    compile_res = _check_py_compile()
    cfg_res = _check_json_and_config()
    link_res = _check_doc_links()
    abs_res = _check_abs_paths()
    struct_res = _check_structure()
    mirror_res = _check_mirrors()
    fb_res = _check_fallback_site_specs()
    sanit_res = _check_sanitization_and_naming()

    ok = (
        py_ok
        and not missing_deps
        and not compile_res["errors"]
        and not cfg_res["errors"]
        and not link_res["broken"]
        and not abs_res["missing"]
        and not struct_res["issues"]
        and not mirror_res["drifted"]
        and not fb_res["drifted"]
        and not sanit_res["xlsx_hits"]
        and not sanit_res["doc_hits"]
    )
    report = {
        "ok": ok,
        "platform": {
            "system": platform.system(),
            "release": platform.release(),
            "is_windows": os.name == "nt",
            "python": sys.version.split()[0],
            "python_exe": sys.executable,
            "python_ok": py_ok,
            "dependencies": dep_status,
            "missing_dependencies": missing_deps,
            "powershell": ps,
            "full_capability": os.name == "nt",
        },
        "py_compile": compile_res,
        "config": cfg_res,
        "doc_links": link_res,
        "abs_paths": abs_res,
        "structure": struct_res,
        "mirrors": mirror_res,
        "fallback_specs": fb_res,
        "sanitization": sanit_res,
    }
    if as_json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0 if ok else 1

    print("== 全包健康体检 (--doctor) ==")
    print("[1/7] 环境与跨平台能力 :", "PASS" if (py_ok and not missing_deps) else "FAIL")
    print(f"      Python {report['platform']['python']} | {report['platform']['system']} {report['platform']['release']}")
    if missing_deps:
        print("      缺失依赖:", ", ".join(missing_deps))
    else:
        print("      依赖齐备:", ", ".join(f"{k}={v}" for k, v in dep_status.items()))
    print(f"      PowerShell: {ps['version'] or '不可用'} ({ps['path'] or '-'})")
    print("      平台能力:", "Windows 全功能（含红框 COM / 独占体检 / .ps1）"
          if os.name == "nt" else "非 Windows（纯 Python 可用；gate full 红框项将 SKIP 返回 2）")

    print(f"[2/7] 脚本语法 py_compile: {'PASS' if not compile_res['errors'] else 'FAIL'} "
          f"({compile_res['ok']}/{compile_res['total']})")
    for e in compile_res["errors"]:
        print(f"      FAIL {e['file']}: {e['error']}")

    print(f"[3/7] JSON 与 口径.yaml  : {'PASS' if not cfg_res['errors'] else 'FAIL'} "
          f"(JSON={cfg_res['json_total']}, sites={cfg_res.get('site_count', 0)}, mappings={cfg_res['mapping_count']}, 版本={cfg_res['cfg_version']})")
    for e in cfg_res["errors"]:
        print(f"      FAIL {e['file']}: {e['error']}")
    for w in cfg_res["warnings"]:
        print(f"      WARN {w}")

    link_ok = not link_res["broken"] and not abs_res["missing"]
    print(f"[4/7] 文档断链与写死路径 : {'PASS' if link_ok else 'FAIL'} "
          f"(文档={link_res['checked_docs']}, 引用={link_res['checked_refs']}, 断链={len(link_res['broken'])}, "
          f"绝对解释器路径={abs_res['checked']}, 本机不存在={len(abs_res['missing'])})")
    for b in link_res["broken"]:
        print(f"      FAIL {b['doc']}:{b['line']} -> {b['ref']} (未找到 {b['resolved']})")
    for m in abs_res["missing"]:
        print(f"      FAIL {m['doc']}:{m['line']} 写死了本机不存在的解释器 {m['ref']}"
              f"（请改成先用 install.py --check 探测，不要写死其它机器的路径）")

    print(f"[5/7] Skill 结构与锁文件 : {'PASS' if not struct_res['issues'] else 'FAIL'} "
          f"(skills={struct_res['skill_count']}, legacy={len(struct_res.get('legacy_dirs', []))})")
    for iss in struct_res["issues"]:
        print(f"      FAIL {iss}")

    print(f"[6/7] 镜像脚本 SHA-256   : {'PASS' if not mirror_res['drifted'] else 'FAIL'} "
          f"({mirror_res['ok']}/{mirror_res['total']})")
    for d in mirror_res["drifted"]:
        print(f"      FAIL {d['a']} <-> {d['b']}: {d['error']}")

    print(f"[7/7] 回退站点正则同步   : {'PASS' if not fb_res['drifted'] else 'FAIL'} "
          f"(scripts={fb_res['checked']}/{fb_res['total']}, sites={fb_res['sites']}, 差异={len(fb_res['drifted'])})")
    for d in fb_res["drifted"]:
        print(f"      FAIL {d['file']} [{d['site']}]: {d['error']}")

    sanit_ok = not sanit_res["xlsx_hits"] and not sanit_res["doc_hits"]
    print(f"[+]   脱敏残留与旧包名   : {'PASS' if sanit_ok else 'FAIL'} "
          f"(xlsx={sanit_res['xlsx_checked']}, 残留={len(sanit_res['xlsx_hits'])}, "
          f"docs={sanit_res['docs_checked']}, 旧包名={len(sanit_res['doc_hits'])})")
    for h in sanit_res["xlsx_hits"]:
        print(f"      FAIL {h['file']} ({h['part']}): 命中禁用词 {h['term']}")
    for h in sanit_res["doc_hits"]:
        print(f"      FAIL {h['doc']}:{h['line']} 出现旧包名 {LEGACY_KIT_DIR_NAME}: {h['text']}")

    print("== 总结:", "ALL PASS" if ok else "FAIL（请修复上述条目后重跑）", "==")
    return 0 if ok else 1


def _atomic_replace_dir(src, dst, ignore, cfg_rel=None, reset_config=False):
    """先复制到同级临时目录，再通过备份+重命名原子替换目标目录；失败自动回滚。

    cfg_rel 支持单个 Path 或 Path 元组（同时保留 口径.yaml 与 copy_style.local.json 等用户配置）。
    返回 (preserved_rels: list[str], had_old: bool)。
    """
    dst.parent.mkdir(parents=True, exist_ok=True)
    staging = Path(tempfile.mkdtemp(prefix=f".{dst.name}.tmp.", dir=str(dst.parent)))
    stage_new = staging / "new"
    backup = staging / "old_backup"
    preserved_rels = []
    had_old = dst.exists()
    swapped_out = False
    cfg_rels = ()
    if cfg_rel:
        cfg_rels = tuple(cfg_rel) if isinstance(cfg_rel, (list, tuple)) else (cfg_rel,)
    try:
        shutil.copytree(src, stage_new, ignore=ignore)
        if had_old and cfg_rels and not reset_config:
            for rel in cfg_rels:
                old_cfg = dst / rel
                new_cfg = stage_new / rel
                if old_cfg.is_file() and new_cfg.parent.is_dir():
                    shutil.copy2(old_cfg, new_cfg)
                    preserved_rels.append(Path(rel).name)
        if had_old:
            os.rename(dst, backup)
            swapped_out = True
        os.rename(stage_new, dst)
        return preserved_rels, had_old
    except Exception:
        if swapped_out and backup.exists() and not dst.exists():
            try:
                os.rename(backup, dst)
            except Exception:
                pass
        raise
    finally:
        shutil.rmtree(staging, ignore_errors=True)


def copy_skill(src, dst, force, dry, reset_config=False):
    if dst.exists() and not force:
        return "skip"
    cfg_rels = (
        (Path("config") / "口径.yaml", Path("config") / "copy_style.local.json")
        if src.name == "amazon-de-pipeline-flash" else None
    )
    if dry:
        if dst.exists() and cfg_rels and any((dst / r).is_file() for r in cfg_rels):
            return "would-copy-reset" if reset_config else "would-copy-keep"
        return "would-copy"
    preserved, had_old = _atomic_replace_dir(src, dst, IGNORE, cfg_rel=cfg_rels, reset_config=reset_config)
    if preserved:
        return "copied-keep"
    if had_old and cfg_rels and reset_config:
        return "copied-reset"
    return "copied"


def install_skills(root, force, dry, reset_config=False):
    # root 指向 skills 容器目录（其下直接是各 skill）
    names = pkg_skills()
    if not names:
        raise SystemExit("包里没有 skills/，无法安装")
    print("目标 skills 目录:", root)
    msg_map = {
        "copied": "已安装",
        "copied-keep": "已覆盖（保留原 config/口径.yaml 及 copy_style.local.json）",
        "copied-reset": "已覆盖（已重置 config/口径.yaml）",
        "skip": "已存在，跳过（--force 覆盖）",
        "would-copy": "将安装（dry-run）",
        "would-copy-keep": "将覆盖并保留原用户配置（dry-run）",
        "would-copy-reset": "将覆盖并重置用户配置（dry-run）",
    }
    res = {"copied": 0, "skip": 0}
    for n in names:
        r = copy_skill(SRC_SKILLS / n, root / n, force, dry, reset_config=reset_config)
        res["skip" if r == "skip" else "copied"] += 1
        print("  %-34s %s" % (n, msg_map[r]))
    print("合计: %d 个 skill，安装 %d，跳过 %d" % (len(names), res["copied"], res["skip"]))
    return res


def _is_nested_inside_kit(dst: Path) -> bool:
    kit_res = KIT.resolve()
    dst_res = dst.resolve()
    return dst_res == kit_res or kit_res in dst_res.parents


def copy_whole_kit(dst, force, dry, reset_config=False):
    if _is_nested_inside_kit(dst):
        print(f"[错误] 目标路径不能位于源码包目录内部（防自嵌套复制）: {dst}", file=sys.stderr)
        return "error"
    if dst.exists() and not force:
        print("已存在，未覆盖（加 --force 覆盖）:", dst)
        return "skip"
    cfg_rels = (
        Path("skills") / "amazon-de-pipeline-flash" / "config" / "口径.yaml",
        Path("skills") / "amazon-de-pipeline-flash" / "config" / "copy_style.local.json",
    )
    if dry:
        if dst.exists() and any((dst / r).is_file() for r in cfg_rels):
            note = "（将重置用户配置）" if reset_config else "（将保留原 config/口径.yaml 及 copy_style.local.json）"
        else:
            note = ""
        print(f"将复制整个 kit{note} ->", dst)
        return "would-copy"
    preserved, had_old = _atomic_replace_dir(KIT, dst, IGNORE, cfg_rel=cfg_rels, reset_config=reset_config)
    if preserved:
        print(f"已复制 kit（原子替换，已保留原 {', '.join(preserved)}） ->", dst)
    elif had_old and reset_config:
        print("已复制 kit（原子替换，已重置用户配置） ->", dst)
    else:
        print("已复制 kit ->", dst)
    return "copied"


def _backup_key(target_key, root):
    if target_key:
        return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(target_key))
    digest = hashlib.sha1(str(root.resolve()).encode("utf-8")).hexdigest()[:8]
    return f"dest-{digest}"


def _list_other_backups(bak_root, current_bak):
    found = []
    legacy = bak_root / "口径.yaml.bak"
    if legacy.is_file() and legacy.resolve() != current_bak.resolve():
        found.append(legacy)
    bak_dir = bak_root / "backups"
    if bak_dir.is_dir():
        for p in sorted(bak_dir.glob("*.口径.yaml.bak")):
            if p.resolve() != current_bak.resolve():
                found.append(p)
    return found


def uninstall_target(mode, root, label, dry, purge=False, target_key=None):
    targets = []
    if mode == "kit":
        if root.exists():
            targets.append(root)
    else:
        for n in pkg_skills():
            p = root / n
            if p.exists():
                targets.append(p)
    if not targets:
        print(f"[{label}] 未检测到已安装内容，无需卸载: {root}")
        return 0
    if mode == "kit":
        cfg_dir = root / "skills" / "amazon-de-pipeline-flash" / "config"
    else:
        cfg_dir = root / "amazon-de-pipeline-flash" / "config"
    cfg_file = cfg_dir / "口径.yaml"
    style_local_file = cfg_dir / "copy_style.local.json"
    bak_root = Path.home() / f".{KIT_DIR_NAME}"
    bak_key = _backup_key(target_key, root)
    bak_file = bak_root / "backups" / f"{bak_key}.口径.yaml.bak"
    style_bak_file = bak_root / "backups" / f"{bak_key}.copy_style.local.json.bak"
    if dry:
        print(f"[{label}] 将删除以下路径（--dry-run，未实际删除）:")
        for t in targets:
            print("  -", t)
        if purge:
            if cfg_file.is_file():
                print(f"  - 同时删除用户配置（--purge）: {cfg_file}")
            if style_local_file.is_file():
                print(f"  - 同时删除本机文案风格（--purge）: {style_local_file}")
            if bak_file.is_file():
                print(f"  - 同时删除该目标历史备份（--purge）: {bak_file}")
        elif cfg_file.is_file():
            print(f"  - 默认备份保留用户配置 -> {bak_file}")
        return 0
    if not purge:
        if cfg_file.is_file():
            bak_file.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(cfg_file, bak_file)
            print(f"[{label}] 已备份保留用户配置 -> {bak_file}")
        if style_local_file.is_file():
            style_bak_file.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(style_local_file, style_bak_file)
            print(f"[{label}] 已备份保留本机文案风格 -> {style_bak_file}")
    print(f"[{label}] 正在卸载:")
    for t in targets:
        shutil.rmtree(t)
        print("  已删除:", t)
    if purge:
        removed_bak = False
        if bak_file.is_file():
            bak_file.unlink()
            removed_bak = True
            print("  已删除备份:", bak_file)
        if style_bak_file.is_file():
            style_bak_file.unlink()
            removed_bak = True
            print("  已删除备份:", style_bak_file)
        others = _list_other_backups(bak_root, bak_file)
        bak_note = "与该目标备份" if removed_bak else ""
        if others:
            other_names = ", ".join(p.name for p in others)
            print(f"[{label}] 卸载完成（共删除 {len(targets)} 项，已清除当前目标用户配置{bak_note}；另保留其他备份: {other_names}）")
        else:
            print(f"[{label}] 卸载完成（共删除 {len(targets)} 项，已彻底清除用户配置{bak_note}）")
    elif cfg_file.exists() is False and bak_file.is_file():
        print(f"[{label}] 卸载完成（共删除 {len(targets)} 项；用户配置已保留于 {bak_file}，重装时可手动拷回；如需彻底清除请加 --purge）")
    else:
        print(f"[{label}] 卸载完成（共删除 {len(targets)} 项）")
    return 0


TARGET_SPECS = {
    "antigravity": ("kit", lambda: Path.home() / ".gemini" / "config" / "skills" / KIT_DIR_NAME, "Antigravity"),
    "workbuddy": ("skills", lambda: Path.home() / ".workbuddy" / "skills", "WorkBuddy"),
    "project": ("skills", lambda: Path.cwd() / ".workbuddy" / "skills", "当前项目 (.workbuddy/skills)"),
    "claude": ("skills", lambda: Path.home() / ".claude" / "skills", "Claude Code"),
    "codex": ("skills", lambda: Path.home() / ".codex" / "skills", "Codex CLI"),
    "cursor": ("skills", lambda: Path.home() / ".cursor" / "skills", "Cursor"),
    "agents": ("skills", lambda: Path.home() / ".agents" / "skills", "通用 Agent Skills (~/.agents/skills)"),
}


def _warn_legacy_dir(dst):
    legacy_dir = dst.parent / LEGACY_KIT_DIR_NAME
    if legacy_dir.exists() and legacy_dir.resolve() != dst.resolve():
        print(f"[提示] 检测到旧目录名: {legacy_dir}")
        print(f"       新默认目录为 {KIT_DIR_NAME}；确认新目录工作正常后，可自行清理旧目录以避免重复加载。")


def main():
    ap = argparse.ArgumentParser(description="amazon-listing-kit 全平台安装器与健康体检")
    ap.add_argument("--check", action="store_true", help="环境自检")
    ap.add_argument("--doctor", action="store_true", help="全包健康体检（py_compile/口径/JSON/文档断链与写死路径/环境/跨平台/回退正则/legacy 残留）")
    ap.add_argument("--json", action="store_true", help="配合 --doctor 输出 JSON")
    ap.add_argument("--list", action="store_true", help="列出包内 skill")
    ap.add_argument("--target", choices=tuple(TARGET_SPECS.keys()), default="",
                    help="安装目标平台：antigravity / workbuddy / project / claude / codex / cursor / agents")
    ap.add_argument("--dest", default="", help="把整个 kit 拷到这个工作区目录下（豆包工作 / 通用仓库等；与 --target 同用时覆盖安装根目录）")
    ap.add_argument("--force", action="store_true", help="已存在时原子覆盖（默认保留 config/口径.yaml）")
    ap.add_argument("--reset-config", action="store_true", help="配合 --force 使用，重置目标目录中已有的 config/口径.yaml")
    ap.add_argument("--uninstall", action="store_true", help="卸载已安装的 kit/skills（默认备份保留 config/口径.yaml；配合 --target 或 --dest）")
    ap.add_argument("--purge", action="store_true", help="配合 --uninstall 使用，彻底删除不备份用户 config/口径.yaml")
    ap.add_argument("--dry-run", action="store_true", help="只打印，不落盘")
    a = ap.parse_args()

    if a.doctor:
        return run_doctor(as_json=a.json)
    if a.check:
        return check_env()
    if a.list:
        for n in pkg_skills():
            print(" -", n)
        return 0
    if a.uninstall:
        if a.target:
            mode, root_fn, label = TARGET_SPECS[a.target]
            if a.dest:
                dest_path = Path(a.dest).expanduser().resolve()
                root = (dest_path / KIT_DIR_NAME) if mode == "kit" else dest_path
            else:
                root = root_fn()
            return uninstall_target(mode, root, label, a.dry_run, purge=a.purge, target_key=a.target)
        if a.dest:
            dst = Path(a.dest).expanduser().resolve() / KIT_DIR_NAME
            return uninstall_target("kit", dst, "自定义工作区", a.dry_run, purge=a.purge, target_key=None)
        print("[错误] --uninstall 需要配合 --target <平台> 或 --dest <目录>", file=sys.stderr)
        return 2
    if a.target:
        mode, root_fn, label = TARGET_SPECS[a.target]
        if a.dest:
            dest_path = Path(a.dest).expanduser().resolve()
            root = (dest_path / KIT_DIR_NAME) if mode == "kit" else dest_path
        else:
            root = root_fn()
        if mode == "kit":
            _warn_legacy_dir(root)
            status = copy_whole_kit(root, a.force, a.dry_run, reset_config=a.reset_config)
            if status == "error":
                return 2
        else:
            if _is_nested_inside_kit(root):
                print(f"[错误] 目标路径不能位于源码包目录内部（防自嵌套复制）: {root}", file=sys.stderr)
                return 2
            if not a.dry_run:
                root.mkdir(parents=True, exist_ok=True)
            install_skills(root, a.force, a.dry_run, reset_config=a.reset_config)
        print(f"\n[{label}] 安装步骤完成！下一步：")
        print("  1) 若尚未填写店铺品牌/GPSR邮箱/定价参数，先运行: python setup_config.py")
        print("  2) 新开一个 AI 会话，直接复制下面这句话发送（替换括号路径）：")
        if mode == "kit":
            print(f"     「/{KIT_DIR_NAME} 请先读 AGENTS.md，用 flash 版跑这批：<你的批次文件夹路径>」")
        else:
            print("     「用 flash 版跑这批，批次目录：<你的批次文件夹绝对路径>」")
        print("  （如未立即识别到新 skill，重启一次对应客户端即可）")
        return 0
    if a.dest:
        dst = Path(a.dest).expanduser().resolve() / KIT_DIR_NAME
        _warn_legacy_dir(dst)
        status = copy_whole_kit(dst, a.force, a.dry_run, reset_config=a.reset_config)
        if status == "error":
            return 2
        if status in ("copied", "would-copy"):
            print("下一步：把该文件夹放进你的 agent 工作区，新会话里说：")
            print(f"  「读 {KIT_DIR_NAME}/AGENTS.md，然后按它执行：用 flash 版跑这批，批次目录 <路径>」")
        return 0
    ap.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
