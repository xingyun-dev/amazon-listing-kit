#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""首次使用交互式配置向导（纯标准库，跨平台）。

用途：
  引导新手用中文问答完成 1 分钟店铺初始化，自动校验格式并写入唯一权威配置：
    skills/amazon-de-pipeline-flash/config/口径.yaml
  随后自动调用 `install.py --check` 验证 Python 环境与依赖。

用法：
  python setup_config.py                     # 交互式中文向导（推荐新手使用）
  python setup_config.py --show              # 仅查看当前配置与占位项状态
  python setup_config.py --non-interactive --site US --brand MYBRAND
  python setup_config.py --non-interactive --site DE --brand MYBRAND --email-resp a@b.com --email-mfr c@d.com
"""
import argparse
import datetime as dt
import json
import math
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

KIT = Path(__file__).resolve().parent
FLASH_SCRIPTS = KIT / "skills" / "amazon-de-pipeline-flash" / "scripts"
CFG_PATH = KIT / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"
INSTALL_SCRIPT = KIT / "install.py"
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
PREFIX_LETTERS_RE = re.compile(r"^[A-Za-z]{2,12}$")

if str(FLASH_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(FLASH_SCRIPTS))
from lib import site_profile as sp  # noqa: E402


def _clean(val: str) -> str:
    return val.strip().strip('"').strip("'").strip()


def _strip_hash_comments(text: str) -> str:
    return "\n".join(line for line in text.splitlines() if not line.lstrip().startswith("#"))


def load_cfg() -> dict:
    raw = CFG_PATH.read_text(encoding="utf-8")
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return json.loads(_strip_hash_comments(raw))


def save_cfg_atomic(cfg: dict) -> None:
    text = json.dumps(cfg, ensure_ascii=False, indent=2) + "\n"
    # 保存前先做一次 JSON 回读校验，防止写坏权威配置
    json.loads(text)
    CFG_PATH.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".koujing_", suffix=".tmp", dir=str(CFG_PATH.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(text)
        os.replace(tmp_name, CFG_PATH)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise
    # 非 Windows 环境收紧权限（含邮箱与业务参数）
    if os.name != "nt":
        try:
            os.chmod(CFG_PATH, 0o600)
        except OSError:
            pass


def mask_email(addr: str) -> str:
    addr = str(addr or "").strip()
    if "@" not in addr:
        return addr
    local, domain = addr.split("@", 1)
    if len(local) <= 2:
        masked_local = local[:1] + "*"
    else:
        masked_local = local[:2] + "*" * min(4, len(local) - 2)
    return f"{masked_local}@{domain}"


def extract_prefix_letters(cfg: dict) -> str:
    naming = cfg.get("命名与目录", {})
    example = str(naming.get("自定义SKU示例", ""))
    m = re.match(r"^([A-Za-z]+)", example)
    return m.group(1).upper() if m else "SHOP"


def calc_demo_price(
    base_price: float,
    ratio: float,
    multiplier: float,
    tail: float,
    freight: float,
    currency_decimals: int = 2,
) -> float:
    """按口径 1 计算展示售价：trunc(建议价 ÷ 比例 × 倍率) + 尾数 − 运费。"""
    val = math.trunc(base_price / ratio * multiplier) + tail - freight
    if int(currency_decimals) == 0:
        return int(round(val))
    return round(val, int(currency_decimals))


def get_site_info(site_code: str) -> dict:
    return sp.load_site_profile(site=site_code)


def show_status(cfg: dict) -> int:
    site_code = sp.get_site_code(explicit=cfg.get("站点"))
    site_info = get_site_info(site_code)
    currency = site_info.get("currency", "EUR")
    currency_decimals = int(site_info.get("currency_decimals", 0 if currency == "JPY" else 2))
    gpsr_req = bool(site_info.get("gpsr_required", True))
    site_name = site_info.get("name_zh", site_code)
    ni_note = str(site_info.get("gpsr_ni_note") or "").strip()

    b = cfg.get("品牌与主体", {})
    p = cfg.get("定价", {})
    emails = [str(x).strip() for x in (b.get("GPSR_邮箱") or []) if str(x).strip()]
    brand = str(b.get("品牌", ""))
    mfr = str(b.get("Hersteller", ""))
    origin = str(b.get("Ursprungsland", ""))
    prefix = extract_prefix_letters(cfg)

    ratio = float(p.get("比例", 0.25))
    mult = float(p.get("倍率", 0.19))
    tail = float(p.get("尾数", 0.98))
    freight = float(p.get("运费", 0))

    placeholders = []
    if brand in ("", "YOUR_BRAND"):
        placeholders.append("品牌")
    if mfr in ("", "YOUR_BRAND"):
        placeholders.append("制造商(Hersteller)")
    if gpsr_req and (len(emails) < 2 or any("example.com" in e.lower() for e in emails)):
        placeholders.append("GPSR_邮箱")

    print("== 当前店铺配置状态 ==")
    print(f"配置文件       : {CFG_PATH}")
    print(f"目标站点       : {site_code}（{site_name} / {site_info.get('domain', '')} / 币种={currency}）")
    print(f"GPSR 合规要求  : {'必需（欧盟站点，需填 2 个有效邮箱）' if gpsr_req else '可选（非欧盟站点，可留空）'}")
    if ni_note:
        print(f"北爱尔兰提醒   : {ni_note}")
    print(f"品牌           : {brand} {'[待修改占位值]' if brand in ('', 'YOUR_BRAND') else '[已配置]'}")
    print(f"制造商         : {mfr} {'[待修改占位值]' if mfr in ('', 'YOUR_BRAND') else '[已配置]'}")
    print(f"原产国         : {origin}")
    if len(emails) >= 2:
        if gpsr_req:
            e0_tag = "[待修改占位值]" if "example.com" in emails[0].lower() else "[已配置]"
            e1_tag = "[待修改占位值]" if "example.com" in emails[1].lower() else "[已配置]"
        else:
            e0_tag = "[可选/占位值]" if "example.com" in emails[0].lower() else "[已配置]"
            e1_tag = "[可选/占位值]" if "example.com" in emails[1].lower() else "[已配置]"
        print(f"GPSR 负责人邮箱: {mask_email(emails[0])} {e0_tag}")
        print(f"GPSR 制造商邮箱: {mask_email(emails[1])} {e1_tag}")
    elif not gpsr_req:
        shown_emails = [mask_email(e) for e in emails] if emails else "未填写"
        print(f"GPSR 邮箱      : {shown_emails} [非 EU 站点可选]")
    else:
        print(f"GPSR 邮箱      : {emails!r} [数量不足 2 个]")
    sample_base = 3000.0 if currency == "JPY" else 20.0
    demo = calc_demo_price(sample_base, ratio, mult, tail, freight, currency_decimals=currency_decimals)
    fmt = f"{{:.{currency_decimals}f}}"
    print(
        f"定价公式参数   : 比例={ratio}, 倍率={mult}, 尾数={tail}, 运费={freight} "
        f"(口径 1 试算 {site_code}={fmt.format(sample_base)} -> {fmt.format(demo)} {currency})"
    )
    print(
        "定价参考提示   : 0.19 ÷ 0.25 = 0.76 仅为历史参考系数（并非加价 19%），"
        "请按各站点 VAT、平台佣金、头尾程运费与目标毛利自行测算。"
    )
    print(f"SKU 前缀示例   : {prefix}")
    if placeholders:
        print(f"提示           : 检测到 {len(placeholders)} 项仍为公开占位值（{' / '.join(placeholders)}），请运行 python setup_config.py 修改。")
    else:
        print("状态           : 店铺核心配置已就绪。")
    return 0


def prompt_site(default_code: str) -> str:
    sites = sp.list_sites()
    valid = {s["code"]: s for s in sites}
    print("  可选目标站点：")
    for idx, s in enumerate(sites, 1):
        gpsr_tag = "需GPSR" if s.get("gpsr_required") else "GPSR可选"
        print(f"    {idx}. {s['code']} - {s['name_zh']}（{s['currency']} / {s['domain']} / {gpsr_tag}）")
    idx_map = {str(i): s["code"] for i, s in enumerate(sites, 1)}
    while True:
        raw = input(f"  请选择站点编号或代码 [默认 {default_code}，直接回车保留]: ")
        val = _clean(raw)
        if not val:
            return default_code
        if val in idx_map:
            return idx_map[val]
        up = val.upper()
        if up == "GB":
            up = "UK"
        if up in valid:
            return up
        print(f"    [错误] 请输入 1-{len(sites)} 或站点代码（{'/'.join(valid.keys())}）。")


def prompt_str(
    label: str,
    default: str,
    validator=None,
    err_msg: str = "输入格式不正确，请重试。",
    mask_default: bool = False,
    allow_empty: bool = False,
) -> str:
    shown = mask_email(default) if (mask_default and default) else (default if default else "空")
    while True:
        raw = input(f"  {label} [默认 {shown}，直接回车保留]: ")
        val = _clean(raw)
        if not val:
            if allow_empty or validator is None or validator(default):
                return default
            print(f"    [提示] 当前默认值无效：{err_msg}")
            continue
        if val in ("-", "无", "清空") and allow_empty:
            return ""
        if validator is None or validator(val):
            return val
        print(f"    [错误] {err_msg}")


def prompt_float(label: str, default: float, must_positive: bool = False) -> float:
    while True:
        raw = input(f"  {label} [默认 {default}，直接回车保留]: ")
        val = _clean(raw)
        if not val:
            return float(default)
        try:
            num = float(val)
        except ValueError:
            print("    [错误] 请输入合法数字（例如 0.25 或 0）。")
            continue
        if not math.isfinite(num):
            print("    [错误] 请输入有限数字（不接受 NaN / Infinity）。")
            continue
        if must_positive and num <= 0:
            print("    [错误] 该数值必须大于 0。")
            continue
        return num


def apply_updates(
    cfg: dict,
    brand: str,
    manufacturer: str,
    origin: str,
    email_resp: str,
    email_mfr: str,
    ratio: float,
    multiplier: float,
    tail: float,
    freight: float,
    sku_prefix: str,
    site: str = None,
) -> dict:
    site_code = sp.get_site_code(explicit=site if site is not None else cfg.get("站点"))
    site_info = get_site_info(site_code)
    gpsr_req = bool(site_info.get("gpsr_required", True))
    currency = site_info.get("currency", "EUR")
    currency_decimals = int(site_info.get("currency_decimals", 0 if currency == "JPY" else 2))

    if not brand:
        raise ValueError("品牌名不能为空")
    if gpsr_req:
        if not EMAIL_RE.match(email_resp):
            raise ValueError(f"当前站点 {site_code} 必须填写有效的 GPSR 负责人邮箱: {email_resp}")
        if not EMAIL_RE.match(email_mfr):
            raise ValueError(f"当前站点 {site_code} 必须填写有效的 GPSR 制造商邮箱: {email_mfr}")
    else:
        if email_resp and not EMAIL_RE.match(email_resp):
            raise ValueError(f"GPSR 负责人邮箱格式无效: {email_resp}")
        if email_mfr and not EMAIL_RE.match(email_mfr):
            raise ValueError(f"GPSR 制造商邮箱格式无效: {email_mfr}")
    for nm, val in (("定价比例", ratio), ("定价倍率", multiplier), ("定价尾数", tail), ("运费", freight)):
        if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(val):
            raise ValueError(f"{nm} 必须为有限数值（不接受 NaN / Infinity），当前: {val!r}")
    if ratio <= 0 or multiplier <= 0:
        raise ValueError("定价比例与倍率必须大于 0")
    if currency_decimals == 0 and not float(tail).is_integer():
        raise ValueError(f"站点 {site_code}（{currency}）为零小数币种，尾数必须为整数（如 0），当前: {tail}")
    if not PREFIX_LETTERS_RE.match(sku_prefix):
        raise ValueError(f"SKU 前缀字母应为 2-12 位英文字母，当前: {sku_prefix}")

    # 保持 "站点" 键在前部，便于人工阅读
    new_cfg = {}
    inserted_site = False
    for k, v in cfg.items():
        if k == "站点":
            new_cfg[k] = site_code
            inserted_site = True
        else:
            new_cfg[k] = v
            if k == "_版本" and not inserted_site:
                new_cfg["站点"] = site_code
                inserted_site = True
    if not inserted_site:
        new_cfg["站点"] = site_code
    cfg = new_cfg

    cfg.setdefault("品牌与主体", {})
    cfg["品牌与主体"]["品牌"] = brand
    cfg["品牌与主体"]["Hersteller"] = manufacturer or brand
    cfg["品牌与主体"]["Ursprungsland"] = origin or "China"
    if gpsr_req:
        cfg["品牌与主体"]["GPSR_邮箱"] = [email_resp, email_mfr]
    else:
        kept_emails = [e for e in (email_resp, email_mfr) if e]
        cfg["品牌与主体"]["GPSR_邮箱"] = kept_emails

    cfg.setdefault("定价", {})
    cfg["定价"]["比例"] = ratio
    cfg["定价"]["倍率"] = multiplier
    cfg["定价"]["尾数"] = int(tail) if (currency_decimals == 0 or float(tail).is_integer()) else tail
    cfg["定价"]["运费"] = int(freight) if float(freight).is_integer() else freight

    pfx_upper = sku_prefix.upper()
    pfx_lower = sku_prefix.lower()
    today_tag = dt.datetime.now().strftime("%y%m%d")
    cfg.setdefault("命名与目录", {})
    cfg["命名与目录"]["自定义SKU"] = f"前缀 + 前缀字母小写(如 {pfx_lower}) + SKU 去掉开头品牌字母；父体行只写前缀"
    cfg["命名与目录"]["自定义SKU示例"] = f"{pfx_upper}{today_tag}{pfx_lower}261112005；父SKU 去掉开头品牌字母后补 {pfx_lower}"
    return cfg


def main() -> int:
    ap = argparse.ArgumentParser(description="amazon-listing-kit 店铺首次配置向导（支持 9 大站点）")
    ap.add_argument("--show", action="store_true", help="仅显示当前配置状态（不修改文件）")
    ap.add_argument("--non-interactive", action="store_true", help="非交互模式，配合参数直接写入")
    ap.add_argument("--skip-check", action="store_true", help="保存后跳过 install.py --check")
    ap.add_argument("--site", default=None, help="目标站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU）")
    ap.add_argument("--brand", default=None)
    ap.add_argument("--manufacturer", default=None)
    ap.add_argument("--origin", default=None)
    ap.add_argument("--email-resp", default=None)
    ap.add_argument("--email-mfr", default=None)
    ap.add_argument("--ratio", type=float, default=None)
    ap.add_argument("--multiplier", type=float, default=None)
    ap.add_argument("--tail", type=float, default=None)
    ap.add_argument("--freight", type=float, default=None)
    ap.add_argument("--sku-prefix", default=None)
    args = ap.parse_args()

    if not CFG_PATH.is_file():
        print(f"[错误] 未找到配置文件: {CFG_PATH}", file=sys.stderr)
        return 1

    cfg = load_cfg()
    if args.show:
        return show_status(cfg)

    try:
        cur_site = sp.get_site_code(explicit=cfg.get("站点"))
    except ValueError:
        cur_site = sp.DEFAULT_SITE

    b = cfg.get("品牌与主体", {})
    p = cfg.get("定价", {})
    raw_emails = [str(x).strip() for x in (b.get("GPSR_邮箱") or [])]
    cur_email_resp = raw_emails[0] if len(raw_emails) >= 1 else ""
    cur_email_mfr = raw_emails[1] if len(raw_emails) >= 2 else ""
    cur_brand = str(b.get("品牌", "YOUR_BRAND"))
    cur_mfr = str(b.get("Hersteller", cur_brand))
    cur_origin = str(b.get("Ursprungsland", "China"))
    cur_ratio = float(p.get("比例", 0.25))
    cur_mult = float(p.get("倍率", 0.19))
    cur_tail = float(p.get("尾数", 0.98))
    cur_freight = float(p.get("运费", 0))
    cur_prefix = extract_prefix_letters(cfg)

    if args.site is not None and not str(args.site).strip():
        print("[错误] --site 不能为空字符串，请指定有效站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU）。", file=sys.stderr)
        return 1

    if args.non_interactive:
        try:
            site_code = sp.get_site_code(explicit=args.site if args.site is not None else cur_site)
        except ValueError as exc:
            print(f"[错误] {exc}", file=sys.stderr)
            return 1
        site_info = get_site_info(site_code)
        gpsr_req = bool(site_info.get("gpsr_required", True))
        currency = site_info.get("currency", "EUR")
        currency_decimals = int(site_info.get("currency_decimals", 0 if currency == "JPY" else 2))
        default_site_tail = site_info.get("default_tail", 0 if currency_decimals == 0 else 0.98)
        brand = _clean(args.brand) if args.brand is not None else cur_brand
        if args.manufacturer is not None:
            mfr = _clean(args.manufacturer)
        elif cur_mfr not in ("", "YOUR_BRAND"):
            mfr = cur_mfr
        else:
            mfr = brand
        origin = _clean(args.origin) if args.origin is not None else cur_origin
        if gpsr_req:
            e_resp = _clean(args.email_resp) if args.email_resp is not None else cur_email_resp
            e_mfr = _clean(args.email_mfr) if args.email_mfr is not None else cur_email_mfr
            if not e_resp or not e_mfr:
                print(
                    f"[警告] 目标站点 {site_code} 为欧盟站，必须提供有效的 GPSR 双邮箱"
                    "（不会自动填入 example.com 占位值）；请补充 --email-resp 与 --email-mfr。",
                    file=sys.stderr,
                )
        else:
            e_resp = _clean(args.email_resp) if args.email_resp is not None else (
                "" if "example.com" in cur_email_resp.lower() else cur_email_resp
            )
            e_mfr = _clean(args.email_mfr) if args.email_mfr is not None else (
                "" if "example.com" in cur_email_mfr.lower() else cur_email_mfr
            )
        ratio = args.ratio if args.ratio is not None else cur_ratio
        mult = args.multiplier if args.multiplier is not None else cur_mult
        if args.tail is not None:
            tail = args.tail
        elif currency_decimals == 0 and not float(cur_tail).is_integer():
            tail = int(default_site_tail)
            print(f"[提示] 站点 {site_code}（{currency}）为零小数币种，默认尾数已自动切换为 {tail}。")
        else:
            tail = cur_tail
            if currency_decimals > 0 and float(cur_tail) == 0.0 and cur_site != site_code:
                print(
                    f"[提示] 从 {cur_site} 切换至 {site_code}（{currency}），未传 --tail，"
                    f"当前保留尾数 0；如需小数位尾数请显式传 --tail {default_site_tail}。",
                    file=sys.stderr,
                )
        freight = args.freight if args.freight is not None else cur_freight
        prefix = _clean(args.sku_prefix) if args.sku_prefix is not None else cur_prefix
    else:
        print("========================================================")
        print("  亚马逊多站点整链（flash 版）· 首次使用中文配置向导")
        print("========================================================")
        show_status(cfg)
        print("\n请逐项输入你的店铺参数（直接回车保留当前默认值，自动去除多余引号/空格）：\n")

        print("[1/4] 目标亚马逊站点")
        if args.site is not None:
            try:
                site_code = sp.get_site_code(explicit=args.site)
            except ValueError as exc:
                print(f"[错误] {exc}", file=sys.stderr)
                return 1
            print(f"  已通过 --site 指定站点: {site_code}")
        else:
            site_code = prompt_site(cur_site)
        site_info = get_site_info(site_code)
        gpsr_req = bool(site_info.get("gpsr_required", True))
        currency = site_info.get("currency", "EUR")
        currency_decimals = int(site_info.get("currency_decimals", 0 if currency == "JPY" else 2))
        default_site_tail = site_info.get("default_tail", 0 if currency_decimals == 0 else 0.98)
        site_name = site_info.get("name_zh", site_code)
        ni_note = str(site_info.get("gpsr_ni_note") or "").strip()
        if ni_note:
            print(f"      提醒：{ni_note}")

        print(f"\n[2/4] 品牌与 {'欧盟 GPSR 合规信息（必需）' if gpsr_req else f'主体信息（{site_code} 站 GPSR 邮箱可选）'}")
        brand = prompt_str("品牌名称 (Brand)", cur_brand, lambda s: bool(s.strip()), "品牌名不能为空")
        mfr_default = brand if cur_mfr in ("", "YOUR_BRAND") else cur_mfr
        mfr = prompt_str("制造商名称 (Manufacturer)", mfr_default, lambda s: bool(s.strip()), "制造商不能为空")
        origin = prompt_str("原产国 (Country of Origin，常用 China / Hongkong / Germany / USA)", cur_origin)
        if gpsr_req:
            resp_default = cur_email_resp or "responsible@example.com"
            mfr_email_default = cur_email_mfr or "manufacturer@example.com"
            e_resp = prompt_str(
                "GPSR 欧盟负责人邮箱",
                resp_default,
                lambda s: bool(EMAIL_RE.match(s)),
                "请输入合法邮箱格式（如 eu-rep@yourdomain.com）",
                mask_default=True,
            )
            e_mfr = prompt_str(
                "GPSR 制造商邮箱",
                mfr_email_default,
                lambda s: bool(EMAIL_RE.match(s)),
                "请输入合法邮箱格式（如 maker@yourdomain.com）",
                mask_default=True,
            )
        else:
            print(f"      提示：{site_code}（{site_name}）为非欧盟站点，GPSR 邮箱可选，直接回车保留或输入 - 清空。")
            e_resp = prompt_str(
                "GPSR 负责人邮箱（可选）",
                "" if "example.com" in cur_email_resp.lower() else cur_email_resp,
                lambda s: bool(EMAIL_RE.match(s)),
                "请输入合法邮箱格式，或直接回车跳过 / 输入 - 清空",
                mask_default=True,
                allow_empty=True,
            )
            e_mfr = prompt_str(
                "GPSR 制造商邮箱（可选）",
                "" if "example.com" in cur_email_mfr.lower() else cur_email_mfr,
                lambda s: bool(EMAIL_RE.match(s)),
                "请输入合法邮箱格式，或直接回车跳过 / 输入 - 清空",
                mask_default=True,
                allow_empty=True,
            )

        print(f"\n[3/4] {site_name}（{site_code}）定价公式参数（币种：{currency}）")
        print(f"      口径 1 公式: 最终展示售价 = trunc({site_code}建议价 ÷ 比例 × 倍率) + 尾数 - 运费")
        print("      重要提示: 0.19 ÷ 0.25 = 0.76 仅为历史参考系数（并非加价 19%），请按各站 VAT、佣金、运费与目标毛利自行测算。")
        ratio = prompt_float("成本占比 / 除数 (比例)", cur_ratio, must_positive=True)
        mult = prompt_float("利润档位 / 乘数 (倍率)", cur_mult, must_positive=True)
        tail_default = default_site_tail if (currency_decimals == 0 and not float(cur_tail).is_integer()) else cur_tail
        if currency_decimals == 0 and tail_default != cur_tail:
            print(f"      提示：{site_code}（{currency}）为零小数币种，默认尾数已自动切换为 {int(tail_default)}。")
        while True:
            tail = prompt_float(
                "尾数 (如 0；零小数币种须填整数)" if currency_decimals == 0 else "尾数 (如 0.98 / 0.99)",
                tail_default,
                must_positive=False,
            )
            if currency_decimals == 0 and not float(tail).is_integer():
                print(f"    [错误] {site_code}（{currency}）为零小数币种，尾数必须为整数（如 0）。")
                continue
            break
        freight = prompt_float("统一运费 (无则填 0)", cur_freight, must_positive=False)
        sample_base = 3000.0 if currency == "JPY" else 20.0
        demo_val = calc_demo_price(sample_base, ratio, mult, tail, freight, currency_decimals=currency_decimals)
        fmt = f"{{:.{currency_decimals}f}}"
        print(f"      -> 试算：若 ERP {site_code}建议价 = {fmt.format(sample_base)} {currency}，则最终展示售价 = {fmt.format(demo_val)} {currency}")

        print("\n[4/4] 店铺自定义 SKU 前缀字母示例")
        prefix = prompt_str(
            "前缀纯字母（2-12位，如 SHOP / MYSTORE）",
            cur_prefix,
            lambda s: bool(PREFIX_LETTERS_RE.match(s)),
            "请输入 2-12 位英文字母（不含数字或空格）",
        )

    try:
        updated = apply_updates(cfg, brand, mfr, origin, e_resp, e_mfr, ratio, mult, tail, freight, prefix, site=site_code)
        save_cfg_atomic(updated)
    except Exception as exc:
        print(f"[错误] 保存配置失败: {exc}", file=sys.stderr)
        return 1

    print("\n[成功] 配置已写入并校验通过:", CFG_PATH)
    show_status(updated)

    if not args.skip_check and INSTALL_SCRIPT.is_file():
        print("\n正在自动执行环境自检 (install.py --check) ...")
        proc = subprocess.run([sys.executable, str(INSTALL_SCRIPT), "--check"], check=False)
        if proc.returncode != 0:
            print("[提示] 环境自检发现缺少依赖，请按上方提示执行: python -m pip install -r requirements.txt")

    print("\n下一步建议：")
    print("  1) 跑一次全包体检: python install.py --doctor")
    print("  2) 打开 examples/README.md 用自带演示表 5 分钟跑通第一遍")
    print("  3) 正式接入 AI 客户端: python install.py --target antigravity（或 workbuddy / cursor / claude / codex）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
