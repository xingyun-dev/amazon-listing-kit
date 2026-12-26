#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""首次使用交互式配置向导（纯标准库，跨平台）。

用途：
  引导新手用中文问答完成 1 分钟店铺初始化，自动校验格式并写入唯一权威配置：
    skills/amazon-de-pipeline-flash/config/口径.yaml
  随后自动调用 `install.py --check` 验证 Python 环境与依赖。

用法：
  python setup_config.py                     # 交互式中文向导（推荐新手使用）
  python setup_config.py --show              # 仅查看当前配置与占位项状态
  python setup_config.py --non-interactive --brand MYBRAND --email-resp a@b.com --email-mfr c@d.com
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

KIT = Path(__file__).resolve().parent
CFG_PATH = KIT / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"
INSTALL_SCRIPT = KIT / "install.py"
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
PREFIX_LETTERS_RE = re.compile(r"^[A-Za-z]{2,12}$")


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


def calc_demo_price(de_price: float, ratio: float, multiplier: float, tail: float, freight: float) -> float:
    return math.trunc(de_price / ratio * multiplier) + tail + freight


def show_status(cfg: dict) -> int:
    b = cfg.get("品牌与主体", {})
    p = cfg.get("定价", {})
    emails = list(b.get("GPSR_邮箱", []))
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
    if not emails or any("example.com" in str(e).lower() for e in emails):
        placeholders.append("GPSR_邮箱")

    print("== 当前店铺配置状态 ==")
    print(f"配置文件       : {CFG_PATH}")
    print(f"品牌           : {brand} {'[待修改占位值]' if brand in ('', 'YOUR_BRAND') else '[已配置]'}")
    print(f"制造商         : {mfr} {'[待修改占位值]' if mfr in ('', 'YOUR_BRAND') else '[已配置]'}")
    print(f"原产国         : {origin}")
    if len(emails) >= 2:
        e0_tag = "[待修改占位值]" if "example.com" in emails[0].lower() else "[已配置]"
        e1_tag = "[待修改占位值]" if "example.com" in emails[1].lower() else "[已配置]"
        print(f"GPSR 负责人邮箱: {mask_email(emails[0])} {e0_tag}")
        print(f"GPSR 制造商邮箱: {mask_email(emails[1])} {e1_tag}")
    else:
        print(f"GPSR 邮箱      : {emails!r} [数量不足 2 个]")
    demo = calc_demo_price(20.0, ratio, mult, tail, freight)
    print(f"定价公式参数   : 比例={ratio}, 倍率={mult}, 尾数={tail}, 运费={freight} (试算 DE=20.00 -> {demo:.2f} EUR)")
    print(f"SKU 前缀示例   : {prefix}")
    if placeholders:
        print(f"提示           : 检测到 {len(placeholders)} 项仍为公开占位值（{' / '.join(placeholders)}），请运行 python setup_config.py 修改。")
    else:
        print("状态           : 店铺核心配置已就绪。")
    return 0


def prompt_str(label: str, default: str, validator=None, err_msg: str = "输入格式不正确，请重试。", mask_default: bool = False) -> str:
    shown = mask_email(default) if mask_default else default
    while True:
        raw = input(f"  {label} [默认 {shown}，直接回车保留]: ")
        val = _clean(raw)
        if not val:
            if validator is None or validator(default):
                return default
            print(f"    [提示] 当前默认值无效：{err_msg}")
            continue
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
) -> dict:
    if not brand:
        raise ValueError("品牌名不能为空")
    if not EMAIL_RE.match(email_resp):
        raise ValueError(f"GPSR 负责人邮箱格式无效: {email_resp}")
    if not EMAIL_RE.match(email_mfr):
        raise ValueError(f"GPSR 制造商邮箱格式无效: {email_mfr}")
    if ratio <= 0 or multiplier <= 0:
        raise ValueError("定价比例与倍率必须大于 0")
    if not PREFIX_LETTERS_RE.match(sku_prefix):
        raise ValueError(f"SKU 前缀字母应为 2-12 位英文字母，当前: {sku_prefix}")

    cfg.setdefault("品牌与主体", {})
    cfg["品牌与主体"]["品牌"] = brand
    cfg["品牌与主体"]["Hersteller"] = manufacturer or brand
    cfg["品牌与主体"]["Ursprungsland"] = origin or "China"
    cfg["品牌与主体"]["GPSR_邮箱"] = [email_resp, email_mfr]

    cfg.setdefault("定价", {})
    cfg["定价"]["比例"] = ratio
    cfg["定价"]["倍率"] = multiplier
    cfg["定价"]["尾数"] = tail
    cfg["定价"]["运费"] = int(freight) if float(freight).is_integer() else freight

    pfx_upper = sku_prefix.upper()
    pfx_lower = sku_prefix.lower()
    today_tag = dt.datetime.now().strftime("%y%m%d")
    cfg.setdefault("命名与目录", {})
    cfg["命名与目录"]["自定义SKU"] = f"前缀 + 前缀字母小写(如 {pfx_lower}) + SKU 去掉开头品牌字母；父体行只写前缀"
    cfg["命名与目录"]["自定义SKU示例"] = f"{pfx_upper}{today_tag}{pfx_lower}261112005；父SKU 去掉开头品牌字母后补 {pfx_lower}"
    return cfg


def main() -> int:
    ap = argparse.ArgumentParser(description="amazon-de-pipeline-flash-kit 店铺首次配置向导")
    ap.add_argument("--show", action="store_true", help="仅显示当前配置状态（不修改文件）")
    ap.add_argument("--non-interactive", action="store_true", help="非交互模式，配合参数直接写入")
    ap.add_argument("--skip-check", action="store_true", help="保存后跳过 install.py --check")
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

    b = cfg.get("品牌与主体", {})
    p = cfg.get("定价", {})
    cur_emails = list(b.get("GPSR_邮箱", ["responsible@example.com", "manufacturer@example.com"]))
    while len(cur_emails) < 2:
        cur_emails.append("manufacturer@example.com")
    cur_brand = str(b.get("品牌", "YOUR_BRAND"))
    cur_mfr = str(b.get("Hersteller", cur_brand))
    cur_origin = str(b.get("Ursprungsland", "China"))
    cur_ratio = float(p.get("比例", 0.25))
    cur_mult = float(p.get("倍率", 0.19))
    cur_tail = float(p.get("尾数", 0.98))
    cur_freight = float(p.get("运费", 0))
    cur_prefix = extract_prefix_letters(cfg)

    if args.non_interactive:
        brand = _clean(args.brand) if args.brand is not None else cur_brand
        mfr = _clean(args.manufacturer) if args.manufacturer is not None else brand
        origin = _clean(args.origin) if args.origin is not None else cur_origin
        e_resp = _clean(args.email_resp) if args.email_resp is not None else cur_emails[0]
        e_mfr = _clean(args.email_mfr) if args.email_mfr is not None else cur_emails[1]
        ratio = args.ratio if args.ratio is not None else cur_ratio
        mult = args.multiplier if args.multiplier is not None else cur_mult
        tail = args.tail if args.tail is not None else cur_tail
        freight = args.freight if args.freight is not None else cur_freight
        prefix = _clean(args.sku_prefix) if args.sku_prefix is not None else cur_prefix
    else:
        print("========================================================")
        print("  亚马逊德国站整链（flash 版）· 首次使用中文配置向导")
        print("========================================================")
        show_status(cfg)
        print("\n请逐项输入你的店铺参数（直接回车保留当前默认值，自动去除多余引号/空格）：\n")
        print("[1/3] 品牌与欧盟 GPSR 合规信息")
        brand = prompt_str("品牌名称 (Markenname)", cur_brand, lambda s: bool(s.strip()), "品牌名不能为空")
        mfr_default = brand if cur_mfr in ("", "YOUR_BRAND") else cur_mfr
        mfr = prompt_str("制造商名称 (Hersteller)", mfr_default, lambda s: bool(s.strip()), "制造商不能为空")
        origin = prompt_str("原产国 (Ursprungsland，常用 China / Hongkong / Deutschland)", cur_origin)
        e_resp = prompt_str(
            "GPSR 欧盟负责人邮箱",
            cur_emails[0],
            lambda s: bool(EMAIL_RE.match(s)),
            "请输入合法邮箱格式（如 eu-rep@yourdomain.com）",
            mask_default=True,
        )
        e_mfr = prompt_str(
            "GPSR 制造商邮箱",
            cur_emails[1],
            lambda s: bool(EMAIL_RE.match(s)),
            "请输入合法邮箱格式（如 maker@yourdomain.com）",
            mask_default=True,
        )

        print("\n[2/3] 德国站定价公式参数")
        print("      公式: 最终展示售价 = 截断(DE建议价 ÷ 比例 × 倍率) + 尾数 + 运费")
        ratio = prompt_float("成本占比 / 除数 (比例)", cur_ratio, must_positive=True)
        mult = prompt_float("利润档位 / 乘数 (倍率)", cur_mult, must_positive=True)
        tail = prompt_float("尾数 (如 0.98 / 0.99)", cur_tail, must_positive=False)
        freight = prompt_float("统一运费 (无则填 0)", cur_freight, must_positive=False)
        demo_20 = calc_demo_price(20.0, ratio, mult, tail, freight)
        print(f"      -> 试算：若 ERP DE建议价 = 20.00 EUR，则最终展示售价 = {demo_20:.2f} EUR")

        print("\n[3/3] 店铺自定义 SKU 前缀字母示例")
        prefix = prompt_str(
            "前缀纯字母（2-12位，如 SHOP / MYSTORE）",
            cur_prefix,
            lambda s: bool(PREFIX_LETTERS_RE.match(s)),
            "请输入 2-12 位英文字母（不含数字或空格）",
        )

    try:
        updated = apply_updates(cfg, brand, mfr, origin, e_resp, e_mfr, ratio, mult, tail, freight, prefix)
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
