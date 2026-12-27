# -*- coding: utf-8 -*-
"""管理可自定义 Listing 生成逻辑（查看一屏中文摘要卡、更新本机默认/单批覆盖、一键还原）。

Usage:
  python manage_copy_style.py --show [--site DE] [--style <override.json>] [--json]
  python manage_copy_style.py --patch '{"title":{"allow_size_system":true}}' [--scope local|batch] [--out <override.json>] [--ack-risk id1,id2] [--site DE]
  python manage_copy_style.py --add-instruction "偏高端极简风，优先突出剪裁与面料垂感" [--scope local|batch] [--out <override.json>]
  python manage_copy_style.py --clear-instructions [--scope local|batch] [--out <override.json>]
  python manage_copy_style.py --reset
"""
import argparse
import json
import sys
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from lib.copy_style import (  # noqa: E402
    PlatformRedlineError,
    format_style_summary_card,
    load_copy_style,
    reset_local_style,
    save_copy_style,
)
from lib.site_profile import load_site_profile  # noqa: E402


def main():
    ap = argparse.ArgumentParser(description="管理可自定义 Listing 生成逻辑配置")
    ap.add_argument("--site", default=None, help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    ap.add_argument("--style", default=None, help="可选：单批覆盖 JSON 路径（传 DEFAULT 可忽略本机默认）")
    ap.add_argument("--show", action="store_true", help="输出当前生效的 Listing 生成逻辑摘要卡")
    ap.add_argument("--json", action="store_true", help="配合 --show 输出完整 JSON")
    ap.add_argument("--patch", default="", help="JSON 字符串形式的补丁")
    ap.add_argument("--patch-file", default="", help="补丁 JSON 文件路径")
    ap.add_argument("--scope", choices=("local", "batch"), default="local", help="保存范围：默认 local（本机长期默认），batch 需配合 --out")
    ap.add_argument("--out", default="", help="当 --scope batch 时的覆盖文件输出路径")
    ap.add_argument("--ack-risk", default="", help="显式确认降级为 WARN 的平台红线风险 ID（逗号分隔）")
    ap.add_argument("--add-instruction", default="", help="追加一条自然语言写作指令")
    ap.add_argument("--clear-instructions", action="store_true", help="清空自然语言写作指令")
    ap.add_argument("--reset", action="store_true", help="删除本机 copy_style.local.json，恢复出厂默认")
    a = ap.parse_args()

    site_prof = load_site_profile(site=a.site)

    if a.reset:
        removed = reset_local_style()
        print("已恢复出厂默认（删除本机 copy_style.local.json）" if removed else "当前未存在本机 copy_style.local.json，已是出厂默认")
        return

    patch = {}
    has_write = False
    if a.patch:
        patch = json.loads(a.patch)
        has_write = True
    elif a.patch_file:
        patch = json.loads(Path(a.patch_file).read_text(encoding="utf-8-sig"))
        has_write = True

    if a.clear_instructions:
        patch["custom_instructions"] = []
        has_write = True
    if a.add_instruction.strip():
        cur = load_copy_style(style_path=a.out if (a.scope == "batch" and a.out and Path(a.out).is_file()) else None,
                              site_profile=site_prof,
                              ignore_local=(a.scope == "batch" and not Path(a.out).is_file() if a.out else False))
        # 仅取目标层已有指令，避免把 local 指令重复复制进 batch
        base_ins = []
        if a.scope == "batch" and a.out and Path(a.out).is_file():
            base_ins = list((json.loads(Path(a.out).read_text(encoding="utf-8-sig")).get("custom_instructions") or []))
        elif a.scope == "local":
            base_ins = list(cur.get("custom_instructions") or [])
        if "custom_instructions" in patch and isinstance(patch["custom_instructions"], list):
            base_ins = list(patch["custom_instructions"])
        txt = a.add_instruction.strip()
        if txt not in base_ins:
            base_ins.append(txt)
        patch["custom_instructions"] = base_ins
        has_write = True

    if has_write:
        acks = [x.strip() for x in a.ack_risk.split(",") if x.strip()]
        try:
            saved = save_copy_style(
                patch,
                scope=a.scope,
                override_path=a.out or None,
                acknowledge_risks=acks or None,
                site_profile=site_prof,
            )
        except PlatformRedlineError as exc:
            print("[红线拦截] 此次修改触碰未确认的亚马逊官方硬红线，已拒绝写入：", file=sys.stderr)
            for c in exc.conflicts:
                print(f"  - [{c['id']}] {c['title']}: {c['detail']}", file=sys.stderr)
                print(f"    平台风险: {c['impact']}", file=sys.stderr)
            ids = ",".join(c["id"] for c in exc.conflicts)
            print(f"若已明确了解风险并坚持放行，请附带: --ack-risk {ids}", file=sys.stderr)
            raise SystemExit(2)
        scope_lbl = "本机长期默认" if a.scope == "local" else "单批临时覆盖"
        print(f"已保存（{scope_lbl}）: {saved}")

    if a.show or not has_write:
        style_arg = a.style or (a.out if (has_write and a.scope == "batch" and a.out) else None)
        style = load_copy_style(style_path=style_arg, site_profile=site_prof)
        if a.json:
            print(json.dumps(style, ensure_ascii=False, indent=2))
        else:
            print(format_style_summary_card(style, site_profile=site_prof))


if __name__ == "__main__":
    main()
