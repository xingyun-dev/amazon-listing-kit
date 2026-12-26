#!/usr/bin/env python3
"""旧入口兼容层：v12/v13 的 scene_studio.py 已并入通用渲染器 aplus_studio.py。
用法不变：python scene_studio.py campaign.json [--out DIR]（旧 m01..m05 结构自动转换）。
"""
import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from aplus_studio import render  # noqa: E402

if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("campaign")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    render(a.campaign, a.out)