#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""交付占用体检（flash v2.12，2026-12-24 用户要求：交付文件不许再被挂着占住）。

做两件事：
  1) 扫目录里的 Office 锁文件 `~$*`（残留/正在打开都会留）；
  2) 对每个交付文件做一次「独占打开」测试（CreateFileW share=0）——
     只要 WPS/Excel 还开着该文档，就会 ERROR_SHARING_VIOLATION。

发现占用时：只报告（文件名 + 持有它的 WPS 窗口 PID/标题 + 处理建议），
**不**自动杀进程、**不**自动关文档、**不**删锁文件（用户可能正开着看、有未保存改动）。
退出码：0 全部可读写；1 有占用或锁文件。

用法：
  python check_locks.py --dir "D:/.../交付/上架模板"
  python check_locks.py --dir a --dir b --json out.json

跨平台：`~$` 锁文件扫描与「读写可打开」测试在任何系统可用；
「独占打开（CreateFileW share=0）+ WPS 窗口匹配」只在 Windows 生效，
非 Windows 上退化为普通读写打开测试（POSIX 下探测不到 Office 的共享锁，结果仅供参考）。
"""
import argparse
import json
import os
import subprocess
import sys

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

IS_WIN = os.name == "nt"
if IS_WIN:
    import ctypes
    from ctypes import wintypes

GENERIC_READ = 0x80000000
GENERIC_WRITE = 0x40000000
OPEN_EXISTING = 3
FILE_SHARE_NONE = 0
ERROR_SHARING_VIOLATION = 32
ERROR_ACCESS_DENIED = 5

if IS_WIN:
    _k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _CreateFileW = _k32.CreateFileW
    _CreateFileW.argtypes = [
        wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, wintypes.LPVOID,
        wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE,
    ]
    _CreateFileW.restype = wintypes.HANDLE
    _CloseHandle = _k32.CloseHandle
    _CloseHandle.argtypes = [wintypes.HANDLE]
    _CloseHandle.restype = wintypes.BOOL

OFFICE_EXT = {".xlsx", ".xlsm", ".xls", ".xlsb", ".csv", ".docx", ".doc", ".pptx", ".ppt"}


def try_exclusive(path):
    """尝试独占打开。返回 (ok: bool, err: int)。

    Windows：CreateFileW(share=0)，WPS/Excel 开着就会 ERROR_SHARING_VIOLATION。
    非 Windows：退化为 r+b 打开（只验证有读写权限，探测不到 Office 共享锁）。
    """
    if not IS_WIN:
        try:
            with open(path, "r+b"):
                return True, 0
        except OSError as e:
            return False, getattr(e, "errno", -1) or -1
    h = _CreateFileW(path, GENERIC_READ | GENERIC_WRITE, FILE_SHARE_NONE, None,
                     OPEN_EXISTING, 0, None)
    if h == wintypes.HANDLE(-1).value or h == -1 or h is None:
        return False, ctypes.get_last_error()
    _CloseHandle(h)
    return True, 0


def office_windows():
    """列出 WPS/Excel 进程里带窗口标题的文档（UID -> 标题）。非 Windows 返回空。"""
    if not IS_WIN:
        return []
    ps = (
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
        "Get-Process -Name wps,et,wpp,excel -ErrorAction SilentlyContinue | "
        "Where-Object { $_.MainWindowTitle } | "
        "ForEach-Object { \"$($_.Name)`t$($_.Id)`t$($_.MainWindowTitle)\" }"
    )
    out = []
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=20)
        for line in (r.stdout or "").splitlines():
            parts = line.split("\t")
            if len(parts) >= 3:
                out.append({"proc": parts[0], "pid": int(parts[1]), "title": parts[2]})
    except Exception:
        pass
    return out


def owner_of(fname, wins):
    """按窗口标题猜持有者（标题里一般就是文档名）。"""
    low = fname.lower()
    hits = [w for w in wins if low in w["title"].lower()]
    return hits


def main():
    ap = argparse.ArgumentParser(description="交付目录占用体检（只报告，不自动关窗口/杀进程）")
    ap.add_argument("--dir", action="append", required=True, help="要检查的目录，可多次给")
    ap.add_argument("--ext", default="", help="只查这些扩展名，逗号分隔（默认 Office 常见格式）")
    ap.add_argument("--json", dest="json_out", default="", help="把结果另存 JSON")
    args = ap.parse_args()

    exts = set(e.strip().lower() for e in args.ext.split(",") if e.strip()) or OFFICE_EXT
    wins = None
    rows = []
    bad = 0

    for d in args.dir:
        if not os.path.isdir(d):
            print(f"[SKIP] 目录不存在: {d}")
            continue
        entries = sorted(os.listdir(d))
        locks = [f for f in entries if f.startswith("~$")]
        for lk in locks:
            target = lk[2:]
            rows.append({"dir": d, "file": target, "kind": "lock", "state": "LOCKFILE",
                         "detail": f"残留锁文件 {lk}"})
            bad += 1
        for f in entries:
            if f.startswith("~$"):
                continue
            stem, ext = os.path.splitext(f)
            if ext.lower() not in exts:
                continue
            p = os.path.join(d, f)
            if not os.path.isfile(p):
                continue
            ok, err = try_exclusive(p)
            if ok:
                rows.append({"dir": d, "file": f, "kind": "file", "state": "FREE"})
            else:
                if wins is None:
                    wins = office_windows()
                holders = owner_of(f, wins)
                hint = ", ".join(f"{h['proc']}(PID {h['pid']}) {h['title']}" for h in holders) or "未匹配到可见窗口（可能是后台实例）"
                rows.append({"dir": d, "file": f, "kind": "file", "state": "LOCKED",
                             "err": err, "holders": holders, "detail": hint})
                bad += 1

    for r in rows:
        if r["state"] == "FREE":
            print(f"FREE    {r['file']}")
        elif r["state"] == "LOCKFILE":
            print(f"LOCKFILE {r['file']}  <- {r['detail']}")
        else:
            print(f"LOCKED  {r['file']}  <- {r['detail']}")

    total = len([r for r in rows if r["kind"] == "file"])
    free = len([r for r in rows if r["state"] == "FREE"])
    print(f"\n合计: 文件 {total}，可读写 {free}，占用 {total - free}；锁文件 {len([r for r in rows if r['kind'] == 'lock'])}")
    if bad:
        print("处理：把上面列出的 WPS 窗口/文档关掉后重跑本脚本；不要擅自结束用户常驻 WPS 进程（可能还开着别的批次）。")

    if args.json_out:
        out_dir = os.path.dirname(os.path.abspath(args.json_out))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        with open(args.json_out, "w", encoding="utf-8") as fh:
            json.dump({"rows": rows, "total": total, "free": free, "bad": bad}, fh,
                      ensure_ascii=False, indent=2)
    return 0 if bad == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
