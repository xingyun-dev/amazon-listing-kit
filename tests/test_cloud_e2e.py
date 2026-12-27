#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""amazon-listing-kit 云端端到端实测套件（零 .git/ 依赖，原生编码模拟）。

支持两种运行方式：
  1) python -m unittest tests/test_cloud_e2e.py -v
  2) python tests/test_cloud_e2e.py --report-dir <out>

设计约束：
  - 纯标准库 + requirements.txt 依赖，不依赖 .git/（可直接放入解压后的 Release ZIP 运行）。
  - 所有子进程默认移除 PYTHONUTF8 与 PYTHONIOENCODING，模拟真实用户原生编码环境。
  - 所有临时目录与假 HOME/USERPROFILE 均在 TemporaryDirectory() 内隔离并自动清理，
    绝不污染用户真实的 ~/.claude、~/.workbuddy 或 ~/.amazon-listing-kit。
  - 仅在环境缺少 scipy 时，对 probe_main_image.py 优雅 skipTest("scipy not installed")。
"""
import argparse
import csv
import functools
import http.server
import importlib.util
import json
import locale
import os
import platform
import shutil
import socketserver
import subprocess
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path

from PIL import Image
import openpyxl

REPO = Path(__file__).resolve().parent.parent
FLASH_ROOT = REPO / "skills" / "amazon-de-pipeline-flash"
FLASH_SCRIPTS = FLASH_ROOT / "scripts"
FLASH_VENDOR = FLASH_SCRIPTS / "vendor"
FLASH_LIB = FLASH_SCRIPTS / "lib"
EXAMPLES = REPO / "examples"

HAS_SCIPY = importlib.util.find_spec("scipy") is not None


class StepRecorder:
    """记录每条端到端步骤的命令、耗时、退出码、状态与 stderr 摘要。"""

    def __init__(self):
        self.steps = []
        self._lock = threading.Lock()

    def add(self, name, command, elapsed_s, exit_code, status, stderr_summary=""):
        with self._lock:
            self.steps.append({
                "name": name,
                "command": command,
                "elapsed_s": round(elapsed_s, 3),
                "exit_code": exit_code,
                "status": status,
                "stderr_summary": (stderr_summary or "")[:400],
            })

    def summary_counts(self):
        counts = {"PASS": 0, "FAIL": 0, "SKIP": 0}
        for s in self.steps:
            st = s.get("status", "FAIL")
            counts[st] = counts.get(st, 0) + 1
        return counts


_ACTIVE_RECORDER = None


def _native_env(extra=None):
    """构造移除 PYTHONUTF8 / PYTHONIOENCODING 后的原生编码子进程环境。"""
    env = dict(os.environ)
    env.pop("PYTHONUTF8", None)
    env.pop("PYTHONIOENCODING", None)
    if extra:
        for k, v in extra.items():
            if v is None:
                env.pop(k, None)
            else:
                env[k] = str(v)
    return env


def _decode_bytes(data):
    """优先 UTF-8 解码，失败时回退系统默认编码，避免父进程因混合编码崩溃。"""
    if not data:
        return ""
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        enc = locale.getpreferredencoding(False) or "latin-1"
        return data.decode(enc, errors="replace")


def _short_err(stderr_text, stdout_text=""):
    text = (stderr_text or "").strip() or (stdout_text or "").strip()
    if not text:
        return ""
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    tail = " | ".join(lines[-3:])
    return tail[:320]


def run_step(name, args, cwd=None, env=None, allow_codes=(0,), timeout=180):
    """以原生编码环境执行 Python 子进程并记录步骤结果。"""
    cmd = [sys.executable] + [str(a) for a in args]
    cmd_disp = " ".join(Path(x).name if i == 1 and os.path.sep in x else x for i, x in enumerate(cmd))
    t0 = time.monotonic()
    proc = subprocess.run(
        cmd,
        cwd=str(cwd) if cwd else None,
        env=_native_env(env),
        capture_output=True,
        timeout=timeout,
    )
    elapsed = time.monotonic() - t0
    stdout = _decode_bytes(proc.stdout)
    stderr = _decode_bytes(proc.stderr)
    ok = proc.returncode in allow_codes
    if _ACTIVE_RECORDER is not None:
        _ACTIVE_RECORDER.add(
            name=name,
            command=cmd_disp,
            elapsed_s=elapsed,
            exit_code=proc.returncode,
            status="PASS" if ok else "FAIL",
            stderr_summary="" if ok else _short_err(stderr, stdout),
        )
    return subprocess.CompletedProcess(cmd, proc.returncode, stdout, stderr)


def _record_skip(name, reason):
    if _ACTIVE_RECORDER is not None:
        _ACTIVE_RECORDER.add(
            name=name,
            command="",
            elapsed_s=0.0,
            exit_code=None,
            status="SKIP",
            stderr_summary=reason,
        )


def _record_check(name, ok, detail="", command="python-inline"):
    if _ACTIVE_RECORDER is not None:
        _ACTIVE_RECORDER.add(
            name=name,
            command=command,
            elapsed_s=0.0,
            exit_code=0 if ok else 1,
            status="PASS" if ok else "FAIL",
            stderr_summary="" if ok else detail[:320],
        )


def _find_example(prefix):
    hits = sorted(EXAMPLES.glob(f"{prefix}*"))
    if not hits:
        raise FileNotFoundError(f"未找到示例文件前缀: {prefix} (in {EXAMPLES})")
    return hits[0]


def _make_de_xlsm_template(path: Path, headers, apis, valid_rows, browse_nodes):
    """合成标准 DE 空白 .xlsm（含 Vorlage / Gültige Werte / Daten durchsuchen）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Vorlage"
    ws.append(["TemplateType=demo", "Version=2026.0101"])
    ws.append(["Beispielzeile"])
    ws.append(["Feldgruppe"])
    ws.append(headers)
    ws.append(apis)
    ws.append(["EXAMPLE-ROW"] + [""] * (len(headers) - 1))

    ws_v = wb.create_sheet("Gültige Werte")
    ws_v.append(["Abschnitt", "Feld", "Gültige Werte"])
    for label, vals in valid_rows:
        ws_v.append(["Section", label] + list(vals))

    ws_b = wb.create_sheet("Daten durchsuchen")
    ws_b.append(["Empfohlene Stöbern-Kategorie"])
    for nd in browse_nodes:
        ws_b.append([nd])

    wb.save(path)


def _write_product_table(path: Path, headers, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "产品数据"
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(path)


def _make_rgb_jpg_no_icc(path: Path, size=(1200, 900), color=(90, 120, 150)):
    """生成无 ICC Profile 的普通 RGB JPG（覆盖 fit_modules.py C-01 回归）。"""
    img = Image.new("RGB", size, color)
    img.save(path, format="JPEG", quality=90)
    return path


def _make_rgba_png(path: Path, size=(400, 600), color=(220, 160, 80, 255)):
    img = Image.new("RGBA", size, color)
    img.save(path, format="PNG")
    return path


def _make_white_bg_jpg(path: Path, size=(800, 800)):
    img = Image.new("RGB", size, (255, 255, 255))
    # 中央绘制模拟服装色块，留足白边满足 white-bg 指标
    for x in range(250, 550):
        for y in range(180, 640):
            img.putpixel((x, y), (180, 140, 120))
    img.save(path, format="JPEG", quality=92)
    return path


class _QuietHandler(http.server.SimpleHTTPRequestHandler):
    def log_message(self, format, *args):
        pass


def _start_local_http(directory: Path):
    """在随机空闲端口启动一次性静态 HTTP 服务器。"""
    handler = functools.partial(_QuietHandler, directory=str(directory))
    httpd = socketserver.TCPServer(("127.0.0.1", 0), handler)
    port = httpd.server_address[1]
    t = threading.Thread(target=httpd.serve_forever, daemon=True)
    t.start()
    return httpd, port


class CloudE2ETests(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory(prefix="alk_e2e_")
        self.addCleanup(self._td.cleanup)
        self.tmp = Path(self._td.name)

    def _run_ok(self, name, args, cwd=None, env=None, timeout=180):
        p = run_step(name, args, cwd=cwd, env=env, allow_codes=(0,), timeout=timeout)
        self.assertEqual(
            p.returncode, 0,
            f"[{name}] rc={p.returncode}\nSTDOUT:\n{p.stdout[-1500:]}\nSTDERR:\n{p.stderr[-1500:]}",
        )
        return p

    # 1) 洁净环境体检
    def test_01_clean_doctor_json(self):
        p = run_step(
            "01.doctor_json",
            [REPO / "install.py", "--doctor", "--json"],
            cwd=REPO,
            allow_codes=(0, 1),
        )
        data = json.loads(p.stdout)
        # 检查全部非 scipy 项目
        for key in ("py_compile", "config", "doc_links", "structure", "mirrors", "fallback_specs", "sanitization"):
            section = data.get(key)
            if isinstance(section, dict) and "ok" in section:
                self.assertTrue(section["ok"], f"doctor[{key}] failed: {section}")
            elif section is not None:
                # 兼容不同字段结构：mirrors.drifted / doc_links 等
                if isinstance(section, dict) and "drifted" in section:
                    self.assertFalse(section["drifted"], f"doctor[{key}] drifted: {section}")
        if not HAS_SCIPY and p.returncode != 0:
            plat_sec = data.get("platform") or data.get("environment") or data.get("env") or {}
            missing_deps = plat_sec.get("missing_dependencies") if isinstance(plat_sec, dict) else []
            self.assertEqual(
                missing_deps, ["scipy"],
                f"doctor failed for non-scipy reason: {data}",
            )
            # 确认其余检查项均无异常
            self.assertTrue(plat_sec.get("python_ok", False), f"python_ok False: {plat_sec}")
            self.assertEqual(data.get("py_compile", {}).get("errors"), [])
            self.assertEqual(data.get("config", {}).get("errors"), [])
            self.assertEqual(data.get("doc_links", {}).get("broken"), [])
            self.assertEqual(data.get("structure", {}).get("issues"), [])
            self.assertEqual(data.get("mirrors", {}).get("drifted"), [])
            self.assertEqual(data.get("fallback_specs", {}).get("drifted"), [])
            self.assertEqual(data.get("sanitization", {}).get("xlsx_hits"), [])
            self.assertEqual(data.get("sanitization", {}).get("doc_hits"), [])
            _record_skip("01.doctor_env_scipy", "scipy not installed (other doctor checks passed)")
        else:
            self.assertEqual(p.returncode, 0, f"doctor failed: {p.stdout[-1200:]}\n{p.stderr[-800:]}")
            self.assertTrue(data.get("ok"), f"doctor ok != True: {data}")

    # 2) 独立安装与脱离包根运行
    def test_02_isolated_install_and_run_outside_kit(self):
        fake_home = self.tmp / "fake_home"
        fake_home.mkdir()
        proj_dir = self.tmp / "clean_proj"
        proj_dir.mkdir()
        iso_env = {"HOME": str(fake_home), "USERPROFILE": str(fake_home)}

        self._run_ok(
            "02.install_project",
            [REPO / "install.py", "--target", "project", "--dest", proj_dir],
            cwd=REPO, env=iso_env,
        )
        self._run_ok(
            "02.install_claude",
            [REPO / "install.py", "--target", "claude"],
            cwd=REPO, env=iso_env,
        )
        self._run_ok(
            "02.install_workbuddy",
            [REPO / "install.py", "--target", "workbuddy"],
            cwd=REPO, env=iso_env,
        )

        # 查找已安装的 amazon-de-pipeline-flash 目录（兼容不同平台目录布局）
        installed_flash = []
        for root in (proj_dir, fake_home):
            for hit in root.rglob("run_stage1.py"):
                if "amazon-de-pipeline-flash" in hit.parts:
                    installed_flash.append(hit.parent)
        self.assertGreaterEqual(len(installed_flash), 3, f"Expected >=3 installed targets, got {installed_flash}")

        # 从脱离包根的安装目录执行 run_stage1.py（01_）和 --help
        in_dir = self.tmp / "stage1_iso_in"
        out_dir = self.tmp / "stage1_iso_out"
        in_dir.mkdir()
        out_dir.mkdir()
        shutil.copy2(_find_example("01_"), in_dir / "ex01.xlsx")

        outside_cwd = self.tmp / "outside_cwd"
        outside_cwd.mkdir()
        for idx, sdir in enumerate(installed_flash[:3]):
            self._run_ok(
                f"02.help_installed_{idx}",
                [sdir / "run_stage1.py", "--help"],
                cwd=outside_cwd, env=iso_env,
            )
            self._run_ok(
                f"02.help_gate_{idx}",
                [sdir / "gate.py", "--help"],
                cwd=outside_cwd, env=iso_env,
            )

        self._run_ok(
            "02.run_stage1_from_installed",
            [
                installed_flash[0] / "run_stage1.py",
                "--in-dir", in_dir, "--out-dir", out_dir,
                "--batch", "260101ISO", "--mode", "suggest", "--dry-run",
            ],
            cwd=outside_cwd, env=iso_env,
        )

    # 3) 阶段 1–3
    def test_03_stages_1_to_3(self):
        ex01 = _find_example("01_")
        ex04 = _find_example("04_")
        ex05 = _find_example("05_")
        ex06 = _find_example("06_")

        adapted_05 = self.tmp / "adapted_05.xlsx"
        adapted_06_de = self.tmp / "adapted_06_de.xlsx"
        adapted_06_jp = self.tmp / "adapted_06_jp.xlsx"
        self._run_ok("03.adapt_erp_05_us", [
            FLASH_SCRIPTS / "adapt_erp.py", "--input", ex05, "--output", adapted_05, "--site", "US",
        ])
        self._run_ok("03.adapt_erp_06_de", [
            FLASH_SCRIPTS / "adapt_erp.py", "--input", ex06, "--output", adapted_06_de, "--site", "DE",
        ])
        self._run_ok("03.adapt_erp_06_jp", [
            FLASH_SCRIPTS / "adapt_erp.py", "--input", ex06, "--output", adapted_06_jp, "--site", "JP",
        ])

        # run_stage1: DE (01_), US (04_), JP (adapted 06_)
        for tag, src, extra in (
            ("de01", ex01, []),
            ("us04", ex04, ["--site", "US"]),
            ("jp06", adapted_06_jp, ["--site", "JP", "--sku-mode", "keep"]),
        ):
            in_d = self.tmp / f"s1_in_{tag}"
            out_d = self.tmp / f"s1_out_{tag}"
            in_d.mkdir()
            out_d.mkdir()
            shutil.copy2(src, in_d / src.name)
            p = self._run_ok(
                f"03.run_stage1_{tag}",
                [
                    FLASH_SCRIPTS / "run_stage1.py",
                    *extra,
                    "--in-dir", in_d, "--out-dir", out_d,
                    "--batch", f"260101{tag.upper()}", "--mode", "suggest", "--dry-run",
                ],
            )
            if tag == "jp06":
                # JP 零小数币种默认 tail=0（不得沿用 DE 的 0.98）
                combined = p.stdout + "\n" + p.stderr
                self.assertNotIn(
                    "tail=0.98", combined,
                    f"JP run_stage1 wrongly used DE tail=0.98: {combined}",
                )
                ok_tail = ("tail=0" in combined) or ("0.98" not in combined)
                _record_check("03.jp_default_tail_0", ok_tail, combined[:240], "assert tail=0")
                self.assertTrue(ok_tail)

        # inspect_tables (含 --site US)
        insp_dir = self.tmp / "insp_us"
        insp_dir.mkdir()
        shutil.copy2(ex04, insp_dir / ex04.name)
        insp_json = self.tmp / "insp_us.json"
        self._run_ok("03.inspect_tables_us", [
            REPO / "skills" / "erp-folder-pipeline" / "scripts" / "inspect_tables.py",
            "--folder", insp_dir, "--site", "US", "--out", insp_json,
        ])
        self.assertTrue(insp_json.is_file())

        # merge_variation_links (--suggest)
        self._run_ok("03.merge_variation_links_suggest", [
            REPO / "skills" / "amazon-variation-link-merging" / "scripts" / "merge_variation_links.py",
            "--input", ex01, "--suggest",
        ])

        # color_variation_number (--dry-run)
        self._run_ok("03.color_variation_number_dryrun", [
            REPO / "skills" / "amazon-variation-color-numbering" / "scripts" / "color_variation_number.py",
            "--input", ex01, "--dry-run", "--site", "DE",
        ])

        # audit_table
        audit_json = self.tmp / "audit_de.json"
        self._run_ok("03.audit_table_de", [
            REPO / "skills" / "erp-product-table-patch-log" / "scripts" / "audit_table.py",
            ex01, "--site", "DE", "--json", audit_json,
        ])
        self.assertTrue(audit_json.is_file())

    # 4) 阶段 4：反查/合规/250字节/回填/词频/文案/HTML
    def test_04_stage_4(self):
        # 4a) merge_reverse.py（德语千分位 "1.299" 排序断言）
        rev_xlsx = self.tmp / "ReverseASIN-DE-B0TEST1234.xlsx"
        wb_r = openpyxl.Workbook()
        ws_r = wb_r.active
        ws_r.append(["流量词", "月搜索量", "流量占比"])
        ws_r.append(["kleinwort damen", "200", "2.0%"])
        ws_r.append(["winterjacke damen", "1.299", "1.0"])
        ws_r.append(["sommerkleid damen", "850", "1.5"])
        wb_r.save(rev_xlsx)
        rev_out = self.tmp / "rev_out"
        rev_out.mkdir()
        self._run_ok("04.merge_reverse_de_thousands", [
            REPO / "skills" / "amazon-de-250-words-backfill" / "scripts" / "merge_reverse.py",
            "--files", rev_xlsx, "--label", "测试德语", "--out-dir", rev_out, "--limit", "249",
        ])
        merged_csv = next(iter(sorted(rev_out.glob("*.csv"))), None)
        if merged_csv:
            with merged_csv.open("r", encoding="utf-8-sig") as fh:
                rows = list(csv.DictReader(fh))
            vol_map = {r.get("关键词", ""): r.get("月搜索量", "") for r in rows}
            v_winter = int(float(vol_map.get("winterjacke damen") or 0))
            _record_check(
                "04.merge_reverse_1_299_assert",
                v_winter == 1299,
                f"Expected winterjacke=1299, got {v_winter} ({vol_map})",
            )
            self.assertEqual(v_winter, 1299, f"DE '1.299' parsed wrongly: {vol_map}")
        else:
            merged_xl = next(iter(sorted(rev_out.glob("*.xlsx"))), None)
            self.assertIsNotNone(merged_xl, f"merge_reverse produced no output in {list(rev_out.iterdir())}")
            wb_m = openpyxl.load_workbook(merged_xl, read_only=True, data_only=True)
            try:
                ws_m = wb_m.active
                mrows = list(ws_m.iter_rows(values_only=True))
                hdr = [str(x or "").strip() for x in mrows[0]]
                idx_kw = hdr.index("关键词")
                idx_vol = hdr.index("月搜索量")
                vol_map = {str(r[idx_kw]): int(float(r[idx_vol] or 0)) for r in mrows[1:] if r and r[idx_kw]}
            finally:
                wb_m.close()
            self.assertEqual(vol_map.get("winterjacke damen"), 1299, f"DE '1.299' parsed wrongly: {vol_map}")

        # 4b) compliance_rules.py（EN/FR/IT/ES 合法词与 100% coton 放行）
        comp_code = (
            "import sys, json; "
            f"sys.path.insert(0, {str(REPO / 'skills' / 'amazon-de-250-words-backfill' / 'scripts')!r}); "
            "import compliance_rules as cr; "
            "cases = ["
            "('women only cotton shirt', 'en'), "
            "('2 pieces loungewear set', 'en'), "
            "('sac de voyage', 'fr'), "
            "('100% coton', 'fr'), "
            "('borsa donna', 'it'), "
            "('100% cotone', 'it'), "
            "('camiseta con bolsillo para niños', 'es'), "
            "('100% algodón', 'es'), "
            "]; "
            "hits = [(w, l, cr.check(w, language=l)) for w, l in cases]; "
            "bad = [h for h in hits if h[2] is not None]; "
            "print(json.dumps(bad, ensure_ascii=False)); "
            "sys.exit(1 if bad else 0)"
        )
        self._run_ok("04.compliance_rules_multilang", ["-c", comp_code])

        # 4c) pack_250_cells.py (DE 249B & JP 500B)
        de_pool = self.tmp / "de_pool.txt"
        de_pool.write_text(
            "\n".join([
                "grüne bluse mädchen", "weiße hose damen", "große schuhe büro",
                "schöne röcke frühling", "kühle kleider sommer", "dünne jacke übergang",
                "süße mütze säugling", "braune gürtel leder", "weiche tücher größe",
                "leichte pullover strick", "modische mäntel herbst", "bequeme jeans alltag",
                "elegante westen anzug", "klassische hemden kragen", "sportliche leggings yoga",
                "lässige shirts baumwolle", "schlichte tops träger", "feine schals kaschmir",
            ]) + "\n",
            encoding="utf-8",
        )
        de_250 = self.tmp / "de_250.xlsx"
        self._run_ok("04.pack_250_de", [
            FLASH_VENDOR / "pack_250_cells.py",
            "--site", "DE", "--xlsx", de_pool, "--out", de_250,
            "--dedup-root", "--strip-colors-sizes",
        ])

        jp_pool = self.tmp / "jp_pool.txt"
        jp_words = [
            "レディース ワンピース 長袖", "きれいめ ブラウス オフィス", "カジュアル パンツ ゆったり",
            "春夏 スカート フレア", "秋冬 ニット セーター", "カーディガン 羽織り 薄手",
            "チュニック 体型カバー 綿", "ジャケット フォーマル 通勤", "コート ロング丈 防寒",
            "ルームウェア パジャマ 部屋着", "スニーカー 軽量 通気性", "トートバッグ 大容量 A4",
            "ショルダーバッグ ミニ 斜めがけ", "ストール マフラー 防風", "キャップ 帽子 日焼け対策",
        ]
        jp_pool.write_text("\n".join(jp_words) + "\n", encoding="utf-8")
        jp_500 = self.tmp / "jp_500.xlsx"
        self._run_ok("04.pack_250_jp", [
            FLASH_VENDOR / "pack_250_cells.py",
            "--site", "JP", "--xlsx", jp_pool, "--out", jp_500,
            "--dedup-root", "--strip-colors-sizes",
        ])

        # 4d) check_250_bytes.py（JP 301B 放行）
        jp_chk_dir = self.tmp / "jp_chk"
        jp_chk_dir.mkdir()
        # 精确构造 301 字节 UTF-8 合法串
        base_str = "レディース ワンピース 長袖 " * 8
        while len(base_str.encode("utf-8")) < 301:
            base_str += "a"
        cell_301_str = base_str
        while len(cell_301_str.encode("utf-8")) > 301:
            cell_301_str = cell_301_str[:-1]
        self.assertEqual(len(cell_301_str.encode("utf-8")), 301)
        wb_jp301 = openpyxl.Workbook()
        ws_jp301 = wb_jp301.active
        ws_jp301.title = "250词"
        ws_jp301.append([cell_301_str])
        wb_jp301.save(jp_chk_dir / "テスト_250词.xlsx")
        self._run_ok("04.check_250_bytes_jp_301b", [
            REPO / "skills" / "amazon-de-250-words-backfill" / "scripts" / "check_250_bytes.py",
            jp_chk_dir, "--site", "JP",
        ])

        # 4e) fill_keywords.py（JP 含汉字回填不丢行）
        fk_base = self.tmp / "fk_jp"
        fk_clean = fk_base / "250词_合规版_字节版"
        fk_clean.mkdir(parents=True)
        (fk_clean / "テスト_gjc.txt").write_text("キッズ パーカー\n子供服\n", encoding="utf-8")
        wb_fk_pool = openpyxl.Workbook()
        ws_fk_pool = wb_fk_pool.active
        ws_fk_pool.title = "250词"
        ws_fk_pool.append(["キッズ パーカー 子供服 長袖 綿"])
        wb_fk_pool.save(fk_clean / "テスト_250词.xlsx")
        map_csv = fk_base / "map.csv"
        map_csv.write_text("SKU,品类,词源\nJPTEST001,テスト,c\n", encoding="utf-8")
        prod_jp = fk_base / "product_JPTEST001.xlsx"
        _write_product_table(prod_jp, ["SKU", "父SKU", "产品名称", "关键词", "250词"], [
            ["JPTEST001", "", "テスト商品", "", ""],
            ["JPTEST001-S", "JPTEST001", "テスト商品 S", "", ""],
        ])
        self._run_ok("04.fill_keywords_jp", [
            REPO / "skills" / "amazon-de-250-words-backfill" / "scripts" / "fill_keywords.py",
            "--base", fk_base, "--clean-dir", fk_clean, "--map-csv", map_csv, "--site", "JP",
        ])
        wb_fk_out = openpyxl.load_workbook(prod_jp, data_only=True)
        try:
            ws_fk = wb_fk_out.active
            hdr_fk = [ws_fk.cell(1, c).value for c in range(1, ws_fk.max_column + 1)]
            idx_250 = hdr_fk.index("250词") + 1
            got_250 = str(ws_fk.cell(2, idx_250).value or "")
        finally:
            wb_fk_out.close()
        self.assertIn("子供服", got_250, f"JP kanji dropped by fill_keywords: {got_250!r}")

        # 4f) analyze_keywords.py（JSON list + JP/FR）
        corpus_list = self.tmp / "corpus_list.json"
        corpus_list.write_text(json.dumps([
            {
                "asin": "B000000001",
                "title": "Robe été légère femmes",
                "bullets": ["レディース ワンピース きれいめ"],
            },
            {
                "asin": "B000000002",
                "title": "Robe été coton femmes",
                "bullets": ["レディース ワンピース 長袖"],
            },
        ], ensure_ascii=False), encoding="utf-8")
        kw_csv = self.tmp / "kw_out.csv"
        self._run_ok("04.analyze_keywords_list_jp_fr", [
            REPO / "skills" / "amazon-de-competitor-keywords" / "scripts" / "analyze_keywords.py",
            "--corpus", corpus_list, "--out", kw_csv, "--min-docs", "1", "--keep-umlauts",
        ])
        kw_text = kw_csv.read_text(encoding="utf-8-sig")
        self.assertIn("ワンピース", kw_text, f"JP token missing from analyze_keywords output: {kw_text[:400]}")
        self.assertIn("été", kw_text, f"FR token missing from analyze_keywords output: {kw_text[:400]}")

        # 4g) solve_title_hl + solve_bullets + validate (examples/03_) + build_html
        ex03 = _find_example("03_")
        copy_out = self.tmp / "copy_out.json"
        bullets_out = self.tmp / "bullets_out.json"
        self._run_ok("04.solve_title_hl", [
            FLASH_SCRIPTS / "solve_title_hl.py",
            ex03 / "copy_params_example.json", copy_out, "--parent",
        ])
        self._run_ok("04.solve_bullets", [
            FLASH_SCRIPTS / "solve_bullets.py",
            ex03 / "bullets_params_example.json", bullets_out,
        ])
        self._run_ok("04.validate_copy", [
            FLASH_SCRIPTS / "validate.py",
            ex03 / "copy_result_example.json", ex03 / "bullets_result_example.json",
            "--parent", "--score",
        ])
        html_out = self.tmp / "html_out"
        html_out.mkdir()
        self._run_ok("04.build_html", [
            REPO / "skills" / "amazon-de-listing-copy-v2" / "scripts" / "build_html.py",
            ex03 / "copy_result_example.json", ex03 / "bullets_result_example.json", html_out,
        ])
        self.assertTrue(any(html_out.glob("*.html")), "build_html produced no .html file")

    # 5) 阶段 5–7：合成 DE .xlsm、填表器（含多尺码列与空子行标题回退）、断言、门禁
    def test_05_stages_5_to_7(self):
        tpl_dir = self.tmp / "tpls"
        data_dir = self.tmp / "data"
        out_dir = self.tmp / "filled"
        for d in (tpl_dir, data_dir, out_dir):
            d.mkdir()

        # 构造标准 DE 模板列（同时含 bottoms_size#1.size 与 shirt_size#1.size 验证 E2 多尺码列）
        headers = [
            "SKU", "Produkttyp", "Aktion", "Eltern/Kind", "Eltern-SKU", "Variationsdesign",
            "Artikelname", "Titel-Differenzierung", "Marke", "Hersteller",
            "Produkt-ID-Typ", "Empfohlene Stöbern-Kategorie", "Empfohlene Stöbern-Kategorie 2",
            "Modellname", "Modellnummer",
            "Produktbeschreibung",
            "Aufzählungspunkt 1", "Aufzählungspunkt 2", "Aufzählungspunkt 3",
            "Aufzählungspunkt 4", "Aufzählungspunkt 5",
            "Allgemeine Suchbegriffe", "Lifestyle", "Stil",
            "Abteilung", "Zielgeschlecht", "Altersbereichsbeschreibung", "Compliance-Altersgruppe",
            "Stofftyp", "Artikeltypname", "Spezielle Größe", "Passform", "Pflegehinweise",
            "Muster", "Elastizität", "Verschlusstyp", "Außenmaterial", "Besonderheit",
            "Wasserbeständigkeitsgrad", "Hosenform", "Vorderseitenstil", "Beinstil", "Webart",
            "Taschenbeschreibung", "Hat Taschen", "Anzahl Taschen", "Bundhöhe",
            "Anzahl Artikel", "Paketmenge", "Geschenknachricht", "Geschenkverpackung",
            "Zustand", "Ursprungsland", "Altersbeschränkung",
            "DSA Verantwortliche Person E-Mail", "GPSR Sicherheitsbescheinigung",
            "E-Mail-Adresse oder elektronische Adresse des Herstellers", "Menge", "Bearbeitungszeit", "Versandgruppe",
            "Erfüllungskanal", "Preis", "Listenpreis", "Teilenummer",
            "Artikelgewicht", "Artikelgewichtseinheit",
            "Gewicht", "Gewichtseinheit", "Länge", "Längeneinheit", "Breite", "Breiteneinheit",
            "Höhe", "Höheneinheit",
            "Farbfamilie", "Farbe",
            "Unterteil-Größensystem", "Unterteil-Größenklasse", "Unterteil-Größe",
            "Unterteil-Größe bis", "Unterteil-Körpertyp", "Unterteil-Größentyp",
            "Oberteil-Größensystem", "Oberteil-Größenklasse", "Oberteil-Größe",
            "Oberteil-Körpertyp", "Oberteil-Größentyp",
            "Hauptbild-URL",
            "Weiteres Bild 1", "Weiteres Bild 2", "Weiteres Bild 3", "Weiteres Bild 4",
            "Weiteres Bild 5", "Weiteres Bild 6", "Weiteres Bild 7", "Weiteres Bild 8",
            "Material", "Gefahrgut",
        ]
        apis = [
            "contribution_sku#1.value", "product_type#1.value", "::record_action",
            "parentage_level#1.value", "child_parent_sku_relationship#1.parent_sku",
            "variation_theme#1.name", "item_name#1.value", "title_differentiation#1.value",
            "brand#1.value", "manufacturer#1.value", "amzn1.volt.ca.product_id_type",
            "recommended_browse_nodes#1.value", "recommended_browse_nodes#2.value",
            "model_name#1.value", "model_number#1.value",
            "product_description#1.value",
            "bullet_point#1.value", "bullet_point#2.value", "bullet_point#3.value",
            "bullet_point#4.value", "bullet_point#5.value",
            "generic_keyword#1.value", "lifestyle#1.value", "style#1.value",
            "department#1.value", "target_gender#1.value", "age_range_description#1.value",
            "compliance_media_content_type#1.value",
            "fabric_type#1.value", "item_type_name#1.value", "special_size_type#1.value",
            "fit_type#1.value", "care_instructions#1.value", "pattern#1.value",
            "apparel_fabric_stretch#1.value", "closure#1.type#1.value", "outer#1.material#1.value",
            "special_feature#1.value", "water_resistance_level#1.value", "pants_form_type#1.value",
            "front_style#1.value", "leg#1.style", "weave_type#1.value",
            "pocket_description#1.value", "has_pockets#1.value", "number_of_pockets#1.value",
            "rise#1.style#1.value", "number_of_items#1.value", "item_package_quantity#1.value",
            "gift_options#1.can_be_messaged", "gift_options#1.can_be_wrapped",
            "condition_type#1.value", "country_of_origin#1.value",
            "is_this_product_subject_to_buyer_age_restrictions#1.value",
            "dsa_responsible_party_address#1.value", "gpsr_safety_attestation#1.value",
            "gpsr_manufacturer_email_address#1.value",
            "fulfillment_availability#1.quantity", "fulfillment_availability#1.lead_time_to_ship_max_days",
            "merchant_shipping_group#1.value",
            "fulfillment_availability#1.fulfillment_channel_code",
            "purchasable_offer#1.our_price", "list_price#1.value", "part_number#1.value",
            "item_weight#1.value", "item_weight#1.unit",
            "item_package_weight#1.value", "item_package_weight#1.unit",
            "item_package_dimensions#1.length.value", "item_package_dimensions#1.length.unit",
            "item_package_dimensions#1.width.value", "item_package_dimensions#1.width.unit",
            "item_package_dimensions#1.height.value", "item_package_dimensions#1.height.unit",
            "color#1.standardized_values", "color#1.value",
            "bottoms_size#1.size_system", "bottoms_size#1.size_class", "bottoms_size#1.size",
            "bottoms_size#1.size_to", "bottoms_size#1.body_type", "bottoms_size#1.height_type",
            "shirt_size#1.size_system", "shirt_size#1.size_class", "shirt_size#1.size",
            "shirt_size#1.body_type", "shirt_size#1.height_type",
            "main_product_image_locator#1.media_location",
            "other_product_image_locator_1#1.media_location",
            "other_product_image_locator_2#1.media_location",
            "other_product_image_locator_3#1.media_location",
            "other_product_image_locator_4#1.media_location",
            "other_product_image_locator_5#1.media_location",
            "other_product_image_locator_6#1.media_location",
            "other_product_image_locator_7#1.media_location",
            "other_product_image_locator_8#1.media_location",
            "material#1", "supplier_declared_dg_hz_regulation#1.value",
        ]
        node_shirt = "Fashion > Herren > Bekleidung > Tops > T-Shirts (1981301031)"
        node_pants = "Fashion > Jungen > Bekleidung > Hosen (1981201031)"
        node_pants_act = "Fashion > Jungen > Bekleidung > Activewear > Hosen (1981156031)"
        node_home = "Küche, Haushalt & Wohnen > Aufbewahrung (123456031)"
        valid_rows = [
            ("Produkt-ID-Typ", ["GTIN-Freistellung"]),
            ("Variationsdesign", ["GRÖSSE/FARBE", "FARBE"]),
            ("Zustand", ["Neu"]),
            ("Gefahrgut", ["Nicht zutreffend"]),
            ("Erfüllungskanal", ["Versand durch Händler (Standard)", "DEFAULT"]),
            ("Altersbereichsbeschreibung", ["Kind", "Kleinkind", "Baby", "Erwachsener"]),
            ("Bundhöhe", ["Mittlere Taille", "Hohe Taille"]),
        ]
        nodes_all = [node_shirt, node_pants, node_pants_act, node_home]

        pants_tpl = tpl_dir / "PANTS.xlsm"
        shirt_tpl = tpl_dir / "SHIRT.xlsm"
        storage_tpl = tpl_dir / "STORAGE_BAG.xlsm"
        _make_de_xlsm_template(pants_tpl, headers, apis, valid_rows, nodes_all)
        _make_de_xlsm_template(shirt_tpl, headers, apis, valid_rows, nodes_all)
        _make_de_xlsm_template(storage_tpl, headers, apis, valid_rows, nodes_all)

        # probe_tpl
        self._run_ok("05.probe_tpl_de", [
            FLASH_SCRIPTS / "probe_tpl.py", "--tpl", pants_tpl, "--product-type", "PANTS", "--site", "DE",
        ])

        # 5a) fill_template.py (PANTS)
        p_hdr = [
            "SKU", "父SKU", "自定义SKU", "自定义父SKU", "分类", "产品名称",
            "德语标题", "德语亮点", "五点描述(完整)", "五点1", "五点2", "五点3", "五点4", "五点5",
            "关键词", "250词", "亚马逊德国站颜色", "尺寸", "纤维成分(EU Fabric)", "材质大类(EU Material)",
            "重量(g)", "长", "宽", "高", "最终展示售价", "代理链接 1", "代理链接 2",
        ]
        pants_data = data_dir / "product_pants_03_列.xlsx"
        _write_product_table(pants_data, p_hdr, [
            [
                "PNT001", "", "DPNT260101", "", "A", "男童纯色运动长裤",
                "Jungen Jogginghose Baumwolle Bequem Alltag", "Weicher Bund Alltag",
                "Bequeme Kinderhose für Alltag und Sport.",
                "Weicher Stoff", "Elastischer Bund", "Gerade Passform", "Einfach kombinierbar", "Einzelne Hose",
                "jungen jogginghose", "jungen jogginghose baumwolle bequem", "Schwarz,Grau", "128,140",
                "100% Cotton", "Cotton", 260, 28, 22, 3, 19.98,
                "https://example.com/p1.jpg", "https://example.com/p2.jpg",
            ],
            [
                "PNT001-BS", "PNT001", "DPNT260101-1", "DPNT260101", "A", "男童纯色运动长裤 黑 128",
                "Jungen Jogginghose Baumwolle Bequem Alltag", "Weicher Bund Alltag",
                "Bequeme Kinderhose für Alltag und Sport.",
                "Weicher Stoff", "Elastischer Bund", "Gerade Passform", "Einfach kombinierbar", "Einzelne Hose",
                "jungen jogginghose", "jungen jogginghose baumwolle bequem", "Schwarz", "128",
                "100% Cotton", "Cotton", 260, 28, 22, 3, 19.98,
                "https://example.com/p1.jpg", "https://example.com/p2.jpg",
            ],
            [
                "PNT001-GM", "PNT001", "DPNT260101-2", "DPNT260101", "A", "男童纯色运动长裤 灰 140",
                "Jungen Jogginghose Baumwolle Bequem Alltag", "Weicher Bund Alltag",
                "Bequeme Kinderhose für Alltag und Sport.",
                "Weicher Stoff", "Elastischer Bund", "Gerade Passform", "Einfach kombinierbar", "Einzelne Hose",
                "jungen jogginghose", "jungen jogginghose baumwolle bequem", "Grau", "140",
                "100% Cotton", "Cotton", 260, 28, 22, 3, 19.98,
                "https://example.com/p3.jpg", "https://example.com/p4.jpg",
            ],
        ])
        mainpos = self.tmp / "mainpos.json"
        mainpos.write_text(json.dumps({
            "PNT001": {"main": 1, "main_url": "https://example.com/p1.jpg"},
        }), encoding="utf-8")
        pants_out = out_dir / "上架模板_PANTS_1父体.xlsm"
        self._run_ok("05.fill_template_pants", [
            FLASH_SCRIPTS / "fill_template.py",
            "--tpl", pants_tpl, "--data", pants_data, "--mainpos", mainpos,
            "--out", pants_out, "--product-type", "PANTS", "--site", "DE",
        ])

        # 5b) fill_template_adult.py (SHIRT_MEN 多尺码列: bottoms_size 空 / shirt_size 有值)
        shirt_data = data_dir / "product_shirt_03_列.xlsx"
        _write_product_table(shirt_data, p_hdr, [
            [
                "SHM001", "", "DSHM260101", "", "A", "男装纯棉短袖T恤",
                "Herren T-Shirt Baumwolle Rundhals Basic", "Atmungsaktiver Stoff",
                "Schlichtes Herren Shirt für jeden Tag.",
                "Weicher Jersey", "Rundhalsausschnitt", "Regular Fit", "Vielseitig tragbar", "Einzelnes Shirt",
                "herren tshirt", "herren tshirt baumwolle rundhals", "Schwarz", "S,M",
                "100% Cotton", "Cotton", 220, 26, 20, 2, 19.98,
                "https://example.com/s1.jpg", "https://example.com/s2.jpg",
            ],
            [
                "SHM001-S", "SHM001", "DSHM260101-1", "DSHM260101", "A", "男装纯棉短袖T恤 S",
                "Herren T-Shirt Baumwolle Rundhals Basic", "Atmungsaktiver Stoff",
                "Schlichtes Herren Shirt für jeden Tag.",
                "Weicher Jersey", "Rundhalsausschnitt", "Regular Fit", "Vielseitig tragbar", "Einzelnes Shirt",
                "herren tshirt", "herren tshirt baumwolle rundhals", "Schwarz", "S",
                "100% Cotton", "Cotton", 220, 26, 20, 2, 19.98,
                "https://example.com/s1.jpg", "https://example.com/s2.jpg",
            ],
            [
                "SHM001-M", "SHM001", "DSHM260101-2", "DSHM260101", "A", "男装纯棉短袖T恤 M",
                "Herren T-Shirt Baumwolle Rundhals Basic", "Atmungsaktiver Stoff",
                "Schlichtes Herren Shirt für jeden Tag.",
                "Weicher Jersey", "Rundhalsausschnitt", "Regular Fit", "Vielseitig tragbar", "Einzelnes Shirt",
                "herren tshirt", "herren tshirt baumwolle rundhals", "Schwarz", "M",
                "100% Cotton", "Cotton", 220, 26, 20, 2, 19.98,
                "https://example.com/s1.jpg", "https://example.com/s2.jpg",
            ],
        ])
        adult_prof = json.loads(
            (FLASH_ROOT / "config" / "mappings" / "ADULT_APPAREL_EXAMPLE.json").read_text(encoding="utf-8-sig")
        )
        adult_prof["types"]["SHIRT_MEN"]["sources"] = ["product_shirt_03_列.xlsx"]
        adult_prof["types"]["SHIRT_MEN"]["nodes"] = node_shirt
        adult_prof_path = self.tmp / "adult_prof.json"
        adult_prof_path.write_text(json.dumps(adult_prof, ensure_ascii=False, indent=2), encoding="utf-8")
        rowpos = self.tmp / "rowpos.json"
        rowpos.write_text(json.dumps({
            "SHM001-S": {"main_url": "https://example.com/s1.jpg"},
            "SHM001-M": {"main_url": "https://example.com/s1.jpg"},
        }), encoding="utf-8")
        self._run_ok("05.fill_template_adult_shirt_multisize", [
            FLASH_SCRIPTS / "fill_template_adult.py",
            "--profile", adult_prof_path, "--data-dir", data_dir, "--tpl-dir", tpl_dir,
            "--out-dir", out_dir, "--rowpos", rowpos, "--type", "SHIRT_MEN", "--site", "DE",
        ])

        # 5c) fill_template_generic.py（空子行标题回退取父行标题）
        gen_data = data_dir / "product_home_03_列.xlsx"
        _write_product_table(gen_data, p_hdr, [
            [
                "HOM001", "", "DHOM260101", "", "A", "收纳袋",
                "Aufbewahrungsbeutel Faltbar Platzsparend", "Robustes Material",
                "Praktische Aufbewahrung für Zuhause.",
                "Großes Volumen", "Faltbares Design", "Einfache Nutzung", "Für Schrank", "Einzelner Beutel",
                "aufbewahrungsbeutel", "aufbewahrungsbeutel faltbar", "Grau,Beige", "",
                "100% Polyester", "Polyester", 320, 40, 30, 2, 18.98,
                "https://example.com/h1.jpg", "https://example.com/h2.jpg",
            ],
            [
                "HOM001-G", "HOM001", "DHOM260101-1", "DHOM260101", "A", "收纳袋 灰",
                "", "", "", "", "", "", "", "",
                "aufbewahrungsbeutel", "aufbewahrungsbeutel faltbar", "Grau", "",
                "100% Polyester", "Polyester", 320, 40, 30, 2, 18.98,
                "https://example.com/h1.jpg", "https://example.com/h2.jpg",
            ],
            [
                "HOM001-B", "HOM001", "DHOM260101-2", "DHOM260101", "A", "收纳袋 米",
                "", "", "", "", "", "", "", "",
                "aufbewahrungsbeutel", "aufbewahrungsbeutel faltbar", "Beige", "",
                "100% Polyester", "Polyester", 320, 40, 30, 2, 18.98,
                "https://example.com/h3.jpg", "https://example.com/h4.jpg",
            ],
        ])
        gen_prof = json.loads(
            (FLASH_ROOT / "config" / "mappings" / "GENERIC_NON_APPAREL_EXAMPLE.json").read_text(encoding="utf-8-sig")
        )
        gen_prof["types"]["HOME_ORGANIZER"]["sources"] = ["product_home_03_列.xlsx"]
        gen_prof["types"]["HOME_ORGANIZER"]["nodes"] = node_home
        gen_prof_path = self.tmp / "gen_prof.json"
        gen_prof_path.write_text(json.dumps(gen_prof, ensure_ascii=False, indent=2), encoding="utf-8")
        gen_out_dir = self.tmp / "filled_generic"
        gen_out_dir.mkdir()
        self._run_ok("05.fill_template_generic_child_title_fallback", [
            FLASH_SCRIPTS / "fill_template_generic.py",
            "--profile", gen_prof_path, "--data-dir", data_dir, "--tpl-dir", tpl_dir,
            "--out-dir", gen_out_dir, "--type", "HOME_ORGANIZER", "--site", "DE",
        ])

        # 5d) assert_filled / assert_parents_match / precheck_flatfile / gen_sku_map / check_locks / gate
        self._run_ok("05.assert_filled_pants", [
            FLASH_LIB / "assert_filled.py", pants_out, "--site", "DE",
        ])
        self._run_ok("05.assert_parents_match_pants", [
            FLASH_SCRIPTS / "assert_parents_match.py", "--tpl", pants_out, "--src", pants_data, "--site", "DE",
        ])
        pc_rep = self.tmp / "precheck_rep.xlsx"
        self._run_ok("05.precheck_flatfile_pants", [
            FLASH_VENDOR / "precheck_flatfile.py",
            "--tpl", pants_out, "--report", pc_rep, "--site", "DE", "--fail-on-blocker",
        ])
        sku_map_out = self.tmp / "ImportSkuMap.xlsx"
        self._run_ok("05.gen_sku_map", [
            FLASH_SCRIPTS / "gen_sku_map.py",
            "--site", "DE", "--waitdir", data_dir, "--tpl", pants_out, "--out", sku_map_out, "--batch", "260101DE",
        ])
        self._run_ok("05.check_locks", [
            FLASH_SCRIPTS / "check_locks.py", "--dir", out_dir,
        ])
        gate_out = self.tmp / "gate_out"
        gate_out.mkdir()
        self._run_ok("05.gate_standard_native_encoding", [
            FLASH_SCRIPTS / "gate.py",
            "--tpl-dir", out_dir, "--src-dir", data_dir, "--out-dir", gate_out,
            "--tier", "standard", "--site", "DE", "--batch", "260101GATE",
        ])

    # 6) A+ 与图像（无 ICC RGB JPG、JP 文案、一次性本地 http.server）
    def test_06_aplus_and_images(self):
        aplus_scripts = REPO / "skills" / "amazon-aplus-studio" / "scripts"
        # read_product_table
        prod_ap = self.tmp / "product_aplus.xlsx"
        _write_product_table(
            prod_ap,
            [
                "SKU", "父SKU", "自定义父SKU", "亚马逊德国站颜色", "尺寸", "重量(g)",
                "代理链接 1", "代理链接 2", "尺码表", "德语标题", "德语亮点",
                "五点描述(完整)", "五点1", "五点2", "五点3", "五点4", "五点5",
                "材质大类(EU Material)", "纤维成分(EU Fabric)",
            ],
            [
                [
                    "AP001", "", "DAP260101", "Schwarz,Grau", "128,140", 260,
                    "https://example.com/a1.jpg", "https://example.com/a2.jpg",
                    "Recommended Age: 7-8 Years Size: 128 Size.: 128 Waist: 54cm Hip: 78cm Pants Length: 76cm Leg opening: 14cm",
                    "Jungen Cargohose Bequem Alltag", "Weicher Bund",
                    "Bequeme Hose.", "Weicher Stoff", "Elastischer Bund", "Taschen", "Gerade Form", "Lieferumfang",
                    "Cotton", "100% Cotton",
                ],
                [
                    "AP001-BS", "AP001", "DAP260101", "Schwarz", "128", 260,
                    "https://example.com/a1.jpg", "https://example.com/a2.jpg", "", "", "",
                    "", "", "", "", "", "", "Cotton", "100% Cotton",
                ],
                [
                    "AP001-GS", "AP001", "DAP260101", "Grau", "128", 260,
                    "https://example.com/a3.jpg", "https://example.com/a4.jpg", "", "", "",
                    "", "", "", "", "", "", "Cotton", "100% Cotton",
                ],
            ],
        )
        facts_json = self.tmp / "facts.json"
        self._run_ok("06.read_product_table", [
            aplus_scripts / "read_product_table.py", prod_ap, "--parent", "AP001", "--out", facts_json,
        ])
        # make_plan（不传 --out，验证无 PYTHONUTF8 下 stdout 打印 ö/ß 不崩）
        plan_stdout = self._run_ok("06.make_plan_stdout", [
            aplus_scripts / "make_plan.py", facts_json,
        ])
        self.assertTrue(plan_stdout.stdout.strip())

        # fit_modules（无 ICC 普通 RGB JPG）
        rgb_jpg = _make_rgb_jpg_no_icc(self.tmp / "plain_rgb.jpg")
        fit_out = self.tmp / "fit_out"
        self._run_ok("06.fit_modules_rgb_no_icc", [
            aplus_scripts / "fit_modules.py", rgb_jpg, "-o", fit_out, "--module", "header",
        ])
        fit_files = list(fit_out.glob("*.jpg"))
        self.assertTrue(fit_files and fit_files[0].stat().st_size > 0, f"fit_modules produced no JPG: {fit_files}")

        # 合成底图并跑 lint_copy + aplus_studio（含 JP 文案不被误杀）
        plates = self.tmp / "plates"
        plates.mkdir()
        _make_rgb_jpg_no_icc(plates / "hero_bg.jpg", size=(1200, 740), color=(70, 95, 115))
        _make_rgb_jpg_no_icc(plates / "tile_1.jpg", size=(600, 600), color=(110, 120, 130))
        _make_rgb_jpg_no_icc(plates / "banner_bg.jpg", size=(1200, 380), color=(85, 80, 90))
        _make_rgba_png(plates / "hero_cut.png", size=(360, 520))

        campaign_jp = self.tmp / "campaign_jp.json"
        aplus_out = self.tmp / "aplus_out"
        campaign_jp.write_text(json.dumps({
            "lang": "ja",
            "site": "JP",
            "out": str(aplus_out),
            "plates": str(plates),
            "accent": [240, 160, 60],
            "modules": [
                {
                    "type": "hero", "bg": "hero_bg.jpg",
                    "eyebrow": "普段使いに", "title": "やさしい着心地",
                    "subtitle": "ゆったりシルエット", "body": ["毎日着やすい", "やわらか素材"],
                    "meta": "綿混",
                },
                {
                    "type": "trio", "bg": "hero_bg.jpg",
                    "title": "ポイント", "title_tail": "3選",
                    "cols": [
                        {"img": "tile_1.jpg", "head": "素材感", "body": ["なめらかな手触り"]},
                        {"img": "tile_1.jpg", "head": "動きやすさ", "body": ["楽なフィット"]},
                        {"img": "tile_1.jpg", "head": "着回し", "body": ["シンプル設計"]},
                    ],
                },
                {
                    "type": "banner", "bg": "banner_bg.jpg",
                    "line1": "季節を問わず", "line2": "快適な一枚",
                    "body": ["デイリーコーデに"],
                },
                {
                    "type": "table", "title": "サイズ表", "subtitle": "目安サイズ",
                    "cols": [["サイズ"], ["ウエスト"], ["総丈"]],
                    "rows": [["128", "54 cm", "76 cm"], ["140", "58 cm", "82 cm"]],
                    "widths": [160, 180, 180], "footnote": "平置き採寸",
                    "image": "hero_cut.png", "image_h": 420, "image_cx": 190, "image_feet": 520, "bg": "warm",
                },
            ],
        }, ensure_ascii=False, indent=2), encoding="utf-8")

        self._run_ok("06.lint_copy_jp", [
            aplus_scripts / "lint_copy.py", campaign_jp, "--site", "JP",
        ])
        self._run_ok("06.aplus_studio_jp", [
            aplus_scripts / "aplus_studio.py", campaign_jp, "--out", aplus_out,
        ])
        rendered = sorted(p for p in aplus_out.glob("*.jpg") if not p.name.startswith("_"))
        self.assertGreaterEqual(len(rendered), 4, f"aplus_studio rendered too few JPGs: {rendered}")
        for img_path in rendered:
            self.assertGreater(img_path.stat().st_size, 0)
            with Image.open(img_path) as im:
                self.assertEqual(im.size[0], 970, f"Unexpected width for {img_path.name}: {im.size}")

        # batch_image_review（一次性本地 http.server，随机端口，finally 关闭）
        img_srv_dir = self.tmp / "img_srv"
        img_srv_dir.mkdir()
        _make_white_bg_jpg(img_srv_dir / "main.jpg")
        httpd, port = _start_local_http(img_srv_dir)
        try:
            url = f"http://127.0.0.1:{port}/main.jpg"
            rev_table = self.tmp / "product_img_review.xlsx"
            _write_product_table(
                rev_table,
                ["SKU", "父SKU", "产品名称", "亚马逊德国站颜色", "代理链接 1"],
                [
                    ["IMG001", "", "测试款", "Schwarz", url],
                    ["IMG001-S", "IMG001", "测试款 S", "Schwarz", url],
                ],
            )
            rev_out = self.tmp / "img_review_out"
            self._run_ok("06.batch_image_review_local_http", [
                FLASH_SCRIPTS / "batch_image_review.py",
                "--file", rev_table, "--out", rev_out, "--workers", "1", "--min-bytes", "100",
            ])
        finally:
            httpd.shutdown()
            httpd.server_close()

    # 7) probe_main_image（有 scipy 必测，缺则优雅 SKIP）
    def test_07_probe_main_image(self):
        if not HAS_SCIPY:
            _record_skip("07.probe_main_image", "scipy not installed")
            self.skipTest("scipy not installed")
        img_srv_dir = self.tmp / "probe_srv"
        img_srv_dir.mkdir()
        _make_white_bg_jpg(img_srv_dir / "main.jpg")
        httpd, port = _start_local_http(img_srv_dir)
        try:
            url = f"http://127.0.0.1:{port}/main.jpg"
            probe_dir = self.tmp / "probe_in"
            probe_work = self.tmp / "probe_work"
            probe_dir.mkdir()
            probe_work.mkdir()
            _write_product_table(
                probe_dir / "product_probe.xlsx",
                ["SKU", "父SKU", "产品名称", "亚马逊德国站颜色", "代理链接 1"],
                [
                    ["PRB001", "", "探测款", "Schwarz", url],
                    ["PRB001-S", "PRB001", "探测款 S", "Schwarz", url],
                ],
            )
            self._run_ok("07.probe_main_image_local_http", [
                FLASH_SCRIPTS / "probe_main_image.py",
                "--dir", probe_dir, "--work", probe_work, "--mode", "general",
            ])
        finally:
            httpd.shutdown()
            httpd.server_close()

    # 8) 卸载与备份（--uninstall 保留含哨兵品牌的备份 → --uninstall --purge 彻底清除）
    def test_08_uninstall_and_purge(self):
        fake_home = self.tmp / "un_home"
        fake_home.mkdir()
        dest = self.tmp / "un_dest"
        kit_dir = dest / "amazon-listing-kit"
        cfg_file = kit_dir / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"
        cfg_file.parent.mkdir(parents=True, exist_ok=True)
        sentinel = "SENTINEL_CLOUD_E2E_BRAND"
        cfg_file.write_text(
            json.dumps({"站点": "DE", "品牌与主体": {"品牌": sentinel}}, ensure_ascii=False),
            encoding="utf-8",
        )
        iso_env = {"HOME": str(fake_home), "USERPROFILE": str(fake_home)}

        # --uninstall 默认保留备份
        self._run_ok("08.uninstall_keep_backup", [
            REPO / "install.py", "--uninstall", "--dest", dest,
        ], env=iso_env)
        baks = list((fake_home / ".amazon-listing-kit").rglob("*口径.yaml.bak")) if (fake_home / ".amazon-listing-kit").exists() else []
        preserved = (cfg_file.is_file() and sentinel in cfg_file.read_text(encoding="utf-8")) or any(
            sentinel in b.read_text(encoding="utf-8", errors="replace") for b in baks
        )
        self.assertTrue(preserved, f"Sentinel backup lost on --uninstall! baks={baks}")

        # 再建并执行 --uninstall --purge 彻底清除
        cfg_file.parent.mkdir(parents=True, exist_ok=True)
        cfg_file.write_text(
            json.dumps({"站点": "DE", "品牌与主体": {"品牌": sentinel}}, ensure_ascii=False),
            encoding="utf-8",
        )
        self._run_ok("08.uninstall_purge", [
            REPO / "install.py", "--uninstall", "--purge", "--dest", dest,
        ], env=iso_env)
        self.assertFalse(kit_dir.exists(), f"--purge left kit dir behind: {kit_dir}")
        self.assertFalse(cfg_file.exists(), f"--purge left config behind: {cfg_file}")


def _write_reports(report_dir: Path, recorder: StepRecorder, result: unittest.TestResult):
    report_dir.mkdir(parents=True, exist_ok=True)
    counts = recorder.summary_counts()
    meta = {
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "preferred_encoding": locale.getpreferredencoding(False),
        "stdout_encoding": getattr(sys.stdout, "encoding", None),
        "utf8_mode": getattr(sys.flags, "utf8_mode", None),
        "has_scipy": HAS_SCIPY,
        "tests_run": result.testsRun,
        "failures": len(result.failures),
        "errors": len(result.errors),
        "skipped": len(result.skipped),
        "step_counts": counts,
    }
    payload = {"meta": meta, "steps": recorder.steps}
    (report_dir / "cloud_e2e_report.json").write_text(
        json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    lines = [
        "# 云端端到端实测报告",
        "",
        f"- 平台：`{meta['platform']}`",
        f"- Python：`{meta['python']}`（`preferred={meta['preferred_encoding']}` / `stdout={meta['stdout_encoding']}` / `utf8_mode={meta['utf8_mode']}`）",
        f"- scipy：`{'已安装' if HAS_SCIPY else '未安装'}`",
        f"- 用例统计：run={meta['tests_run']} / fail={meta['failures']} / err={meta['errors']} / skip={meta['skipped']}",
        f"- 步骤统计：PASS={counts.get('PASS', 0)} / FAIL={counts.get('FAIL', 0)} / SKIP={counts.get('SKIP', 0)}",
        "",
        "| 步骤 | 状态 | 退出码 | 耗时(s) | 命令 | stderr 摘要 |",
        "|---|---|---:|---:|---|---|",
    ]
    for s in recorder.steps:
        ec = "" if s["exit_code"] is None else str(s["exit_code"])
        cmd = s["command"].replace("|", "\\|")
        err = s["stderr_summary"].replace("|", "\\|").replace("\n", " ")
        lines.append(f"| {s['name']} | {s['status']} | {ec} | {s['elapsed_s']:.2f} | `{cmd}` | {err} |")
    if result.failures or result.errors:
        lines.append("")
        lines.append("## 失败详情")
        for tc, tb in list(result.failures) + list(result.errors):
            lines.append(f"### {tc}")
            lines.append("```text")
            lines.append(tb.strip()[-2000:])
            lines.append("```")
    (report_dir / "cloud_e2e_report.md").write_text("\n".join(lines) + "\n", encoding="utf-8")


def main():
    global _ACTIVE_RECORDER
    ap = argparse.ArgumentParser(description="amazon-listing-kit 云端端到端实测入口")
    ap.add_argument("--report-dir", default="", help="输出 cloud_e2e_report.json 与 .md 的目录")
    args = ap.parse_args()

    recorder = StepRecorder()
    _ACTIVE_RECORDER = recorder
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(CloudE2ETests)
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    _ACTIVE_RECORDER = None

    if args.report_dir:
        _write_reports(Path(args.report_dir), recorder, result)

    has_fail = bool(result.failures or result.errors) or any(s["status"] == "FAIL" for s in recorder.steps)
    sys.exit(1 if has_fail else 0)


if __name__ == "__main__":
    main()
