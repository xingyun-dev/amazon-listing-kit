#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""amazon-listing-kit v1.1 回归测试（纯标准库 unittest，跨平台，零 scipy 依赖）。

运行方式（包根目录）：
  python -m unittest discover -s tests -v

不修改仓库任何文件，全部使用 tempfile 合成表格与临时副本。
覆盖 9 大类断言：
  1) 9 大站点 site_profile.py 加载 + UTF-8 BOM 配置不回退 DE
  2) 8 个非 US 站点 price_regex 拒绝 19.99 US$
  3) setup_config.py 矩阵：拒绝 NaN/Inf、--site "" 非 0、DE->US 清空占位邮箱、JP 整数尾数
  4) install.py：--uninstall 默认保留 config/口径.yaml（--purge 删除）、--dest . 自嵌套拦截、
     --doctor --json 反假绿（注入 1 字节镜像漂移报 FAIL）
  5) precheck_flatfile.py：FBA（AMAZON_EU）空库存不误报 MUST_EMPTY、¥2,000 / $1,200 千分位不误报倒挂
  6) assert_filled._to_float：¥2,000 == 2000.0、1.299（DE）== 1299.0
  7) gen_sku_map.py --site US 解析 Template 表名正常输出绑定表
  8) adapt_erp.py：重复未映射列 备注 不覆盖数据、Frozen Weight / Bulb Weight 不误判为 oz / lb
  9) 多语种文案与合规：100% 合法材质不误杀、wholesale bag 不被 sale 误杀、
     EN/FR/JP clean_st_tokens 清洗颜色词、suggest_nodes FR 复数标签 / JP 全角括号 / niños & garçons 受众、
     pack_250_cells DE 249B（ä/ö/ü/ß）与 JP 500B
"""
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
FLASH_ROOT = REPO / "skills" / "amazon-de-pipeline-flash"
FLASH_SCRIPTS = FLASH_ROOT / "scripts"
FLASH_VENDOR = FLASH_SCRIPTS / "vendor"
FLASH_LIB = FLASH_SCRIPTS / "lib"

for _p in (str(FLASH_SCRIPTS), str(FLASH_LIB), str(REPO)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import openpyxl  # noqa: E402

import adapt_erp  # noqa: E402
import assert_filled  # noqa: E402
import copy_rules  # noqa: E402
import prep_copy_stage  # noqa: E402
import site_profile  # noqa: E402
import suggest_nodes  # noqa: E402
import validate as validate_mod  # noqa: E402

ALL_SITES = ("DE", "US", "UK", "FR", "IT", "ES", "JP", "CA", "AU")
NON_US_SITES = ("DE", "UK", "FR", "IT", "ES", "JP", "CA", "AU")


def run_py(args, cwd=None, env=None):
    """以当前解释器运行子进程，统一 UTF-8 解码。"""
    full_env = dict(os.environ)
    full_env["PYTHONUTF8"] = "1"
    if env:
        full_env.update(env)
    return subprocess.run(
        [sys.executable] + [str(a) for a in args],
        cwd=str(cwd) if cwd else None,
        env=full_env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def _make_setup_sandbox(tmp: Path) -> Path:
    kit_copy = tmp / "kit_setup"
    kit_copy.mkdir(parents=True, exist_ok=True)
    shutil.copy2(REPO / "setup_config.py", kit_copy / "setup_config.py")
    shutil.copytree(FLASH_ROOT / "config", kit_copy / "skills" / "amazon-de-pipeline-flash" / "config")
    shutil.copytree(FLASH_LIB, kit_copy / "skills" / "amazon-de-pipeline-flash" / "scripts" / "lib")
    return kit_copy


def _make_minimal_tpl(path: Path, sheet_name: str, rows: list, headers=None, apis=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    if headers is None:
        headers = [
            "SKU", "Item Name", "Brand", "Product ID Type", "Condition",
            "Fulfillment Channel", "Quantity", "Your Price", "List Price",
            "Main Image URL", "Recommended Browse Nodes",
        ]
    if apis is None:
        apis = [
            "contribution_sku#1.value",
            "item_name#1.value",
            "brand#1.value",
            "amzn1.volt.ca.product_id_type",
            "condition_type#1.value",
            "fulfillment_availability#1.fulfillment_channel_code",
            "fulfillment_availability#1.quantity",
            "purchasable_offer#1.our_price",
            "list_price#1.value",
            "main_product_image_locator#1.media_location",
            "recommended_browse_nodes#1.value",
        ]
    ws.append(["TemplateType=demo"])
    ws.append([""])
    ws.append([""])
    ws.append(headers)
    ws.append(apis)
    ws.append(["EXAMPLE-ROW"])
    for r in rows:
        ws.append(r)
    wb.save(path)


class V11RegressionTests(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.addCleanup(self._td.cleanup)
        self.tmp = Path(self._td.name)

    # 1) 9 大站点加载 + UTF-8 BOM 不回退 DE
    def test_01_site_profile_all_9_and_utf8_bom(self):
        for code in ALL_SITES:
            with self.subTest(site=code):
                prof = site_profile.load_site_profile(site=code)
                self.assertEqual(prof["code"], code)
                self.assertIn("price_regex", prof)
                expected_max = 500 if code == "JP" else 249
                self.assertEqual(int(prof["search_term_max_bytes"]), expected_max)

        bom_cfg = self.tmp / "口径_bom.yaml"
        bom_cfg.write_bytes('{"站点": "US"}\n'.encode("utf-8-sig"))
        detected = site_profile._read_cfg_site(cfg_path=bom_cfg)
        self.assertEqual(detected, "US", f"UTF-8 BOM config fell back instead of US: {detected!r}")

    # 2) 全部 8 个非 US 站点 price_regex 拒绝 19.99 US$
    def test_02_non_us_price_regex_rejects_usd_dollar(self):
        for code in NON_US_SITES:
            with self.subTest(site=code):
                prof = json.loads((FLASH_ROOT / "config" / "sites" / f"{code}.json").read_text(encoding="utf-8"))
                rx = re.compile(prof["price_regex"], re.I)
                sample = f"{code}:20%利润价格: 19.99 US$"
                m = rx.search(sample)
                self.assertIsNone(m, f"{code} price_regex wrongly matched {sample!r}: {m.group(0) if m else None}")

    # 3) setup_config.py 矩阵
    def test_03_setup_config_matrix(self):
        kit = _make_setup_sandbox(self.tmp)
        sc = kit / "setup_config.py"
        cfg_path = kit / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"

        # --site "" 必须非 0 退出
        p_empty = run_py([sc, "--non-interactive", "--site", "", "--skip-check"])
        self.assertNotEqual(p_empty.returncode, 0, f"Expected non-zero for empty --site: {p_empty.stdout}\n{p_empty.stderr}")

        # 拒绝 NaN / Inf
        for flag, bad in (("--ratio", "nan"), ("--ratio", "inf"), ("--multiplier", "nan"), ("--tail", "inf"), ("--freight", "nan")):
            with self.subTest(flag=flag, value=bad):
                p_bad = run_py([sc, "--non-interactive", "--site", "DE", flag, bad, "--skip-check"])
                self.assertNotEqual(p_bad.returncode, 0, f"Expected non-zero for {flag} {bad}")

        # DE（含 example.com 占位邮箱）-> US 清空占位邮箱
        cfg_de = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        cfg_de["站点"] = "DE"
        cfg_de.setdefault("品牌与主体", {})["GPSR_邮箱"] = [
            "responsible@example.com",
            "manufacturer@example.com",
        ]
        cfg_path.write_text(json.dumps(cfg_de, ensure_ascii=False, indent=2), encoding="utf-8")

        p_us = run_py([sc, "--non-interactive", "--site", "US", "--brand", "TESTUS", "--skip-check"])
        self.assertEqual(p_us.returncode, 0, f"DE->US failed: {p_us.stderr}\n{p_us.stdout}")
        cfg_us = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        self.assertEqual(cfg_us["站点"], "US")
        emails_us = [str(x).strip() for x in (cfg_us.get("品牌与主体", {}).get("GPSR_邮箱") or []) if str(x).strip()]
        self.assertFalse(
            any("example.com" in e.lower() for e in emails_us),
            f"Placeholder email leaked after DE->US: {emails_us}",
        )

        # JP 默认整数尾数 0
        p_jp = run_py([sc, "--non-interactive", "--site", "JP", "--brand", "TESTJP", "--skip-check"])
        self.assertEqual(p_jp.returncode, 0, f"US->JP failed: {p_jp.stderr}\n{p_jp.stdout}")
        cfg_jp = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        self.assertEqual(cfg_jp["站点"], "JP")
        self.assertEqual(cfg_jp["定价"]["尾数"], 0)
        self.assertTrue(float(cfg_jp["定价"]["尾数"]).is_integer())

    # 4) install.py：--uninstall 保留 config/口径.yaml + --purge 删除 + --dest . 拦截 + --doctor --json 反假绿
    def test_04_install_uninstall_dest_and_doctor_anti_fake_green(self):
        fake_home = self.tmp / "fake_home"
        fake_home.mkdir()
        home_env = {"HOME": str(fake_home), "USERPROFILE": str(fake_home)}

        # --uninstall 默认保留 config/口径.yaml（原地保留或按目标备份至 ~/.amazon-listing-kit/backups/<target|dest-hash>.口径.yaml.bak）
        dest1 = self.tmp / "un_keep"
        kit1 = dest1 / "amazon-listing-kit"
        cfg1 = kit1 / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"
        cfg1.parent.mkdir(parents=True, exist_ok=True)
        sentinel = '{"站点": "DE", "品牌与主体": {"品牌": "KEEP_ME_SENTINEL"}}\n'
        cfg1.write_text(sentinel, encoding="utf-8")

        p_un = run_py([REPO / "install.py", "--uninstall", "--dest", dest1], env=home_env)
        self.assertEqual(p_un.returncode, 0, f"--uninstall failed: {p_un.stderr}\n{p_un.stdout}")
        bak_dir1 = fake_home / ".amazon-listing-kit" / "backups"
        baks1 = sorted(bak_dir1.glob("*.口径.yaml.bak")) if bak_dir1.is_dir() else []
        preserved = (cfg1.is_file() and "KEEP_ME_SENTINEL" in cfg1.read_text(encoding="utf-8")) or any(
            "KEEP_ME_SENTINEL" in b.read_text(encoding="utf-8") for b in baks1
        )
        self.assertTrue(
            preserved,
            f"config/口径.yaml was lost on --uninstall! baks={baks1} out={p_un.stdout}",
        )

        # --uninstall --purge 彻底删除（含对应目标备份）
        dest2 = self.tmp / "un_purge"
        kit2 = dest2 / "amazon-listing-kit"
        cfg2 = kit2 / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"
        cfg2.parent.mkdir(parents=True, exist_ok=True)
        cfg2.write_text('{"站点": "DE", "品牌与主体": {"品牌": "PURGE_ME"}}\n', encoding="utf-8")
        fake_home2 = self.tmp / "fake_home2"
        fake_home2.mkdir()
        home_env2 = {"HOME": str(fake_home2), "USERPROFILE": str(fake_home2)}

        p_purge = run_py([REPO / "install.py", "--uninstall", "--purge", "--dest", dest2], env=home_env2)
        self.assertEqual(p_purge.returncode, 0, f"--uninstall --purge failed: {p_purge.stderr}\n{p_purge.stdout}")
        self.assertFalse(kit2.exists(), f"--purge left kit dir behind: {kit2}")
        self.assertFalse(cfg2.exists(), f"--purge left config behind: {cfg2}")
        bak_root2 = fake_home2 / ".amazon-listing-kit"
        leftover_baks2 = (
            sorted(bak_root2.rglob("*口径.yaml.bak")) if bak_root2.exists() else []
        )
        self.assertEqual(leftover_baks2, [], f"--purge should not keep config backup: {leftover_baks2}")

        # --dest . 自嵌套拦截
        p_nest = run_py([REPO / "install.py", "--dest", ".", "--dry-run"], cwd=REPO)
        self.assertNotEqual(p_nest.returncode, 0,
                            f"Expected non-zero for --dest . self-nesting: {p_nest.stdout}\n{p_nest.stderr}")

        # --doctor --json 反假绿：临时副本注入 1 字节镜像漂移
        kit_copy = self.tmp / "kit_drift"
        shutil.copytree(
            REPO,
            kit_copy,
            ignore=shutil.ignore_patterns(".git", "__pycache__", "*.pyc", "*.pyo", "_tmp*"),
        )
        mirror_target = kit_copy / "skills" / "amazon-de-sku-binding-map" / "scripts" / "gen_sku_map.py"
        with mirror_target.open("ab") as fh:
            fh.write(b"\n")
        p_doc = run_py([kit_copy / "install.py", "--doctor", "--json"], cwd=kit_copy)
        self.assertNotEqual(p_doc.returncode, 0, "Expected --doctor to FAIL on 1-byte mirror drift")
        data = json.loads(p_doc.stdout)
        self.assertFalse(data["ok"])
        self.assertTrue(data["mirrors"]["drifted"], f"Expected non-empty mirrors.drifted, got {data['mirrors']}")

    # 5) precheck_flatfile.py：FBA 空库存不误报 MUST_EMPTY + 千分位价格不误报倒挂
    def test_05_precheck_fba_and_thousands_price(self):
        # FBA（AMAZON_EU）空库存
        fba_tpl = self.tmp / "fba_eu.xlsx"
        fba_rep = self.tmp / "fba_eu_rep.xlsx"
        _make_minimal_tpl(
            fba_tpl,
            "Vorlage",
            [[
                "FBA-DEMO-1", "Demo Artikel", "DEMO", "GTIN Exemption", "New",
                "AMAZON_EU", None, 29.99, 39.99, "https://example.com/1.jpg", "123456",
            ]],
        )
        p_fba = run_py([
            FLASH_VENDOR / "precheck_flatfile.py",
            "--tpl", fba_tpl, "--report", fba_rep, "--site", "DE", "--fail-on-blocker",
        ])
        self.assertEqual(p_fba.returncode, 0, f"FBA precheck failed: {p_fba.stdout}\n{p_fba.stderr}")
        self.assertNotIn("MUST_EMPTY", p_fba.stdout + p_fba.stderr)

        # 千分位 ¥2,000（JP）与 $1,200（US）不误报划线价倒挂
        for site, sheet, list_p, our_p in (
            ("JP", "テンプレート", "¥2,000", "¥999"),
            ("US", "Template", "$1,200", "$899"),
        ):
            with self.subTest(site=site, list_price=list_p, our_price=our_p):
                tpl = self.tmp / f"tho_{site}.xlsx"
                rep = self.tmp / f"tho_{site}_rep.xlsx"
                _make_minimal_tpl(
                    tpl,
                    sheet,
                    [[
                        f"THO-{site}-1", "Demo Item", "DEMO", "GTIN Exemption", "New",
                        "DEFAULT", 5, our_p, list_p, "https://example.com/1.jpg", "123456",
                    ]],
                )
                p = run_py([
                    FLASH_VENDOR / "precheck_flatfile.py",
                    "--tpl", tpl, "--report", rep, "--site", site, "--fail-on-blocker",
                ])
                self.assertEqual(p.returncode, 0, f"{site} thousands price failed: {p.stdout}\n{p.stderr}")
                self.assertNotIn("倒挂", p.stdout + p.stderr)

    # 6) assert_filled._to_float 千分位解析
    def test_06_assert_filled_to_float_thousands(self):
        self.assertAlmostEqual(assert_filled._to_float("¥2,000", "JP"), 2000.0, places=6)
        self.assertAlmostEqual(assert_filled._to_float("$1,200", "US"), 1200.0, places=6)
        self.assertAlmostEqual(assert_filled._to_float("1.299", "DE"), 1299.0, places=6)

    # 7) gen_sku_map.py --site US 解析 Template 表名正常输出绑定表
    def test_07_gen_sku_map_us_template(self):
        waitdir = self.tmp / "wait_us"
        waitdir.mkdir()
        wb_erp = openpyxl.Workbook()
        ws_erp = wb_erp.active
        ws_erp.append(["SKU", "自定义SKU"])
        ws_erp.append(["ORIG-1", "USHOP260101-1"])
        ws_erp.append(["ORIG-2", "USHOP260101-2"])
        wb_erp.save(waitdir / "product_us.xlsx")

        tpl_us = self.tmp / "us_template.xlsx"
        _make_minimal_tpl(
            tpl_us,
            "Template",
            [
                ["USHOP260101-1", "Item 1", "DEMO", "GTIN Exemption", "New",
                 "DEFAULT", 5, 19.99, 29.99, "https://example.com/1.jpg", "123456"],
                ["USHOP260101-2", "Item 2", "DEMO", "GTIN Exemption", "New",
                 "DEFAULT", 5, 24.99, 29.99, "https://example.com/2.jpg", "123456"],
            ],
        )
        out_map = self.tmp / "ImportSkuMap_US.xlsx"
        p = run_py([
            FLASH_SCRIPTS / "gen_sku_map.py",
            "--site", "US",
            "--waitdir", waitdir,
            "--tpl", tpl_us,
            "--out", out_map,
            "--batch", "260101US",
        ])
        self.assertEqual(p.returncode, 0, f"gen_sku_map --site US failed: {p.stdout}\n{p.stderr}")
        self.assertTrue(out_map.is_file())
        wb_m = openpyxl.load_workbook(out_map, data_only=True)
        try:
            ws_m = wb_m.active
            pairs = {ws_m.cell(r, 1).value: ws_m.cell(r, 2).value for r in range(2, ws_m.max_row + 1)}
        finally:
            wb_m.close()
        self.assertEqual(pairs, {"ORIG-1": "USHOP260101-1", "ORIG-2": "USHOP260101-2"})

    # 8) adapt_erp.py：重复未映射列 备注 不覆盖数据 & Frozen/Bulb Weight 不误判 oz/lb
    def test_08_adapt_erp_dup_notes_and_unit_word_boundaries(self):
        # 单位词边界
        f_frozen, _ = adapt_erp._detect_unit_factor("Frozen Weight", "weight")
        f_bulb, _ = adapt_erp._detect_unit_factor("Bulb Weight", "weight")
        self.assertAlmostEqual(f_frozen, 1.0, places=6, msg=f"Frozen Weight wrongly detected as factor={f_frozen}")
        self.assertAlmostEqual(f_bulb, 1.0, places=6, msg=f"Bulb Weight wrongly detected as factor={f_bulb}")

        # 重复未映射列 "备注" 不覆盖
        wb_in = openpyxl.Workbook()
        ws_in = wb_in.active
        ws_in.append(["SKU", "SPU", "Product Name", "Price", "Color", "备注", "备注"])
        ws_in.append(["S1-B", "S1", "Demo Mug", "19.99", "Black", "FIRST_NOTE", "SECOND_NOTE"])
        in_xlsx = self.tmp / "dup_note_in.xlsx"
        out_xlsx = self.tmp / "dup_note_out.xlsx"
        wb_in.save(in_xlsx)

        p = run_py([
            FLASH_SCRIPTS / "adapt_erp.py",
            "--input", in_xlsx, "--output", out_xlsx, "--site", "US",
        ])
        self.assertEqual(p.returncode, 0, f"adapt_erp dup notes failed: {p.stdout}\n{p.stderr}")
        wb_out = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            ws_out = wb_out.active
            hdr = [ws_out.cell(1, c).value for c in range(1, ws_out.max_column + 1)]
            row_vals = [ws_out.cell(3, c).value for c in range(1, ws_out.max_column + 1)]
            note_pairs = [(h, v) for h, v in zip(hdr, row_vals) if h and str(h).startswith("备注")]
        finally:
            wb_out.close()
        note_vals = [str(v) for _, v in note_pairs]
        self.assertIn("FIRST_NOTE", note_vals, f"FIRST_NOTE overwritten: {note_pairs}")
        self.assertIn("SECOND_NOTE", note_vals, f"SECOND_NOTE missing: {note_pairs}")

    # 9) 多语种文案与合规
    def test_09_multilang_copy_and_compliance(self):
        # 9a) 100% 合法材质不误杀（copy_rules + validate）
        for text, lang in (
            ("100% ポリエステル", "ja"),
            ("100%コットンです", "ja"),
            ("100% coton", "fr"),
        ):
            with self.subTest(material=text, lang=lang):
                issues = copy_rules.find_eu_claim_issues(text, language=lang)
                blockers = [it for it in issues if it[0] == "BLOCKER"]
                self.assertEqual(blockers, [], f"False BLOCKER on {text!r}: {blockers}")
                self.assertIsNone(validate_mod.EU_ABS_100_RE.search(text),
                                  f"validate.EU_ABS_100_RE wrongly matched {text!r}")

        # 9b) wholesale bag 不被 sale 误杀
        us_prof = site_profile.load_site_profile("US")
        cleaned = prep_copy_stage._clean_kw(
            ["wholesale bag", "designer salerno dress", "mega sale shirt"],
            site_prof=us_prof,
        )
        self.assertIn("wholesale bag", cleaned, f"wholesale bag wrongly filtered: {cleaned}")
        self.assertIn("designer salerno dress", cleaned, f"salerno wrongly filtered: {cleaned}")
        self.assertNotIn("mega sale shirt", cleaned, f"sale promo not filtered: {cleaned}")

        # 9c) EN/FR/JP clean_st_tokens 清洗颜色词
        en_st = copy_rules.clean_st_tokens(["black cotton dress", "red silk gown"], language="en")
        self.assertNotIn("black", en_st.split(), f"EN color leaked: {en_st!r}")
        self.assertNotIn("red", en_st.split(), f"EN color leaked: {en_st!r}")

        fr_st = copy_rules.clean_st_tokens(["robe noire femme", "tunique rouge été"], language="fr")
        self.assertNotIn("noire", fr_st.split(), f"FR color leaked: {fr_st!r}")
        self.assertNotIn("rouge", fr_st.split(), f"FR color leaked: {fr_st!r}")

        jp_st = copy_rules.clean_st_tokens(["レディース 黒色 ワンピース", "ブラック ドレス"], language="ja")
        self.assertNotIn("黒色", jp_st.split(), f"JP color leaked: {jp_st!r}")
        self.assertNotIn("ブラック", jp_st.split(), f"JP color leaked: {jp_st!r}")

        # 9d) suggest_nodes：FR 复数标签 + JP 全角括号 + niños / garçons 受众判定
        self.assertTrue(
            any("noeuds de navigation" in t or "nœuds de navigation" in t
                for t in suggest_nodes.BROWSE_NODE_LABEL_TOKENS),
            "Missing FR plural browse node label token",
        )
        nid, npath, _ = suggest_nodes.parse_node_full("ファッション > レディース > トップス（99999999）")
        self.assertEqual(nid, "99999999", f"JP fullwidth parens node ID lost: nid={nid!r}, path={npath!r}")
        self.assertEqual(suggest_nodes.detect_audience("ropa para niños"), "kinder")
        self.assertEqual(suggest_nodes.detect_audience("chemise garçons"), "jungen")

        # 9e) pack_250_cells：DE 249B（含 ä/ö/ü/ß）与 JP 500B
        de_pool = self.tmp / "de_pool.txt"
        de_out = self.tmp / "de_250.xlsx"
        de_words = [
            "grüne bluse mädchen", "weiße hose damen", "große schuhe büro",
            "schöne röcke frühling", "kühle kleider sommer", "dünne jacke übergang",
            "süße mütze säugling", "braune gürtel leder", "weiche tücher größe",
            "leichte pullover strick", "modische mäntel herbst", "bequeme jeans alltag",
            "elegante westen anzug", "klassische hemden kragen", "sportliche leggings yoga",
            "lässige shirts baumwolle", "schlichte tops träger", "feine schals kaschmir",
            "robuste stiefel draußen", "wärmende socken winter",
        ]
        de_pool.write_text("\n".join(de_words) + "\n", encoding="utf-8")
        p_de = run_py([
            FLASH_VENDOR / "pack_250_cells.py",
            "--site", "DE", "--xlsx", de_pool, "--out", de_out,
            "--dedup-root", "--strip-colors-sizes",
        ])
        self.assertEqual(p_de.returncode, 0, f"pack_250_cells DE failed: {p_de.stdout}\n{p_de.stderr}")
        wb_de = openpyxl.load_workbook(de_out, data_only=True)
        try:
            ws_de = wb_de["250词"]
            de_cells = [str(ws_de.cell(r, 1).value or "") for r in range(1, ws_de.max_row + 1) if ws_de.cell(r, 1).value]
        finally:
            wb_de.close()
        self.assertTrue(de_cells, "DE pack produced no cells")
        for c in de_cells:
            blen = len(c.encode("utf-8"))
            self.assertLessEqual(blen, 249, f"DE cell exceeds 249B ({blen}B): {c!r}")

        jp_pool = self.tmp / "jp_pool.txt"
        jp_out = self.tmp / "jp_500.xlsx"
        jp_words = [
            "レディース ワンピース 長袖", "きれいめ ブラウス オフィス", "カジュアル パンツ ゆったり",
            "春夏 スカート フレア", "秋冬 ニット セーター", "カーディガン 羽織り 薄手",
            "チュニック 体型カバー 綿", "ジャケット フォーマル 通勤", "コート ロング丈 防寒",
            "ルームウェア パジャマ 部屋着", "スニーカー 軽量 通気性", "トートバッグ 大容量 A4",
            "ショルダーバッグ ミニ 斜めがけ", "ストール マフラー 防風", "キャップ 帽子 日焼け対策",
            "ベルト 調整可能 レザー風", "靴下 ソックス クルー丈", "インナー キャミソール 吸汗",
            "パーカー フード付き 裏起毛", "トレーナー スウェット 無地", "デニム ストレート 美脚",
            "ワイドパンツ ガウチョ ウエストゴム", "レギンス スパッツ ストレッチ", "ベスト ジレ レイヤード",
            "シャツ 襟付き コットン", "ポロシャツ 速乾 ゴルフ", "スポーツウェア ヨガ ジム",
            "レインコート 防水 自転車", "折りたたみ傘 晴雨兼用 軽量", "手袋 スマホ対応 保温",
        ]
        jp_pool.write_text("\n".join(jp_words) + "\n", encoding="utf-8")
        p_jp = run_py([
            FLASH_VENDOR / "pack_250_cells.py",
            "--site", "JP", "--xlsx", jp_pool, "--out", jp_out,
            "--dedup-root", "--strip-colors-sizes",
        ])
        self.assertEqual(p_jp.returncode, 0, f"pack_250_cells JP failed: {p_jp.stdout}\n{p_jp.stderr}")
        wb_jp = openpyxl.load_workbook(jp_out, data_only=True)
        try:
            ws_jp = wb_jp["250词"]
            jp_cells = [str(ws_jp.cell(r, 1).value or "") for r in range(1, ws_jp.max_row + 1) if ws_jp.cell(r, 1).value]
        finally:
            wb_jp.close()
        self.assertTrue(jp_cells, "JP pack produced no cells")
        for c in jp_cells:
            blen = len(c.encode("utf-8"))
            self.assertLessEqual(blen, 500, f"JP cell exceeds 500B ({blen}B): {c!r}")

    def test_10_compliance_promo_inflections_and_pack_default_filter(self):
        # 10a) compliance_rules 拦截德语促销变格且放行正常词
        import importlib.util
        cr_path = REPO / "skills" / "amazon-de-250-words-backfill" / "scripts" / "compliance_rules.py"
        spec = importlib.util.spec_from_file_location("_test_cr", str(cr_path))
        cr = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cr)
        for bad_kw in ("damen tshirt kostenloser versand", "kostenlose lieferung", "versandkostenfrei shirt"):
            self.assertEqual(cr.check(bad_kw, language="de"), "促销价格词", f"Expected promo block for {bad_kw!r}")
        self.assertIsNone(cr.check("damen tshirt baumwolle", language="de"))

        # 10b) pack_250_cells 默认启用合规过滤，剔除品牌词/促销变格/单字母残词
        demo_rev = REPO / "examples" / "02_反查词表与250词示例" / "ReverseASIN_演示_TShirt.xlsx"
        out_filtered = self.tmp / "demo02_filtered.xlsx"
        p_def = run_py([
            FLASH_VENDOR / "pack_250_cells.py",
            "--site", "DE", "--xlsx", demo_rev, "--out", out_filtered,
            "--dedup-root", "--strip-colors-sizes",
        ])
        self.assertEqual(p_def.returncode, 0, f"pack_250_cells default failed: {p_def.stdout}\n{p_def.stderr}")
        wb = openpyxl.load_workbook(out_filtered, data_only=True)
        try:
            self.assertIn("合规剔除", wb.sheetnames)
            blocked_terms = {
                str(wb["合规剔除"].cell(r, 1).value or "").strip().lower()
                for r in range(2, wb["合规剔除"].max_row + 1)
                if wb["合规剔除"].cell(r, 1).value
            }
            self.assertIn("nike damen tshirt", blocked_terms)
            self.assertIn("damen tshirt kostenloser versand", blocked_terms)
            self.assertTrue(any("t shirt" in t for t in blocked_terms), f"Missing stray-letter block: {blocked_terms}")

            st_text = " ".join(
                str(wb["250词"].cell(r, 1).value or "").lower()
                for r in range(1, wb["250词"].max_row + 1)
            )
            kw_text = " ".join(
                str(wb["回填关键词"].cell(r, 2).value or "").lower()
                for r in range(2, wb["回填关键词"].max_row + 1)
            )
            for forbidden in ("nike", "kostenloser", "versand"):
                self.assertNotIn(forbidden, st_text, f"{forbidden!r} leaked into 250词: {st_text}")
                self.assertNotIn(forbidden, kw_text, f"{forbidden!r} leaked into 回填关键词: {kw_text}")
            for r in range(1, wb["250词"].max_row + 1):
                val = str(wb["250词"].cell(r, 1).value or "")
                if val:
                    self.assertLessEqual(len(val.encode("utf-8")), 249)
        finally:
            wb.close()

        # 10c) --no-compliance 逃生开关兼容旧行为
        out_raw = self.tmp / "demo02_nocomp.xlsx"
        p_raw = run_py([
            FLASH_VENDOR / "pack_250_cells.py",
            "--site", "DE", "--xlsx", demo_rev, "--out", out_raw,
            "--dedup-root", "--strip-colors-sizes", "--no-compliance",
        ])
        self.assertEqual(p_raw.returncode, 0, f"pack_250_cells --no-compliance failed: {p_raw.stdout}\n{p_raw.stderr}")
        wb_raw = openpyxl.load_workbook(out_raw, data_only=True)
        try:
            self.assertNotIn("合规剔除", wb_raw.sheetnames)
            raw_st = " ".join(
                str(wb_raw["250词"].cell(r, 1).value or "").lower()
                for r in range(1, wb_raw["250词"].max_row + 1)
            )
            self.assertIn("nike", raw_st)
        finally:
            wb_raw.close()

    def test_11_fill_templates_original_image_mode_and_start_pos(self):
        # 复用 test_cloud_e2e 中的 DE 合成模板与产品表 helper，覆盖三套填表器的 original 模式与 --start-pos 回退
        e2e_spec = importlib.util.spec_from_file_location("_test_e2e_helpers", str(REPO / "tests" / "test_cloud_e2e.py"))
        e2e = importlib.util.module_from_spec(e2e_spec)
        e2e_spec.loader.exec_module(e2e)

        tpl_dir = self.tmp / "tpls"
        data_dir = self.tmp / "data"
        out_dir = self.tmp / "out"
        tpl_dir.mkdir()
        data_dir.mkdir()
        out_dir.mkdir()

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
        node_pants = "Fashion > Jungen > Bekleidung > Hosen (1981201031)"
        node_pants_act = "Fashion > Jungen > Bekleidung > Activewear > Hosen (1981156031)"
        node_shirt = "Fashion > Herren > Bekleidung > Tops > T-Shirts (1981301031)"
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
        nodes = [node_pants, node_pants_act, node_shirt, node_home]
        pants_tpl = tpl_dir / "PANTS.xlsm"
        shirt_tpl = tpl_dir / "SHIRT.xlsm"
        home_tpl = tpl_dir / "HOME.xlsm"
        e2e._make_de_xlsm_template(pants_tpl, headers, apis, valid_rows, nodes)
        e2e._make_de_xlsm_template(shirt_tpl, headers, apis, valid_rows, nodes)
        e2e._make_de_xlsm_template(home_tpl, headers, apis, valid_rows, nodes)

        def read_main_imgs(xlsm_path):
            wb_x = openpyxl.load_workbook(xlsm_path, read_only=True, data_only=True)
            try:
                rows_x = list(wb_x["Vorlage"].iter_rows(values_only=True))
                c_sku = rows_x[4].index("contribution_sku#1.value")
                c_img = rows_x[4].index("main_product_image_locator#1.media_location")
                return {str(r[c_sku]): str(r[c_img]) for r in rows_x[6:] if r and r[c_sku]}
            finally:
                wb_x.close()

        common_hdr = [
            "SKU", "父SKU", "自定义SKU", "自定义父SKU", "分类", "产品名称",
            "德语标题", "德语亮点", "五点描述(完整)", "五点1", "五点2", "五点3", "五点4", "五点5",
            "关键词", "250词", "亚马逊德国站颜色", "尺寸", "纤维成分(EU Fabric)", "材质大类(EU Material)",
            "重量(g)", "长", "宽", "高", "最终展示售价", "代理链接 1", "代理链接 2",
        ]
        # Child 1 has pos2, Child 2 has empty pos2 (should fall back to pos1)
        u1 = "https://example.com/pos1.jpg"
        u2 = "https://example.com/pos2.jpg"
        u1_only = "https://example.com/only1.jpg"

        # 11a) fill_template.py
        p_data = data_dir / "product_pants_03_列.xlsx"
        e2e._write_product_table(p_data, common_hdr, [
            ["P1", "", "CP1", "", "A", "男童运动裤", "Jungen Hose Test", "Weicher Bund", "Desc",
             "B1", "B2", "B3", "B4", "B5", "jungen hose", "jungen hose baumwolle", "Schwarz,Grau", "128,140",
             "100% Cotton", "Cotton", 200, 25, 20, 3, 19.98, u1, u2],
            ["P1-1", "P1", "CP1-1", "CP1", "A", "男童运动裤", "Jungen Hose Test", "Weicher Bund", "Desc",
             "B1", "B2", "B3", "B4", "B5", "jungen hose", "jungen hose baumwolle", "Schwarz", "128",
             "100% Cotton", "Cotton", 200, 25, 20, 3, 19.98, u1, u2],
            ["P1-2", "P1", "CP1-2", "CP1", "A", "男童运动裤", "Jungen Hose Test", "Weicher Bund", "Desc",
             "B1", "B2", "B3", "B4", "B5", "jungen hose", "jungen hose baumwolle", "Grau", "140",
             "100% Cotton", "Cotton", 200, 25, 20, 3, 19.98, u1_only, ""],
        ])
        p_out = out_dir / "pants_orig.xlsm"
        p_stats = out_dir / "pants_stats.json"
        r1 = run_py([FLASH_SCRIPTS / "fill_template.py", "--site", "DE", "--tpl", pants_tpl,
                     "--data", p_data, "--out", p_out, "--start-pos", "2", "--stats-out", p_stats])
        self.assertEqual(r1.returncode, 0, r1.stdout + "\n" + r1.stderr)
        st1 = json.loads(p_stats.read_text(encoding="utf-8"))
        self.assertEqual(st1["image_mode"], "original")
        self.assertEqual(st1["start_pos"], 2)
        self.assertEqual(st1["image_fallback_rows"], 1)
        imgs1 = read_main_imgs(p_out)
        self.assertEqual(imgs1["CP1-1"], u2)
        self.assertEqual(imgs1["CP1-2"], u1_only)

        # Missing explicit --mainpos must fail loudly
        r1_bad = run_py([FLASH_SCRIPTS / "fill_template.py", "--site", "DE", "--tpl", pants_tpl,
                         "--data", p_data, "--mainpos", self.tmp / "nonexistent.json", "--out", out_dir / "bad.xlsm"])
        self.assertNotEqual(r1_bad.returncode, 0)

        # 11b) fill_template_adult.py
        s_data = data_dir / "product_shirt_03_列.xlsx"
        e2e._write_product_table(s_data, common_hdr, [
            ["S1", "", "CS1", "", "T", "男装T恤", "Herren T-Shirt Test", "Weich", "Desc",
             "B1", "B2", "B3", "B4", "B5", "herren shirt", "herren shirt baumwolle", "Schwarz,Grau", "M,L",
             "100% Cotton", "Cotton", 180, 25, 20, 2, 16.98, u1, u2],
            ["S1-1", "S1", "CS1-1", "CS1", "T", "男装T恤", "Herren T-Shirt Test", "Weich", "Desc",
             "B1", "B2", "B3", "B4", "B5", "herren shirt", "herren shirt baumwolle", "Schwarz", "M",
             "100% Cotton", "Cotton", 180, 25, 20, 2, 16.98, u1, u2],
            ["S1-2", "S1", "CS1-2", "CS1", "T", "男装T恤", "Herren T-Shirt Test", "Weich", "Desc",
             "B1", "B2", "B3", "B4", "B5", "herren shirt", "herren shirt baumwolle", "Grau", "L",
             "100% Cotton", "Cotton", 180, 25, 20, 2, 16.98, u1_only, ""],
        ])
        adult_prof = json.loads((FLASH_ROOT / "config" / "mappings" / "ADULT_APPAREL_EXAMPLE.json").read_text(encoding="utf-8"))
        adult_prof["types"] = {"SHIRT_MEN": adult_prof["types"]["SHIRT_MEN"]}
        adult_prof["types"]["SHIRT_MEN"]["template"] = "SHIRT.xlsm"
        adult_prof["types"]["SHIRT_MEN"]["sources"] = ["product_shirt_03_列.xlsx"]
        adult_prof["types"]["SHIRT_MEN"]["nodes"] = {"T": node_shirt}
        adult_prof["types"]["SHIRT_MEN"]["item_type"] = {"T": "T-Shirt"}
        adult_prof["types"]["SHIRT_MEN"]["out_name"] = "adult_orig_{parents}.xlsm"
        adult_prof_p = self.tmp / "adult_prof.json"
        adult_prof_p.write_text(json.dumps(adult_prof, ensure_ascii=False), encoding="utf-8")
        a_stats = out_dir / "adult_stats.json"
        r2 = run_py([FLASH_SCRIPTS / "fill_template_adult.py", "--site", "DE", "--profile", adult_prof_p,
                     "--data-dir", data_dir, "--tpl-dir", tpl_dir, "--out-dir", out_dir,
                     "--start-pos", "2", "--stats-out", a_stats])
        self.assertEqual(r2.returncode, 0, r2.stdout + "\n" + r2.stderr)
        st2 = json.loads(a_stats.read_text(encoding="utf-8"))[0]
        self.assertEqual(st2["image_mode"], "original")
        self.assertEqual(st2["start_pos"], 2)
        self.assertEqual(st2["image_fallback_rows"], 1)
        imgs2 = read_main_imgs(out_dir / "adult_orig_1.xlsm")
        self.assertEqual(imgs2["CS1-1"], u2)
        self.assertEqual(imgs2["CS1-2"], u1_only)

        # Missing explicit --rowpos must fail loudly
        r2_bad = run_py([FLASH_SCRIPTS / "fill_template_adult.py", "--site", "DE", "--profile", adult_prof_p,
                         "--data-dir", data_dir, "--tpl-dir", tpl_dir, "--out-dir", out_dir,
                         "--rowpos", self.tmp / "nonexistent.json"])
        self.assertNotEqual(r2_bad.returncode, 0)

        # 11c) fill_template_generic.py
        h_data = data_dir / "product_home_03_列.xlsx"
        e2e._write_product_table(h_data, common_hdr, [
            ["H1", "", "CH1", "", "O", "收纳盒", "Aufbewahrungsbox", "Stapelbar", "Desc",
             "B1", "B2", "B3", "B4", "B5", "box", "box haushalt", "Schwarz,Grau", "",
             "PP", "Kunststoff", 300, 30, 20, 15, 14.98, u1, u2],
            ["H1-1", "H1", "CH1-1", "CH1", "O", "收纳盒", "Aufbewahrungsbox", "Stapelbar", "Desc",
             "B1", "B2", "B3", "B4", "B5", "box", "box haushalt", "Schwarz", "",
             "PP", "Kunststoff", 300, 30, 20, 15, 14.98, u1, u2],
            ["H1-2", "H1", "CH1-2", "CH1", "O", "收纳盒", "Aufbewahrungsbox", "Stapelbar", "Desc",
             "B1", "B2", "B3", "B4", "B5", "box", "box haushalt", "Grau", "",
             "PP", "Kunststoff", 300, 30, 20, 15, 14.98, u1_only, ""],
        ])
        gen_prof = {
            "series": "TEST_HOME",
            "common": {"fam_map": {"Schwarz": "Schwarz", "Grau": "Grau"}},
            "types": {
                "HOME": {
                    "template": "HOME.xlsm",
                    "out_name": "home_orig_{parents}.xlsm",
                    "sources": ["product_home_03_列.xlsx"],
                    "theme": "FARBE",
                    "use_color": True,
                    "nodes": {"O": node_home},
                }
            },
        }
        gen_prof_p = self.tmp / "gen_prof.json"
        gen_prof_p.write_text(json.dumps(gen_prof, ensure_ascii=False), encoding="utf-8")
        g_stats = out_dir / "gen_stats.json"
        r3 = run_py([FLASH_SCRIPTS / "fill_template_generic.py", "--site", "DE", "--profile", gen_prof_p,
                     "--data-dir", data_dir, "--tpl-dir", tpl_dir, "--out-dir", out_dir,
                     "--start-pos", "2", "--stats-out", g_stats])
        self.assertEqual(r3.returncode, 0, r3.stdout + "\n" + r3.stderr)
        st3 = json.loads(g_stats.read_text(encoding="utf-8"))[0]
        self.assertEqual(st3["image_mode"], "original")
        self.assertEqual(st3["start_pos"], 2)
        self.assertEqual(st3["image_fallback_rows"], 1)
        imgs3 = read_main_imgs(out_dir / "home_orig_1.xlsm")
        self.assertEqual(imgs3["CH1-1"], u2)
        self.assertEqual(imgs3["CH1-2"], u1_only)

        # Missing explicit --rowpos must fail loudly
        r3_bad = run_py([FLASH_SCRIPTS / "fill_template_generic.py", "--site", "DE", "--profile", gen_prof_p,
                         "--data-dir", data_dir, "--tpl-dir", tpl_dir, "--out-dir", out_dir,
                         "--rowpos", self.tmp / "nonexistent.json"])
        self.assertNotEqual(r3_bad.returncode, 0)

    def test_12_customizable_copy_style_profile_and_redline_guard(self):
        # 12a) --show prints two-layer Chinese summary card with 3 user entry options
        r_show = run_py([FLASH_SCRIPTS / "manage_copy_style.py", "--show", "--site", "DE", "--style", "DEFAULT"])
        self.assertEqual(r_show.returncode, 0, r_show.stdout + "\n" + r_show.stderr)
        self.assertIn("第一层：亚马逊官方合规红线", r_show.stdout)
        self.assertIn("第二层：Listing 风格偏好", r_show.stdout)
        self.assertIn("按当前逻辑直接写", r_show.stdout)

        # 12b) Custom house-style override works end-to-end across solver, mirror, bullets, validate & audit
        override_p = self.tmp / "copy_style.override.json"
        patch = {
            "title": {"allow_size_system": True, "crowd_first": False},
            "highlight": {"format": "sentence"},
            "bullets": {
                "header_style": "bracket",
                "clause_style": "sentence",
                "bullet5_mode": "free",
                "forbid_dedicated_fields": False,
            },
            "custom_instructions": ["偏高端极简风格，突出垂感与剪裁"],
        }
        r_patch = run_py([
            FLASH_SCRIPTS / "manage_copy_style.py", "--site", "DE",
            "--scope", "batch", "--out", override_p, "--show",
            "--patch", json.dumps(patch, ensure_ascii=False),
        ])
        self.assertEqual(r_patch.returncode, 0, r_patch.stdout + "\n" + r_patch.stderr)
        self.assertTrue(override_p.is_file())
        self.assertIn("[已自定义]", r_patch.stdout)
        self.assertIn("偏高端极简风格", r_patch.stdout)

        # Title with Große Größen & non-leading Damen (valid only under custom style)
        copy_params = [{
            "sku": "CST-1",
            "crowd": "Damen",
            "title_candidates": [
                "Sommerkleid Damen Große Größen Weich Fließend Elegant Maxi Kleid Kurzarm"
            ],
            "hl_phrases": [
                "Der Schnitt fällt locker.",
                "Weicher Stoff mit Struktur",
                "Praktische Seitentaschen",
                "Angenehm leicht für warme Tage",
            ],
        }]
        self.assertTrue(68 <= len(copy_params[0]["title_candidates"][0]) <= 75)
        cp_path = self.tmp / "copy_params.json"
        co_flash = self.tmp / "copy_out_flash.json"
        co_v2 = self.tmp / "copy_out_v2.json"
        cp_path.write_text(json.dumps(copy_params, ensure_ascii=False), encoding="utf-8")

        r_st = run_py([FLASH_SCRIPTS / "solve_title_hl.py", cp_path, co_flash, "--site", "DE", "--parent", "--style", override_p])
        self.assertEqual(r_st.returncode, 0, r_st.stdout + "\n" + r_st.stderr)
        v2_solve = REPO / "skills" / "amazon-de-listing-copy-v2" / "scripts" / "solve_copy.py"
        r_sv2 = run_py([v2_solve, cp_path, co_v2, "--site", "DE", "--parent", "--style", override_p])
        self.assertEqual(r_sv2.returncode, 0, r_sv2.stdout + "\n" + r_sv2.stderr)
        self.assertEqual(co_flash.read_text(encoding="utf-8"), co_v2.read_text(encoding="utf-8"))

        # Bullets with 【Header】 + sentence period + composition mention + custom bullet 5
        def _mk_b(hdr, lead):
            return {"h": hdr, "c": [lead + " " + "angenehm leicht und formstabil gefertigt für entspannte Tage im Alltag und auf Reisen"]}
        b_params = [{
            "sku": "CST-1",
            "bullets": [
                _mk_b("Schnitt", "Bequeme Passform mit weiter Silhouette für bewegungsfreie Stunden im Büro"),
                _mk_b("Material", "Gefertigt aus 95% Polyester und 5% Elasthan mit weichem Griff für angenehmes Tragen"),
                _mk_b("Details", "Sauber gearbeitete Nähte und klassischer Rundhalsausschnitt für vielseitige Outfits"),
                _mk_b("Anlass", "Stilvolle Wahl für Freizeit, Urlaub und entspannte Treffen mit Freunden im Sommer"),
                _mk_b("Hinweis", "Alle Maße entsprechen der Größentabelle und leichte Farbabweichungen sind möglich"),
            ],
        }]
        # Ensure each bullet lands in [200, 254]
        for bi in b_params[0]["bullets"]:
            cur_len = len(f"【{bi['h']}】{bi['c'][0]}.")
            if cur_len < 200:
                bi["c"][0] += " " + ("z" * (205 - cur_len)).replace("z", "sehr angenehm zu tragen ")[:205 - cur_len]
        bp_path = self.tmp / "bullet_params.json"
        bo_path = self.tmp / "bullet_out.json"
        bp_path.write_text(json.dumps(b_params, ensure_ascii=False), encoding="utf-8")

        r_sb = run_py([FLASH_SCRIPTS / "solve_bullets.py", bp_path, bo_path, "--site", "DE", "--style", override_p])
        self.assertEqual(r_sb.returncode, 0, r_sb.stdout + "\n" + r_sb.stderr)
        b_out = json.loads(bo_path.read_text(encoding="utf-8"))
        self.assertTrue(b_out[0]["b1"].startswith("【Schnitt】"))
        self.assertTrue(b_out[0]["b1"].endswith("."))

        # Validate with override passes; validate with DEFAULT fails
        r_val_ok = run_py([FLASH_SCRIPTS / "validate.py", co_flash, bo_path, "--site", "DE", "--parent", "--style", override_p])
        self.assertEqual(r_val_ok.returncode, 0, r_val_ok.stdout + "\n" + r_val_ok.stderr)
        r_val_def = run_py([FLASH_SCRIPTS / "validate.py", co_flash, bo_path, "--site", "DE", "--parent", "--style", "DEFAULT"])
        self.assertNotEqual(r_val_def.returncode, 0)

        # Write a synthetic product table and verify audit_official.py reports BLOCKER=0
        prod_dir = self.tmp / "audit_prod"
        prod_dir.mkdir(exist_ok=True)
        c_row = json.loads(co_flash.read_text(encoding="utf-8"))[0]
        b_row = b_out[0]
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["SKU", "父SKU", "分类", "德语标题", "德语亮点", "五点描述(完整)", "五点1", "五点2", "五点3", "五点4", "五点5"])
        ws.append(["CST-1", "", "女裙", c_row["title"], c_row["highlight"], b_row["bullets"],
                   b_row["b1"], b_row["b2"], b_row["b3"], b_row["b4"], b_row["b5"]])
        ws.append(["CST-1-1", "CST-1", "女裙", c_row["title"], c_row["highlight"], b_row["bullets"],
                   b_row["b1"], b_row["b2"], b_row["b3"], b_row["b4"], b_row["b5"]])
        wb.save(prod_dir / "product_test_03_列.xlsx")
        audit_out = self.tmp / "_audit_custom.json"
        r_aud = run_py([FLASH_SCRIPTS / "audit_official.py", "--site", "DE", "--dir", prod_dir, "--out", audit_out, "--style", override_p])
        self.assertEqual(r_aud.returncode, 0, r_aud.stdout + "\n" + r_aud.stderr)
        aud = json.loads(audit_out.read_text(encoding="utf-8"))
        blockers = [i for i in aud["issues"] if i["level"] == "BLOCKER"]
        self.assertEqual(blockers, [], f"unexpected blockers: {blockers}")
        self.assertIn("title.allow_size_system", aud["copy_style_summary"]["custom_diffs"])

        # 12c) Platform hard redline gate: title.hi=120 rejected without --ack-risk (exit 2), allowed with ack
        risk_override = self.tmp / "copy_style.risk.json"
        r_rej = run_py([
            FLASH_SCRIPTS / "manage_copy_style.py", "--site", "DE",
            "--scope", "batch", "--out", risk_override,
            "--patch", json.dumps({"title": {"hi": 120}}),
        ])
        self.assertEqual(r_rej.returncode, 2, r_rej.stdout + "\n" + r_rej.stderr)
        self.assertIn("title_max_exceeded", r_rej.stderr)
        self.assertFalse(risk_override.exists())

        r_ack = run_py([
            FLASH_SCRIPTS / "manage_copy_style.py", "--site", "DE",
            "--scope", "batch", "--out", risk_override,
            "--patch", json.dumps({"title": {"hi": 120}}),
            "--ack-risk", "title_max_exceeded",
        ])
        self.assertEqual(r_ack.returncode, 0, r_ack.stdout + "\n" + r_ack.stderr)
        self.assertTrue(risk_override.is_file())

        # 90-char title downgraded to WARN (not BLOCKER) in audit_official.py when risk acknowledged
        long_title = "Damen Sommerkleid Elegantes Maxikleid Locker Geschnitten Mit Taschen Weich Und Luftig Klein"
        self.assertTrue(75 < len(long_title) <= 120)
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.append(["SKU", "父SKU", "分类", "德语标题", "德语亮点", "五点描述(完整)", "五点1", "五点2", "五点3", "五点4", "五点5"])
        ws2.append(["RSK-1", "", "女裙", long_title, "Weicher Stoff, Lockere Passform, Seitentaschen, Sommerlich leicht", b_row["bullets"],
                    b_row["b1"], b_row["b2"], b_row["b3"], b_row["b4"], b_row["b5"]])
        risk_dir = self.tmp / "risk_prod"
        risk_dir.mkdir(exist_ok=True)
        wb2.save(risk_dir / "product_risk_03_列.xlsx")
        # merge risk + style flags into one file for audit
        merged_style = self.tmp / "copy_style.risk_merged.json"
        r_m = run_py([
            FLASH_SCRIPTS / "manage_copy_style.py", "--site", "DE",
            "--scope", "batch", "--out", merged_style,
            "--patch", json.dumps({"title": {"hi": 120, "allow_size_system": True},
                                   "bullets": {"header_style": "bracket", "clause_style": "sentence",
                                               "bullet5_mode": "free", "forbid_dedicated_fields": False}}),
            "--ack-risk", "title_max_exceeded",
        ])
        self.assertEqual(r_m.returncode, 0, r_m.stdout + "\n" + r_m.stderr)
        aud_risk_out = self.tmp / "_audit_risk.json"
        r_ar = run_py([FLASH_SCRIPTS / "audit_official.py", "--site", "DE", "--dir", risk_dir, "--out", aud_risk_out, "--style", merged_style])
        self.assertEqual(r_ar.returncode, 0, r_ar.stdout + "\n" + r_ar.stderr)
        ar = json.loads(aud_risk_out.read_text(encoding="utf-8"))
        self.assertEqual([i for i in ar["issues"] if i["level"] == "BLOCKER"], [], f"unexpected blockers: {ar['issues']}")
        self.assertTrue(any("用户确认风险降级" in i["rule"] and i["level"] == "WARN" for i in ar["issues"]))

        # 12d) install.py --force preserves both 口径.yaml and copy_style.local.json
        inst_dst = self.tmp / "inst_kit_dst"
        r_i1 = run_py([REPO / "install.py", "--dest", inst_dst])
        self.assertEqual(r_i1.returncode, 0, r_i1.stdout + "\n" + r_i1.stderr)
        cfg_dst = inst_dst / "amazon-listing-kit" / "skills" / "amazon-de-pipeline-flash" / "config"
        sentinel_style = cfg_dst / "copy_style.local.json"
        sentinel_style.write_text('{"custom_instructions": ["KEEP_ME"]}\n', encoding="utf-8")
        sentinel_yaml = cfg_dst / "口径.yaml"
        sentinel_yaml.write_text(sentinel_yaml.read_text(encoding="utf-8").replace("YOUR_BRAND", "KEEP_BRAND"), encoding="utf-8")
        r_i2 = run_py([REPO / "install.py", "--dest", inst_dst, "--force"])
        self.assertEqual(r_i2.returncode, 0, r_i2.stdout + "\n" + r_i2.stderr)
        self.assertIn("KEEP_ME", sentinel_style.read_text(encoding="utf-8"))
        self.assertIn("KEEP_BRAND", sentinel_yaml.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
