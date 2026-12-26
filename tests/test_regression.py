#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""amazon-listing-kit 回归测试（纯标准库 unittest，Windows / Linux / macOS 通用）。

运行方式（包根目录）：
  python -m unittest discover -s tests -v

覆盖 7 项回归断言：
  1) setup_config.py --non-interactive --site JP 默认尾数为整数 0
  2) adapt_erp 边界：19,99 € -> 19.99 EUR、Length in cm -> x1.0、Cloudinary 逗号 URL
  3) fill_copy.load_pool(language="ja") 保留日文汉字
  4) build_erp_columns --sku-mode strip 撞车非零退出 + price_regex / parse_price_number
  5) setup_config.calc_demo_price 与 build_erp_columns 口径 1（- 运费）一致
  6) precheck_flatfile.py 不对 Quantity=0 误报 MUST_EMPTY
  7) install.py --uninstall --dry-run 退出 0 且不删除文件
"""
import json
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
ERP_SCRIPTS = REPO / "skills" / "erp-columns-builder" / "scripts"

for _p in (str(ERP_SCRIPTS), str(FLASH_SCRIPTS), str(REPO)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import openpyxl  # noqa: E402

import adapt_erp  # noqa: E402
import build_erp_columns as bec  # noqa: E402
import fill_copy  # noqa: E402
import setup_config  # noqa: E402


def run_py(args):
    """以当前解释器运行子进程，统一 UTF-8 解码，避免 Windows 默认编码乱码。"""
    return subprocess.run(
        [sys.executable] + [str(a) for a in args],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )


class RegressionTests(unittest.TestCase):
    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.addCleanup(self._td.cleanup)
        self.tmp = Path(self._td.name)

    def test_01_setup_config_jp_default_tail_is_integer_zero(self):
        kit_copy = self.tmp / "kit"
        kit_copy.mkdir(parents=True, exist_ok=True)
        shutil.copy2(REPO / "setup_config.py", kit_copy / "setup_config.py")
        shutil.copytree(
            FLASH_ROOT / "config",
            kit_copy / "skills" / "amazon-de-pipeline-flash" / "config",
        )
        shutil.copytree(
            FLASH_SCRIPTS / "lib",
            kit_copy / "skills" / "amazon-de-pipeline-flash" / "scripts" / "lib",
        )
        proc = run_py([
            kit_copy / "setup_config.py",
            "--non-interactive", "--site", "JP",
            "--brand", "TESTJP", "--sku-prefix", "JPTEST",
            "--skip-check",
        ])
        self.assertEqual(proc.returncode, 0, f"setup_config JP failed: {proc.stderr}\n{proc.stdout}")
        cfg_path = kit_copy / "skills" / "amazon-de-pipeline-flash" / "config" / "口径.yaml"
        cfg_jp = json.loads(cfg_path.read_text(encoding="utf-8"))
        self.assertEqual(cfg_jp["站点"], "JP")
        jp_tail = cfg_jp["定价"]["尾数"]
        self.assertEqual(jp_tail, 0)
        self.assertTrue(float(jp_tail).is_integer(), f"Expected JP tail=0 integer, got {jp_tail!r}")

    def test_02_adapt_erp_edge_cases(self):
        factor, _ = adapt_erp._detect_unit_factor("Length in cm", "dim")
        self.assertAlmostEqual(factor, 1.0, places=9, msg=f"Length in cm factor={factor}")

        cdn_url = "https://res.cloudinary.com/demo/image/upload/w_800,c_fill/sample.jpg"
        wb_in = openpyxl.Workbook()
        ws_in = wb_in.active
        ws_in.append(["SKU", "SPU", "Product Name", "Price", "Color", "Size", "Length(cm)", "Images"])
        ws_in.append(["S1-B-M", "S1", "Demo Shirt", "19,99 €", "Schwarz", "M", "25",
                      f"{cdn_url},https://example.com/2.jpg"])
        in_xlsx = self.tmp / "edge_in.xlsx"
        out_xlsx = self.tmp / "edge_out.xlsx"
        wb_in.save(in_xlsx)
        p_ad = run_py([
            FLASH_SCRIPTS / "adapt_erp.py",
            "--input", in_xlsx, "--output", out_xlsx, "--site", "DE",
        ])
        self.assertEqual(p_ad.returncode, 0, f"adapt_erp edge failed: {p_ad.stderr}\n{p_ad.stdout}")
        wb_out = openpyxl.load_workbook(out_xlsx, data_only=True)
        try:
            ws_out = wb_out.active
            hdr = [ws_out.cell(1, c).value for c in range(1, ws_out.max_column + 1)]
            child_row = [ws_out.cell(3, c).value for c in range(1, ws_out.max_column + 1)]
            row_map = dict(zip(hdr, child_row))
        finally:
            wb_out.close()
        self.assertIn("19.99 EUR", str(row_map.get("亚马逊建议价", "")), f"Bad price: {row_map.get('亚马逊建议价')}")
        self.assertEqual(float(row_map.get("长")), 25.0, f"Bad length: {row_map.get('长')}")
        self.assertEqual(row_map.get("代理链接 1"), cdn_url, f"Cloudinary URL broken: {row_map.get('代理链接 1')}")
        self.assertEqual(row_map.get("代理链接 2"), "https://example.com/2.jpg",
                         f"Second URL broken: {row_map.get('代理链接 2')}")

    def test_03_fill_copy_load_pool_ja_keeps_kanji(self):
        pool_dir = self.tmp / "pool_ja"
        pool_dir.mkdir()
        (pool_dir / "A_gjc.txt").write_text("レディース ワイドパンツ 黒\n", encoding="utf-8")
        wb_ja = openpyxl.Workbook()
        ws_ja = wb_ja.active
        ws_ja.title = "250词"
        ws_ja.append(["レディース ワイドパンツ 黒"])
        ws_ja.append(["250词表头示例"])
        wb_ja.save(pool_dir / "A_250词.xlsx")
        pools = fill_copy.load_pool(str(pool_dir), language="ja")
        self.assertIn("レディース ワイドパンツ 黒", pools["A"][1], f"JA kanji dropped: {pools}")

    def test_04_sku_strip_collision_and_price_regex(self):
        wb_col = openpyxl.Workbook()
        ws_col = wb_col.active
        ws_col.append(["SKU", "父SKU", "亚马逊建议价"])
        ws_col.append(["AB1002", None, "亚马逊-DE：19,99 EUR"])
        ws_col.append(["CD1002", None, "亚马逊-DE：1.299,00 EUR"])
        col_in = self.tmp / "col_in.xlsx"
        col_out = self.tmp / "col_out.xlsx"
        wb_col.save(col_in)
        p_col = run_py([
            ERP_SCRIPTS / "build_erp_columns.py",
            "--input", col_in, "--output", col_out,
            "--prefix", "SHOP260101", "--sku-mode", "strip",
        ])
        self.assertNotEqual(p_col.returncode, 0, "Expected non-zero exit for SKU strip collision AB1002/CD1002")

        cases = [
            ("JP", "亚马逊-JP：¥2,980", 2980.0),
            ("US", "亚马逊-US：$1,299.00", 1299.0),
            ("DE", "亚马逊-DE：19,99 EUR", 19.99),
            ("DE", "亚马逊-DE：1.299,00 EUR", 1299.0),
        ]
        for site, sample, expected in cases:
            with self.subTest(site=site, sample=sample):
                prof = json.loads((FLASH_ROOT / "config" / "sites" / f"{site}.json").read_text(encoding="utf-8"))
                m = re.search(prof["price_regex"], sample, re.I)
                self.assertIsNotNone(m, f"price_regex failed for {site}: {sample}")
                got = bec.parse_price_number(
                    m.group(1),
                    currency=prof.get("currency", ""),
                    currency_decimals=prof.get("currency_decimals", 2),
                )
                self.assertAlmostEqual(got, expected, places=6, msg=f"{site} {sample}: expected {expected}, got {got}")

    def test_05_pricing_parity_minus_freight(self):
        wb_p = openpyxl.Workbook()
        ws_p = wb_p.active
        ws_p.append(["SKU", "父SKU", "亚马逊建议价"])
        ws_p.append(["SKU1", None, "亚马逊-DE：20.00 EUR"])
        p_in = self.tmp / "price_in.xlsx"
        p_out = self.tmp / "price_out.xlsx"
        wb_p.save(p_in)
        p_pr = run_py([
            ERP_SCRIPTS / "build_erp_columns.py",
            "--input", p_in, "--output", p_out,
            "--site", "DE", "--ratio", "0.25", "--multiplier", "0.19",
            "--tail", "0.98", "--freight", "3.5",
        ])
        self.assertEqual(p_pr.returncode, 0, f"build_erp_columns pricing failed: {p_pr.stderr}\n{p_pr.stdout}")
        wb_po = openpyxl.load_workbook(p_out, data_only=True)
        try:
            ws_po = wb_po.active
            ph = [ws_po.cell(1, c).value for c in range(1, ws_po.max_column + 1)]
            pv = [ws_po.cell(2, c).value for c in range(1, ws_po.max_column + 1)]
            pmap = dict(zip(ph, pv))
        finally:
            wb_po.close()
        calc_val = setup_config.calc_demo_price(20.0, 0.25, 0.19, 0.98, 3.5)
        self.assertAlmostEqual(
            float(pmap["最终展示售价"]), float(calc_val), places=6,
            msg=f"Parity mismatch: erp={pmap['最终展示售价']} vs setup={calc_val}",
        )

    def test_06_precheck_accepts_quantity_zero(self):
        wb_pc = openpyxl.Workbook()
        ws_pc = wb_pc.active
        ws_pc.title = "Template"
        ws_pc.append(["TemplateType=demo"])
        ws_pc.append([""])
        ws_pc.append([""])
        ws_pc.append([
            "SKU", "Item Name", "Brand", "Product ID Type", "Condition",
            "Fulfillment Channel", "Quantity", "Your Price", "Main Image URL",
            "Recommended Browse Nodes",
        ])
        ws_pc.append([
            "contribution_sku#1.value", "item_name#1.value", "brand#1.value",
            "amzn1.volt.ca.product_id_type", "condition_type#1.value",
            "fulfillment_availability#1.fulfillment_channel_code",
            "fulfillment_availability#1.quantity",
            "purchasable_offer#1.our_price",
            "main_product_image_locator#1.media_location",
            "recommended_browse_nodes#1.value",
        ])
        ws_pc.append(["EXAMPLE-ROW"])
        ws_pc.append([
            "DEMO-ZERO-QTY", "Demo Kitchen Mat", "DEMO", "GTIN Exemption", "New",
            "DEFAULT", 0, 18.99, "https://example.com/images/demo.jpg", "123456",
        ])
        pc_in = self.tmp / "precheck_qty0.xlsx"
        pc_rep = self.tmp / "precheck_qty0_report.xlsx"
        wb_pc.save(pc_in)
        p_pc = run_py([
            FLASH_SCRIPTS / "vendor" / "precheck_flatfile.py",
            "--tpl", pc_in, "--report", pc_rep,
            "--site", "US", "--fail-on-blocker",
        ])
        self.assertEqual(p_pc.returncode, 0, f"precheck_flatfile failed on Quantity=0: {p_pc.stderr}\n{p_pc.stdout}")
        self.assertNotIn("MUST_EMPTY", p_pc.stdout + p_pc.stderr, f"Unexpected MUST_EMPTY: {p_pc.stdout}")

    def test_07_uninstall_dry_run_keeps_files(self):
        un_dest = self.tmp / "uninstall_dest"
        kit_un = un_dest / "amazon-listing-kit"
        kit_un.mkdir(parents=True, exist_ok=True)
        marker = kit_un / "marker.txt"
        marker.write_text("keep-me", encoding="utf-8")
        p_un = run_py([REPO / "install.py", "--uninstall", "--dry-run", "--dest", un_dest])
        self.assertEqual(p_un.returncode, 0, f"install --uninstall --dry-run failed: {p_un.stderr}\n{p_un.stdout}")
        self.assertTrue(marker.is_file(), "install --uninstall --dry-run deleted files!")


if __name__ == "__main__":
    unittest.main(verbosity=2)
