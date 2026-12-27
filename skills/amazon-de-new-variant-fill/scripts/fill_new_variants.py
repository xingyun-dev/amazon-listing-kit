#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把新变体填进亚马逊后台导出的「添加新变体」flat file 模板（.xlsm）。

职责（确定性部分）：
  1. 自动识别目录已有子体样例行（C1 含 "In deinem Katalog gefunden"）；
  2. 样例有值、且不属于新变体专属/身份列的字段，整列继承到新变体行（含 .unit 单位列）；
  3. 按 variants.json 写入新变体专属字段（标题/亮点/五点/描述/图/变体属性/尺寸/重量/价格/库存）；
  4. 身份列固定为新建子体口径；
  5. 出校验报告（行数、DV 条数、必填空值、父 SKU、库存、价格）。

行精简（删除父体行/样例行/ABC123 示例行）用 --prune；默认只写不删，便于先 dry-run 核对。

用法：
  python fill_new_variants.py --template Add_new_variant.xlsm --data variants.json \
      --out Add_new_variant_fertig.xlsm [--prune] [--dry-run]

variants.json 结构见 references/field-mapping.md；bullets 为 5 条，description 缺省时
由 bullets 用 <br><br> 连接生成。
"""

import argparse
import importlib.util
import json
import sys
from pathlib import Path

import openpyxl

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

_SITE_DEFAULTS = {
    "DE": {
        "sheet": ["Vorlage", "Template"],
        "catalog_hit": ["In deinem Katalog gefunden"],
        "recommended_action": "Neue Variante hinzufügen",
        "record_action": "Erstellen oder Ersetzen (Vollständige Aktualisierung)",
        "child": "Kind",
        "gtin_exempt": "GTIN-Freistellung",
        "voltage": "100 bis 240 Volt und 50 Hertz",
    },
    "US": {
        "sheet": ["Template", "Vorlage"],
        "catalog_hit": ["Found in your catalog"],
        "recommended_action": "Add a new variation",
        "record_action": "Create or Replace (Full Update)",
        "child": "Child",
        "gtin_exempt": "GTIN Exempt",
        "voltage": "100 to 240 Volts and 50 Hertz",
    },
    "UK": {
        "sheet": ["Template", "Vorlage"],
        "catalog_hit": ["Found in your catalogue", "Found in your catalog"],
        "recommended_action": "Add a new variation",
        "record_action": "Create or Replace (Full Update)",
        "child": "Child",
        "gtin_exempt": "GTIN Exempt",
        "voltage": "100 to 240 Volts and 50 Hertz",
    },
    "CA": {
        "sheet": ["Template", "Vorlage"],
        "catalog_hit": ["Found in your catalog"],
        "recommended_action": "Add a new variation",
        "record_action": "Create or Replace (Full Update)",
        "child": "Child",
        "gtin_exempt": "GTIN Exempt",
        "voltage": "100 to 240 Volts and 50 Hertz",
    },
    "AU": {
        "sheet": ["Template", "Vorlage"],
        "catalog_hit": ["Found in your catalog"],
        "recommended_action": "Add a new variation",
        "record_action": "Create or Replace (Full Update)",
        "child": "Child",
        "gtin_exempt": "GTIN Exempt",
        "voltage": "100 to 240 Volts and 50 Hertz",
    },
    "FR": {
        "sheet": ["Modèle", "Modele", "Template"],
        "catalog_hit": ["Trouvé dans votre catalogue"],
        "recommended_action": "Ajouter une nouvelle variante",
        "record_action": "Créer ou remplacer (Mise à jour complète)",
        "child": "Enfant",
        "gtin_exempt": "Exemption GTIN",
        "voltage": "100 à 240 volts et 50 hertz",
    },
    "IT": {
        "sheet": ["Modello", "Template"],
        "catalog_hit": ["Trovato nel tuo catalogo"],
        "recommended_action": "Aggiungi una nuova variante",
        "record_action": "Crea o sostituisci (Aggiornamento completo)",
        "child": "Figlio",
        "gtin_exempt": "Esenzione GTIN",
        "voltage": "100-240 Volt e 50 Hertz",
    },
    "ES": {
        "sheet": ["Plantilla", "Template"],
        "catalog_hit": ["Encontrado en tu catálogo"],
        "recommended_action": "Añadir una nueva variante",
        "record_action": "Crear o reemplazar (Actualización completa)",
        "child": "Hijo",
        "gtin_exempt": "Exención de GTIN",
        "voltage": "100 a 240 voltios y 50 hercios",
    },
    "JP": {
        "sheet": ["テンプレート", "Template"],
        "catalog_hit": ["カタログで見つかりました"],
        "recommended_action": "新しいバリエーションを追加",
        "record_action": "作成または置換（完全更新）",
        "child": "子",
        "gtin_exempt": "製品コード免除",
        "voltage": "100～240ボルト、50ヘルツ",
    },
}


def _load_site_defaults(site=None):
    code = str(site).strip().upper() if site else None
    if code == "GB":
        code = "UK"
    here = Path(__file__).resolve()
    candidates = [here.parent / "lib" / "site_profile.py", here.parent.parent / "lib" / "site_profile.py"]
    if len(here.parents) > 2:
        candidates.append(here.parents[2] / "amazon-de-pipeline-flash" / "scripts" / "lib" / "site_profile.py")
    prof = None
    for p in candidates:
        if p.is_file():
            try:
                spec = importlib.util.spec_from_file_location("_flash_site_profile", str(p))
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)
                prof = mod.load_site_profile(site=code)
                code = prof.get("code", code or "DE")
                break
            except Exception:
                break
    code = code if code in _SITE_DEFAULTS else "DE"
    d = dict(_SITE_DEFAULTS[code])
    if prof:
        tpl_sheets = prof.get("template_sheets", {}).get("template")
        if tpl_sheets:
            d["sheet"] = list(tpl_sheets)
        if prof.get("default_action"):
            d["record_action"] = prof["default_action"]
        ch = prof.get("parentage", {}).get("child")
        if ch:
            d["child"] = ch[0]
    d["code"] = code
    return d

# 身份列 API 父片段（这些列不继承样例，按新建子体固定填）
IDENTITY_API = {
    "::recommended_action", "::record_action",
    "parentage_level", "child_parent_sku_relationship", "variation_theme",
    "amzn1.volt.ca.product_id_type", "amzn1.volt.ca.product_id_value",
    "contribution_sku",
}

DIM_SUBS = ("length", "width", "height")


def api_key(api: str) -> str:
    if not api:
        return ""
    a = api.split("[")[0]
    if "#" in a:
        a = a.split("#")[0]
    return a


def build_col_map(ws):
    by_key, by_full = {}, {}
    for c in range(1, ws.max_column + 1):
        api = ws.cell(row=5, column=c).value
        if api:
            by_full[str(api)] = c
            by_key.setdefault(api_key(str(api)), c)
    return by_key, by_full


def find_sample_row(ws, markers=None):
    all_markers = list(markers or [])
    if not all_markers:
        for d in _SITE_DEFAULTS.values():
            all_markers.extend(d["catalog_hit"])
    for r in range(7, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v:
            sv = str(v)
            if any(m in sv for m in all_markers):
                return r
    return None


def find_col(by_full, frag, sub=None):
    """按 API 父片段 + 子字段（如 .length / .unit / .quantity）定位列。"""
    for api, c in by_full.items():
        if frag not in api:
            continue
        if sub is None or sub in api:
            return c
    return None


def find_value_col(by_full, frag, sub):
    """精确命中 .{sub}.value 列（维度/包装尺寸 value，避开同名 .unit 单位列）。"""
    for api, c in by_full.items():
        if frag in api and f".{sub}.value" in api:
            return c
    return None


def norm_int(v):
    """1.0 / '1.0' 这类整浮点规整为 '1'；其余原样返回。"""
    try:
        f = float(v)
        if f.is_integer():
            return str(int(f))
    except (TypeError, ValueError):
        pass
    return v


def set_cell(ws, r, c, value):
    if c is None:
        return False
    ws.cell(row=r, column=c).value = value
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True)
    ap.add_argument("--data", required=True)
    ap.add_argument("--out")
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml 或 DE）")
    ap.add_argument("--prune", action="store_true", help="删除非提交行（父体/样例/示例行）")
    ap.add_argument("--dry-run", action="store_true", help="只体检与核对，不写文件")
    args = ap.parse_args()

    sdef = _load_site_defaults(args.site)
    tpl = Path(args.template)
    data = json.loads(Path(args.data).read_text(encoding="utf-8-sig"))
    variants = data["variants"]

    wb = openpyxl.load_workbook(tpl, data_only=False, keep_vba=True)
    ws = None
    for sname in sdef["sheet"]:
        if sname in wb.sheetnames:
            ws = wb[sname]
            break
    if ws is None:
        all_tpls = [s for d in _SITE_DEFAULTS.values() for s in d["sheet"]]
        ws = next((wb[s] for s in all_tpls if s in wb.sheetnames), wb.active)
    by_key, by_full = build_col_map(ws)

    sample_r = find_sample_row(ws, markers=sdef["catalog_hit"] + [m for d in _SITE_DEFAULTS.values() for m in d["catalog_hit"]])
    if sample_r is None:
        print(f"⚠ 未找到目录已有子体样例行（站点 {sdef['code']}），将跳过继承。")
    else:
        print(f"✓ 样例行：R{sample_r}  SKU={ws.cell(sample_r, 2).value}")

    # 样例行快照（清场后继承用）
    sample_snapshot = {}
    sample_parent = None
    sample_theme = None
    if sample_r:
        for c in range(1, ws.max_column + 1):
            sample_snapshot[c] = ws.cell(sample_r, c).value
        c6 = find_col(by_full, "child_parent_sku_relationship")
        sample_parent = sample_snapshot.get(c6)
        c7 = find_col(by_full, "variation_theme")
        sample_theme = sample_snapshot.get(c7)

    sku_col = find_col(by_full, "contribution_sku") or 2
    existing = {}
    for r in range(7, ws.max_row + 1):
        sku = ws.cell(r, sku_col).value
        if sku:
            existing[str(sku)] = r

    # prune 模式：写入前先清掉模板自带数据行（保留 R1–R6 表头），新变体固定从 R7 起写
    prune = args.prune and not args.dry_run
    if prune and ws.max_row >= 7:
        ws.delete_rows(7, ws.max_row - 6)

    written_rows = []
    warnings = []

    for idx, v in enumerate(variants):
        sku = v["sku"]
        if prune:
            r = 7 + idx
        else:
            r = existing.get(sku)
            if r is None:
                r = ws.max_row + 1
        print(f"\n→ 变体 {sku}  行 R{r}")

        owned = set()  # 本变体专属写入的列号（继承/扫描时跳过）

        # 身份列固定值
        def put_identity(frag, value):
            c = find_col(by_full, frag)
            set_cell(ws, r, c, value)
            if c:
                owned.add(c)

        put_identity("::recommended_action", v.get("recommended_action") or sdef["recommended_action"])
        put_identity("::record_action", v.get("record_action") or sdef["record_action"])
        put_identity("parentage_level", v.get("parentage_level") or sdef["child"])
        put_identity("child_parent_sku_relationship", v.get("parent_sku") or sample_parent)
        put_identity("variation_theme", v.get("variation_theme") or sample_theme)
        put_identity("amzn1.volt.ca.product_id_type", v.get("product_id_type") or sdef["gtin_exempt"])
        put_identity("amzn1.volt.ca.product_id_value", None)
        put_identity("contribution_sku", sku)

        # 专属标量字段
        def put(frag, value, sub=None):
            if value is None:
                return
            c = find_col(by_full, frag, sub)
            if not set_cell(ws, r, c, value):
                warnings.append(f"{sku}: 未定位到列 {frag}")
            elif c:
                owned.add(c)

        put("item_name", v.get("title"))
        put("title_differentiation", v.get("highlight"))
        # 优先精确命中 color#1.value（Farbe），避开排在前面的 standardized_values#1（Farbzuordnung）
        if v.get("color") is not None:
            c_col = (find_col(by_full, "color", sub="#1.value")
                     or find_col(by_full, "color", sub=".value")
                     or find_col(by_full, "color"))
            if not set_cell(ws, r, c_col, v.get("color")):
                warnings.append(f"{sku}: 未定位到列 color#1.value")
            elif c_col:
                owned.add(c_col)
        if v.get("color_family") is not None:
            c_fam = find_col(by_full, "color", sub="standardized_values")
            if set_cell(ws, r, c_fam, v.get("color_family")) and c_fam:
                owned.add(c_fam)
        # 价格优先命中含 value_with_tax / our_price 且排除 B2B 与 currency 的列
        if v.get("price") is not None:
            c_lp = (find_col(by_full, "list_price", sub="value_with_tax")
                    or next((c for api, c in by_full.items()
                             if "list_price" in api and ".currency" not in api), None))
            if not set_cell(ws, r, c_lp, v.get("price")):
                warnings.append(f"{sku}: 未定位到列 list_price")
            elif c_lp:
                owned.add(c_lp)
        put("fulfillment_availability", v.get("qty"), sub="quantity")
        offer_val = v.get("offer_price") if v.get("offer_price") is not None else v.get("price")
        if offer_val is not None:
            c_op = next((c for api, c in by_full.items()
                         if "purchasable_offer" in api and "B2B" not in api
                         and ("value_with_tax" in api or "our_price" in api)
                         and ".currency" not in api), None) or find_col(by_full, "purchasable_offer")
            if not set_cell(ws, r, c_op, offer_val):
                warnings.append(f"{sku}: 未定位到列 purchasable_offer")
            elif c_op:
                owned.add(c_op)
        put("item_weight", v.get("weight"))
        put("item_package_weight", v.get("pkg_weight") or v.get("weight"))

        for sub in DIM_SUBS:
            c = find_value_col(by_full, "item_length_width_height", sub)
            if v.get(sub) is not None:
                set_cell(ws, r, c, v.get(sub)); owned.add(c)
            c2 = find_value_col(by_full, "item_package_dimensions", sub)
            if v.get(f"pkg_{sub}") is not None:
                set_cell(ws, r, c2, v.get(f"pkg_{sub}")); owned.add(c2)

        # 合规/说明书（缺省：电压频率仅在模板有该列时写入默认合法值；说明书未给则继承样例）
        if v.get("voltage_frequency") is not None:
            put("accepted_voltage_frequency", v.get("voltage_frequency"))
        else:
            c_vf = find_col(by_full, "accepted_voltage_frequency")
            if c_vf:
                set_cell(ws, r, c_vf, sample_snapshot.get(c_vf) or sdef["voltage"])
                owned.add(c_vf)
        put("directions", v.get("directions"))

        # 五点
        bullets = v.get("bullets") or []
        for i, b in enumerate(bullets, start=1):
            c = find_col(by_full, "bullet_point", sub=f"#{i}.")
            if c:
                ws.cell(r, c).value = b
                owned.add(c)
            else:
                warnings.append(f"{sku}: 未定位到五点 {i} 列")
        desc = v.get("description") or ("\n<br><br>\n".join(bullets) if bullets else None)
        put("product_description", desc)

        # 图片：images[0]=主图，其余副图按序
        images = v.get("images") or []
        if images:
            cm = find_col(by_full, "main_product_image_locator")
            set_cell(ws, r, cm, images[0])
            if cm:
                owned.add(cm)
            for i, img in enumerate(images[1:], start=1):
                co = find_col(by_full, "other_product_image_locator", sub=f"_{i}")
                set_cell(ws, r, co, img)
                if co:
                    owned.add(co)

        # 继承样例：样例非空、非身份、非专属、非图片的列（含 .unit 单位列）
        IMAGE_API = ("main_product_image_locator", "other_product_image_locator")
        if sample_snapshot:
            for c in range(1, ws.max_column + 1):
                if c in owned:
                    continue
                sv = sample_snapshot.get(c)
                if sv in (None, ""):
                    continue
                api = str(ws.cell(5, c).value or "")
                if api_key(api) in IDENTITY_API:
                    continue
                if any(frag in api for frag in IMAGE_API):
                    continue
                if "unit_count" in api and api.endswith(".value"):
                    sv = norm_int(sv)
                ws.cell(r, c).value = sv

        written_rows.append(r)

    # 校验报告
    print("\n==== 校验报告 ====")
    print(f"提交变体行数：{len(written_rows)}  数据验证(DV)条数：{len(ws.data_validations.dataValidation)}")
    for r in written_rows:
        sku = ws.cell(r, sku_col).value
        c6 = find_col(by_full, "child_parent_sku_relationship")
        qty = find_col(by_full, "fulfillment_availability", sub="quantity")
        price = next((c for api, c in by_full.items()
                      if "purchasable_offer" in api and "B2B" not in api
                      and ("value_with_tax" in api or "our_price" in api)
                      and ".currency" not in api), None) or find_col(by_full, "purchasable_offer")
        print(f"  R{r} {sku}  父SKU={ws.cell(r,c6).value}  库存={ws.cell(r,qty).value}  价格={ws.cell(r,price).value}")

    IMAGE_API = ("main_product_image_locator", "other_product_image_locator")
    if sample_snapshot:
        missing = []
        for r in written_rows:
            for c in range(1, ws.max_column + 1):
                api = str(ws.cell(5, c).value or "")
                if api_key(api) in IDENTITY_API:
                    continue
                if any(frag in api for frag in IMAGE_API):
                    continue
                sv = sample_snapshot.get(c)
                nv = ws.cell(r, c).value
                if sv not in (None, "") and nv in (None, ""):
                    missing.append((r, str(ws.cell(4, c).value), api[:40]))
        if missing:
            print(f"\n⚠ 样例有值但新变体仍空的列（{len(missing)}）：")
            for r, h, api in missing[:30]:
                print(f"  R{r} {h} | {api}")
        else:
            print("✓ 继承列无缺填")

    for w in warnings:
        print("⚠", w)

    if args.dry_run:
        print("\n[dry-run] 未写文件。")
        return

    out = Path(args.out) if args.out else tpl.with_name(tpl.stem + "_fertig.xlsm")
    wb.save(out)
    wb.close()
    print(f"\n✓ 已保存：{out}")


if __name__ == "__main__":
    sys.exit(main())
