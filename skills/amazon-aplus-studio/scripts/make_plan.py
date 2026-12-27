#!/usr/bin/env python3
"""make_plan.py — 根据产品事实（profile.json）生成 A+ 拍摄/排版计划（plan.json）。

用法：
    python read_product_table.py product.xlsx --parent AGX261124006 --out profile.json
    python make_plan.py profile.json --main-color Armeegrün --out plan.json

它不写死任何品类：根据产品标题/亮点/五点判断品类原型（服装童装/成人、厨房、
家居、宠物、电子、玩具、头饰配件、通用），给出：
    - scene_recipe：首屏与横幅该拍什么（谁、在哪、做什么、什么光）
    - features：五点的标题与首句（供挑 3 个做三列卖点）
    - recommended_modules：按数据有无选模块（hero/trio/banner/colors/table）
    - table：有尺码数据 → Größentabelle；否则 → Produktdetails 参数表（只用真实字段）
    - colors / downloads：每色代理图链接与本地文件名
    - warnings：缺链接、颜色不足等
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

_SITE_TO_LANG = {
    "DE": "de", "US": "en", "UK": "en", "GB": "en", "CA": "en", "AU": "en",
    "FR": "fr", "IT": "it", "ES": "es", "JP": "ja",
}
_TABLE_LABELS = {
    "de": {
        "size_title": "Größentabelle",
        "size_sub": "Alle Maße in cm – gemessen am liegenden Produkt.",
        "size_cols": [["Etiketten-", "größe"], ["Alter", ""], ["Bundweite", "cm"], ["Hüftumfang", "cm"], ["Länge", "cm"], ["Gewicht", "ca."]],
        "size_foot": "Bundweite = halber Umfang, flach gemessen. Gewicht laut Hersteller.",
        "spec_title": "Produktdetails",
        "spec_sub": "Alle Angaben laut Hersteller.",
        "spec_cols": ["Merkmal", "Detail"],
        "spec_foot": "Alle Angaben ohne Gewähr.",
        "material": "Material", "composition": "Zusammensetzung", "weight": "Gewicht",
        "colors": "Farben", "variants": "{n} Varianten",
    },
    "en": {
        "size_title": "Size Chart",
        "size_sub": "All measurements in cm – measured flat.",
        "size_cols": [["Tag", "Size"], ["Age", ""], ["Waist", "cm"], ["Hip", "cm"], ["Length", "cm"], ["Weight", "approx."]],
        "size_foot": "Waist measured flat (half circumference). Weight per manufacturer.",
        "spec_title": "Product Details",
        "spec_sub": "All details per manufacturer.",
        "spec_cols": ["Feature", "Detail"],
        "spec_foot": "All details subject to change.",
        "material": "Material", "composition": "Composition", "weight": "Weight",
        "colors": "Colors", "variants": "{n} options",
    },
    "fr": {
        "size_title": "Guide des tailles",
        "size_sub": "Toutes les mesures en cm – à plat.",
        "size_cols": [["Taille", "étiquette"], ["Âge", ""], ["Taille", "cm"], ["Hanches", "cm"], ["Longueur", "cm"], ["Poids", "env."]],
        "size_foot": "Mesures prises à plat. Poids selon le fabricant.",
        "spec_title": "Détails du produit",
        "spec_sub": "Informations fournies par le fabricant.",
        "spec_cols": ["Caractéristique", "Détail"],
        "spec_foot": "Sous réserve de modifications.",
        "material": "Matière", "composition": "Composition", "weight": "Poids",
        "colors": "Couleurs", "variants": "{n} variantes",
    },
    "it": {
        "size_title": "Tabella delle taglie",
        "size_sub": "Tutte le misure in cm – misurate in piano.",
        "size_cols": [["Taglia", "etichetta"], ["Età", ""], ["Vita", "cm"], ["Fianchi", "cm"], ["Lunghezza", "cm"], ["Peso", "ca."]],
        "size_foot": "Misure prese in piano. Peso secondo il produttore.",
        "spec_title": "Dettagli del prodotto",
        "spec_sub": "Dati secondo il produttore.",
        "spec_cols": ["Caratteristica", "Dettaglio"],
        "spec_foot": "Salvo modifiche.",
        "material": "Materiale", "composition": "Composizione", "weight": "Peso",
        "colors": "Colori", "variants": "{n} varianti",
    },
    "es": {
        "size_title": "Tabla de tallas",
        "size_sub": "Todas las medidas en cm – medidas en plano.",
        "size_cols": [["Talla", "etiqueta"], ["Edad", ""], ["Cintura", "cm"], ["Cadera", "cm"], ["Largo", "cm"], ["Peso", "aprox."]],
        "size_foot": "Medidas en plano. Peso según fabricante.",
        "spec_title": "Detalles del producto",
        "spec_sub": "Datos según el fabricante.",
        "spec_cols": ["Característica", "Detalle"],
        "spec_foot": "Sujeto a cambios.",
        "material": "Material", "composition": "Composición", "weight": "Peso",
        "colors": "Colores", "variants": "{n} variantes",
    },
    "ja": {
        "size_title": "サイズ表",
        "size_sub": "すべて平置き採寸（単位：cm）。",
        "size_cols": [["タグ", "サイズ"], ["対象年齢", ""], ["ウエスト", "cm"], ["ヒップ", "cm"], ["丈", "cm"], ["重量", "約"]],
        "size_foot": "平置き実寸（若干の誤差が生じる場合があります）。",
        "spec_title": "商品仕様",
        "spec_sub": "メーカー公表値に基づく仕様です。",
        "spec_cols": ["項目", "内容"],
        "spec_foot": "仕様は予告なく変更される場合があります。",
        "material": "素材", "composition": "組成", "weight": "重量",
        "colors": "カラー", "variants": "{n}色展開",
    },
}

# ------------------------------------------------------------ 品类原型规则
ARCHETYPES = [
    ("pet", ["katze", "hund", "haustier", "kätzchen", "welpe", "kratzbaum", "hunde", "katzen"]),
    ("kitchen", ["küche", "küchen", "schürze", "schneidebrett", "backen", "koch", "pfanne", "topf",
                 "thermos", "brotdose", "vorratsdose", "sieb", "mörser", "quirl"]),
    ("headwear_accessory", ["mütze", "hut", "kappe", "stirnband", "handschuh", "schal", "halstuch",
                            "rucksack", "tasche", "geldbörse", "gürtel", "sonnenbrille"]),
    ("electronics", ["usb", "bluetooth", "akku", "kabel", "ladegerät", "projektor", "kamera",
                     "lautsprecher", "kopfhörer", "steckdose", "adapter", "lampe mit", "led-"]),
    ("home", ["lampe", "leuchte", "kissen", "decke", "vorhang", "teppich", "aufbewahrung", "regal",
              "vase", "duschvorhang", "matratze", "bettwäsche", "handtuch"]),
    ("toy", ["spielzeug", "puzzle", "bausteine", "puppe", "ferngesteuert", "malbuch"]),
]
APPAREL_WORDS = ["hose", "cargohose", "jogginghose", "shorts", "jacke", "mantel", "hemd", "shirt",
                 "t-shirt", "pullover", "hoodie", "sweatshirt", "kleid", "rock", "socken",
                 "unterwäsche", "strampler", "body", "weste", "bluse", "jeans", "anzug", "wäsche"]
KIDS_WORDS = ["jungen", "mädchen", "kinder", "baby", "kleinkind", "kind", "schüler"]

PLAYBOOKS = {
    "apparel_kids": {
        "label": "服装 · 童装",
        "who": "一名 7–9 岁儿童（按尺码段选年龄，全身入画，头顶留天空）",
        "where": "室外水泥球场或塑胶跑道，背景是虚化的绿树和围栏",
        "action": "穿着本品自然奔跑，产品（裤子/上衣）在画面里清晰可见，裤脚/下摆不能被裁掉",
        "props": "素色运动鞋与白 T 恤，不抢产品；不戴帽子、不背书包遮挡产品",
        "light": "傍晚暖光，侧逆光，地面有轻微影子",
        "banner": "同一室外跑道，横向宽幅，人物在画面右侧 2/3、左侧跑道与天空留空给文字",
        "detail": "从「代理链接 1」详情图里裁：面料纹理、腰头/拉链/纽扣、口袋或结构特写；口袋这类结构必须用真实实拍，不让 AI 画",
        "copy": "主标题可自造「材质/触感 + weich/frei」复合词（如 Waffelweich）；副标 <品类> für Jungen；正文从五点第 1 条与亮点提炼两行",
    },
    "apparel_adult": {
        "label": "服装 · 成人",
        "who": "一名成年模特（全身或大半身，头顶留天空）",
        "where": "城市街道 / 公园步道 / 户外运动场，背景干净虚化",
        "action": "穿着本品自然行走或运动，衣服版型与面料质感要清楚",
        "props": "素色基础款搭配，不遮挡产品关键结构",
        "light": "自然侧光，色调干净",
        "banner": "同场景宽幅，人物偏右，左侧留出干净背景给文字",
        "detail": "从「代理链接 1」详情图裁面料、做工、五金/口袋特写",
        "copy": "主标题突出版型或面料（如 Leicht & Weit）；副标 <品类> für Damen/Herren；正文来自五点",
    },
    "headwear_accessory": {
        "label": "头饰 / 配饰",
        "who": "佩戴本品的儿童或成人（半身或头肩特写，产品占画面主体）",
        "where": "户外公园 / 校园门口 / 街道，背景虚化绿树或柔和街景",
        "action": "自然佩戴或手持本品，产品正对镜头、细节清晰",
        "props": "素色衣服，不出现其他帽子/包抢镜",
        "light": "自然日光，暖调",
        "banner": "同场景宽幅，人物偏右、左侧留空",
        "detail": "从「代理链接 1」详情图裁车线、帽檐/扣具、面料特写",
        "copy": "主标题突出佩戴感或材质（如 Warm & Weich）；副标 <品类>；正文来自五点",
    },
    "kitchen": {
        "label": "厨房用品 / 围裙",
        "who": "一名成人在厨房使用本品的半身或手部特写（围裙则穿在身上）",
        "where": "明亮整洁的厨房：浅色橱柜、木质台面，背景虚化",
        "action": "真实使用动作：系着围裙做饭 / 切菜 / 倒水 / 拿取食物",
        "props": "少量新鲜食材与厨具，画面温暖有生活气",
        "light": "窗边自然光 + 暖调",
        "banner": "同一厨房横向宽幅，人物在右侧操作，左侧台面/背景留空",
        "detail": "从「代理链接 1」详情图裁面料/口袋/绑带/防水涂层等真实结构",
        "copy": "主标题突出使用感受（如 Küchenliebe / Bleib sauber）；副标 <品类>；正文来自五点",
    },
    "home": {
        "label": "家居",
        "who": "可无人物；有人手入镜使用更自然",
        "where": "客厅或卧室，暖色软装，背景干净虚化",
        "action": "产品在真实家居环境中被使用或摆放到位",
        "props": "一两个同色系家居物件，不堆杂物",
        "light": "午后自然光，暖调",
        "banner": "同一空间宽幅，产品偏右、左侧留空",
        "detail": "从「代理链接 1」详情图裁材质、做工、接口/配件特写",
        "copy": "主标题写场景收益（如 Gemütlich zu Hause）；副标 <品类>；正文来自五点",
    },
    "pet": {
        "label": "宠物用品",
        "who": "一只猫 / 狗（与产品匹配的宠物），自然姿态",
        "where": "温馨客厅，木地板或地毯，背景虚化",
        "action": "宠物正在使用或互动（追逐投影光斑 / 趴在垫子上 / 玩玩具）",
        "props": "少量宠物玩具，画面干净",
        "light": "暖色室内光",
        "banner": "同一客厅宽幅，宠物偏右、左侧留空",
        "detail": "从「代理链接 1」详情图裁材质、尺寸对比、部件特写",
        "copy": "主标题写宠物反应（如 Katzenliebe）；副标 <品类>；正文来自五点",
    },
    "electronics": {
        "label": "电子 / 小电器",
        "who": "无人或手部入镜操作",
        "where": "木质书桌或客厅边几，背景简洁虚化",
        "action": "产品处于开机/使用状态，灯光或屏幕效果可见",
        "props": "一两件极简桌面物件（笔记本、杯子）",
        "light": "冷暖对比的室内光，突出产品发光部分",
        "banner": "同桌面宽幅，产品偏右、左侧留空",
        "detail": "从「代理链接 1」详情图裁接口、按键、配件、尺寸对比",
        "copy": "主标题写核心功能点（如 Einfach stark）；副标 <品类>；正文来自五点",
    },
    "toy": {
        "label": "玩具",
        "who": "一名儿童（或手部特写）",
        "where": "儿童房或客厅地毯，暖色软装",
        "action": "孩子正在玩本品，有动作感与笑容",
        "props": "少量同款玩具配件",
        "light": "明亮自然光",
        "banner": "同场景宽幅，孩子偏右、左侧留空",
        "detail": "从「代理链接 1」详情图裁材质、零件、安全细节",
        "copy": "主标题写玩法或快乐（如 Spielspaß）；副标 <品类>；正文来自五点",
    },
    "generic": {
        "label": "通用产品",
        "who": "手部入镜或产品主体特写（有明确目标用户就放对应人物）",
        "where": "与产品使用场景一致的真实环境，背景干净虚化",
        "action": "产品正在被使用，主体占画面 40–60%",
        "props": "1–2 个场景道具，不遮挡产品",
        "light": "自然侧光，暖调",
        "banner": "同场景宽幅，产品偏右、左侧留空",
        "detail": "从「代理链接 1」详情图裁材质、结构、配件、尺寸对比",
        "copy": "主标题写最大收益（≤2 词或复合词）；副标 <品类>；正文来自五点",
    },
}

FABER_DE = {
    "viscose": "Viskose", "elastane": "Elasthan", "spandex": "Elasthan", "polyamide": "Polyamid",
    "nylon": "Polyamid", "acrylic": "Polyacryl", "cotton": "Baumwolle", "wool": "Wolle",
    "linen": "Leinen", "polyurethane": "Polyurethan", "cashmere": "Kaschmir", "silk": "Seide",
}
MATERIAL_DE = {
    "polyester blend": "Polyester-Mischung", "cotton blend": "Baumwoll-Mischung",
    "polyester": "Polyester", "cotton": "Baumwolle", "wool": "Wolle", "linen": "Leinen",
}


def de_text(s: str) -> str:
    out = s
    for k, v in FABER_DE.items():
        out = re.sub(rf"\b{k}\b", v, out, flags=re.I)
    return out.strip()


"""服装词优先于配饰词：Cargohose 里的 "Taschen" 是口袋不是包，Handschuhe 也不算 Hose。"""
APPAREL_EXCLUDE = ["handschuhe", "handschuh"]


def _has_apparel(t: str) -> bool:
    cleaned = t
    for w in APPAREL_EXCLUDE:
        cleaned = cleaned.replace(w, " ")
    return any(w in cleaned for w in APPAREL_WORDS)


def detect_archetype(text: str):
    t = text.lower()
    d = dict(ARCHETYPES)
    # 1) 强特征品类先判：宠物 / 厨房
    for key in ("pet", "kitchen"):
        if any(k in t for k in d[key]):
            return key
    # 2) 服装（童装/成人）——要在配饰、玩具等之前判，避免 "Taschen" 被当包、"Modell" 被当模型
    if _has_apparel(t):
        return "apparel_kids" if any(k in t for k in KIDS_WORDS) else "apparel_adult"
    # 3) 其余品类
    for key in ("headwear_accessory", "electronics", "home", "toy"):
        if any(k in t for k in d[key]):
            return key
    return "generic"


def parse_features(bullets):
    feats = []
    for i, b in enumerate(bullets or [], 1):
        if not b:
            continue
        m = re.match(r"\s*【(.+?)】\s*(.*)", b, re.S)
        head, body = (m.group(1).strip(), m.group(2).strip()) if m else (b[:40].strip(), b)
        first = re.split(r"(?<=[.!?])\s+", body, maxsplit=1)[0].strip()
        feats.append({"index": i, "headline": head, "first_sentence": first, "body": body})
    return feats


def build_table(profile, lang="de"):
    lb = _TABLE_LABELS.get(str(lang or "de").lower()[:2], _TABLE_LABELS["de"])
    is_de = str(lang or "de").lower().startswith("de")
    rows_src = profile.get("size_rows") or []
    if rows_src:
        rows = []
        for r in rows_src:
            w = r.get("weight_g") or ""
            rows.append([r["size"], r["age"], str(r["waist_cm"]), str(r["hip_cm"]),
                         str(r["length_cm"]), f"{w} g" if w else "–"])
        return {
            "kind": "size", "title": lb["size_title"],
            "subtitle": lb["size_sub"],
            "cols": lb["size_cols"],
            "rows": rows,
            "footnote": lb["size_foot"],
        }

    rows = []
    mat = (profile.get("material") or "").strip()
    raw_fab = (profile.get("fabric") or "").strip()
    fab = de_text(raw_fab) if is_de else raw_fab
    if mat:
        rows.append([lb["material"], MATERIAL_DE.get(mat.lower(), de_text(mat)) if is_de else mat])
    if fab:
        rows.append([lb["composition"], fab])
    weights = []
    for c in profile.get("colors") or []:
        if str(c.get("weight_g", "")).strip().isdigit():
            weights.append(int(c["weight_g"]))
    if weights:
        lo, hi = min(weights), max(weights)
        rows.append([lb["weight"], f"{lo}–{hi} g" if lo != hi else f"{lo} g"])
    ncol = len(profile.get("colors") or [])
    if ncol:
        rows.append([lb["colors"], lb["variants"].format(n=ncol)])
    if not rows:
        return None
    return {
        "kind": "spec", "title": lb["spec_title"],
        "subtitle": lb["spec_sub"],
        "cols": lb["spec_cols"], "rows": rows,
        "footnote": lb["spec_foot"],
    }


def _safe_color_file(name: str) -> str:
    safe = re.sub(r'[<>:"/\\|?*]+', "_", str(name or "")).strip(" .") or "color"
    return f"colors/{safe}.jpg"


def make_plan(profile, main_color=None, lang="de"):
    text = " ".join([profile.get("title", ""), profile.get("highlights", ""),
                     " ".join(profile.get("bullets") or [])])
    arch = detect_archetype(text)
    pb = PLAYBOOKS[arch]
    colors = profile.get("colors") or []
    if not colors and profile.get("parent"):
        colors = []
    names = [c["name"] for c in colors]
    if main_color is None and names:
        main_color = names[0]
    if main_color not in names and names:
        main_color = names[0]

    mods = ["hero", "trio", "banner"]
    if len(names) >= 3:
        mods.append("colors")
    table = build_table(profile, lang=lang)
    if table:
        mods.append("table")

    warnings = list(profile.get("warnings") or [])
    if len(names) < 3:
        warnings.append(f"颜色只有 {len(names)} 个，不做 04 colors 阵列（可补 2 张真实细节图扩充 trio）")
    if table is None:
        warnings.append("既没有尺码表也没有材质/重量等参数，table 模块跳过")

    plan = {
        "parent": profile.get("parent"),
        "custom_parent": profile.get("custom_parent"),
        "archetype": arch,
        "playbook": {"label": pb["label"], "scene": {k: pb[k] for k in ("who", "where", "action", "props", "light", "banner")},
                     "detail_angle": pb["detail"], "copy_angle": pb["copy"]},
        "main_color": main_color,
        "recommended_modules": mods,
        "features": parse_features(profile.get("bullets")),
        "colors": [
            {
                "name": c["name"],
                "file": _safe_color_file(c["name"]),
                "link2": c.get("link2", ""),
            }
            for c in colors
        ],
        "main_detail_link": next((c["link1"] for c in colors if c["name"] == main_color and c.get("link1")), ""),
        "table": table,
        "warnings": warnings,
        "prompt_outline": {
            "hero": f"产品身份锁（颜色/材质纹理/部件，照抄产品表与主图）＋场景：{pb['who']}，{pb['where']}，{pb['action']}；{pb['light']}；"
                    f"构图：人物在右半，左侧 55% 干净留白给文字；全身入画、头顶留天空；画面无任何文字/字母/水印/logo",
            "banner": f"同款产品与同一人物，{pb['banner']}；画面无任何文字/字母/水印/logo",
            "detail": pb["detail"],
        },
        "notes": [
            "文案与最终 campaign.json 由 Agent 按 SKILL.md 的文案规则改写，不要直接照抄五点长句",
            "图内文字一律脚本排版，AI 只出无字底图",
        ],
    }
    return plan


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("profile")
    ap.add_argument("--main-color", default=None)
    ap.add_argument("--site", default=None, help="亚马逊站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU）")
    ap.add_argument("--lang", default=None, help="语言代码（de/en/fr/it/es/ja，覆盖 --site）")
    ap.add_argument("--out", default=None)
    a = ap.parse_args()
    prof = json.loads(Path(a.profile).read_text(encoding="utf-8-sig"))
    eff_lang = (a.lang or (_SITE_TO_LANG.get(a.site.strip().upper(), "de") if a.site else prof.get("lang") or "de")).lower()
    plan = make_plan(prof, a.main_color, lang=eff_lang)
    txt = json.dumps(plan, ensure_ascii=False, indent=2)
    if a.out:
        out_p = Path(a.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(txt, encoding="utf-8")
        print(f"写好了：{out_p}  archetype={plan['archetype']}  modules={plan['recommended_modules']}")
    else:
        print(txt)