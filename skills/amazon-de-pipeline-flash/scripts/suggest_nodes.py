#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Step 4.6 自动化：类目节点推荐、模板复用分组与 mapping 字段体检。

直接解析官方空白 .xlsm 模板的 Gültige Werte（Empfohlene Stöbern-Kategorie）
与 Daten durchsuchen（Browse Node / Pfad durchsuchen），结合产品表「分类 / 产品名称 /
德语标题 / 关键词」自动输出：
  1) 模板复用分组（哪些产品表/分类合并进同一份 .xlsm 模板）
  2) 每个 (产品表, 分类) 的推荐 Browse Node ID 与 Top-K 候选（含命中词与置信度）
  3) 若传入 --mapping <mappings/*.json>：逐项体检缺失/非法节点、缺失来源表、枚举外值

用法：
  python suggest_nodes.py --tpl-dir <上传模板文件> --data-dir <交付> \
      [--out <批次>_类目节点清单.md] [--mapping config/mappings/ADULT_GLITTER.json] \
      [--json <out.json>] [--batch 261224DE] [--top-k 5]
"""
import argparse
import collections
import glob
import json
import os
import re
import sys
from pathlib import Path

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

try:
    import openpyxl
except ImportError:
    sys.exit("需要 openpyxl")

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lib.site_profile import (  # noqa: E402
    get_site_code, load_site_profile, resolve_sheet_name, get_color_cands,
)


SKIP_TABLE_TOKENS = ("_备份_", "ImportSkuMap", "预检报告", "错误汇总", "交付门禁")

BROWSE_NODE_LABEL_TOKENS = (
    "stöbern-kategorie", "stoebern-kategorie",
    "recommended browse node", "browse node",
    "catégorie recommandée", "categorie recommandee",
    "nœud de navigation", "noeud de navigation",
    "nœuds de navigation", "noeuds de navigation",
    "nodo di navigazione", "nodi di navigazione",
    "nodo de búsqueda", "nodo de busqueda", "nodos de búsqueda", "categoría recomendada",
    "推奨ブラウズノード", "ブラウズノード",
)

BROWSE_HEADER_TOKENS = (
    "browse", "pfad", "node", "path", "chemin", "percorso", "ruta", "ノード", "パス",
)

# 多语种品类语义词典（覆盖 DE/EN/FR/IT/ES/JP 常见节点关键词）
CATEGORY_RULES = [
    {
        "name": "长裤/阔腿裤/休闲裤",
        "src_kw": ("阔腿裤", "直筒裤", "长裤", "哈伦裤", "西装裤", "休闲裤", "灯芯绒裤",
                   "运动裤", "卫裤", "工装裤", "喇叭裤", "palazzo", "hose", "hosen", "pants",
                   "trousers", "bootcut", "jogginghose", "cargo", "chino", "pantalon",
                   "pantaloni", "pantalones", "パンツ", "ズボン", "ワイドパンツ"),
        "node_pos": ("hosen", "hose", "cargo", "jogging", "jeans", "stoffhosen",
                     "pants", "trousers", "slacks", "chinos", "joggers",
                     "pantalons", "pantaloni", "pantalones", "パンツ", "ズボン"),
        "node_neg": ("radfahren", "kricket", "baseball", "softball", "hockey", "reiten",
                     "fußball", "golf", "tennis", "ski", "snowboard", "wandern", "schwimmen",
                     "bademode", "umstandsmode", "trachten", "unterwäsche", "schlafanzüge",
                     "strumpfhosen", "leggings", "shorts", "lätze", "regen", "arbeit",
                     "cycling", "swim", "maternity", "underwear", "sleepwear", "pajama",
                     "maillot", "maternité", "costumi", "premaman", "maternidad", "マタニティ", "水着"),
        "pt_pref": ("PANTS",),
    },
    {
        "name": "短裤",
        "src_kw": ("短裤", "五分裤", "热裤", "shorts", "bermuda", "short", "pantaloncini", "ショートパンツ"),
        "node_pos": ("shorts", "bermuda", "capris", "pantaloncini", "ショートパンツ"),
        "node_neg": ("radfahren", "bademode", "unterwäsche", "fußball", "golf", "schwimmen",
                     "cycling", "swim", "underwear"),
        "pt_pref": ("SHORTS", "PANTS"),
    },
    {
        "name": "打底裤/紧身裤",
        "src_kw": ("打底裤", "瑜伽裤", "紧身裤", "leggings", "tights", "collant", "mallas", "レギンス"),
        "node_pos": ("leggings", "hosen", "tights", "mallas", "レギンス"),
        "node_neg": ("radfahren", "schwimmen", "umstandsmode", "maternity", "swim"),
        "pt_pref": ("PANTS",),
    },
    {
        "name": "半身裙",
        "src_kw": ("半身裙", "包臀裙", "百褶裙", "短裙", "长裙", "裙子", "minirock", "maxirock",
                   "midirock", "abendrock", "rock", "röcke", "skirt", "skirts", "jupe", "jupes",
                   "gonna", "gonne", "falda", "faldas", "スカート"),
        "node_pos": ("röcke", "rock", "minirock", "skirts", "skirt", "jupes", "jupe",
                     "gonne", "gonna", "faldas", "falda", "スカート"),
        "node_neg": ("tennis", "golf", "hockey", "kricket", "bademode", "kostüm", "dirndl",
                     "umstandsmode", "kleid", "strumpfhose", "petti", "maternity", "swim"),
        "pt_pref": ("SKIRT",),
    },
    {
        "name": "连衣裙",
        "src_kw": ("连衣裙", "晚礼服", "礼服裙", "长款裙", "kleid", "abendkleid", "dress", "dresses",
                   "robe", "robes", "vestito", "abito", "vestido", "ワンピース", "ドレス"),
        "node_pos": ("kleider", "abendkleider", "cocktailkleider", "freizeitkleider",
                     "dresses", "dress", "robes", "abiti", "vestiti", "vestidos", "ワンピース", "ドレス"),
        "node_neg": ("tennis", "eiskunstlauf", "bademode", "kostüm", "umstandsmode", "dirndl",
                     "maternity", "costume", "swim"),
        "pt_pref": ("DRESS",),
    },
    {
        "name": "背心/吊带/无袖上衣",
        "src_kw": ("背心", "吊带", "无袖", "挂脖", "抹胸", "tanktop", "tank", "trägertop",
                   "trägershirt", "cami", "camisole", "ärmellos", "neckholder", "top",
                   "débardeur", "canotta", "tirantes", "タンクトップ", "キャミソール"),
        "src_neg": ("table top", "tabletop", "countertop", "counter top", "laptop", "desktop",
                    "cooktop", "stovetop", "worktop", "vanity top", "benchtop", "roof top",
                    "bar top", "desk top", "sink top"),
        "node_pos": ("tanktops", "träger-tops", "trägertops", "tops", "tanks", "camisoles",
                     "débardeurs", "canotte", "camisetas sin mangas", "タンクトップ", "キャミソール"),
        "node_neg": ("radfahren", "fußball", "basketball", "unterwäsche", "unterhemden",
                     "bademode", "schlafanzug", "umstandsmode", "sport-bh", "bh",
                     "underwear", "swim", "maternity", "sleepwear"),
        "pt_pref": ("SHIRT", "TOP"),
    },
    {
        "name": "开衫/针织衫/毛衣",
        "src_kw": ("开衫", "针织开衫", "毛衣", "针织衫", "套头衫", "cardigan", "strickjacke",
                   "pullover", "sweater", "strick", "pull", "maglione", "suéter", "jersey",
                   "カーディガン", "セーター", "ニット"),
        "node_pos": ("strickjacken", "pullover & strickjacken", "pullover", "cardigan",
                     "sweaters", "cardigans", "pulls", "maglioni", "jerséis", "カーディガン", "セーター"),
        "node_neg": ("golf", "tennis", "kricket", "umstandsmode", "trachten", "weihnacht",
                     "kostüm", "hund", "dog", "pet", "maternity"),
        "pt_pref": ("SWEATER",),
    },
    {
        "name": "卫衣/帽衫",
        "src_kw": ("卫衣", "连帽衫", "帽衫", "hoodie", "sweatshirt", "sweat", "felpa", "sudadera",
                   "パーカー", "スウェット"),
        "node_pos": ("sweatshirts", "hoodies", "kapuzenpullover", "pullover", "sweats",
                     "felpe", "sudaderas", "パーカー", "トレーナー"),
        "node_neg": ("fußball", "basketball", "rugby", "golf", "tennis", "umstandsmode", "maternity"),
        "pt_pref": ("SWEATER", "SWEATSHIRT"),
    },
    {
        "name": "衬衫/长袖上衣/T恤",
        "src_kw": ("上衣", "衬衫", "长袖", "短袖", "衬衣", "罩衫", "雪纺衫", "T恤", "t恤",
                   "bluse", "blusen", "tunika", "tuniken", "t-shirt", "shirt", "tee", "blouse",
                   "oberteil", "langarm", "polo", "hemd", "chemise", "tunic", "camicia",
                   "maglietta", "camisa", "camiseta", "シャツ", "ブラウス", "Tシャツ"),
        "node_pos": ("blusen", "tuniken", "t-shirts", "tops, t-shirts & blusen", "hemden", "poloshirts",
                     "shirts", "blouses", "tees", "tops", "chemises", "camicie", "t-shirt",
                     "camisas", "camisetas", "シャツ", "ブラウス", "トップス"),
        "node_neg": ("radfahren", "fußball", "rugby", "basketball", "baseball", "kricket",
                     "hockey", "tennis", "golf", "reiten", "ski", "bademode", "unterwäsche",
                     "unterhemden", "schlafanzug", "umstandsmode", "trachten", "arbeit", "kostüm",
                     "cycling", "football", "swim", "underwear", "sleepwear", "maternity", "costume"),
        "pt_pref": ("SHIRT",),
    },
    {
        "name": "外套/夹克/西装外套",
        "src_kw": ("外套", "夹克", "大衣", "风衣", "西装", "皮衣", "羽绒", "棉服", "马甲",
                   "jacke", "mantel", "blazer", "weste", "jacket", "coat", "outerwear",
                   "veste", "manteau", "giacca", "cappotto", "chaqueta", "abrigo",
                   "ジャケット", "コート", "アウター"),
        "node_pos": ("jacken", "mäntel", "blazer", "westen", "oberbekleidung",
                     "jackets", "coats", "blazers", "vests", "outerwear",
                     "vestes", "manteaux", "giacche", "cappotti", "chaquetas", "abrigos",
                     "ジャケット", "コート", "アウター"),
        "node_neg": ("ski", "snowboard", "radfahren", "fußball", "regen", "arbeit", "schwimm",
                     "cycling", "swim", "safety", "work"),
        "pt_pref": ("COAT", "JACKET", "BLAZER", "OUTERWEAR"),
    },
    # ---- 非服装基础品类规则（家居收纳 / 厨房 / 宠物 / 户外 / 3C 配件）----
    {
        "name": "家居收纳",
        "domain": "non_apparel",
        "src_kw": ("收纳", "收纳盒", "收纳箱", "收纳篮", "收纳袋", "整理箱", "置物架", "挂钩", "衣架",
                   "storage", "organizer", "organiser", "basket", "bin", "caddy", "rack", "shelf",
                   "drawer", "aufbewahrung", "aufbewahrungsbox", "regal", "korb", "sortierbox",
                   "kleiderbügel", "rangement", "boîte", "panier", "organizzatore", "scatola",
                   "organizador", "caja", "収納", "ボックス", "バスケット"),
        "src_compound": ("aufbewahrung", "sortierbox", "kleiderbügel", "organizer", "regal", "korb"),
        "node_pos": ("aufbewahrung", "ordnung", "regale", "körbe", "boxen", "kleiderbügel",
                     "storage", "organization", "organizers", "baskets", "bins", "shelves", "racks",
                     "rangement", "organizzatori", "organización", "収納"),
        "node_neg": ("werkzeug", "garage", "auto", "server", "battery"),
        "pt_pref": ("HOME_ORGANIZER", "STORAGE_BOX", "STORAGE_BAG", "SHELF", "HOME", "HOME_FURNISHING"),
    },
    {
        "name": "厨房用品",
        "domain": "non_apparel",
        "src_kw": ("厨房", "硅胶垫", "台面垫", "餐垫", "隔热垫", "餐具", "烘焙", "保鲜", "砧板",
                   "kitchen", "countertop", "counter top", "table top", "tabletop", "silicone mat",
                   "mat", "cutting board", "utensil", "cookware", "bakeware", "spatula", "trivet",
                   "küche", "küchenutensilien", "backen", "schneidebrett", "silikonmatte",
                   "kochgeschirr", "geschirr", "topf", "pfanne", "cuisine", "cucina", "cocina",
                   "キッチン", "台所", "マット"),
        "src_compound": ("küche", "silikon", "matte", "schneide", "kochgeschirr", "geschirr", "backen"),
        "node_pos": ("küche", "haushalt & wohnen", "kochgeschirr", "backzubehör", "küchenhelfer",
                     "geschirr", "unterlagen", "matten", "tischset", "kitchen", "dining",
                     "cookware", "bakeware", "gadgets", "mats", "cuisine", "cucina", "cocina", "キッチン"),
        "node_neg": ("kinderspiel", "spielküche", "puppe", "play kitchen", "toy"),
        "pt_pref": ("KITCHEN", "KITCHEN_TOOLS", "HOME", "COOKWARE", "BAKEWARE"),
    },
    {
        "name": "宠物用品",
        "domain": "non_apparel",
        "src_kw": ("宠物", "猫", "狗", "猫玩具", "狗玩具", "猫爬架", "猫砂", "狗绳", "牵引绳", "项圈", "宠物窝",
                   "pet", "cat", "dog", "puppy", "kitten", "leash", "collar", "scratcher", "litter",
                   "pet toy", "haustier", "haustiere", "katze", "katzen", "katzenspielzeug",
                   "hund", "hunde", "hundespielzeug", "spielzeug", "kratzbaum", "leine", "halsband",
                   "futter", "tierbedarf", "animalerie", "chat", "chien", "animali", "gatto", "cane",
                   "mascota", "gato", "perro", "ペット", "猫", "犬"),
        "src_compound": ("katze", "katzen", "hund", "hunde", "spielzeug", "haustier",
                         "kratzbaum", "tierbedarf", "katzenstreu", "hundebett", "katzenbett"),
        "node_pos": ("haustier", "tierbedarf", "katzen", "hunde", "katzenspielzeug", "hundespielzeug",
                     "tiere", "pet", "pets", "pet supplies", "cats", "dogs", "cat toys", "dog toys",
                     "animalerie", "chats", "chiens", "animali", "gatti", "cani",
                     "mascotas", "gatos", "perros", "ペット用品", "猫", "犬"),
        "node_neg": ("kinder", "baby", "kleinkind", "puppe", "lego", "brettspiel",
                     "kids", "children", "toddler", "board game"),
        "pt_pref": ("PET_SUPPLIES", "PET_TOY", "PET_BED", "PET_ACCESSORY"),
    },
    {
        "name": "户外/运动/露营",
        "domain": "non_apparel",
        "src_kw": ("户外", "露营", "帐篷", "睡袋", "登山", "徒步", "野餐", "背包", "手电", "防潮垫",
                   "outdoor", "camping", "tent", "sleeping bag", "hiking", "backpack", "picnic",
                   "lantern", "camp", "rucksack", "zelt", "schlafsack", "wandern", "picknick",
                   "taschenlampe", "outdoorausrüstung", "randonnée", "campeggio", "senderismo",
                   "アウトドア", "キャンプ", "テント"),
        "src_compound": ("camping", "rucksack", "schlafsack", "wandern", "picknick", "taschenlampe"),
        "node_pos": ("sport & freizeit", "camping", "outdoor", "zelte", "schlafsäcke", "rucksäcke",
                     "wandern", "picknick", "outdoors", "hiking", "tents", "backpacks",
                     "randonnée", "campeggio", "senderismo", "アウトドア", "キャンプ"),
        "node_neg": ("spielzeug", "puppe", "kinderzelt", "toy"),
        "pt_pref": ("OUTDOOR_RECREATION_PRODUCT", "CAMPING_EQUIPMENT", "SPORTING_GOODS", "BACKPACK"),
    },
    {
        "name": "3C 配件/数码周边",
        "domain": "non_apparel",
        "src_kw": ("手机壳", "保护壳", "数据线", "充电器", "充电宝", "支架", "耳机壳", "钢化膜", "转接头", "扩展坞",
                   "平板壳", "蓝牙", "phone case", "cable", "charger", "charging", "usb", "usb-c",
                   "adapter", "hub", "stand", "mount", "screen protector", "earbuds", "power bank",
                   "laptop", "desktop", "handyhülle", "schutzhülle", "ladekabel", "ladegerät",
                   "netzteil", "halterung", "schutzfolie", "kopfhörer", "coque", "câble", "chargeur",
                   "custodia", "caricabatterie", "funda", "cargador", "スマホケース", "ケーブル", "充電器"),
        "src_compound": ("hülle", "kabel", "ladegerät", "netzteil", "halterung", "schutzfolie", "kopfhörer"),
        "node_pos": ("elektronik", "foto", "handy", "smartphone", "zubehör", "hüllen", "kabel",
                     "ladegeräte", "adapter", "halterungen", "computer", "cell phones",
                     "accessories", "cases", "cables", "chargers", "adapters", "stands", "mounts",
                     "electronics", "high-tech", "téléphonie", "elettronica", "electrónica",
                     "家電", "スマホ", "アクセサリー"),
        "node_neg": ("spielzeug", "toy", "bademode"),
        "pt_pref": ("CELLULAR_PHONE_CASE", "ELECTRONIC_ACCESSORY", "CABLE", "CHARGER",
                    "WIRELESS_ACCESSORY", "COMPUTER_ADD_ON"),
    },
]

AUDIENCE_RULES = [
    ("baby", ("baby", "婴儿", "宝宝", "新生儿", "monate", "bébé", "neonato", "bebé", "ベビー"),
     ("baby", "bébé", "neonato", "bebé", "ベビー"), ("herren", "damen", "men", "women", "メンズ", "レディース")),
    ("mädchen", ("mädchen", "女童", "女孩", "girl", "girls", "fille", "filles", "bambina", "ragazza", "niña", "ガールズ"),
     ("mädchen", "girls", "girl", "filles", "fille", "bambina", "ragazza", "niña", "ガールズ"),
     ("herren", "jungen", "damen", "men", "boys", "women")),
    ("jungen", ("jungen", "男童", "男孩", "boy", "boys", "garçon", "garçons", "bambino", "ragazzo", "niño", "ボーイズ"),
     ("jungen", "boys", "boy", "garçons", "garçon", "bambino", "ragazzo", "niño", "ボーイズ"),
     ("herren", "mädchen", "damen", "men", "girls", "women")),
    ("kinder", ("kinder", "儿童", "童装", "kids", "children", "enfant", "enfants", "bambini", "niños", "infantil", "キッズ"),
     ("mädchen", "jungen", "kinder", "unisex kinder", "kids", "children", "enfant", "enfants", "bambini", "niños", "infantil", "キッズ"),
     ("herren", "damen", "men", "women")),
    ("damen", ("damen", "女士", "女装", "女款", "women", "woman", "frau", "frauen", "femme", "femmes", "donna", "mujer", "レディース"),
     ("damen", "women", "woman", "femme", "femmes", "donna", "mujer", "レディース"),
     ("herren", "jungen", "baby", "men", "boys")),
    ("herren", ("herren", "男士", "男装", "男款", "men", "man", "mann", "homme", "hommes", "uomo", "hombre", "メンズ"),
     ("herren", "men", "man", "homme", "hommes", "uomo", "hombre", "メンズ"),
     ("damen", "mädchen", "baby", "women", "girls")),
]

GLOBAL_NODE_NEG = (
    "erotik", "fetisch", "leder & latex", "sexspielzeug", "drogerie & körperpflege",
    "reitsport", "trachten", "dirndl", "kostüme", "fasching", "karneval",
    "umstandsmode", "bademode", "strandmode", "unterwäsche", "schlafanzüge",
    "arbeitskleidung", "sicherheitskleidung",
    "erotic", "fetish", "sex toys", "costume", "maternity", "swimwear", "underwear", "lingerie",
    "maternité", "costumi", "premaman", "maternidad", "マタニティ", "コスプレ", "下着", "水着",
)


def norm(v):
    return re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ")).strip()


def norm_api(a):
    return re.sub(r"\[[^\]]*\]", "", str(a or "")).strip()


def parse_node_full(text):
    """'Fashion > Damen > Hosen (1981874031)' -> (id, path, full)（兼容 JP 全角括号）。"""
    s = norm(text)
    m = re.match(r"^(.*?)\s*[(\uff08](\d{5,})[)\uff09]\s*$", s)
    if m:
        return m.group(2), m.group(1).strip(), s
    return "", s, s


def tokenize(text):
    return [w for w in re.findall(r"[a-zA-ZäöüÄÖÜßàâéèêîïôùûçÀÂÉÈÊÎÏÔÙÛÇñáíóúÑÁÍÓÚ0-9\u3040-\u30ff\u4e00-\u9fff]+", (text or "").lower()) if len(w) >= 2]


def parse_template(path, site=None):
    """解析空白 .xlsm 模板：product_type、节点池、枚举表、尺码组前缀（支持 9 站本地化表名）。"""
    p = Path(path)
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    info = {
        "file": p.name,
        "path": str(p),
        "product_type": p.stem.upper(),
        "nodes": [],
        "valid": {},
        "valid_by_key": {},
        "api": {},
        "label": {},
        "size_prefixes": [],
    }

    tpl_sheet = resolve_sheet_name(wb.sheetnames, "template", site=site)
    if tpl_sheet:
        rows = list(wb[tpl_sheet].iter_rows(min_row=1, max_row=6, values_only=True))
        if len(rows) >= 5:
            max_c = max(len(rows[3]), len(rows[4]))
            sp = set()
            for c in range(max_c):
                a = rows[4][c] if c < len(rows[4]) else None
                lab = rows[3][c] if c < len(rows[3]) else None
                if a:
                    na = norm_api(a)
                    info["api"].setdefault(na, c + 1)
                    m = re.match(r"^([a-z_]+size)#1\.", na)
                    if m:
                        sp.add(m.group(1))
                if lab:
                    info["label"][c + 1] = norm(lab)
            info["size_prefixes"] = sorted(sp)

    node_map = {}  # id_or_path -> dict
    gn = resolve_sheet_name(wb.sheetnames, "valid_values", site=site)
    if gn:
        for row in wb[gn].iter_rows(values_only=True):
            if len(row) < 2 or not row[1]:
                continue
            raw_key = norm(row[1])
            vals = [norm(x) for x in row[2:] if x not in (None, "")]
            if not vals:
                continue
            rk_low = raw_key.lower()
            is_browse = any(tok in rk_low for tok in BROWSE_NODE_LABEL_TOKENS)
            m_pt = re.search(r"\[\s*([A-Z0-9_]+)\s*\]", raw_key)
            if m_pt and is_browse:
                info["product_type"] = m_pt.group(1)
            label_key = raw_key.split(" - [")[0].strip()
            info["valid"].setdefault(label_key, set()).update(vals)
            info["valid_by_key"].setdefault(raw_key, set()).update(vals)
            if is_browse:
                for v in vals:
                    nid, npath, full = parse_node_full(v)
                    k = nid or full
                    node_map[k] = {
                        "id": nid,
                        "path": npath,
                        "full": full,
                        "path_lower": npath.lower(),
                        "tokens": set(tokenize(npath)),
                        "in_valid": True,
                    }

    bn = resolve_sheet_name(wb.sheetnames, "browse_data", site=site)
    if bn:
        for i, row in enumerate(wb[bn].iter_rows(values_only=True)):
            if not row or len(row) < 2:
                continue
            c0, c1 = norm(row[0]), norm(row[1])
            if i == 0 and any(tok in c0.lower() or tok in c1.lower() for tok in BROWSE_HEADER_TOKENS):
                continue
            if not c0 or not c1:
                continue
            nid = c0 if re.fullmatch(r"\d{5,}", c0) else ""
            if not nid:
                continue
            if nid not in node_map:
                node_map[nid] = {
                    "id": nid,
                    "path": c1,
                    "full": f"{c1} ({nid})",
                    "path_lower": c1.lower(),
                    "tokens": set(tokenize(c1)),
                    "in_valid": False,
                }
            else:
                if not node_map[nid]["path"]:
                    node_map[nid]["path"] = c1
                    node_map[nid]["path_lower"] = c1.lower()

    wb.close()
    info["nodes"] = list(node_map.values())
    return info


def parse_product_table(path, site=None):
    """按 (表名, 分类) 聚合产品信息。"""
    p = Path(path)
    site_prof = load_site_profile(site=site)
    title_cands = list(site_prof.get("copy_columns", {}).get("title", [])) + ["德语标题", "标题", "Title"]
    color_cands = list(get_color_cands(site=site)) + ["亚马逊德国站颜色", "颜色"]
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    try:
        hdr = [norm(h) for h in next(it)]
    except StopIteration:
        wb.close()
        return []
    ix = {h: i for i, h in enumerate(hdr) if h}

    def g(r, key):
        i = ix.get(key)
        if i is None or i >= len(r):
            return ""
        return norm(r[i])

    def g_first(r, keys):
        for k in keys:
            v = g(r, k)
            if v:
                return v
        return ""

    groups = collections.defaultdict(lambda: {
        "file": p.name,
        "cat": "",
        "parents": 0,
        "children": 0,
        "skipped_shell": 0,
        "names": [],
        "titles": [],
        "keywords": [],
    })

    for r in it:
        if not r or not any(r):
            continue
        sku = g(r, "SKU")
        if not sku:
            continue
        par = g(r, "父SKU")
        cat = g(r, "分类") or p.stem
        rec = groups[(p.name, cat)]
        rec["cat"] = cat
        if not par:
            rec["parents"] += 1
            nm = g(r, "产品名称")
            tt = g_first(r, title_cands)
            kw = g(r, "关键词")
            if nm and nm not in rec["names"] and len(rec["names"]) < 10:
                rec["names"].append(nm)
            if tt and tt not in rec["titles"] and len(rec["titles"]) < 10:
                rec["titles"].append(tt)
            if kw and kw not in rec["keywords"] and len(rec["keywords"]) < 10:
                rec["keywords"].append(kw)
        else:
            if "," in g_first(r, color_cands) or "," in g(r, "尺寸"):
                rec["skipped_shell"] += 1
            else:
                rec["children"] += 1

    wb.close()
    return list(groups.values())


_LAT_CHAR = r"A-Za-zÀ-ÖØ-öø-ÿŒœŠšŽžŸß"
_LAT_NUM_L = r"(?<![" + _LAT_CHAR + r"0-9])"
_LAT_NUM_R = r"(?![" + _LAT_CHAR + r"0-9])"


def _kw_in_text(kw, text_low):
    """拉丁字母词（含重音字符 ñ/ç/é 等）按词边界匹配，防止 'men' 命中 'damen' 或 'niño' 命中 'niños'。"""
    kl = kw.lower()
    if re.fullmatch(r"[" + _LAT_CHAR + r"0-9\- ]+", kl):
        return bool(re.search(_LAT_NUM_L + re.escape(kl) + _LAT_NUM_R, text_low))
    return kl in text_low


def detect_audience(text_low):
    """按优先级识别受众标签（带词边界，避免 'men' 命中 'damen'）。"""
    best_aud, best_cnt = "", 0
    for aud, kws, _, _ in AUDIENCE_RULES:
        cnt = sum(1 for k in kws if _kw_in_text(k, text_low))
        if cnt > best_cnt:
            best_aud, best_cnt = aud, cnt
    return best_aud


def match_category_rules(text_low):
    hits = []
    for rule in CATEGORY_RULES:
        cleaned = text_low
        for neg_phrase in rule.get("src_neg", ()):
            cleaned = re.sub(re.escape(neg_phrase.lower()), " ", cleaned)
        matched = [k for k in rule["src_kw"] if _kw_in_text(k, cleaned)]
        # 德语复合词子串补充匹配（如 Katzenspielzeug 命中 katze / katzen / spielzeug）
        compound_hits = [
            ck for ck in rule.get("src_compound", ())
            if ck.lower() in cleaned and ck not in matched
        ]
        all_matched = matched + compound_hits
        if all_matched:
            weight = sum(len(k) for k in all_matched)
            hits.append((rule, all_matched, weight))
    hits.sort(key=lambda x: (-x[2], -len(x[1])))
    return hits


def score_node(node, tpl, text_low, src_tokens, aud, matched_rules):
    pl = node["path_lower"]
    segs = [s.strip() for s in pl.split(">")]
    leaf = segs[-1] if segs else pl
    score = 0.0
    reasons = []

    if node["in_valid"]:
        score += 4.0

    # 1) 受众匹配
    if aud:
        for rule_aud, _, pos_a, neg_a in AUDIENCE_RULES:
            if rule_aud == aud:
                if any(_kw_in_text(p, pl) for p in pos_a):
                    score += 18.0
                    reasons.append(f"受众:{aud}")
                elif any(_kw_in_text(n, pl) for n in neg_a):
                    score -= 22.0
                break

    # 1b) 全局非主营节点惩罚（如 Erotik / Drogerie / Umstandsmode / Kostüme）
    for gneg in GLOBAL_NODE_NEG:
        if gneg in pl and gneg not in text_low:
            score -= 35.0
            break

    # 2) 品类规则匹配
    top_rule = matched_rules[0][0] if matched_rules else None
    if top_rule:
        if tpl["product_type"] in top_rule["pt_pref"]:
            score += 20.0
            reasons.append(f"模板:{tpl['product_type']}")
        else:
            score -= 8.0
        pos_hit = [p for p in top_rule["node_pos"] if p in leaf]
        if not pos_hit:
            pos_hit = [p for p in top_rule["node_pos"] if p in pl]
            if pos_hit:
                score += 10.0
                reasons.append(f"路径命中:{pos_hit[0]}")
        else:
            score += 24.0
            reasons.append(f"末级命中:{pos_hit[0]}")
        # 如果产品文本本身没提负向词，重罚运动/孕装/民族/泳装等无关节点
        for neg in top_rule["node_neg"]:
            if neg in pl and neg not in text_low:
                score -= 18.0
                break

    # 3) 特别细分词加成（如 blusen vs t-shirts vs tanktops）
    sub_pairs = (
        ("tanktop", ("tanktops", "träger-tops")),
        ("träger", ("tanktops", "träger-tops")),
        ("ärmellos", ("tanktops", "träger-tops")),
        ("bluse", ("blusen",)),
        ("tunika", ("tuniken", "blusen")),
        ("t-shirt", ("t-shirts",)),
        ("cardigan", ("strickjacken",)),
        ("strickjacke", ("strickjacken",)),
        ("minirock", ("röcke",)),
        ("palazzo", ("hosen",)),
        ("jogginghose", ("jogginghosen", "hosen")),
    )
    for sk, nks in sub_pairs:
        if sk in text_low and any(nk in leaf for nk in nks):
            score += 8.0
            reasons.append(f"细分:{sk}")

    # 4) 通用 token 重叠（兼顾非服装品类）
    overlap = sorted(src_tokens & node["tokens"])
    if overlap:
        score += min(16.0, 2.5 * len(overlap))
        if not reasons:
            reasons.append("词重叠:" + ",".join(overlap[:3]))

    # 5) 偏好适中深度的类目（非过浅根类目）
    if len(segs) >= 4:
        score += 1.5
    if "activewear" in pl and "sport" not in text_low and "fitness" not in text_low:
        score -= 5.0
    if (not top_rule or top_rule.get("domain") != "non_apparel") and "bekleidung" in pl and "bekleidung" not in leaf:
        score += 1.0

    # 去重理由
    uniq_r = list(dict.fromkeys(reasons))
    return round(score, 1), uniq_r


def recommend_for_group(grp, tpls, top_k=5):
    text = " ".join(grp["names"] + grp["titles"] + grp["keywords"] + [grp["file"], grp["cat"]])
    text_low = text.lower()
    src_tokens = set(tokenize(" ".join(grp["titles"] + grp["keywords"])))
    aud = detect_audience(text_low)
    matched_rules = match_category_rules(text_low)

    cands = []
    for tpl in tpls:
        for node in tpl["nodes"]:
            sc, reasons = score_node(node, tpl, text_low, src_tokens, aud, matched_rules)
            cands.append({
                "tpl_file": tpl["file"],
                "product_type": tpl["product_type"],
                "node_id": node["id"],
                "path": node["path"],
                "full": node["full"],
                "in_valid": node["in_valid"],
                "score": sc,
                "reasons": reasons,
            })

    cands.sort(key=lambda x: (-x["score"], not x["in_valid"], len(x["path"])))
    top = cands[:top_k]
    best = top[0] if top else None
    gap = (top[0]["score"] - top[1]["score"]) if len(top) >= 2 else (top[0]["score"] if top else 0)
    if best and best["score"] >= 45 and gap >= 3:
        conf = "高置信"
    elif best and best["score"] >= 28:
        conf = "中置信(建议复核)"
    else:
        conf = "低置信(待人工确认)"
    return {
        "file": grp["file"],
        "cat": grp["cat"],
        "parents": grp["parents"],
        "children": grp["children"],
        "skipped_shell": grp["skipped_shell"],
        "audience": aud or "未识别",
        "rule_hit": matched_rules[0][0]["name"] if matched_rules else "通用词匹配",
        "sample_name": grp["names"][0] if grp["names"] else "",
        "sample_title": grp["titles"][0] if grp["titles"] else "",
        "confidence": conf,
        "best": best,
        "top_k": top,
    }


def check_mapping(mapping_path, tpls, data_dir, groups):
    """体检 mapping JSON：来源表/节点/尺码前缀/枚举字段缺失或非法。"""
    mp = json.loads(Path(mapping_path).read_text(encoding="utf-8"))
    tpl_by_name = {t["file"]: t for t in tpls}
    tpl_by_pt = {t["product_type"]: t for t in tpls}
    issues = []

    def add(lv, scope, code, msg):
        issues.append({"level": lv, "scope": scope, "code": code, "msg": msg})

    def _chk_enum(tpl, scope, label_cands, field_name, val):
        if val in (None, ""):
            return
        for lab in label_cands:
            vs = tpl["valid"].get(lab)
            if vs:
                if str(val) not in vs:
                    add("BLOCKER", scope, "INVALID_ENUM",
                        f"{field_name}={val!r} 不在模板「{lab}」合法枚举内（共 {len(vs)} 项）")
                return

    # 兼容两套 schema：ADULT_GLITTER / GENERIC (含 types) vs PANTS (顶层 product_type)
    if "types" in mp:
        common = mp.get("common", {})
        data_files = {p.name for p in Path(data_dir).glob("*.xlsx")} if data_dir else set()
        covered_files = set()

        for pt, prof in mp["types"].items():
            tpl = tpl_by_name.get(prof.get("template", "")) or tpl_by_pt.get(pt)
            if not tpl:
                add("WARN", pt, "TPL_MISSING", f"模板文件 {prof.get('template')!r} 不在当前 --tpl-dir")
                continue

            # 来源表核对
            for src in prof.get("sources", []):
                covered_files.add(src)
                if data_dir and src not in data_files:
                    add("WARN", pt, "SOURCE_MISSING", f"mapping 引用的源表 {src!r} 不在 --data-dir（若换批请更新 sources）")

            # 节点合法性
            valid_nodes = {n["full"] for n in tpl["nodes"] if n["in_valid"]}
            valid_ids = {n["id"] for n in tpl["nodes"] if n["id"] and n["in_valid"]}
            nodes_def = prof.get("nodes")
            node_items = list(nodes_def.items()) if isinstance(nodes_def, dict) else [("DEFAULT", nodes_def)]
            if not nodes_def:
                add("BLOCKER", pt, "NODE_EMPTY", "mapping 未配置 nodes")
            for k, nd in node_items:
                if not nd or "<请替换" in str(nd):
                    add("BLOCKER", pt, "NODE_PLACEHOLDER", f"节点[{k}] 仍为占位符: {nd!r}")
                elif valid_nodes and nd not in valid_nodes:
                    nid, _, _ = parse_node_full(nd)
                    if nid and nid in valid_ids:
                        add("WARN", pt, "NODE_PATH_DIFF", f"节点[{k}] ID={nid} 有效，但路径字符串与模板略异: {nd}")
                    else:
                        add("BLOCKER", pt, "INVALID_NODE", f"节点[{k}] 不在 {tpl['file']} 合法节点池内: {nd}")

            # 尺码前缀核对
            sp = prof.get("size_prefix")
            if sp and tpl["size_prefixes"] and sp not in tpl["size_prefixes"]:
                add("BLOCKER", pt, "INVALID_SIZE_PREFIX",
                    f"size_prefix={sp!r} 不在 {tpl['file']} 实际前缀 {tpl['size_prefixes']} 中")

            # 关键枚举核对
            def opt(k):
                return prof[k] if k in prof else common.get(k)

            checks = [
                (("Abteilungsname", "Zielabteilung", "Abteilung",
                  "Department Name", "Department", "Département", "Service",
                  "Reparto", "Departamento", "部門"), "department", opt("department")),
                (("Geschlecht", "Zielgeschlecht",
                  "Target Gender", "Gender", "Sexe", "Genre",
                  "Genere", "Género", "Sexo", "性別"), "target_gender", opt("target_gender")),
                (("Altersgruppe (Beschreibung)", "Altersbereich",
                  "Age Range Description", "Age Range", "Tranche d'âge", "Groupe d'âge",
                  "Fascia d'età", "Rango de edad", "対象年齢"), "age_range_description", opt("age_range_description")),
                (("Konformität – Altersbereich",
                  "Compliance Age Range", "Conformité - Tranche d'âge",
                  "Conformità - Fascia d'età", "Cumplimiento - Rango de edad"), "compliance_age_range", opt("compliance_age_range")),
                (("Lifestyle", "Lebensstil", "Style de vie", "Stile di vita", "Estilo de vida", "ライフスタイル"), "lifestyle", opt("lifestyle")),
                (("Stil", "Style", "Stile", "Estilo", "スタイル"), "style", opt("style")),
                (("Passformtyp", "Passform", "Fit Type", "Coupe", "Vestibilità", "Tipo de ajuste", "フィットタイプ"), "fit_type", opt("fit_type")),
                (("Sondergröße", "Sondergrößentyp", "Special Size Type", "Taille spéciale", "Taglia speciale", "Talla especial", "特殊サイズ"), "special_size_type", opt("special_size_type")),
                (("Pflegehinweise", "Pflegeanleitung", "Care Instructions", "Instructions d'entretien", "Istruzioni di lavaggio", "Instrucciones de cuidado", "お手入れ方法"), "care_instructions", opt("care_instructions")),
                (("Muster", "Pattern", "Motif", "Fantasia", "Estampado", "柄"), "pattern", opt("pattern")),
                (("Außenmaterial", "Outer Material", "Matériau extérieur", "Materiale esterno", "Material exterior", "表地"), "outer_material_default", opt("outer_material_default")),
                (("Besondere Eigenschaften", "Special Feature", "Caractéristique spéciale", "Caratteristica speciale", "Característica especial", "特徴"), "special_feature", opt("special_feature")),
                (("Futtermaterial", "Futter", "Innenmaterial", "Lining Material", "Doublure", "Fodera", "Forro", "裏地"), "lining_material", opt("lining_material")),
                (("Wasserfestigkeitsgrenze", "Wasserbeständigkeitsgrad", "Water Resistance Level", "Niveau de résistance à l'eau", "Livello di resistenza all'acqua", "Nivel de resistencia al agua", "耐水性"), "water_resistance_level", opt("water_resistance_level")),
                (("Sitz", "Rise Style", "Taille haute", "Vita", "Tiro", "股上"), "rise_style", opt("rise_style")),
            ]
            for labs, fname, val in checks:
                _chk_enum(tpl, pt, labs, fname, val)

            it_type_labs = (
                "Artikeltyp – Name", "Artikeltypname", "Produkttypname",
                "Item Type Name", "Item Type Keyword", "Type d'article", "Nom du type d'article",
                "Nome tipo articolo", "Tipo de artículo", "Nombre del tipo de artículo", "商品タイプ名",
            )
            it_def = prof.get("item_type")
            if isinstance(it_def, dict):
                for ck, iv in it_def.items():
                    _chk_enum(tpl, pt, it_type_labs, f"item_type[{ck}]", iv)
            else:
                _chk_enum(tpl, pt, it_type_labs, "item_type", it_def)

            # 映射表值合法性（fam_map / mat_map / size_map）
            fam_map = prof.get("fam_map") or common.get("fam_map") or {}
            mat_map = prof.get("mat_map") or common.get("mat_map") or {}
            size_map = prof.get("size_map") or common.get("size_map") or {}
            fv = next((tpl["valid"][k] for k in (
                "Farbzuordnung", "Color Map", "Colour Map", "Standardized Color",
                "Couleur standard", "Mappa colore", "Mapa de color", "カラーマップ",
            ) if tpl["valid"].get(k)), None)
            if fv:
                bad_f = sorted({v for v in fam_map.values() if v not in fv})
                if bad_f:
                    add("WARN", pt, "FAM_MAP_INVALID", f"fam_map 含模板枚举外色系: {bad_f[:8]}")
            mv = next((tpl["valid"][k] for k in (
                "Material", "Material Type", "Matière", "Type de matériau",
                "Materiale", "Tipo di materiale", "Tipo de material", "素材",
            ) if tpl["valid"].get(k)), None)
            if mv:
                bad_m = sorted({v for v in mat_map.values() if v not in mv})
                if bad_m:
                    add("BLOCKER", pt, "MAT_MAP_INVALID", f"mat_map 含模板枚举外材质: {bad_m[:8]}")
            sv = next((tpl["valid"][k] for k in (
                "Bekleidungsgröße", "Apparel Size", "Size",
                "Taille", "Taglia", "Talla", "サイズ",
            ) if tpl["valid"].get(k)), None)
            if sv:
                bad_s = sorted({v for v in size_map.values() if v not in sv})
                if bad_s:
                    add("WARN", pt, "SIZE_MAP_INVALID", f"size_map 含模板枚举外尺码: {bad_s[:8]}")

            # 缺失项提示：模板中常用但 mapping 未填的字段
            for req_key in ("item_type", "style", "lifestyle"):
                if not prof.get(req_key) and req_key not in common:
                    add("INFO", pt, "FIELD_UNSET", f"mapping 未显式配置 {req_key}（若为非服装模板可忽略）")

        # 覆盖率提示：数据目录里未被 mapping sources 引用的产品表
        if data_dir:
            for f in sorted(data_files):
                if f.startswith("product_") and not any(tok in f for tok in SKIP_TABLE_TOKENS):
                    if f not in covered_files:
                        add("INFO", "BATCH", "SOURCE_UNREFERENCED", f"数据目录存在未被 mapping 引用的产品表: {f}")
    else:
        # 旧版 PANTS.json schema
        pt = mp.get("product_type", "")
        tpl = tpl_by_pt.get(pt)
        if not tpl:
            add("WARN", pt or "ROOT", "TPL_MISSING", f"未找到 {pt} 对应空白模板")
        else:
            valid_nodes = {n["full"] for n in tpl["nodes"] if n["in_valid"]}
            for a_item in mp.get("audience", []):
                for nd in a_item.get("nodes", []):
                    if valid_nodes and nd not in valid_nodes:
                        add("BLOCKER", f"{pt}/{a_item.get('prefix')}", "INVALID_NODE",
                            f"节点不在 {tpl['file']} 合法节点池内: {nd}")
            mv = tpl["valid"].get("Material")
            if mv:
                bad_m = sorted({v for v in (mp.get("material_map") or {}).values() if v not in mv})
                if bad_m:
                    add("BLOCKER", pt, "MAT_MAP_INVALID", f"material_map 含枚举外值: {bad_m}")

    return issues


def render_markdown(batch, tpl_dir, data_dir, tpls, recs, map_path, map_issues, top_k):
    lines = [
        f"# {batch} 类目节点与模板复用清单",
        "",
        f"- 空白模板目录：`{tpl_dir}`（解析 {len(tpls)} 份）",
        f"- 产品表目录：`{data_dir}`（识别 {len(recs)} 个「表×分类」分组）",
    ]
    if map_path:
        cnt = collections.Counter(x["level"] for x in map_issues)
        lines.append(f"- Mapping 体检：`{Path(map_path).name}`（BLOCKER {cnt.get('BLOCKER', 0)} / WARN {cnt.get('WARN', 0)} / INFO {cnt.get('INFO', 0)}）")

    # 1. 模板复用分组总览
    reuse = collections.defaultdict(list)
    for r in recs:
        key = r["best"]["tpl_file"] if r["best"] else "未匹配"
        reuse[key].append(r)

    lines += ["", "## 1. 模板复用分组", "", "| 模板文件 | product_type | 合并产品表 | 覆盖分类 | 父体 / 子体 | 推荐主节点数 |", "|---|---|---|---|---|---|"]
    for tpl_name in sorted(reuse):
        items = reuse[tpl_name]
        pt = items[0]["best"]["product_type"] if items[0]["best"] else "-"
        tables = sorted({x["file"] for x in items})
        cats = sorted({x["cat"] for x in items})
        p_sum = sum(x["parents"] for x in items)
        c_sum = sum(x["children"] for x in items)
        node_ids = sorted({x["best"]["node_id"] for x in items if x["best"] and x["best"]["node_id"]})
        lines.append(f"| `{tpl_name}` | `{pt}` | {' + '.join(tables)} | {', '.join(cats)} | {p_sum} 父 / {c_sum} 子 | {len(node_ids)} 个 |")

    # 2. 分类 → 推荐 Browse Node ID
    lines += ["", "## 2. 分类推荐节点清单", "", "| 产品表 | 分类 | 父/子 | 受众 | 推荐模板 | Browse Node ID | 推荐节点路径（原样取自模板） | 置信度 | 得分/依据 |", "|---|---|---|---|---|---|---|---|---|"]
    for r in recs:
        b = r["best"]
        if b:
            lines.append(
                f"| `{r['file']}` | `{r['cat']}` | {r['parents']}/{r['children']} | {r['audience']} "
                f"| `{b['tpl_file']}` | `{b['node_id']}` | {b['full']} | {r['confidence']} | {b['score']}（{', '.join(b['reasons'][:3])}） |"
            )
        else:
            lines.append(f"| `{r['file']}` | `{r['cat']}` | {r['parents']}/{r['children']} | {r['audience']} | - | - | 未匹配 | 低置信(待人工确认) | - |")

    # 3. Top-K 备选节点明细
    lines += ["", f"## 3. 各分类 Top-{top_k} 候选节点", ""]
    for r in recs:
        lines.append(f"### `{r['file']}` / `{r['cat']}`（{r['parents']} 父 / {r['children']} 子，{r['rule_hit']}）")
        if r["sample_name"] or r["sample_title"]:
            lines.append(f"- 样例：{r['sample_name']} | `{r['sample_title']}`")
        for idx, c in enumerate(r["top_k"], 1):
            src_tag = "Gültige Werte" if c["in_valid"] else "Daten durchsuchen"
            lines.append(
                f"  {idx}. `[{c['product_type']}]` **`{c['node_id']}`** {c['full']} "
                f"— 分数 `{c['score']}` | {src_tag} | {', '.join(c['reasons']) or '通用匹配'}"
            )
        lines.append("")

    # 4. 空白模板节点池摘要
    lines += ["## 4. 空白模板解析摘要", "", "| 模板 | product_type | 合法节点数(Valid Values) | 总节点数(含 Browse Data) | 尺码组前缀 |", "|---|---|---|---|---|"]
    for t in tpls:
        nv = sum(1 for n in t["nodes"] if n["in_valid"])
        lines.append(f"| `{t['file']}` | `{t['product_type']}` | {nv} | {len(t['nodes'])} | `{', '.join(t['size_prefixes']) or '-'}` |")

    # 5. Mapping 体检
    if map_path:
        lines += ["", f"## 5. Mapping 体检（`{Path(map_path).name}`）", ""]
        if not map_issues:
            lines.append("- ✅ 未发现缺失/非法节点或枚举外值。")
        else:
            lines += ["| 级别 | 范围 | 代码 | 说明 |", "|---|---|---|---|"]
            for x in sorted(map_issues, key=lambda i: ({"BLOCKER": 0, "WARN": 1, "INFO": 2}.get(i["level"], 9), i["scope"], i["code"])):
                lines.append(f"| {x['level']} | `{x['scope']}` | `{x['code']}` | {x['msg']} |")
    lines.append("")
    return "\n".join(lines)


def main():
    ap = argparse.ArgumentParser(description="Step 4.6 自动化：解析空白模板节点池、推荐 Browse Node ID 与模板复用分组")
    ap.add_argument("--tpl-dir", default="", help="空白模板目录（*.xlsm）")
    ap.add_argument("--tpl", action="append", default=[], help="指定单个空白模板路径（可多次给）")
    ap.add_argument("--data-dir", default="", help="产品表目录（product_*.xlsx）")
    ap.add_argument("--data", action="append", default=[], help="指定单个产品表路径（可多次给）")
    ap.add_argument("--mapping", default="", help="可选：待体检的 config/mappings/*.json")
    ap.add_argument("--batch", default="", help="批次名（默认取数据目录上级名）")
    ap.add_argument("--out", default="", help="输出 Markdown 路径（默认 <data-dir>/<批次>_类目节点清单.md）")
    ap.add_argument("--json", dest="json_out", default="", help="可选：同步输出 JSON 路径")
    ap.add_argument("--top-k", type=int, default=5, help="每分类保留前 K 个候选节点（默认 5）")
    ap.add_argument("--site", default="", help="站点代码（DE/US/UK/FR/IT/ES/JP/CA/AU，默认读 口径.yaml）")
    a = ap.parse_args()
    site_code = get_site_code(explicit=a.site or None)

    tpl_paths = [os.path.abspath(p) for p in a.tpl]
    if a.tpl_dir:
        tpl_paths += sorted(
            p for p in glob.glob(os.path.join(os.path.abspath(a.tpl_dir), "*.xlsm"))
            if not os.path.basename(p).startswith("~$") and "POSITIVE_CONTROL" not in os.path.basename(p)
        )
    tpl_paths = list(dict.fromkeys(tpl_paths))
    if not tpl_paths:
        raise SystemExit("未找到空白 .xlsm 模板（请传 --tpl-dir 或 --tpl）")

    data_paths = [os.path.abspath(p) for p in a.data]
    if a.data_dir:
        data_paths += sorted(
            p for p in glob.glob(os.path.join(os.path.abspath(a.data_dir), "product_*.xlsx"))
            if not os.path.basename(p).startswith("~$")
            and not any(tok in os.path.basename(p) for tok in SKIP_TABLE_TOKENS)
        )
    data_paths = list(dict.fromkeys(data_paths))
    if not data_paths:
        raise SystemExit("未找到产品表 .xlsx（请传 --data-dir 或 --data）")

    batch = a.batch or (Path(a.data_dir).resolve().parent.name if a.data_dir else Path(data_paths[0]).parent.name)
    out_md = Path(a.out) if a.out else (Path(a.data_dir or Path(data_paths[0]).parent) / f"{batch}_类目节点清单.md")

    tpls = [parse_template(p, site=site_code) for p in tpl_paths]
    groups = []
    for dp in data_paths:
        groups.extend(parse_product_table(dp, site=site_code))
    if not groups:
        raise SystemExit("产品表里未读取到任何有效分类行")

    recs = [recommend_for_group(g, tpls, top_k=max(1, a.top_k)) for g in groups]
    map_issues = []
    if a.mapping:
        map_issues = check_mapping(a.mapping, tpls, a.data_dir, groups)

    md = render_markdown(batch, a.tpl_dir or os.path.dirname(tpl_paths[0]),
                         a.data_dir or os.path.dirname(data_paths[0]),
                         tpls, recs, a.mapping, map_issues, max(1, a.top_k))
    out_md.parent.mkdir(parents=True, exist_ok=True)
    out_md.write_text(md, encoding="utf-8")

    if a.json_out:
        jp = Path(a.json_out)
        jp.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "batch": batch,
            "templates": [{"file": t["file"], "product_type": t["product_type"],
                           "valid_nodes": sum(1 for n in t["nodes"] if n["in_valid"]),
                           "total_nodes": len(t["nodes"]), "size_prefixes": t["size_prefixes"]} for t in tpls],
            "recommendations": recs,
            "mapping_issues": map_issues,
        }
        jp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    reuse_cnt = len({r["best"]["tpl_file"] for r in recs if r["best"]})
    low_cnt = sum(1 for r in recs if "低置信" in r["confidence"])
    m_blocker = sum(1 for x in map_issues if x["level"] == "BLOCKER")
    print(f"[nodes] 模板 {len(tpls)} 份 / 分组 {len(recs)} 个 / 复用分组 {reuse_cnt} 组 / 低置信待确认 {low_cnt} 个")
    for r in recs:
        b = r["best"]
        print(f"  - {r['file']} [{r['cat']}] ({r['parents']}父/{r['children']}子) -> "
              f"{b['tpl_file']} | {b['node_id']} | {b['full']} [{r['confidence']}]")
    if a.mapping:
        print(f"[nodes] mapping 体检: BLOCKER={m_blocker} / 总计 {len(map_issues)} 条")
    print(f"[nodes] 输出: {out_md}")
    if a.json_out:
        print(f"[nodes] JSON: {a.json_out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
