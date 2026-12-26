#!/usr/bin/env python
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

try:
    import openpyxl
except ImportError:
    sys.exit("需要 openpyxl")


SKIP_TABLE_TOKENS = ("_备份_", "ImportSkuMap", "预检报告", "错误汇总", "交付门禁")

# 双语品类语义词典：(识别关键词列表, 节点正向词列表, 推荐 product_type 偏好列表, 节点负向词列表)
CATEGORY_RULES = [
    {
        "name": "长裤/阔腿裤/休闲裤",
        "src_kw": ("阔腿裤", "直筒裤", "长裤", "哈伦裤", "西装裤", "休闲裤", "灯芯绒裤",
                   "运动裤", "卫裤", "工装裤", "喇叭裤", "palazzo", "hose", "hosen", "pants",
                   "bootcut", "jogginghose", "cargo", "chino"),
        "node_pos": ("hosen", "hose", "cargo", "jogging", "jeans", "stoffhosen"),
        "node_neg": ("radfahren", "kricket", "baseball", "softball", "hockey", "reiten",
                     "fußball", "golf", "tennis", "ski", "snowboard", "wandern", "schwimmen",
                     "bademode", "umstandsmode", "trachten", "unterwäsche", "schlafanzüge",
                     "strumpfhosen", "leggings", "shorts", "lätze", "regen", "arbeit"),
        "pt_pref": ("PANTS",),
    },
    {
        "name": "短裤",
        "src_kw": ("短裤", "五分裤", "热裤", "shorts", "bermuda"),
        "node_pos": ("shorts", "bermuda", "capris"),
        "node_neg": ("radfahren", "bademode", "unterwäsche", "fußball", "golf", "schwimmen"),
        "pt_pref": ("SHORTS", "PANTS"),
    },
    {
        "name": "打底裤/紧身裤",
        "src_kw": ("打底裤", "瑜伽裤", "紧身裤", "leggings", "tights"),
        "node_pos": ("leggings", "hosen"),
        "node_neg": ("radfahren", "schwimmen", "umstandsmode"),
        "pt_pref": ("PANTS",),
    },
    {
        "name": "半身裙",
        "src_kw": ("半身裙", "包臀裙", "百褶裙", "短裙", "长裙", "裙子", "minirock", "maxirock",
                   "midirock", "abendrock", "rock", "röcke", "skirt"),
        "node_pos": ("röcke", "rock", "minirock"),
        "node_neg": ("tennis", "golf", "hockey", "kricket", "bademode", "kostüm", "dirndl",
                     "umstandsmode", "kleid", "strumpfhose", "petti"),
        "pt_pref": ("SKIRT",),
    },
    {
        "name": "连衣裙",
        "src_kw": ("连衣裙", "晚礼服", "礼服裙", "长款裙", "kleid", "abendkleid", "dress"),
        "node_pos": ("kleider", "abendkleider", "cocktailkleider", "freizeitkleider"),
        "node_neg": ("tennis", "eiskunstlauf", "bademode", "kostüm", "umstandsmode", "dirndl"),
        "pt_pref": ("DRESS",),
    },
    {
        "name": "背心/吊带/无袖上衣",
        "src_kw": ("背心", "吊带", "无袖", "挂脖", "抹胸", "tanktop", "tank", "trägertop",
                   "trägershirt", "cami", "ärmellos", "neckholder", "top"),
        "node_pos": ("tanktops", "träger-tops", "trägertops", "tops"),
        "node_neg": ("radfahren", "fußball", "basketball", "unterwäsche", "unterhemden",
                     "bademode", "schlafanzug", "umstandsmode", "sport-bh", "bh"),
        "pt_pref": ("SHIRT", "TOP"),
    },
    {
        "name": "开衫/针织衫/毛衣",
        "src_kw": ("开衫", "针织开衫", "毛衣", "针织衫", "套头衫", "cardigan", "strickjacke",
                   "pullover", "sweater", "strick"),
        "node_pos": ("strickjacken", "pullover & strickjacken", "pullover", "cardigan"),
        "node_neg": ("golf", "tennis", "kricket", "umstandsmode", "trachten", "weihnacht",
                     "kostüm", "hund"),
        "pt_pref": ("SWEATER",),
    },
    {
        "name": "卫衣/帽衫",
        "src_kw": ("卫衣", "连帽衫", "帽衫", "hoodie", "sweatshirt"),
        "node_pos": ("sweatshirts", "hoodies", "kapuzenpullover", "pullover"),
        "node_neg": ("fußball", "basketball", "rugby", "golf", "tennis", "umstandsmode"),
        "pt_pref": ("SWEATER", "SWEATSHIRT"),
    },
    {
        "name": "衬衫/长袖上衣/T恤",
        "src_kw": ("上衣", "衬衫", "长袖", "短袖", "衬衣", "罩衫", "雪纺衫", "T恤", "t恤",
                   "bluse", "blusen", "tunika", "tuniken", "t-shirt", "shirt", "oberteil",
                   "langarm", "polo", "hemd"),
        "node_pos": ("blusen", "tuniken", "t-shirts", "tops, t-shirts & blusen", "hemden", "poloshirts"),
        "node_neg": ("radfahren", "fußball", "rugby", "basketball", "baseball", "kricket",
                     "hockey", "tennis", "golf", "reiten", "ski", "bademode", "unterwäsche",
                     "unterhemden", "schlafanzug", "umstandsmode", "trachten", "arbeit", "kostüm"),
        "pt_pref": ("SHIRT",),
    },
    {
        "name": "外套/夹克/西装外套",
        "src_kw": ("外套", "夹克", "大衣", "风衣", "西装", "皮衣", "羽绒", "棉服", "马甲",
                   "jacke", "mantel", "blazer", "weste", "jacket", "coat"),
        "node_pos": ("jacken", "mäntel", "blazer", "westen", "oberbekleidung"),
        "node_neg": ("ski", "snowboard", "radfahren", "fußball", "regen", "arbeit", "schwimm"),
        "pt_pref": ("COAT", "JACKET", "BLAZER", "OUTERWEAR"),
    },
]

AUDIENCE_RULES = [
    ("baby", ("baby", "婴儿", "宝宝", "新生儿", "monate"), ("baby",), ("herren", "damen")),
    ("mädchen", ("mädchen", "女童", "女孩", "girl", "girls"), ("mädchen",), ("herren", "jungen", "damen")),
    ("jungen", ("jungen", "男童", "男孩", "boy", "boys"), ("jungen",), ("herren", "mädchen", "damen")),
    ("kinder", ("kinder", "儿童", "童装", "kids"), ("mädchen", "jungen", "kinder", "unisex kinder"), ("herren", "damen")),
    ("damen", ("damen", "女士", "女装", "女款", "women", "woman", "frau", "frauen"), ("damen",), ("herren", "jungen", "baby")),
    ("herren", ("herren", "男士", "男装", "男款", "men", "man", "mann"), ("herren",), ("damen", "mädchen", "baby")),
]

GLOBAL_NODE_NEG = (
    "erotik", "fetisch", "leder & latex", "sexspielzeug", "drogerie & körperpflege",
    "reitsport", "trachten", "dirndl", "kostüme", "fasching", "karneval",
    "umstandsmode", "bademode", "strandmode", "unterwäsche", "schlafanzüge",
    "arbeitskleidung", "sicherheitskleidung",
)


def norm(v):
    return re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ")).strip()


def norm_api(a):
    return re.sub(r"\[[^\]]*\]", "", str(a or "")).strip()


def parse_node_full(text):
    """'Fashion > Damen > Hosen (1981874031)' -> (id, path, full)."""
    s = norm(text)
    m = re.match(r"^(.*?)\s*\((\d{5,})\)\s*$", s)
    if m:
        return m.group(2), m.group(1).strip(), s
    return "", s, s


def tokenize(text):
    return [w for w in re.findall(r"[a-zA-ZäöüÄÖÜß0-9]+", (text or "").lower()) if len(w) >= 2]


def parse_template(path):
    """解析空白 .xlsm 模板：product_type、节点池、枚举表、尺码组前缀。"""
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

    if "Vorlage" in wb.sheetnames:
        rows = list(wb["Vorlage"].iter_rows(min_row=1, max_row=6, values_only=True))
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
    if "Gültige Werte" in wb.sheetnames or "Gueltige Werte" in wb.sheetnames:
        gn = "Gültige Werte" if "Gültige Werte" in wb.sheetnames else "Gueltige Werte"
        for row in wb[gn].iter_rows(values_only=True):
            if len(row) < 2 or not row[1]:
                continue
            raw_key = norm(row[1])
            vals = [norm(x) for x in row[2:] if x not in (None, "")]
            if not vals:
                continue
            m_pt = re.search(r"\[\s*([A-Z0-9_]+)\s*\]", raw_key)
            if m_pt and ("Stöbern-Kategorie" in raw_key or "Stoebern-Kategorie" in raw_key):
                info["product_type"] = m_pt.group(1)
            label_key = raw_key.split(" - [")[0].strip()
            info["valid"].setdefault(label_key, set()).update(vals)
            info["valid_by_key"].setdefault(raw_key, set()).update(vals)
            if "Stöbern-Kategorie" in label_key or "Stoebern-Kategorie" in label_key:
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

    if "Daten durchsuchen" in wb.sheetnames:
        for i, row in enumerate(wb["Daten durchsuchen"].iter_rows(values_only=True)):
            if not row or len(row) < 2:
                continue
            c0, c1 = norm(row[0]), norm(row[1])
            if i == 0 and ("browse" in c0.lower() or "pfad" in c1.lower()):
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


def parse_product_table(path):
    """按 (表名, 分类) 聚合产品信息。"""
    p = Path(path)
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
            tt = g(r, "德语标题")
            kw = g(r, "关键词")
            if nm and nm not in rec["names"] and len(rec["names"]) < 10:
                rec["names"].append(nm)
            if tt and tt not in rec["titles"] and len(rec["titles"]) < 10:
                rec["titles"].append(tt)
            if kw and kw not in rec["keywords"] and len(rec["keywords"]) < 10:
                rec["keywords"].append(kw)
        else:
            if "," in g(r, "亚马逊德国站颜色") or "," in g(r, "尺寸"):
                rec["skipped_shell"] += 1
            else:
                rec["children"] += 1

    wb.close()
    return list(groups.values())


def _kw_in_text(kw, text_low):
    """ASCII 英文/德文词按词边界匹配，防止 'men' 误命中 'damen'、'top' 误命中 'stop'。"""
    kl = kw.lower()
    if re.fullmatch(r"[a-zäöüß0-9\- ]+", kl):
        return bool(re.search(r"(?<![a-zäöüß0-9])" + re.escape(kl) + r"(?![a-zäöüß0-9])", text_low))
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
        matched = [k for k in rule["src_kw"] if _kw_in_text(k, text_low)]
        if matched:
            weight = sum(len(k) for k in matched)
            hits.append((rule, matched, weight))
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
    if "bekleidung" in pl and "bekleidung" not in leaf:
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
                (("Abteilungsname", "Zielabteilung", "Abteilung"), "department", opt("department")),
                (("Geschlecht", "Zielgeschlecht"), "target_gender", opt("target_gender")),
                (("Altersgruppe (Beschreibung)", "Altersbereich"), "age_range_description", opt("age_range_description")),
                (("Konformität – Altersbereich",), "compliance_age_range", opt("compliance_age_range")),
                (("Lifestyle", "Lebensstil"), "lifestyle", opt("lifestyle")),
                (("Stil",), "style", opt("style")),
                (("Passformtyp", "Passform"), "fit_type", opt("fit_type")),
                (("Sondergröße", "Sondergrößentyp"), "special_size_type", opt("special_size_type")),
                (("Pflegehinweise", "Pflegeanleitung"), "care_instructions", opt("care_instructions")),
                (("Muster",), "pattern", opt("pattern")),
                (("Außenmaterial",), "outer_material_default", opt("outer_material_default")),
                (("Besondere Eigenschaften",), "special_feature", opt("special_feature")),
                (("Futtermaterial", "Futter", "Innenmaterial"), "lining_material", opt("lining_material")),
                (("Wasserfestigkeitsgrenze", "Wasserbeständigkeitsgrad"), "water_resistance_level", opt("water_resistance_level")),
                (("Sitz",), "rise_style", opt("rise_style")),
            ]
            for labs, fname, val in checks:
                _chk_enum(tpl, pt, labs, fname, val)

            it_def = prof.get("item_type")
            if isinstance(it_def, dict):
                for ck, iv in it_def.items():
                    _chk_enum(tpl, pt, ("Artikeltyp – Name", "Artikeltypname", "Produkttypname"), f"item_type[{ck}]", iv)
            else:
                _chk_enum(tpl, pt, ("Artikeltyp – Name", "Artikeltypname", "Produkttypname"), "item_type", it_def)

            # 映射表值合法性（fam_map / mat_map / size_map）
            fam_map = prof.get("fam_map") or common.get("fam_map") or {}
            mat_map = prof.get("mat_map") or common.get("mat_map") or {}
            size_map = prof.get("size_map") or common.get("size_map") or {}
            fv = tpl["valid"].get("Farbzuordnung")
            if fv:
                bad_f = sorted({v for v in fam_map.values() if v not in fv})
                if bad_f:
                    add("WARN", pt, "FAM_MAP_INVALID", f"fam_map 含模板枚举外色系: {bad_f[:8]}")
            mv = tpl["valid"].get("Material")
            if mv:
                bad_m = sorted({v for v in mat_map.values() if v not in mv})
                if bad_m:
                    add("BLOCKER", pt, "MAT_MAP_INVALID", f"mat_map 含模板枚举外材质: {bad_m[:8]}")
            sv = tpl["valid"].get("Bekleidungsgröße")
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
    lines += ["## 4. 空白模板解析摘要", "", "| 模板 | product_type | 合法节点数(Gültige Werte) | 总节点数(含 Daten durchsuchen) | 尺码组前缀 |", "|---|---|---|---|---|"]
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
    a = ap.parse_args()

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

    tpls = [parse_template(p) for p in tpl_paths]
    groups = []
    for dp in data_paths:
        groups.extend(parse_product_table(dp))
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
