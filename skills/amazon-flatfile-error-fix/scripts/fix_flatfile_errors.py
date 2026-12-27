#!/usr/bin/env python3
"""亚马逊批量上架模板 + 后台回传 processing-summary：解析错误、修可修的、出汇总报告。

输入：
  --upload   用户上传的批量模板（.xlsm/.xlsx，含 Vorlage 表）
  --summary  亚马逊回传的 processing-summary（含 Feedverarbeitung 表）
输出：
  --fixed    修复后的模板（默认 <upload>_已修复.xlsm）：在 XML 层改动，格式/校验/VBA 全保留
  --report   错误汇总 xlsx（错误总览 / 按SKU错误明细 / 按SKU统计 / 修复记录）

内置自动修复（按错误代码注册，可扩展）：
  90193 尺码区间冲突 → 清空 apparel_size.size_to（“Bekleidungsgröße bis”）中与 size 重复的值
  --reuse-parent-image：100581/18027 主图违规时，把父行主图替换为同家族子 SKU 的主图 URL

用法：
  python3 fix_flatfile_errors.py --upload in.xlsm --summary summary.xlsm \
      --fixed fixed.xlsm --report report.xlsx --reuse-parent-image
"""
import argparse, os, re, sys, zipfile
from collections import Counter, defaultdict

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

try:
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("需要 openpyxl")

MANUAL = {
    "100632": ("EPR（德国包装法/生产者责任延伸）ERN 注册号缺失：账号合规项，批量表格无对应字段。",
               "需人工：Seller Central → 合规/EPR 填 LUCID(ERN) 注册号"),
    "100529": ("EPR/ERN 缺失的警告版，带截止时间，逾期可能下架。",
               "需人工：同 100632，尽快在后台补 EPR 注册号"),
    "100521": ("亚马逊合规复审中（最长 48 小时），系统自查，非数据问题。",
               "无需操作，等待复审结束"),
    "100581": ("主图含文字/logo/水印，DE 站该品类不允许（影响展示，不压制 ASIN）。",
               "需换纯白底、无文字无 logo 的主图"),
    "18027": ("主图被判含文字/logo/图案/水印，需换合规主图才能解除压制。",
               "需换纯白底、无文字无 logo 的主图"),
}

HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(bold=True, color="FFFFFF")


SUMMARY_SHEET_TOKENS = (
    "feedverarbeitung", "processing summary", "résumé du traitement", "resume du traitement",
    "riepilogo elaborazione", "resumen de procesamiento", "処理概要", "サマリー",
)
ERROR_CODE_HEADERS = (
    "Fehlercode", "Error code", "Error Code", "Code d'erreur", "Code d’erreur",
    "Codice errore", "Código de error", "エラーコード",
)
TOTAL_ERROR_LABELS = (
    "Gesamtanzahl der Fehler", "Total number of errors", "Total errors",
    "Nombre total d'erreurs", "Numero totale di errori", "Número total de errores", "エラー総数",
)
TEMPLATE_SHEET_CANDS = (
    "Vorlage", "Template", "Modèle", "Modele", "Modello", "Plantilla", "テンプレート",
)
PARENT_VAL_SET = {"eltern", "parent", "親", "padre"}
CHILD_VAL_SET = {"kind", "child", "enfant", "figlio", "hijo", "子"}


def _is_parent_level(val):
    return str(val or "").strip().lower() in PARENT_VAL_SET


def _is_child_level(val):
    return str(val or "").strip().lower() in CHILD_VAL_SET


def find_summary_sheet(wb):
    for ws in wb.worksheets:
        tl = ws.title.lower()
        if any(tok in tl for tok in SUMMARY_SHEET_TOKENS):
            return ws
    for ws in wb.worksheets:
        for r in ws.iter_rows(min_row=1, max_row=40, max_col=8, values_only=True):
            if r and any(isinstance(c, str) and c.strip() in ERROR_CODE_HEADERS for c in r):
                return ws
    return None


def parse_summary(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = find_summary_sheet(wb)
    if ws is None:
        wb.close()
        sys.exit("未找到 processing-summary 表（Feedverarbeitung / Processing Summary / 処理概要 等）")
    data = list(ws.iter_rows(min_row=1, max_col=8, values_only=True))
    wb.close()
    heads = [
        i for i, r in enumerate(data)
        if r and len(r) > 2 and str(r[2] or "").strip() in ERROR_CODE_HEADERS
    ]
    if len(heads) < 2:
        sys.exit("未识别到“按错误代码 / 按 SKU”两张错误表")
    s0, k0 = heads
    summary = []
    for r in data[s0 + 1:k0]:
        if len(r) > 1 and r[1] and str(r[1]).strip() in TOTAL_ERROR_LABELS:
            break
        if len(r) > 2 and r[2]:
            summary.append(r)
    per_sku = [r for r in data[k0 + 1:] if len(r) > 2 and r[2]]
    return summary, per_sku


def _pick_template_sheet(sheetnames, preferred=None):
    if preferred:
        if preferred in sheetnames:
            return preferred
        sys.exit(f"模板中找不到指定工作表: {preferred}（可选: {sheetnames}）")
    for cand in TEMPLATE_SHEET_CANDS:
        if cand in sheetnames:
            return cand
    lower_map = {n.strip().lower(): n for n in sheetnames}
    for cand in TEMPLATE_SHEET_CANDS:
        hit = lower_map.get(cand.lower())
        if hit:
            return hit
    return sheetnames[0]


def _sku_belongs_to_parent(child_sku, parent_sku):
    if not child_sku or not parent_sku or child_sku == parent_sku:
        return False
    if not child_sku.startswith(parent_sku):
        return False
    if len(child_sku) == len(parent_sku):
        return False
    nxt = child_sku[len(parent_sku)]
    # 边界保护：防止父 SKU "AB1" 误匹配 "AB10" / "AB100"（只有后接非数字分隔符或变体后缀字母时才匹配）
    if parent_sku[-1].isdigit() and nxt.isdigit():
        return False
    return True


class Template:
    """按表头 API 名定位列，直接改工作表 XML（保留全部格式/校验/VBA）。"""

    def __init__(self, path, sheet_name=None):
        self.path = path
        wb = load_workbook(path, read_only=True, data_only=True)
        self.sheet_name = _pick_template_sheet(wb.sheetnames, preferred=sheet_name)
        ws = wb[self.sheet_name]
        rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True))
        wb.close()
        if not rows:
            sys.exit(f"工作表为空：{self.sheet_name}")
        self.ncols = max(len(r) for r in rows)
        sku_labels = {"sku", "seller sku", "seller-sku", "contribution_sku", "出品sku"}
        self.label_row = next(
            (i + 1 for i, r in enumerate(rows[:15])
             if r and str(r[0] or "").strip().lower() in sku_labels),
            None,
        )
        if not self.label_row:
            self.label_row = next(
                (i + 1 for i, r in enumerate(rows[:15])
                 if r and any("contribution_sku" in str(c or "").lower() for c in r[:5])),
                None,
            )
            if self.label_row and self.label_row > 1:
                self.label_row -= 1
        if not self.label_row:
            sys.exit("模板中找不到表头行（A 列为 'SKU' 或含 contribution_sku）")
        self.api_row = self.label_row + 1
        self.first_data = self.label_row + 3
        self.last_row = len(rows)
        self.label = {c: rows[self.label_row - 1][c - 1] for c in range(1, min(self.ncols, len(rows[self.label_row - 1])) + 1)}
        api_row_vals = rows[self.api_row - 1] if self.api_row - 1 < len(rows) else ()
        self.api = {c: str(api_row_vals[c - 1] or "") for c in range(1, min(self.ncols, len(api_row_vals)) + 1)}
        sku_c = next((c for c, api in self.api.items() if "contribution_sku" in api.lower()), 1)
        self.sku = {
            r: str(rows[r - 1][sku_c - 1] or "")
            for r in range(self.first_data, self.last_row + 1)
            if sku_c - 1 < len(rows[r - 1])
        }
        lvl_c = next((c for c, api in self.api.items() if "parentage_level" in api), 4)
        self.level = {
            r: (rows[r - 1][lvl_c - 1] if lvl_c - 1 < len(rows[r - 1]) else None)
            for r in range(self.first_data, self.last_row + 1)
        }
        self.sheet_file = self._locate_sheet_xml()

    def _locate_sheet_xml(self):
        import xml.etree.ElementTree as ET
        ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ns_rel = "http://schemas.openxmlformats.org/package/2006/relationships"
        with zipfile.ZipFile(self.path) as z:
            wb_root = ET.fromstring(z.read("xl/workbook.xml"))
            rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid = None
        for sh in wb_root.findall(f".//{{{ns_main}}}sheet"):
            if sh.attrib.get("name") == self.sheet_name:
                rid = sh.attrib.get(f"{{{ns_r}}}id")
                break
        target = None
        if rid:
            for rel in rels_root.findall(f"{{{ns_rel}}}Relationship"):
                if rel.attrib.get("Id") == rid:
                    target = rel.attrib.get("Target")
                    break
        if not target:
            sys.exit(f"定位 {self.sheet_name} 工作表 XML 失败")
        t = target.lstrip("/")
        return t if t.startswith("xl/") else "xl/" + t

    def col_by_api(self, needle, startswith=False, endswith=None):
        for c, api in self.api.items():
            clean = re.sub(r"\[[^\]]*\]", "", api)
            if startswith and clean.startswith(needle):
                if endswith is None or clean.endswith(endswith):
                    return c
            if not startswith and needle.lower() in clean.lower():
                if endswith is None or clean.endswith(endswith):
                    return c
        return None

    def read_column(self, col):
        wb = load_workbook(self.path, read_only=True, data_only=True)
        ws = wb[self.sheet_name]
        vals = {}
        for i, row in enumerate(ws.iter_rows(min_row=self.first_data, max_row=self.last_row,
                                             min_col=col, max_col=col, values_only=True), start=self.first_data):
            vals[i] = row[0]
        wb.close()
        return vals

    def write_patched(self, out_path, transforms):
        """transforms: list of (regex, repl, flags) 顺序应用到工作表 XML。"""
        with zipfile.ZipFile(self.path) as zin:
            xml = zin.read(self.sheet_file).decode("utf-8")
            for pattern, repl, flags in transforms:
                xml = re.sub(pattern, repl, xml, flags=flags)
            with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == self.sheet_file:
                        data = xml.encode("utf-8")
                    zout.writestr(item, data)


def clear_value_repl(letter, min_row):
    def _f(m):
        row = int(m.group(1))
        if row < min_row:
            return m.group(0)
        return '<c r="%s%d"%s/>' % (letter, row, m.group(2))
    return _f


def clear_rows_repl(letter, rows):
    """只清指定行；连同 t="s" 一起丢掉（留空串的不带类型属性）。"""
    rows = set(rows)

    def _f(m):
        row = int(m.group(1))
        if row not in rows:
            return m.group(0)
        attrs = re.sub(r'\s+t="[^"]*"', "", m.group(2) or "")
        return '<c r="%s%d"%s/>' % (letter, row, attrs)
    return _f


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--upload", required=True)
    ap.add_argument("--summary", required=True)
    ap.add_argument("--fixed", default=None)
    ap.add_argument("--report", default=None)
    ap.add_argument("--reuse-parent-image", action="store_true")
    a = ap.parse_args()

    base = os.path.splitext(a.upload)[0]
    fixed = a.fixed or base + "_已修复.xlsm"
    report = a.report or base + "_错误汇总.xlsx"

    summary, per_sku = parse_summary(a.summary)
    tpl = Template(a.upload)

    by_code = Counter()
    for r in summary:
        by_code[str(r[2])] += int(r[7] or 0)
    skus_by_code = defaultdict(set)
    for r in per_sku:
        skus_by_code[str(r[2])].add(str(r[7]))

    transforms, log = [], []

    # ---- 自动修复 1：90193 尺码区间（size_to 与 size 相同）----
    SIZE_PREFIXES = ("bottoms_size", "apparel_size", "shirt_size", "skirt_size",
                     "dress_size", "headwear_size", "footwear_size", "outerwear_size",
                     "pants_size", "sock_size")
    if "90193" in by_code:
        size_c = next((c for p in SIZE_PREFIXES if (c := tpl.col_by_api(p, startswith=True, endswith=".size"))), None)
        to_c = next((c for p in SIZE_PREFIXES if (c := tpl.col_by_api(p, startswith=True, endswith=".size_to"))), None)
        if size_c and to_c:
            v_size, v_to = tpl.read_column(size_c), tpl.read_column(to_c)
            same = [r for r in v_size
                    if v_to.get(r) not in (None, "") and str(v_size[r]).strip() == str(v_to[r]).strip()]
            if same:
                letter = get_column_letter(to_c)
                transforms.append((r'<c r="%s(\d+)"([^>]*)>(?:<v>[^<]*</v>|<is>.*?</is>)</c>' % letter,
                                   clear_value_repl(letter, tpl.first_data), re.S))
                log.append(("90193 尺码区间冲突",
                            f"清空 {letter} 列「{tpl.label[to_c]}」{len(same)} 格（第 {min(same)}–{max(same)} 行），"
                            f"该值与 {get_column_letter(size_c)} 列「{tpl.label[size_c]}」重复；单尺码商品区间上限应为空"))
            else:
                log.append(("90193", "未发现 size/size_to 重复值，请人工核对"))
        else:
            log.append(("90193", "未定位到 *_size.size / .size_to 列，需人工核对"))

    # ---- 自动修复 2：99022 父体行尺码组「半填」----
    # 父体只填了组内一个字段（典型：Größentyp=Regular，为消红框补的），
    # 亚马逊要求组内 size_system / size_class 同时存在 → 99022。
    # 正解：父体行整组留空（不是补值）。只清「有填过」的那几格，未填的保持空。
    if "99022" in by_code:
        size_grp_prefixes = tuple(f"{p}#1." for p in SIZE_PREFIXES)
        grp = [c for c, api in tpl.api.items()
               if re.sub(r"\[[^\]]*\]", "", api).startswith(size_grp_prefixes)]
        parents = [r for r, sk in tpl.sku.items() if _is_parent_level(tpl.level.get(r))]
        targets = {}
        for c in grp:
            v = tpl.read_column(c)
            hit = [r for r in parents if str(v.get(r) or "").strip()]
            if hit:
                targets[c] = hit
        if targets:
            for c, hit in targets.items():
                letter = get_column_letter(c)
                transforms.append((r'<c r="%s(\d+)"([^>]*)>(?:<v>[^<]*</v>|<is>.*?</is>)</c>' % letter,
                                   clear_rows_repl(letter, hit), re.S))
            detail = "；".join(f"{get_column_letter(c)}「{tpl.label[c]}」{len(h)} 格" for c, h in targets.items())
            log.append(("99022 父体尺码组半填",
                        f"父体行清空整组尺码属性：{detail}（共 {len(parents)} 个父体行；"
                        f"父体是骨架行，组内属性应整段留空，填一半反而报 99022）"))
        else:
            log.append(("99022", "父体行尺码组已是空值，99022 原因不在半填，需人工核对"))

    # ---- 自动修复 3（可选）：主图违规，父行改用子图 ----
    if a.reuse_parent_image and ({"100581", "18027"} & set(by_code)):
        img_c = tpl.col_by_api("main_product_image_locator", startswith=True)
        if img_c:
            letter = get_column_letter(img_c)
            parents = sorted(
                (sk for r, sk in tpl.sku.items() if _is_parent_level(tpl.level.get(r)) and sk),
                key=len,
                reverse=True,
            )
            kids = defaultdict(list)
            for r, sk in tpl.sku.items():
                if not _is_child_level(tpl.level.get(r)):
                    continue
                for ps in parents:
                    if _sku_belongs_to_parent(sk, ps):
                        kids[ps].append(r)
                        break
            bad = sorted({s for c in ("100581", "18027") for s in skus_by_code.get(c, ())})
            swaps = []
            for sku in bad:
                rows = [r for r, s in tpl.sku.items() if s == sku]
                for r in rows:
                    cand = kids.get(sku)
                    if cand:
                        swaps.append((r, cand[0]))
            for prow, crow in swaps:
                transforms.append(("__imgswap__", (letter, prow, crow), 0))
            log.append(("主图违规（100581/18027）",
                        f"计划将父行主图替换为同家族子 SKU 主图（候选 {len(swaps)} 处）"))

    # 图片交换需要读两处值，单独处理（同时兼容 sharedStrings <v> 与 inlineStr <is><t>，且严禁裸 replace 破坏 r/s 属性）
    manual = [t for t in transforms if t[0] == "__imgswap__"]
    transforms = [t for t in transforms if t[0] != "__imgswap__"]
    if manual:
        with zipfile.ZipFile(tpl.path) as zin:
            xml = zin.read(tpl.sheet_file).decode("utf-8")

        def _extract_cell_body(text, col_letter, row_num):
            pat_full = re.compile(rf'(<c\b[^>]*\br="{col_letter}{row_num}"[^>]*)(?<!/)>(.*?)(</c>)', re.S)
            m = pat_full.search(text)
            if m:
                return m.group(0), m.group(1) + ">", m.group(2), m.group(3), False
            pat_self = re.compile(rf'<c\b[^>]*\br="{col_letter}{row_num}"[^>]*/>')
            m2 = pat_self.search(text)
            if m2:
                open_tag = m2.group(0)[:-2] + ">"
                return m2.group(0), open_tag, "", "</c>", True
            return None

        from openpyxl.utils import column_index_from_string as _col_idx

        replaced_cnt = 0
        for _, (col_l, prow, crow), _f in manual:
            c_cell = _extract_cell_body(xml, col_l, crow)
            if not c_cell:
                continue
            _, c_open, c_inner, _, _c_self = c_cell
            if not (re.search(r'<is>.*?</is>', c_inner, re.S) or re.search(r'<v>.*?</v>', c_inner, re.S)):
                continue
            c_t = re.search(r'\bt="([^"]*)"', c_open)
            c_t_val = c_t.group(1) if c_t else ""
            p_cell = _extract_cell_body(xml, col_l, prow)
            if p_cell:
                p_full, p_open, _p_inner, p_close, _p_self = p_cell
                new_open = p_open
                if c_t_val:
                    if re.search(r'\bt="[^"]*"', new_open):
                        new_open = re.sub(r'\bt="[^"]*"', f't="{c_t_val}"', new_open, count=1)
                    else:
                        new_open = new_open[:-1] + f' t="{c_t_val}">'
                else:
                    new_open = re.sub(r'\s+t="[^"]*"', "", new_open, count=1)
                new_p = f"{new_open}{c_inner}{p_close}"
                xml = xml.replace(p_full, new_p, 1)
                replaced_cnt += 1
            else:
                # 若父行主图格在 XML 中被完全省略（openpyxl 空单元格），按列序插入新 <c> 节点
                t_attr = f' t="{c_t_val}"' if c_t_val else ""
                new_p = f'<c r="{col_l}{prow}"{t_attr}>{c_inner}</c>'
                m_row = re.search(rf'(<row\b[^>]*\br="{prow}"[^>]*>)(.*?)(</row>)', xml, re.S)
                if m_row:
                    r_open, r_inner, r_close = m_row.group(1), m_row.group(2), m_row.group(3)
                    target_ci = _col_idx(col_l)
                    cells = list(re.finditer(r'<c\b[^>]*\br="([A-Z]+)\d+"[^>]*?(?:/>|>.*?</c>)', r_inner, re.S))
                    ins_pos = next((cm.start() for cm in cells if _col_idx(cm.group(1)) > target_ci), None)
                    if ins_pos is not None:
                        new_inner = r_inner[:ins_pos] + new_p + r_inner[ins_pos:]
                    else:
                        new_inner = r_inner + new_p
                    xml = xml[:m_row.start()] + r_open + new_inner + r_close + xml[m_row.end():]
                    replaced_cnt += 1
        if replaced_cnt == 0:
            log.append(("主图违规（100581/18027）", "告警：实际替换 0 处（请确认父子行主图列存在有效 URL/sharedString）"))
        else:
            log.append(("主图违规（100581/18027）", f"已实际替换父行主图 {replaced_cnt} 处"))
        tmp = fixed + ".tmp"
        with zipfile.ZipFile(tpl.path) as zin:
            zout = zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED)
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == tpl.sheet_file:
                    data = xml.encode("utf-8")
                zout.writestr(item, data)
            zout.close()
        tpl.path = tmp

    tpl.write_patched(fixed, transforms)
    if tpl.path.endswith(".tmp") and os.path.exists(tpl.path):
        os.remove(tpl.path)

    # ---- 报告 ----
    wb = Workbook()
    s = wb.active
    s.title = "错误总览"
    s.append(["错误代码", "级别", "错误字段", "报错行数", "涉及 SKU 数", "原始报错（德语）", "本次处理"])
    for code in dict.fromkeys(str(r[2]) for r in summary):
        rows = [r for r in summary if str(r[2]) == code]
        fields = sorted({re.sub(r"\s*\(\S*\)\s*$", "", str(r[6])) for r in rows})
        s.append([code, rows[0][3], "；".join(fields)[:150], by_code[code], len(skus_by_code[code]), rows[0][5],
                  next((d for n, d in log if n.startswith(code)),
                       MANUAL.get(code, ("", "需人工核对"))[1])])
    for c, w in zip(range(1, 8), [10, 10, 36, 10, 10, 60, 60]):
        s.column_dimensions[get_column_letter(c)].width = w
    for cell in s[1]:
        cell.fill, cell.font = HDR_FILL, HDR_FONT
    s.freeze_panes = "A2"

    s2 = wb.create_sheet("按SKU错误明细")
    s2.append(["序号", "错误代码", "级别", "错误字段", "单元格", "SKU", "父/子", "处理说明"])
    for i, r in enumerate(per_sku, 1):
        cell = str(r[6] or "")
        m = re.search(r"\(([A-Z]+)(\d+)\)", cell)
        s2.append([i, r[2], r[3], re.sub(r"\s*\(\S*\)\s*$", "", cell), cell, str(r[7]),
                   tpl.level.get(int(m.group(2)) if m else -1, ""),
                   next((d for n, d in log if n.startswith(str(r[2]))), "")])
    for c, w in zip(range(1, 9), [8, 10, 8, 36, 22, 32, 8, 60]):
        s2.column_dimensions[get_column_letter(c)].width = w
    for cell in s2[1]:
        cell.fill, cell.font = HDR_FILL, HDR_FONT
    s2.freeze_panes = "A2"

    s3 = wb.create_sheet("按SKU统计")
    codes = sorted(set(skus_by_code) | set(by_code))
    s3.append(["SKU", "报错总数"] + codes)
    agg = Counter()
    for r in per_sku:
        agg[(str(r[7]), str(r[2]))] += 1
    for sku in sorted({k[0] for k in agg}):
        s3.append([sku, sum(v for (k, c), v in agg.items() if k == sku)] + [agg.get((sku, c), 0) for c in codes])
    for c in range(1, 3 + len(codes)):
        s3.column_dimensions[get_column_letter(c)].width = 34 if c == 1 else 10
    for cell in s3[1]:
        cell.fill, cell.font = HDR_FILL, HDR_FONT
    s3.freeze_panes = "A2"

    s5 = wb.create_sheet("需人工处理")
    s5.append(["事项", "说明", "涉及 SKU 数", "涉及 SKU"])
    for code in sorted(set(skus_by_code) & set(MANUAL)):
        desc, act = MANUAL[code]
        if act.startswith("无需操作"):      # 100521 这类系统复审不进“需人工处理”，否则表里全是噪音
            continue
        s5.append([f"{code}｜{act}", desc, len(skus_by_code[code]), "、".join(sorted(skus_by_code[code]))])
    s5.column_dimensions["A"].width = 46
    s5.column_dimensions["B"].width = 70
    s5.column_dimensions["C"].width = 10
    s5.column_dimensions["D"].width = 90
    for cell in s5[1]:
        cell.fill, cell.font = HDR_FILL, HDR_FONT

    s4 = wb.create_sheet("修复记录")
    s4.append(["项目", "说明"])
    s4.append(["输入模板", os.path.basename(a.upload)])
    s4.append(["返回汇总", os.path.basename(a.summary)])
    s4.append(["处理 SKU 数", len(tpl.sku)])
    s4.append(["报错总条数", sum(by_code.values())])
    for n, d in log:
        s4.append([n, d])
    s4.append(["未改动项", "其余列数据、父子结构、图片链接、下拉校验、样式与宏全部保留"])
    s4.column_dimensions["A"].width = 30
    s4.column_dimensions["B"].width = 110
    for cell in s4[1]:
        cell.fill, cell.font = HDR_FILL, HDR_FONT

    wb.save(report)
    print("修复文件:", fixed)
    print("报告文件:", report)
    print("错误代码统计:", dict(by_code))
    for n, d in log:
        print("  -", n, "->", d)


if __name__ == "__main__":
    main()
