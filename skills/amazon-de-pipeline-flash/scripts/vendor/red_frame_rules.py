#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""提取上架模板条件格式完整规则链，供 red_frame_batch.ps1 批量求值。

Amazon flat file 每列的红框由多条 cfRule 按 priority 升序 + stopIfTrue 共同决定：
只有「第一个命中的规则」的 dxf 带红边时该格才显示红框。因此必须按序复现全部规则，
不能只取红框 dxf 的规则（否则高优先级白框规则被忽略，产生大量假阳性）。

输出 JSON：
{
  "red_dxf": [3, 9],
  "all4_edges": true,
  "rules": {"11": [
      {"f": "ApplicablePTList1", "red": false, "stop": true},
      ...
  ], ...},
  "unsafe_cols": []
}
"""
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

for _s in (sys.stdout, sys.stderr):
    if hasattr(_s, "reconfigure"):
        try:
            _s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

sys.path.insert(0, __file__.rsplit('\\', 1)[0].rsplit('/', 1)[0])
from red_cols import red_dxf_ids, sheet_path_from_wb, resolve_template_sheet  # noqa: E402

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
CELL_REF = re.compile(r'(?<![A-Za-z0-9_!])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_])')


def abs_col_refs(formula):
    """把公式里的相对列引用改成绝对列（$K7），行仍相对；防止写到辅助列时列偏移。"""
    def repl(m):
        col_abs, col, row_abs, row = m.groups()
        return '$' + col + row_abs + row if not col_abs else m.group(0)
    return CELL_REF.sub(repl, formula)


def extract(xlsm, sheet=''):
    with zipfile.ZipFile(xlsm) as z:
        sheet_name = resolve_template_sheet(z, sheet)
        sheet_xml = sheet_path_from_wb(z, sheet_name)
        red_ids, all4 = red_dxf_ids(z)
        root = ET.fromstring(z.read(sheet_xml))
    by_col = {}
    unsafe = set()
    for cf in root.iter('{%s}conditionalFormatting' % NS):
        sq = (cf.get('sqref') or '').strip()
        rules = []
        for rule in cf.findall('{%s}cfRule' % NS):
            d = rule.get('dxfId')
            priority = int(rule.get('priority') or 999999)
            stop = rule.get('stopIfTrue') in ('1', 'true', 'True')
            f = '|'.join((x.text or '') for x in rule.findall('{%s}formula' % NS))
            if not f:
                continue
            rules.append((priority, d is not None and int(d) in red_ids, stop, f))
        if not rules:
            continue
        for part in sq.split():
            m = re.match(r'(\$?[A-Z]+)\$?(\d+)(?::(\$?[A-Z]+)\$?(\d+))?', part)
            if not m:
                continue
            def _cidx(letters):
                val = 0
                for ch in letters.replace('$', ''):
                    val = val * 26 + (ord(ch) - 64)
                return val
            c1 = _cidx(m.group(1))
            c2 = _cidx(m.group(3)) if m.group(3) else c1
            for col in range(min(c1, c2), max(c1, c2) + 1):
                for pr, is_red, stop, f in rules:
                    if not stop:
                        unsafe.add(col)  # 非 stopIfTrue 的叠加语义本批量模式不覆盖，回退逐格
                    by_col.setdefault(col, []).append({
                        'priority': pr, 'red': is_red, 'stop': stop, 'f': abs_col_refs(f)
                    })
    result = {}
    for col, rs in sorted(by_col.items()):
        rs.sort(key=lambda x: x['priority'])
        if any(r['red'] for r in rs):
            result[col] = rs
    return {
        'sheet': sheet_name,
        'red_dxf': sorted(red_ids),
        'all4_edges': all4,
        'rules': {str(k): v for k, v in sorted(result.items())},
        'unsafe_cols': sorted(unsafe),
    }


def main():
    ap = __import__('argparse').ArgumentParser()
    ap.add_argument('xlsm')
    ap.add_argument('--sheet', default='')
    ap.add_argument('--out', default='')
    a = ap.parse_args()
    d = extract(a.xlsm, a.sheet)
    txt = json.dumps(d, ensure_ascii=False)
    print(txt)
    if a.out:
        with open(a.out, 'w', encoding='utf-8') as f:
            f.write(txt)


if __name__ == '__main__':
    main()
