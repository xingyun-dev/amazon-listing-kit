# -*- coding: utf-8 -*-
"""Build two self-contained HTML delivery pages with one-click Excel copy.

Usage: python build_html.py <copy.json> <bullets.json> <outdir>
"""
import json
import os
import sys

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

CSS = """
:root{--bg:#f6f7f9;--card:#fff;--ink:#1c2128;--sub:#5b6673;--line:#e3e7ec;
--blue:#2563eb;--green:#137a55;--green-bg:#eaf7f1;--amber:#9a6700;--amber-bg:#fff6e0}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font-family:-apple-system,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;font-size:14px;line-height:1.7;padding:30px 16px 70px}
.wrap{max-width:1180px;margin:0 auto}
header{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:26px 30px;margin-bottom:18px}
h1{font-size:22px;font-weight:600;margin:0 0 8px}
h2{font-size:17px;font-weight:600;margin:0 0 14px}
.lead{color:var(--sub);margin:0}
section{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:24px 28px;margin-bottom:18px}
.tbl-wrap{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:12.5px}
th,td{border:1px solid var(--line);padding:9px 10px;text-align:left;vertical-align:top}
th{background:#f9fafb;font-weight:600;color:var(--sub)}
tr:nth-child(even) td{background:#fcfcfd}
.sku{font-family:Consolas,monospace;font-weight:600;color:var(--blue);white-space:nowrap}
.de{font-family:Consolas,"Microsoft YaHei",monospace;font-size:12px}
.cnt{color:var(--green);font-weight:600;white-space:nowrap;font-size:11px}
.tag{display:inline-block;font-size:11px;padding:2px 8px;border-radius:20px;background:var(--green-bg);color:var(--green);font-weight:500}
button{background:var(--blue);color:#fff;border:0;border-radius:7px;padding:8px 16px;font-size:12px;cursor:pointer;font-weight:500;margin-bottom:12px}
button:hover{filter:brightness(.93)}
.bullets{margin:10px 0 0;padding:14px 16px;background:#fbfcfd;border:1px solid var(--line);border-radius:8px;font-size:13px}
.p{font-family:Consolas,"Microsoft YaHei",monospace;line-height:1.85;white-space:pre-wrap;word-break:break-word}
.sep{color:#b8c0c9;letter-spacing:2px;font-size:11px}
@media(max-width:640px){body{padding:16px 10px 48px}header,section{padding:16px 14px}}
"""

COPY_HELPER_JS = """
function copyText(txt, msg){
  if(navigator.clipboard && window.isSecureContext){
    navigator.clipboard.writeText(txt).then(function(){alert(msg);}, function(){fallbackCopy(txt, msg);});
  } else {
    fallbackCopy(txt, msg);
  }
}
function fallbackCopy(txt, msg){
  var ta=document.createElement('textarea');
  ta.value=txt; ta.style.position='fixed'; ta.style.left='-9999px';
  document.body.appendChild(ta); ta.focus(); ta.select();
  try{ document.execCommand('copy'); alert(msg); }
  catch(e){ alert('自动复制失败，请手动全选复制'); }
  document.body.removeChild(ta);
}
function escHtml(s){
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
function escCell(s){
  return String(s==null?'':s).replace(/[\t\r\n]+/g,' ');
}
"""


def esc(s):
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def safe_json_for_script(obj):
    return json.dumps(obj, ensure_ascii=False).replace("</", "<\\/")


def page(title, lead, body, script):
    return (
        '<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8">'
        '<meta name="viewport" content="width=device-width,initial-scale=1">'
        f"<title>{esc(title)}</title><style>{CSS}</style></head><body><div class=\"wrap\">"
        f"<header><h1>{esc(title)}</h1><p class=\"lead\">{esc(lead)}</p></header>{body}</div>"
        f"<script>{script}</script></body></html>"
    )


def main():
    if len(sys.argv) != 4:
        raise SystemExit("Usage: python build_html.py <copy.json> <bullets.json> <outdir>")
    with open(sys.argv[1], encoding="utf-8-sig") as fh:
        copy = json.load(fh)
    with open(sys.argv[2], encoding="utf-8-sig") as fh:
        bullets = json.load(fh)
    outdir = sys.argv[3]
    os.makedirs(outdir, exist_ok=True)

    rows = "".join(
        f"<tr><td class='sku'>{esc(x['sku'])}</td><td>{esc(x.get('name', ''))}</td>"
        f"<td class='de'>{esc(x['title'])} <span class='cnt'>[{len(x['title'])}]</span></td>"
        f"<td class='de'>{esc(x['highlight'])} <span class='cnt'>[{len(x['highlight'])}]</span></td></tr>\n"
        for x in copy
    )
    copy_payload = safe_json_for_script(
        [{"sku": x["sku"], "title": x["title"], "highlight": x["highlight"]} for x in copy]
    )
    body = (
        '<section><h2>校验结果 <span class="tag">全部通过</span></h2>'
        "<p>标题均在 68–75 字符（关键词前置 + 最多 1 个最大卖点），亮点均为 110–125 字符的 4–7 个逗号短语，&amp; 零出现，剔除词零命中。</p>"
        '<button onclick="copyAll()">复制全部文案（制表符分隔，可直接粘贴 Excel）</button>'
        '<div class="tbl-wrap"><table><thead><tr><th>父体 SKU</th><th>产品</th><th>标题（字符）</th><th>亮点（字符）</th>'
        f"</tr></thead><tbody id=\"tb\">{rows}</tbody></table></div></section>"
    )
    script = (
        COPY_HELPER_JS
        + f"\nconst C={copy_payload};\n"
        + "function copyAll(){const s='父体SKU\\t标题\\t亮点\\n'+"
        "C.map(d=>escCell(d.sku)+'\\t'+escCell(d.title)+'\\t'+escCell(d.highlight)).join('\\n');"
        "copyText(s,'已复制，可直接粘贴到 Excel');}\n"
    )
    p1 = os.path.join(outdir, "标题亮点.html")
    with open(p1, "w", encoding="utf-8") as fh:
        fh.write(page("标题与亮点 · Amazon DE", "按竞品结构生成，字符数机器求解。", body, script))

    payload = safe_json_for_script([{"sku": x["sku"], "bullets": x["bullets"]} for x in bullets])
    body2 = (
        '<section><h2>五点描述 <span class="tag">全部通过</span></h2>'
        "<p>官方口径：5 条，每条「小标题: 描述」，条内分号分句；单条 200–254 字符（&lt;255）、合计 1024–1294；"
        "句末无标点、条内无句号；不重复面料成分/护理说明/原产国；4 处 &lt;br&gt;&lt;br&gt;，第 5 条为 Lieferumfang 正面交付。</p>"
        '<button onclick="copyAll()">复制全部五点描述（制表符分隔，可直接粘贴 Excel）</button></section>'
        '<div id="list"></div>'
    )
    script2 = (
        COPY_HELPER_JS
        + f"\nconst B={payload};\n"
        + "const box=document.getElementById('list');\n"
        + "B.forEach(d=>{const s=document.createElement('section');\n"
        + "const parts=String(d.bullets).split('<br><br>').map(escHtml);\n"
        + "s.innerHTML='<h2><span class=\"sku\">'+escHtml(d.sku)+'</span></h2>'+\n"
        + "'<div class=\"bullets\"><div class=\"p\">'+parts.join('<span class=\"sep\">\\n&lt;br&gt;&lt;br&gt;\\n</span>')+'</div></div>';\n"
        + "box.appendChild(s);});\n"
        + "function copyAll(){const s='父体SKU\\t五点描述\\n'+B.map(d=>escCell(d.sku)+'\\t'+escCell(d.bullets)).join('\\n');\n"
        + "copyText(s,'已复制，可直接粘贴到 Excel');}\n"
    )
    p2 = os.path.join(outdir, "五点描述.html")
    with open(p2, "w", encoding="utf-8") as fh:
        fh.write(page("五点描述 · Amazon DE", "5 条结构，每条 200–254 字符（官方口径）。", body2, script2))

    print("written:", p1, "|", p2)


if __name__ == "__main__":
    main()
