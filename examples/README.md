# 新手 10 分钟上手演练包（`examples/`）

这一目录里的所有表格、词表与参数均 **100% 虚构脱敏**，可以直接拿来离线试跑，不需要你先准备真实商品表或亚马逊模板。

## 目录内容

| 文件 / 目录 | 用途 |
|---|---|
| `01_原始ERP产品表_入门演示.xlsx` | 3 个父体 / 11 行的演示 ERP 表：含同款可合并组（`DEMO260101 ↔ DEMO260102`）与不同品类对照组（`DEMO260103`） |
| `02_反查词表与250词示例/ReverseASIN_演示_TShirt.xlsx` | 38 条德语女士纯棉 T 恤高频/长尾词 + 2 条刻意放入的违规演示词（品牌词 `nike` / 促销词 `kostenloser versand`） |
| `03_配置与文案参数示例/extra_merge_map_example.json` | 确认合并方案示例 JSON |
| `03_配置与文案参数示例/copy_params_example.json` | 标题/亮点求解器输入示例 |
| `03_配置与文案参数示例/bullets_params_example.json` | 五点求解器输入示例 |
| `03_配置与文案参数示例/copy_result_example.json` | 求解后德语标题/亮点样例（可直接给 `validate.py` 校验） |
| `03_配置与文案参数示例/bullets_result_example.json` | 求解后德语五点样例（可直接给 `validate.py` 校验） |

---

## 4 步离线演练（在包根目录执行）

> 下面命令中的 `python` 请换成 `python install.py --check` 打印出来的解释器路径。

### 第 1 步：1 分钟初始化店铺配置（占位演示可先跳过）
```bash
python setup_config.py --show      # 先看当前配置状态
# 正式使用时运行：python setup_config.py
```

### 第 2 步：试跑 Stage 1（体检 + 自动召回可合并大链接）
```bash
# 只读体检与合并建议（不会改动原始表）
python skills/amazon-de-pipeline-flash/scripts/run_stage1.py \
  --in-dir examples --out-dir _demo_out --batch 260101DE --mode suggest

# 确认合并后一路产出 01_合并 / 02_编号 / 03_加列
python skills/amazon-de-pipeline-flash/scripts/run_stage1.py \
  --in-dir examples --out-dir _demo_out --batch 260101DE --mode apply \
  --prefix SHOP260101 \
  --extra-map examples/03_配置与文案参数示例/extra_merge_map_example.json
```
**预期结果**：
- `_demo_out/260101DE_阶段1汇总报告.md` 会召回 `DEMO260101 ↔ DEMO260102` 为 Tier 1 强推荐合并大链接，`DEMO260103`（开衫）不会被误并；
- `_demo_out/03_加列/` 生成带 `自定义SKU / 最终展示售价` 的产品表（演练完删掉 `_demo_out/` 即可）。

### 第 3 步：试跑反查词表合并 + 合规过滤 + 250 词满载打包
```bash
# 1) 合并去重，输出 _demo_out/kw/TShirt_合并词表.csv 与候选表
python skills/amazon-de-250-words-backfill/scripts/merge_reverse.py \
  --files examples/02_反查词表与250词示例/ReverseASIN_演示_TShirt.xlsx \
  --label TShirt --out-dir _demo_out/kw

# 2) 用合规规则库过滤掉竞品品牌词/促销词（如 nike damen tshirt / kostenloser versand）后再打包
python -c "import csv, sys; sys.path.insert(0, 'skills/amazon-de-250-words-backfill/scripts'); from compliance_rules import check; rows=list(csv.DictReader(open('_demo_out/kw/TShirt_合并词表.csv', encoding='utf-8-sig'))); keep=[r for r in rows if not check(r.get('流量词') or r.get('关键词',''))]; w=csv.DictWriter(open('_demo_out/kw/TShirt_合规词表.csv','w',encoding='utf-8-sig',newline=''), fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(keep); print(f'保留 {len(keep)}/{len(rows)} 词')"

# 3) 按 UTF-8 ≤249 字节满载打包成 250 词 Excel
python skills/amazon-de-pipeline-flash/scripts/vendor/pack_250_cells.py \
  --csv _demo_out/kw/TShirt_合规词表.csv \
  --out _demo_out/kw/TShirt_250词.xlsx \
  --dedup-root
```
**预期结果**：
- `merge_reverse.py` 正常输出 40 词合并 CSV 与竞争密度列；
- `compliance_rules.check()` 拦截并剔除 `nike damen tshirt`（竞品品牌）以及含单字母残词的空格写法（`t shirt ...`），保留 37 词；
- `pack_250_cells.py` 打包出接近 `249 UTF-8 字节` 的满载 250 词格（默认 `--min-pool-bytes 230` 强校验）。

### 第 4 步：试跑德语文案合规机检
```bash
python skills/amazon-de-pipeline-flash/scripts/validate.py \
  examples/03_配置与文案参数示例/copy_result_example.json \
  examples/03_配置与文案参数示例/bullets_result_example.json \
  --parent --score
```
**预期结果**：`ALL PASS`（0 ERROR），并输出每款质量评分（标题 68–75 字符、亮点 110–125 字符、五点 5 条 200–254 字符、第 5 条 `Lieferumfang:`）。

---

## 直接复制发给 AI 的 4 张话术卡

### 卡片 1：首次试跑演练包
```text
请先读 amazon-de-pipeline-flash-kit/AGENTS.md，然后用 examples/01_原始ERP产品表_入门演示.xlsx 带我只读跑一遍 Stage 1 体检和合并建议（--mode suggest），把结果用中文大白话讲给我听。
```

### 卡片 2：正式新批次开工
```text
用 flash 版跑这批：<你的批次文件夹路径>
从第 0 步开始，先做体检和合并建议清单给我确认；确认后再往下跑文案和关键词，到 4.6 告诉我该去亚马逊后台下载哪些类目模板。
品类：<例如 成人女装 / 童装长裤 / 家居收纳>。取词：先给我种子词选 A 或 B。A+ 图：先不做。
```

### 卡片 3：发回空白模板，填表 + 交付门禁
```text
我已把从亚马逊后台下载的空白 .xlsm 模板放进 <批次文件夹>/上传模板文件/ 了。
请接着跑 5.5 填模板 + 交付门禁 full 档（gate.py --tier full），全部 PASS 后告诉我上传哪两个文件。
```

### 卡片 4：中途断了 / 第二天继续
```text
继续跑 <批次文件夹> 这一批，昨天停在第 <N> 步，产物都在 交付/ 和 工作/ 里。请先读进度再告诉我下一步要我确认什么。
```
