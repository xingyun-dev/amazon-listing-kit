---
name: erp-product-table-patch-log
description: 处理跨境/亚马逊 ERP 导出的产品表（SKU/父SKU/颜色/尺寸/成分/价格/库存/图片链接等宽表）：体检哪些字段缺失或异常，按用户指定口径补值，把改动单元格标蓝，并生成逐条可查的修改记录台账。当用户上传 ERP 导出的 product/商品表并说"检查缺少了什么""把某某列补上""标注修改内容""记录改动""生成变更表"时使用。
---

# ERP 产品表体检、补值与留痕

固定流程：体检 → 定口径 → 补值标蓝 → 出台账 → 交付。默认只改用户点名的那一列，其余单元格一格不动。

## 1. 体检（先看，不改）

```bash
python3 scripts/audit_table.py <文件.xlsx> --json report.json
```

脚本自动定位 SKU / 父SKU / 颜色 / 尺寸列，输出：整列全空、部分为空（含缺失行号）、父子结构（父体无子体、颜色清单缺子体、重复 SKU）、尺寸空行、组内不一致（父子重量/尺寸/成分互相矛盾）、文本双空格。可加 `--compare "重量(g),尺寸"` 限定一致性检查列。

结论按**影响上架的程度**分 4 层讲，不要平铺流水账：整列全空 → 部分为空（点名到行/SKU）→ 表里根本没有的字段 → 有值但自相矛盾。

## 2. 定范围与口径

- **只改用户点名的内容**。用户说"图片不用管""品牌/UPC 不用管"就不再提、也不顺手修别的列。
- 补什么值不明确时用 `interaction_ask` 给 2–4 个实际选项确认（如"全部 Free Size / 均码 35-43 / 均码 36-43"），同时问交付形式。**不猜业务值**，没依据就留空并说明缺什么来源。
- 父子体一起补时用 SKU 前缀匹配（子体 SKU 均以父 SKU 开头）。

## 3. 补值 + 蓝色标注

```bash
# 补空白（跳过已有值），前缀匹配自动带上同族子体
python3 scripts/patch_and_mark.py 原文件.xlsx 成品.xlsx \
  --column 尺寸 --value "Free Size" \
  --skus "LZL261009007,LZL261009008" --match prefix --mode blank \
  --changes c1.json --reason "原尺寸为空，按统一口径补填"

# 改已有值（统一写法），必须显式 --mode all
python3 scripts/patch_and_mark.py 成品.xlsx 成品2.xlsx \
  --column 尺寸 --value "Free Size" --skus "DGS261012025" --match exact \
  --mode all --changes c2.json --reason "统一尺码写法，与子体一致"
```

脚本另存副本再改；只动目标列；保留原字体名/字号/加粗，仅把字色改为 `FF0000FF`；改完做全表逐格对比，目标列以外有任何变化即报错退出。输出 `changed`（改动数）与 `diffs`（全表差异），用于向用户证明"只改了这些"。

## 4. 生成修改台账

```bash
python3 scripts/build_change_log.py c1.json c2.json \
  --output 修改记录.xlsx --source-file 成品2.xlsx --date 2026-11-26 \
  --extra-note "按用户确认口径统一为 Free Size"
```

台账为**独立文件**，不要往 ERP 主表加 sheet（回导易报错）。结构：标题 + 元信息（日期/文件/字段/处数/蓝色标注方式）+ 明细（序号、源表行号、SKU、父SKU、产品名称、修改字段、修改前内容、修改后内容、修改说明）+ 小计（补空白几处、改写几处、涉及几个父体几个变体）。"修改前内容"空白写「（空白）」，改写保留原文备查。

## 5. 交付

ERP 回导场景默认交**本地 xlsx**（用户明确要在线表格再导入飞书）。说明：改了哪些行、共几格、校验结论（非目标列 0 处改动）、扩展名注意（`.xls` 实为 xlsx 时另存 `.xlsx`；系统只认 `.xls` 则改回后缀）。

## 硬性规则

- 不改主表结构、不新增列、不做美化；只补指定列的值。
- 不编造：无来源的数值/编码宁可空着并报告缺口。
- 每次补值都产出 changes.json 并汇总成台账；同一文件多轮修改追加多条记录。
- 交付给最终文件本身，不复用上一轮卡片。

## 脚本

| 脚本 | 用途 |
| --- | --- |
| `scripts/audit_table.py` | 体检：填充率、父子结构、组内一致性、异常 |
| `scripts/patch_and_mark.py` | 按列补值 + 蓝色字体 + 差异校验 + 变更 JSON |
| `scripts/build_change_log.py` | 变更 JSON → 格式化修改台账 xlsx |

判断"这列通常该有值吗"时读 `references/erp-columns.md`（本类导出表的常见空列与口径）。
