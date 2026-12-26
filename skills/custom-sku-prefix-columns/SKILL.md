---
name: custom-sku-prefix-columns
description: 单组入口——只给 ERP 产品表加「自定义SKU前缀 / 自定义SKU / 自定义父SKU」三列（前缀+前缀小写+SKU去掉开头品牌字母、前缀+前缀小写+父SKU去掉开头品牌字母、父体行只留前缀、SKU 有底色则同底色），内部统一调用 erp-columns-builder 的插入引擎。当用户只要求"给 SKU 加前缀""生成自定义SKU 列""自定义父SKU""插入店铺号前缀列"且不需要同时算德国售价时使用；要同时加自定义SKU 三列和 DE 定价四列 → 直接用 erp-columns-builder。
---

# 自定义 SKU 三列（单组入口）

本 Skill 只是 `erp-columns-builder` 的单组入口，**脚本统一走 builder 的 `build_erp_columns.py`**（旧版脚本已移除，避免逻辑与引擎不一致）。

## 1. 先问前缀（不可跳过）

开新任务第一句：

> 伙伴！你的自定义 SKU 前缀是什么？

- 默认用「店铺前缀 + 当天日期」（如 SHOP260101）；日期不确定就用当前日期，别沿用样例里的旧日期。
- 前缀整列常量（形如 SHOP260101），SKU 开头的品牌字母（如 ZJY / AGX）要换成前缀小写字母（如 `shop`），再拼在前缀后。

## 2. 确认源表

- 用用户本轮指定的那份（通常是大链接合并之后的表）；同目录多版本时问清楚，别自行选。
- 默认插在「父SKU」右侧；已有同名三列时脚本会拒绝，避免重复插入。

## 3. 执行

```bash
# Windows 可直接用 python 或专属解释器；macOS/Linux 用 python3
python "<skill根>/erp-columns-builder/scripts/build_erp_columns.py" \
  --input 源表.xlsx --output 产品_自定义SKU.xlsx --prefix SHOP260101 --drop-empty-sku-col
```

可选：`--sheet`、`--sku-col`、`--parent-col`（表头不规范时指定列字母）、`--widths "15,30,30"`、`--drop-empty-sku-col`（同时删除多余空 SKU 列，替代旧占位列流程）。

填值规则：

| 列 | 规则 |
| --- | --- |
| 自定义SKU前缀 | 每行都写前缀 |
| 自定义SKU | 前缀 + 前缀字母小写(shop) + SKU 去掉开头品牌字母，例 `SHOP260101shop261208014A` |
| 自定义父SKU | 前缀 + 前缀字母小写(shop) + 父SKU 去掉开头品牌字母；父体行父SKU为空 → 只写前缀本身 |
| 底色 | SKU 单元格有底色（黄底标记父体）→ 自定义SKU 同底色，颜色照抄原格 |

## 4. 自检与交付

脚本会打印内容差异（应 0）、样式差异（应 0）、列宽异常数、图片张数与锚点校验、复制底色行数、行高保持；任一不过就非零退出，**不要交付**。

交付时说明：前缀值、三列位置、拼出的示例 SKU、黄底行数，以及"其余列仅整体右移三格，内容/样式/图片/标注未变"。

## 5. 只改需求、不改表

- 改前缀时从**原始源表**重跑，不要在已生成三列的表上再插一次。
- 多组列一起要时改用 `erp-columns-builder`，一次插入，别连跑两遍（列宽和图片锚点会被位移两轮）。
