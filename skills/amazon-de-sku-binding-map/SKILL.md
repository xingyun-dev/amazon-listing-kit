---
name: amazon-de-sku-binding-map
description: 生成 ERP SKU ↔ 亚马逊平台SKU 的绑定表（ImportSkuMap 两列表：SKU / 平台SKU），用于 ERP 后台做 SKU 绑定/映射导入，并与成品上架模板 Vorlage 的 contribution_sku 列做 0 未命中交叉校验。当用户说「生成 SKU 绑定表」「把 SKU 和平台SKU 整理成映射表」「ImportSkuMap」「ERP SKU 绑定」「上架模板填好了，顺便把绑定表出了」时使用。
---

# SKU 绑定表（ERP SKU ↔ 平台SKU）

## 1. 在链里的位置

上架模板（flat file）填写完即可生成，**不看是否上传成功**——SKU 映射本身与平台审核结果无关：

```text
上架模板填写完成 → 跑 gen_sku_map.py 出绑定表 → 连同模板一起交付
```

一批多份模板取并集，只出**一份** `ImportSkuMap_<批次>_全部_已填.xlsx`（`gate.py` 会自动调用本脚本）。

## 2. 唯一口径

| 列 | 取值 |
|---|---|
| `SKU` | 产品表表头 `SKU` 列（原 SKU） |
| `平台SKU` | 产品表表头 `自定义SKU` 列 |

- 一律按**表头名**定位 `SKU` 与 `自定义SKU`，不写死列号；缺这两列的文件会被跳过并打印 `[map] 跳过无目标列`。
- 只保留成品上架模板 `Vorlage` 第 7 行起 `contribution_sku` 列实际用到的 SKU（空壳汇总行不进模板也不进绑定表）。
- 产物固定单表 `ImportSkuMap`（两列：`SKU` / `平台SKU`），不复制底色格式。

## 3. 正确用法（与脚本 `argparse` 100% 一致）

```bash
python scripts/gen_sku_map.py \
  --waitdir "<待上架或交付产品表目录>" \
  --tpl "<上架模板1.xlsm>" [--tpl "<上架模板2.xlsm>" ...] \
  --out "<交付目录>/ImportSkuMap_<批次>_全部_已填.xlsx" \
  [--batch "<批次名>"]
```

- `--waitdir`（必填）：非递归扫描该目录下 `*.xlsx` 主表，自动跳过 `~$*` 锁文件及文件名含 `_备份_` / `ImportSkuMap` / `预检报告` / `错误汇总` / `交付门禁` 的文件。
- `--tpl`（必填，可重复传入）：支持一批多份 `.xlsm` 模板合并取并集，用 `read_only=True` 流式读取 `Vorlage` 第 5 行 API 含 `contribution_sku` 的列（第 7 行起）。
- `--out`（必填）：输出绑定表路径（自动排除输出文件自身避免误读）。
- 运行前自动调用 `ensure_no_lock()` 检查 `~$` 锁文件，若目录内文件被 Excel/WPS 占用则直接报错退出，不静默覆盖。

## 4. 验收标准

- 脚本结尾输出：`[map] 文件 N 张 / 映射 X 行 / 模板SKU Y / 保留 Z / 未命中 M`；
- **`未命中` 必须为 `0`**（退出码 `0`）；若存在未命中会打印样例并返回退出码 `1`，需核对 `--waitdir` 是否指向含最终 `自定义SKU` 的最新交付目录。
- 本脚本与 `skills/amazon-de-pipeline-flash/scripts/gen_sku_map.py` 保持字节级一致（`install.py --doctor` 第 6 项强制校验 SHA-256）。
