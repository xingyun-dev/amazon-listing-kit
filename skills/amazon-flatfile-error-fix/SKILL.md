---
name: amazon-flatfile-error-fix
description: 亚马逊批量上传（flat file / Bulk-Upload）模板的报错预防与修复。两个方向：①**上传前**只用模板本身做本地预检，提前拦住「必然报错」的结构问题（99022 父体尺码组半填、90193 尺码区间、SKU 空/重复、父子断裂、变体键重复、枚举外值、必填缺值、节点 0/>3），BLOCKER=0 才允许上传；②**上传后**解析后台回传的 processing-summary 错误文件，自动修掉能靠改表解决的报错，输出中文错误汇总表与可直接重传的表格。当用户上传「批量上架表格（.xlsm/.xlsx，含 Vorlage 表）」要求查有没有错、要不要改，或同时给了「错误文件（含 Feedverarbeitung / Fehler und Warnungen）」要求说明报错、给错误汇总表、给修复文件时使用。
---

# 亚马逊 flat file 报错：上传前预检 + 上传后修复

> 跨批次台账在 `references/error-log.md`（每单追加一行；新代码先查那里再改脚本）。
> **两个脚本分工别混**：`precheck_flatfile.py` 上传前只读扫描（不改表，exit 1 拦门）；`fix_flatfile_errors.py` 上传后按真实报错改表。

## A. 上传前预检（填完模板就跑，不等回传）

```bash
python scripts/precheck_flatfile.py --tpl 上架模板.xlsm --report 上架模板_预检报告.xlsx --fail-on-blocker
```

只读 `Vorlage`（第 4 行中文/德文列名、第 5 行 API 名、第 7 行起数据）+ `Gültige Werte`（枚举），按 API 名定位列，**不动表**。输出 `预检总览 / 明细 / 规则说明` 三张表，BLOCKER>0 时 exit 1。

| 能本地预判（对应后台码） | 判定口径 |
|---|---|
| `99022` 父体尺码组半填 | Eltern 行上 `bottoms_size#1.*` / `apparel_size#1.*` 任意字段非空 → 报；正解是父体整组留空 |
| `90193` 尺码区间 | `size` 与 `size_to` 同值 |
| SKU 空 / 全表重复 | — |
| 父子断裂 | Kind 行父 SKU 空、或父 SKU 不在本表 Eltern 集合；Eltern 行 0 个子体 |
| 变体键重复 | 同父下 `(size, color#1.value)` 组合重复 |
| 枚举外值 | 值不在 `Gültige Werte` 对应行（`Größentyp` / `Bekleidungsgröße` / `Größenklassifizierung` / `Farbzuordnung` / `Artikelzustand` 等） |
| 必填缺值 | 标题 / 品牌 / ID 类型 / 状态 / 渠道 / 库存 / 价格 / 主图 URL |
| 节点 | 0 个，或 >3 个（本批口径 ≤3） |

**预检管不到的**（本地没有判定依据，别因为绿灯就当没事）：`100521` 合规复审、`100632/100529` EPR 注册号、`100581/18027` 主图含文字——前者等 48h，中者后台补，后者人眼看图。

**预检会漏判的「级联属性冲突」**（值本身在全量枚举里合法，但与同组前置属性不自洽，绿灯≠能传）：典型是**月龄尺码配了儿童年龄组**——`Bekleidungsgröße=6 Monate/12 Monate` 却把 `age_range_description` 填成 `Kind`。官方 flat file 的尺码下拉是**动态级联**的：由 `product_type + target_gender + age_range_description + size_system + size_class` 经 VLOOKUP 拼成命名范围、再用 INDIRECT 引用候选；`Kind` 下只有 `1–18 Jahre`，月龄 `0/3/6/9/12 Monate` 只在 `Baby`/`Kleinkind`（→ Toddler/Infant）下。**判据**：模板里点开尺码下拉是空白，或某格的值不属于它那一组前置列算出的候选 → 就是级联冲突，不是显示问题，后台会打回。修法：月龄→年龄组改 `Kleinkind`/`Baby`，岁码→保持 `Kind`。本批 261221DE 有 2 行（HAY261116016）踩此坑，用户改年龄组后上传成功。

**实测基线（261210DE 男士长裤系列，1239 行 / 28 父 / 1211 子）**：填完未修版 → `99022` × 28（父体 `Größentyp=Regular`）；清空父体该列后 → BLOCKER 0、WARN 0，与后台回传结论一致。负向注入 8 类错误（99022 / 90193 / SKU 重复 / 父子断裂 / 变体键重复 / 枚举外值 / 节点 0 / 节点 >3）全部命中、零误报。

## B. 上传后修复：输入两份文件

| 文件 | 关键内容 |
|---|---|
| 上传模板 `*.xlsm` | `Vorlage` 表：第 4 行中文/德文列名、第 5 行 API 名、第 6 行示例、**第 7 行起是数据**；第 1–2 行是 settings，绝不能改 |
| 返回的 `*-processing-summary.xlsm` | `Feedverarbeitung` 表：上部“错误代码总览”（代码/级别/字段/条数），下部“按 SKU 明细”（单元格 + SKU） |

**注意**：返回模板的列位可能比上传模板多 3 列（亚马逊会在回传时插列），所以**不要用错误里的单元格字母直接去改上传表**，要用 API 名（第 5 行）定位列。

## B2. 处理流程

1. **先出结论**：解析返回文件，算清“处理 N 个 SKU、成功/失败/带警告各多少、共多少条报错、归成几类代码”。
2. **分类处置**，每类只走一条路：
   - **可在表内修** → 自动改 + 写进修复记录（典型：90193 尺码区间）。
   - **账号合规** → 说明去后台哪里补（典型：100632/100529 EPR/ERN 注册号，表里无字段）。
   - **系统复审** → 无需操作（典型：100521，48 小时）。
   - **素材问题** → 换图/换图源（典型：100581/18027 主图含文字水印）。
3. **只改该改的**：用 XML 级补丁（zip 内替换工作表 XML，单元格保留样式 `s=`），不动其它表、公式、下拉校验、宏；不重建工作簿。
4. **自检**：修复文件与原件逐格比对，除目标列外 0 差异；行数、表数量一致；目标单元格已清空/替换。
5. **交付**：先给错误汇总 xlsx（错误总览 / 按SKU错误明细 / 按SKU统计 / 需人工处理 / 修复记录），再给可直接重传的修复文件；正文用表格列“代码 → 影响 → 处理”，并明确“重传后还会剩什么”。

## 常见代码处置表

| 代码 | 含义 | 处理 |
|---|---|---|
| 90193 | 尺码区间冲突：`size` 与 `size_to`（Bekleidungsgröße / Bekleidungsgröße bis）填了同一个值 | **清空 size_to**（单尺码商品区间上限留空）。整批子 SKU 常 100% 命中 |
| 99022 | 尺码组「半填」：父体行只填了组内一个字段（典型 `bottoms_size#1.height_type=Regular`，多为消红框补的），亚马逊要求 `size_system` + `size_class` 同时存在 → 每父体 2 条。另有父体只填 `size_system` 的写法 | **父体行整组清空**（不是补值）；脚本已按「父体行有填过的组内字段逐个清空」自动修 |
| 100632 | 缺 EPR/ERN（德国包装法）注册号，FEHLER | 后台补 LUCID/ERN，表里无字段 |
| 100529 | 同上，ACHTUNG 警告版，带截止时间 | 同上，尽快 |
| 100521 | 合规复审中（≤48h） | 无需操作 |
| 100581 / 18027 | 主图含文字/logo/水印 | 换白底无文字主图；可用 `--reuse-parent-image` 先把父行指到同家族子图 |

## 脚本

| 脚本 | 时机 | 作用 |
|---|---|---|
| `scripts/precheck_flatfile.py` | **上传前** | 只读扫描模板，提前拦结构错（见 A 节）；`--fail-on-blocker` 时 BLOCKER>0 → exit 1 |
| `scripts/fix_flatfile_errors.py` | **上传后** | 按 processing-summary 自动改表 + 出报告（见 B 节） |

`scripts/fix_flatfile_errors.py`（openpyxl + zipfile；已验证：3040 SKU / 12088 条报错 / 清空 2987 格 / 与人工成品逐格 0 差异）

```bash
python3 scripts/fix_flatfile_errors.py \
  --upload 261117DE加热马甲.xlsm \
  --summary "261117DE加热马甲-processing-summary (1).xlsm" \
  --fixed 261117DE加热马甲_已修复.xlsm \
  --report 加热马甲_上传错误汇总与修复说明.xlsx \
  --reuse-parent-image
```

参数说明：`--fixed/--report` 省略时按输入文件名自动生成；`--reuse-parent-image` 仅在出现 100581/18027 时生效；报告与修复文件是同一份数据源生成，改脚本里的 `MANUAL` 字典即可扩展人工类错误的处置文案，扩展自动修复则在 `main()` 里加一个 transform。

## 踩坑记录

- **API 名带 `marketplace_id` 参数**：真实写法是 `bottoms_size[marketplace_id=A1PA6795UKMFR9]#1.size_system`。用 `startswith("bottoms_size#1.")` 直接匹配会得到 0 列，自动修复静默跳过、日志还写“原因不在半填”，差点把人误导。任何 `startswith` / `endswith` 判断前先 `re.sub(r"\[[^\]]*\]", "", api)`（261210DE 实测）。
- **产品 ID 类型是 `GTIN-Freistellung` 时产品ID必须为空**：预检里"产品ID缺失"必须条件化，否则 1239 行全报假错（261210DE 首版预检就是这么误报的）。判定：`ID 类型` 含 `Freistellung`/`exempt` 才允许空。
- **变体键用 `color#1.value`（Farbe），不是 `color#1.standardized_values#1`（Farbzuordnung）**：后者是归一色系（Dunkelgrau / Grau / Marine → 都压成 Grau/Blau），拿它做键会造出 384 行"假重复"。预检的变体重复判定只能用具体颜色槽位。
- **枚举要按 `Gültige Werte` 表反查，不能凭印象**：该表一行一个字段，B 列写「字段名 - [ PANTS ]」，右侧单元格是合法值。`Größentyp` 的 23 个值里**有** `Regular`（所以红框不是值非法，而是必填未填），`Bekleidungsgröße` 381 个值里含 `XL` / `3XL` / `S (s)` 两种写法并存 —— 尺码映射只要落在枚举里就是合法，别自己另造规则。
- **合法 ≠ 可用：尺码下拉是动态级联的**（261221DE）：一个值在 `Gültige Werte` 全量枚举里合法，不代表在它那组前置列下可用。`Bekleidungsgröße` 下拉由 `product_type/gender/age_range_description/size_system/size_class` 经 VLOOKUP 拼命名范围 + INDIRECT 引用候选——`Kind`+`Alter` 下候选是 `1–18 Jahre`（无月龄），月龄只在 `Baby`/`Kleinkind` 下。月龄配 `Kind` → 下拉空白 + 后台打回，而本地预检 BLOCKER=0（全量表里有 `6 Monate`）。**填模板时按年龄组选尺码体系**：婴儿月龄→`Kleinkind`/`Baby`，儿童岁码→`Kind`；遇到下拉空白先查级联，别当显示问题。
- **红框逼出来的补值可能是错的**：为消 `Größentyp` 红框，在父体行补 `height_type=Regular`，红框没了，却换来 28 父体 × 2 条 `99022`。父体骨架行的成组属性只能整段空，红框要按“父体该不该有这一列”判断，不是见红就填。
- **回传 summary 的 `Vorlage` 比上传模板多 3 列**（Submission Status / 属性错误数 / 警告数），SKU 从 A 列挪到 D 列，`A1` 不再是 `SKU`；拿回传表当模板会把状态列写进 SKU。一律按第 5 行 API 名定位，且修复要拿**原始上传文件**做底。
- **read_only 模式别用 `ws.cell(r,c)` 随机访问**：3046×63 的表会变成几分钟；必须一次 `iter_rows(values_only=True)` 读成 list 再取。
- 错误文件里“按错误代码”表的字段写作 `Bekleidungsgröße (BJ)`（无行号），“按 SKU”表写作 `Bekleidungsgröße (BJ8)`（带行号），正则要兼容两种。
- 表头识别：A 列等于 `SKU` 的那行是列名行，其 +1 行是 API 名、+3 行是首条数据（中间是示例行）。
- 列位优先用 API 名匹配（如 `apparel_size...#1.size` / `...#1.size_to`、`main_product_image_locator`），不要按字母猜。
- 用 openpyxl 整体读写 `.xlsm` 会丢校验/条件格式甚至宏；必须走 zip 级替换工作表 XML。
- 清空单元格时保留 `s=` 样式属性（`<c r="BH8" s="82"/>`），否则整列样式会变形。

## 迭代约定（每跑完一单就回来补这里）

**每单必做**：往 `references/error-log.md` 追加一行台账（日期 / 批次 / product type / 规模 / 错误码×条数 / 根因 / 处置 / 重传结果），这是跨批次查“这个码以前怎么修的”的唯一入口。

1. **新错误代码** → 加进“常见代码处置表”，同时在脚本 `MANUAL` 字典补中文处置文案；能自动修的，在 `main()` 加一个 transform 并在自检里断言改了几格。
2. **新模板结构**（列位不同、多出/少掉工作表、语言不是德语、`.xlsx` 而非 `.xlsm`）→ 写进“踩坑记录”，并优先改用 API 名匹配而不是列字母。
3. **用户纠正过的判断**（例如某个报错该不该动表、哪些 SKU 算同一家族）→ 直接写成硬规则，避免下次再问一遍。
4. 每次交付的“修复记录” sheet 里保留了本次全部改动明细，它就是下次的回归基线：新脚本跑完先和上一份成品逐格比对，0 差异才交付。
5. **预检命中但后台没报的规则** → 先别删，记进 `references/error-log.md` 的「假错教训」，改判定条件（典型：`GTIN-Freistellung` 允许产品 ID 为空）。反之，后台报过、预检没抓到的，必须补一条规则——否则下次还是等 48 小时才知道。
