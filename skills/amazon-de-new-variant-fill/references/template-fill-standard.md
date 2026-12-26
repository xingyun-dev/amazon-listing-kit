# 新建链接批量上架：模板填写标准（复用件）

适用场景：手上没有现成大链接，要从零建父体 + 子体（或父体 + 单品），把官方 flat file（例如 DRESS / SWEATSHIRT / AUTO_PART / PET_SUPPLY）填成可直接上传的 `.xlsm`。
与"给已有大链接加变体"的差别：没有样例行可继承，全部口径要自己给；父子结构与主题选择完全由我们决定。

## 1. 三条铁律

1. **只写 `Vorlage` 一张表**：zip 级注入，替换 `xl/worksheets/sheet5.xml` 的 sheetData，其余部件逐字节复制。不要用 openpyxl 整本 `load → save`（会重写样式、共享字符串、条件格式，用户明确否决）。
2. **数据从第 7 行写，第 1–6 行原样**（设置、分组、德语表头、API 名、示例行）。第 6 行示例行保留不删，数据行沿用其样式并更新 `dimension`。
3. **列按第 5 行 API 名定位**，不记列号——同一字段在不同模板里列号完全不同（DRESS 352 / SWEATSHIRT 265 / AUTO_PART 264）。

## 2. 合法值

- 读 `Gültige Werte`：B 列标签 `split(' - [')[0]` 归一成字典。
- 枚举值一律**原样使用下拉串**（尺码写 `XXL (xx_l)`，不写 `XXL`），否则上传报"值不在有效值列表"。
- 同义字段备候选列表逐个试（领型 `Rundhals / Crew Neck / Rundausschnitt`），全不命中就告警不写，不硬塞自由文本。

## 3. 行结构与变体

| 行类型 | 写 | 不写 |
|---|---|---|
| 父体 `Abstammungsgrad=Parent` | SKU、产品类型、变体主题、标题、品牌、类目、（衣类）材质底色 | `child_parent_sku_relationship`、`parent_child`、`color`、`Modellnummer` |
| 子体 | SKU、父 SKU、`parent_child=Kind`、主题值、`Modellnummer`=原 SKU | `Abstammungsgrad` |
| 单品（独立链接） | SKU、标题、品牌、类目、自有属性 | `variation_theme`、`parent_child`、`child_parent_sku_relationship`、`Abstammungsgrad` 全不写 |

- **单品不要写 `Abstammungsgrad=Kind`**：会被判缺父 SKU + 缺主题而标红（实测 4 条单品 8 个红框，改留空归零）。
- **变体主题必须等于真实差异维度**：只有颜色不同才用 `FARBE`；功能款不同（"投影款 / 刹车感应投影款"）不要套颜色，否则子体无颜色值 → 上传报缺少变体主题值。
- 空壳行（父 SKU 非空且尺寸或颜色含逗号）整行跳过。

## 4. 固定口径

- `Markenname` 与 `Hersteller`：填模板下拉里的默认品牌（读取 `口径.yaml`，占位为 `YOUR_BRAND`，运行 `setup_config.py` 改为自己的品牌），不要用自定义 SKU 前缀当品牌。
- `Ursprungsland` = `Hongkong`（原样串，K 小写）。
- `Modellname` = 产品表「关键词」列；`Modellnummer` = 原 SKU 原样（子体填、父体空），不改写。
- `SKU` = 自定义前缀（如 `SHOP` + 六位日期）+ 原 SKU。
- 库存 `fulfillment_availability#1.quantity` = 500。
- 价格：`purchasable_offer[audience=ALL].our_price` = 最终展示售价；`list_price` = 划线价。
- `Versand durch Händler (Standard)`、`Versandvorlage` = 0、`Artikelzustand` = `Neu`。
- `Gefahrgutvorschriften` = `Nicht zutreffend`、`GPSR-Sicherheitsbescheinigung` = `Ja`。
- GPSR 邮箱：负责人 `responsible@example.com`、制造商 `manufacturer@example.com`（请改为 `口径.yaml` 中自己的真实邮箱）。
- `Anzahl der Artikel` / `Anzahl von Paketen` = 1；礼赠两项 Nein；年龄限制 Nein。
- `Figurtyp` 与 `Größentyp`（`apparel_size#1.height_type`）= `Regular`。
- 尺码：区间拆 `Bekleidungsgröße` + `Bekleidungsgröße bis`；单数 `1 Jahr`；成人 `S (s)` / `M (m)` / `L (l)` / `XL` / `XXL (xx_l)` / `3XL`–`5XL`。
- 颜色：`Farbzuordnung` 只取 20 个标准色（无 Pink / Wein / Holzoptik）；商品色名列可留「主色 - 造型名」。
- 图片：服装主图用白底图（通常是第 2 条代理链接），其余进副图 1–8；非服装用第 1 条代理链接。
- 单位一律模板合法串（Gramm / Zentimeter / Wattstunden）。

## 5. 必须留空

`Immer verfügbarer Bestand (DE)`（`is_inventory_available`，与数量冲突）、商品长宽高 `item_dimensions` 及单位（包装尺寸与重量照填）、`ships_globally`、`epr_product_packaging[...]` 整段（无 LUCID 号）、B2B 报价、`automated_pricing`、`minimum/maximum_seller_allowed_price`、`max_order_quantity`、`package_contains_sku`。

## 6. 红框自检

模板第 4 行没有红格式，红框来自每列一条的 `conditionalFormatting`（公式引用 `PTList0` 等定义名称，Python 无法求值）。只能读 Excel 渲染后的颜色：

```powershell
& 工作\scripts\red_excel2.ps1 -Path <xlsm>
```

- `DisplayFormat.Borders.Item(7|8|9|10).Color` / `Interior.Color` 偏红即标红；**Excel 颜色是 BGR 整数，红取低字节 `%256`**。
- 单份 40–90 秒；四份连查会转后台，用 `TaskOutput(block=true)` 取回。
- **上千行的大表要全量跑，别抽检（1446 行 × 298 列实测）**：`DisplayFormat` 每格都现场求值条件格式、跨进程 COM 调用，又没有 `EXCEL.EXE`（被 WPS 接管到 `et.exe`），约 1.0 秒/行 → 25 分钟以上。用 `amazon-de-pipeline/scripts/red_frame_check.ps1` 的三招压到 13 分钟：`python red_cols.py <xlsm> --out red_cols.txt`（只留挂了红框 dxf 的列：298→130）→ `-ColsFile red_cols.txt`；`ALL4=True`（红框四边同色）时加 `-Fast`（只读一条边）；`-ProgressEvery 100` 看进度。实测 `CHECKED_ROWS=1446 REDCOUNT=0 ELAPSED=775–825s`（两版脚本前后各跑一遍）。
- **阳性对照必做**：复制成品删掉 2 个已知必填格（别动 A 列——按 A 列非空判行，清空 A 列整行会被跳过），跑几行应恰好报出那两格（清空 E8/F8 → `R8C5`/`R8C6`）；否则 `REDCOUNT=0` 可能只是检查器没生效。
- 红框 = 必填未填：能填的自行填（`included_components`、`warranty_description`、`water_resistance_level`、`inner[...].material`、`apparel_size#1.height_type` 都是自由文本或合法值），填不了的列清单报告。

## 7. 上传前核对

1. 改动部件只有 `xl/worksheets/sheet5.xml`；缺失/多余 0；第 1–6 行逐字一致；下拉条数与原模板相同。
2. 红框能填尽填，剩余逐条说明原因。
3. 行数：父 / 子 / 跳过空壳与产品表一致。
4. 抽查价格、库存、品牌、原产地、`Modellnummer`、图片条数。
5. 输出"父体仍空必填列"清单给用户。

## 8. 坑

- **示例值污染**：AUTO_PART 的 `Enthaltene Komponenten` 示例 `Kameragehäuse, Batteriepaket`、`Prozentsatz der Akkulaufzeit` 示例 `>90%`、EPR 段示例 `Papier / Karton / 100 / 50`，照抄等于主动申报含电池或包装 EPR。
- **AUTO_PART 无电池字段**（无 `batteries_required` / `batteries_included` / `battery[...]` / `lithium_battery[...]`）：LED、电子类用它上架，后台拿不到电池申报，极易被德国电池 EPR（BattG / ERN）判不可售。要么换带电池字段的模板明确申报 `Nein`，要么先拿 ERN。
- **类目与标题一致**：宠物文案挂汽车类目会同时踩两套合规体系。
- 图片与文案避免电池仓、充电线、USB 口、`Akku` / `aufladbar`。
- 用户常在 Excel 打开产物 → `PermissionError`：先写 `_fill_out` 暂存，再逐份 `Copy-Item` 覆盖；被锁立刻告知，不静默重试。

## 9. 操作步骤

```powershell
python -c "import sys,os; sys.path.insert(0,'工作/scripts'); import fill_v3 as m; m.OUT=os.path.abspath('工作/_fill_out'); m.main()"
python 工作\scripts\check_v3.py
& 工作\scripts\red_excel2.ps1 -Path 工作\_fill_out\<文件>.xlsm
Copy-Item 工作\_fill_out\*.xlsm 交付\上架模板\ -Force
```

命名：`上架模板_{模板}_{产品中文名}_{父SKU}.xlsm`；同名旧版直接覆盖。模板填完即同步生成 SKU 绑定表（`ImportSkuMapTemplate_<批次>_已填.xlsx`，两列 SKU / 平台SKU），不等上架。

## 10. 套装模板 `COORDINATED_OUTFIT` 实测口径（261215DE：29 父体 / 1417 子体 / 跳过 17 空壳）

- **父子分工**：`common()` 那套（标题 / 亮点 / 五点 / 关键词 / 品牌 / ID类型 / 两个节点 / 描述 / 人群 / 材质 / 价格 / 库存 / 备货天数 / GPSR / part_number…）父子行都写；**父体只多留空这几项**：`child_parent_sku_relationship`、`color#1.value`、`color#1.standardized_values#1`、`size`、`material#1` 及全部图片；子体写 `Eltern` 反向的父 SKU + 颜色/尺码/材质 + 自己一套图。`color#1.value` 写原值（`01# Lila` 的编号前缀原样保留），`standardized_values#1` 去编号后映射标准色。
- **变体主题按父体内真实颜色数自动定**：颜色 >1 → `GRÖSSE/FARBE`（本批 1394 行 / 24 父体）；只有 1 色 → `GRÖSSE`（23 行 / 5 父体）。同父颜色数看 `亚马逊德国站颜色` 去重，不看行数。
- **节点按标题开头判人群，每行 2 个**（从 `Gültige Werte` 原样取）：`Mädchen` / `Kinder` → `…Bekleidungssets > Hosen & Top Sets (9222657031)` + 父级 `Bekleidungssets (1981256031)`（department `Mädchen` 或 `Unisex Kinder`、gender `Weiblich`/`Unisex`、age `Kind`）；`Jungen` → `Hosen & Shirt Sets (9222655031)` + `(1981167031)`；`Baby Jungen` → `Hosen & Shirt Sets (9222660031)` + `(1981025031)`（age `Baby`、department `Baby - Jungen`）。标题开头认不出人群就报错停下，别硬猜。
- **去 `[marketplace_id=…]` 后同名的列取第一个**：价格 `#170` 与 B2B 报价 `#179` 去掉市场后缀后 API 名相同，按前缀定位会撞车 —— `C(prefix)` 一律取最小列号；`closure#1.type#1`、`outer#1.material#1`、`item_weight#1.value` 这类带 `#` 的前缀同理（取最小列，避免落到后面的重复槽位）。
- **空壳行整行跳过**：父 SKU 非空、但 颜色 或 尺寸 含逗号（ERP 合并后的汇总串）→ 跳过（本批 17 个 SKU），报「父体数 + 有效子体数 + 跳过数 = 源表行数」；规范化 (父 SKU, 尺码, 颜色) 键必须 0 重复。
- **尺码规范化**：`2-3 Years` / `2-3Years` → `2-3 Jahre`、`3Years`/`10Years` → `3 Jahre`/`10 Jahre`、`0-6 Months` → `0-6 Monate`，纯数字 `110…170` 原样；否则同一父体下 `3Years` 与 `3 Jahre` 会成两个变体。
- **主图位逐 (父SKU, 颜色) 块实测**：先试父体级验证过的默认位；该块同位置 `border_white<0.9` 或 `all_white<0.5` 时，下载该块其余链接按「①纯白平铺 border≥0.98 且 0.28≤all≤0.86 → ②白棚 border≥0.9 且 all≥0.5」重选；其余 1–8 条按原顺序进 `other_product_image_locator_1..8`。本批 253 块：200 用默认位 / 48 改纯白平铺 / 5 改白棚模特；同色不同尺码共用同一张图（md5 相同）。
- **分类属性表**（本批 A–F）：闭合方式 A/B/E=`Pull on`、C/D=`Reißverschluss`、F=`Knopfleiste`（个别覆盖：`AQI261027005→Knopfleiste`、`YJN261119001→Reißverschluss`）；`included_components` A/B=`Sweatshirt`+`Hose`、C/F=`Jacke`+`Hose`、D/E=`Pullover`+`Hose`、`DJJ261030001` 三件套=`Sweatshirt`+`Jacke`+`Hose`；`item_type_name` E 类=`Strickpullover` 其余 `Trainingsanzug`；`fit_type` E=`Regular` 其余 `Locker`；`pattern` 按产品名称（纯色→`Einfarbig`、豹纹→`Tierdruck`、条纹→`Gestreift`、格子→`Kariert`，其余不写）；`collection` 冬=`Winter`/秋=`Herbst`/否则 `Alle`。
