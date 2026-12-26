---
name: amazon-de-new-variant-fill
description: 亚马逊德国站给已有大链接（父体 ASIN）批量添加新变体（颜色/尺寸/款式/型号等，变体主题按后台弹窗与模板定）：把后台「添加新变体」导出的 flat file 模板（.xlsm，Vorlage 表）填成可直接上传的文件。自动识别目录已有子体样例行、对齐其父子关联与合规/属性默认值，写入新变体的标题/亮点/五点/图片/变体属性/尺寸/重量/价格/库存，最后精简为只含待上传变体。当用户给了 Add_new_variant / 添加新变体 / 变体表模板 .xlsm，要求"往这个大链接加几个变体""按已有那款把新变体填进模板""对齐目录里已有的那款""只保留要上传的变体""填好这张上架表"，或提到 flat file 变体上传、ParentSKU 挂接、新变体上架时使用。
---

# 给已有大链接添加新变体（flat file 填表）

目标：输入后台导出的变体模板 + 新变体产品数据，产出一份只含待上传变体、父子关联正确、合规字段齐全、可直接回传后台的 `.xlsm`。

## 输入

| 文件 | 内容 |
|---|---|
| 后台模板 `*.xlsm` | `Vorlage` 表：R1–R2 settings（不能改），R3 参考标签，R4 德语列名，R5 API 名，R6 `ABC123` 示例行，R7 起数据；内含父体行、目录已有子体样例行、待填新变体行 |
| 新变体数据 | 源产品表（ERP 导出 / Listing 表）或现成 `variants.json`：SKU、标题、亮点、五点、图片 URL、变体属性、尺寸、重量、价格等 |

文案若还没写，先走 `amazon-de-listing-copy` 出标题/亮点/五点；颜色主题的去重前缀走 `amazon-variation-color-numbering`；定价口径走 `erp-de-markup-pricing`；上传后报错回修走 `amazon-flatfile-error-fix`。本 Skill 只负责把已定稿的数据填进模板并对齐样例。

## 场景分叉：加变体 vs 从零建链接

上面的三步流程针对"已有大链接、往里加变体"（模板里有样例行可继承）。若手上**没有现成大链接**，要从零建父体+子体或父体+单品（例如每批新品整批上架），改走 `references/template-fill-standard.md` 的标准：**只写 `Vorlage`（zip 级注入 `sheet5.xml`，禁用 openpyxl 整本保存）**、第 7 行起写、按第 5 行 API 名定位列、单品不写 `Abstammungsgrad`、变体主题必须等于真实差异维度、红框用 Excel `DisplayFormat` 自检。两种场景共用库存 500、尺码合法串、五点和图片规则。

## 模板里的三类行（先认清楚再动手）

按 C1「Empfohlene Aktion」标签区分，**不要照搬样例的动作类型和 ID 类型**：

| 行类型 | C1 标签 | C4 动作 | C5 层级 | C11 ID 类型 | C12 Produkt-ID |
|---|---|---|---|---|---|
| 父体行 | `Übergeordnete Zeile > Nicht bearbeiten oder löschen` | Erstellen/Ersetzen | Eltern | GTIN-Freistellung | 空 |
| 目录已有子体（**样例**） | `In deinem Katalog gefunden > Keine weiteren Angaben erforderlich` | Bearbeiten (Teilaktualisierung) | Kind | ASIN | 已有 ASIN |
| 待填新变体 | `Neue Variante hinzufügen` | Erstellen oder Ersetzen (Vollständige Aktualisierung) | Kind | GTIN-Freistellung | 留空（新 ASIN 尚不存在） |

**父 SKU 核对（最容易出错）**：模板里常有两套 SKU——父体行自身 SKU（Eltern 行 C2）和目录子体实际挂的父 SKU（样例行 C6）。新变体必须挂**样例 C6 那个**（通常是自定义店铺前缀的父 SKU），先读样例 C6 照抄，不要读父体行 C2。

**变体主题（C7）按实际定**：主题不一定是颜色，可能是 FARBE（颜色）、GRÖSSE（尺寸）、MODELL（型号）、STIL（款式）等，以后台弹窗和样例行 C7 为准；脚本缺省继承样例主题，JSON 里可用 `variation_theme` 覆盖。变体属性值写到对应主题列：颜色写 Farbe（C69），尺寸写 Größe，款式写 Stil，不要一律塞进颜色列。

## 工作流程

1. **先备份**：复制一份原始模板只读备份，后续所有改动在副本上做；出错可从备份干净重做。
2. **识别样例**：找到 C1 含 `In deinem Katalog gefunden` 的目录子体行；它是新变体对齐的默认值来源。读它的父 SKU、品牌、类目、材质、合规、包装、渠道等填法。
3. **填新变体专属字段**：SKU、标题、亮点、五点/描述、图片、变体属性、尺寸、重量、价格、库存（见 `references/field-mapping.md` 列映射）。
4. **继承样例默认值**：与颜色/款式无关的属性（品牌、类目、材质、属性标签、合规、包装单位、履约渠道、状态、说明书等）整列沿用样例；图片不沿用样例，只取新变体自己的图。
5. **精简提交文件**：最终只保留待上传的新变体行；父体行、目录已有子体行、`ABC123` 示例行都不进提交文件（父体已在目录，重传无意义）。
6. **校验后交付**：核对行数、父 SKU、库存、价格、必填空值、DV 条数；交 `.xlsm` 给用户回传。

## 硬口径（默认遵守，用户另有要求时覆盖）

- **库存**：统一填 `500`；`Immer verfügbarer Bestand (DE)`（`is_inventory_available`）留空，与数量冲突。
- **变体属性去重**：仅当主题为颜色时，与父链接内已有颜色重复才加 `01# `、`02# ` 序号前缀（两位数字+#+空格），颜色名拼写保持原样只加前缀；尺寸/款式等其他主题按各自属性值填，不套颜色前缀。
- **供电表述**：文案不出现 Akku / Batterie / aufladbar / Netzteil 等电池、充电字样；统一表述为 USB 有线供电（USB-Kabel / USB-betrieben）。
- **主图要挑，不能盲取第一张链接**：产品表里 `代理链接 1…9` 的位置含义随供应商而变，不同品各不相同 —— 实测同一批里，连衣裙/条纹的子体 `1` 就是白底模特（可直接当主图），而女士两件套的子体 `1` 全是街拍场景、`2` 才是本色白底，父体行 `1` 又是「模特大图 + 多色小图」拼贴，`3` 常是尺码表。拼图 / 尺码表 / 带卖点字的图当主图必被判违规，甚至整条链接「已禁止显示搜索结果」。做法：**每品先抽 1 个代表 SKU 把 `1–9` 全下载拼一张对照图，确认「本色 + 白底 + 无字」在第几位，再按此位填整品**，不要写死列位；同款多色拼图不要指望亚马逊替你拆。夜景、场景图、尺码表只放副图。
- **五点结构**：每条以 `【小标题】` 开头；C47 整段描述用 `\n<br><br>\n` 把五条连成一段，C48–C52 每格一条，前后一致。
- **合规四列**（取值必须在模板 `Gültige Werte` 下拉内，不要手打）：
  - 电压频率 `100 bis 240 Volt und 50 Hertz`
  - 原产地：加变体沿用样例；从零建链接填 `Hongkong`
  - 品牌 `Markenname` / `Hersteller`：加变体沿用样例；从零建链接读取 `口径.yaml` 品牌配置（占位为 `YOUR_BRAND`，首次使用先跑 `setup_config.py`）
  - 电池 `Nein`
  - 危化品 `Nicht zutreffend`
- 改动单元格标蓝、重点标红；保留原表行高、列宽、下拉校验，不做无关改动。

## 脚本用法

`scripts/fill_new_variants.py` 完成样例识别、默认值继承、专属字段写入、精简与校验。

```bash
python scripts/fill_new_variants.py \
  --template Add_new_variant.xlsm \
  --data variants.json \
  --out Add_new_variant_fertig.xlsm \
  --prune
```

- `--prune`：写入前清掉模板自带数据行（保留 R1–R6 表头），新变体固定从 R7 起写；不加则保留原行便于对照。
- `--dry-run`：只体检和出校验报告，不写文件。
- `--out` 省略时按模板名自动加 `_fertig`。

### `variants.json` 结构

```json
{
  "variants": [
    {
      "sku": "SHOP260101XKL260101003",
      "parent_sku": "SHOP260101CYI260101001",
      "title": "德语标题",
      "highlight": "德语亮点",
      "bullets": ["【小标题】第一条", "第二条", "第三条", "第四条", "第五条"],
      "description": "整段描述，缺省时由 bullets 用 <br><br> 连接",
      "variation_theme": "FARBE",
      "color": "Schwarz",
      "price": "36.98",
      "qty": "500",
      "offer_price": "36.98",
      "length": "18", "width": "16", "height": "15",
      "weight": "350",
      "pkg_length": "18", "pkg_width": "16", "pkg_height": "15", "pkg_weight": "350",
      "directions": "德语说明书，缺省继承样例",
      "voltage_frequency": "100 bis 240 Volt und 50 Hertz",
      "images": ["主图白底URL", "副图1", "副图2"]
    }
  ]
}
```

`parent_sku` 缺省时自动取样例 C6；`voltage_frequency` 缺省取默认合法值；`description` 缺省由 bullets 生成。

## 工程坑（务必避开）

- **openpyxl 多次重存会累积丢数据验证**：DV 条数会从 702 掉到 386。尽量单次加载、单次保存；需要干净重做时从原始备份加载，不要在已改过的文件上反复叠存。
- **保留宏**：加载 `.xlsm` 用 `keep_vba=True`。
- **按 API 名定位列，不靠列字母猜**：列位随品类/回传模板会变；以第 5 行 API 名匹配，维度/包装尺寸精确命中 `.{length|width|height}.value`，避开同名 `.unit` 单位列。
- **单位列继承样例**：长/宽/高/重量的 `.unit` 不写专属值，从样例复制（Zentimeter / Gramm）。
- **图片列不继承样例**：新变体有几张图就填几张，多余副图列留空，不要沿用样例图。
- **电池相关整组字段**：电池选 `Nein` 后，电池成分、电池重量、锂电等子列保持留空，不要从样例带值。
- 模板第 1–2 行 settings、第 5 行 API 名行绝不能改。

## 交付说明要点

交付 `.xlsm` 时正文说明：每个变体的 SKU / 父 SKU / 变体属性 / 库存 / 价格；继承自样例的字段范围；仍待人工确认的真实性疑点（临时代理图链长期有效性、GTIN 豁免资质、GPSR/责任人邮箱留空等）；以及上传后若报错，交 `amazon-flatfile-error-fix` 处理。
