# 新变体模板字段映射（PET_TOY / 德国站实例）

> 列号只对本套模板有效；**定位列一律用第 5 行 API 名**，不要按字母猜。换到新品类时先读 `Vorlage` 表第 4 行（德语表头）+ 第 5 行（API 名）重新对齐。
> 模板表结构：R1–R2 settings/说明（绝不能改），R3 参考标签，R4 列名，R5 API 名，R6 `ABC123` 示例行，R7 起数据。

## 1. 身份与关联列（按新变体身份固定填，不照搬样例的 ASIN/编辑动作）

| 列 | 德语表头 | API 名 | 新变体填法 | 样例（目录已有子体）对照 |
|---|---|---|---|---|
| C1 | Empfohlene Aktion | `::recommended_action` | `Neue Variante hinzufügen` | `In deinem Katalog gefunden > Keine weiteren Angaben erforderlich` |
| C2 | SKU | `contribution_sku#1.value` | 新变体自定义 SKU（自定义店铺前缀+日期） | 已有子体 SKU |
| C3 | Produkttyp | `product_type#1.value` | 与样例一致（如 `PET_TOY`） | `PET_TOY` |
| C4 | Angebotsaktion | `::record_action` | `Erstellen oder Ersetzen (Vollständige Aktualisierung)` | `Bearbeiten (Teilaktualisierung)`（仅已有 ASIN 用） |
| C5 | Abstammungsgrad | `parentage_level[...]#1.value` | `Kind` | `Kind` |
| C6 | Übergeordnete SKU | `child_parent_sku_relationship[...]#1.parent_sku` | **照搬样例子体挂的父 SKU**（自定义前缀那个父 SKU），不是父体行自身 SKU | 样例 C6 值 |
| C7 | Variationsthemabezeichnung | `variation_theme#1.name` | 与样例一致；主题按后台弹窗定（`FARBE` 颜色 / `GRÖSSE` 尺寸 / `MODELL` 型号 / `STIL` 款式等） | 样例 C7 值 |
| C11 | Art der Produkt-ID | `amzn1.volt.ca.product_id_type` | `GTIN-Freistellung`（新建豁免） | `ASIN`（已有目录） |
| C12 | Produkt-ID | `amzn1.volt.ca.product_id_value` | 留空（新 ASIN 还不存在） | 已有 ASIN，如 `B0HT434MPV` |

**父 SKU 核对要点**：模板里常有两套 SKU——父体行自身 SKU（Eltern 行 C2）和样例子体实际挂的父 SKU（样例 C6）。新变体必须挂**样例 C6 那个**，先读样例 C6 照抄，不要读父体行 C2。

## 2. 内容列（按新变体自身数据填，逐款不同）

| 列 | 德语表头 | API 名 | 填法 |
|---|---|---|---|
| C8 | Artikelname | `item_name[...]#1.value` | 德语标题，尺寸/供电方式与五点、A+ 同一组数字 |
| C9 | Artikel-Highlight | `title_differentiation[...]#1.value` | 德语亮点（短卖点串） |
| C47 | Beschreibung | `product_description[...]#1.value` | 整段描述：五条五点用 `\n<br><br>\n` 连成一段 |
| C48–C52 | Aufzählungspunkt 1–5 | `bullet_point[...]#1..5.value` | 每格一条，以 `【小标题】` 开头；与 C47 对应一致 |
| C31 | URL Hauptbild | `main_product_image_locator[...]#1.media_location` | **白底产品图**；夜景/场景图降到副图 |
| C32–C39 | Andere Bild-URL 1–8 | `other_product_image_locator_1..8[...]#1.media_location` | 副图 URL，按顺序填 |
| C69 | Farbe | `color[...]#1.value` | 仅颜色主题填：颜色名；与父链接内已有颜色重复时加 `01# `、`02# ` 前缀（两位数字+#+空格）。尺寸/款式主题改填 Größe / Stil 等对应列 |
| C140/C142/C144 | 高/长/宽 | `item_length_width_height[...]#1.{height,length,width}.value` | 实物尺寸（数值） |
| C141/C143/C145 | 高/长/宽单位 | 同上 `.unit` | `Zentimeter` |
| C157/C158 | 商品重 + 单位 | `item_weight[...]#1.value` / `.unit` | 重量数值 + `Gramm` |
| C162 | Listenpreis mit Steuern | `list_price[...]#1.value_with_tax` | 含税标价 EUR |
| C186 | Menge (DE) | `fulfillment_availability#1.quantity` | **默认 500** |
| C190 | Ihr Preis EUR | `purchasable_offer[...]#1.our_price#1.schedule#1.value_with_tax` | 售价 EUR（与 C162 同值） |
| C216/C218/C220 | 包装长/宽/高 | `item_package_dimensions[...]#1.{length,width,height}.value` | 包装尺寸数值 |
| C217/C219/C221 | 包装单位 | 同上 `.unit` | `Zentimeter` |
| C222/C223 | 包装重 + 单位 | `item_package_weight[...]#1.value` / `.unit` | 包装重 + `Gramm` |

## 3. 样例继承列（从目录已有子体整列复制，新变体与大链接保持一致）

这些列与颜色/款式无关，照抄样例行即可，不要自己另填：

- 品牌 C10 `brand`、类目 C13 `recommended_browse_nodes`、型号 C26/C27、制造商 C28 `manufacturer`
- 属性：C59 Stil、C60/C61 Material、C67 Wasserfestigkeit、C68 Motivcharakter、C70 Größe、C72 Form、C73–C76 Thema、C90–C92 Rassenempfehlung、C93 Lebensmittel、C103 Netzstecker、C112 Muster、C113/C114 Einheiten、C116–C119 Komponenten、C121–C125 Verwendung、C132–C136 Verwendungsbereiche、C137 Duft、C138 Innen/Außen、C146 Spielzeug-Typ、C147 Hunderasse、C150 Packungen、C151 Haustiertyp
- 报价/合规/履约：C159 skip_offer=`Nein`、C160 Zustand=`Neu`、C185 Versandkanal=`Versand durch Händler (Standard)`、C215 Versandvorlage=`0`、C227 Ursprungsland、C228 Garantie、C230 Batterien、C254 Gefahrgut、C259 Flüssig、C265 Anleitung

## 4. 报红合规四列合法取值（必须在模板 `Gültige Werte` 下拉内）

| 列 | API 名 | 本单取值 | 说明 |
|---|---|---|---|
| C107 | `Zulässige Spannungsfrequenz` | `100 bis 240 Volt und 50 Hertz` | 从下拉 7 项里选，不要手打 |
| C227 | `country_of_origin` | `Hongkong`（或 `China`） | 沿用样例 |
| C230 | `batteries_required` | `Nein` | 文案不出现 Akku/Batterie/aufladbar/Netzteil，统一 USB 有线供电 |
| C254 | `supplier_declared_dg_hz_regulation` | `Nicht zutreffend` | 不含危险品 |

## 5. 常见留空项（样例也空，不阻塞上传）

GPSR 责任人邮箱、制造商邮箱、GPSR 安全声明等；若后台单独报红，再去后台对应资质位补，表里无字段。
