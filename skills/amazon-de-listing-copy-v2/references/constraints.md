# 硬约束与用户规则偏好（以 `口径.yaml` `_版本` 为准）

依据：Amazon Seller Central《商品名称要求和指南》《商品要点要求》《搜索优化》《有效使用搜索词》《计划政策变更》（2026-07-27 起标题 75 字符 + 商品亮点 125 字符，合计 200）；课件《标题书写技巧》；用户 2026-12-14/15/16/23/26 口径。数值/边界/硬规则唯一权威：`amazon-de-pipeline-flash/config/口径.yaml`（当前 `v2.22`）。

## 1. 字符数与平台上限

| 字段 | 平台上限（现行） | 生成区间 | 目标值 | 备注 |
|---|---|---|---|---|
| 标题（商品名称） | ≤75 字符（含空格；2026-07-27 起，旧 200 不再用） | 68–75 | 72 | 超限/违规会被搜索抑制 |
| 亮点（商品亮点 Highlight） | ≤125 字符（含空格），与标题合计 ≤200 | 110–125 | 122 | 4–7 个逗号分隔短语；仅标题≤75 时启用 |
| 五点总长 | 官方至少 3 条、每条 10–<255 字符（Seller Central EU 页） | 5 条 × 200–254 | 约 1125 | 含 4 处 `<br><br>`，合计 1024–1294 |
| 单条五点 | <255 字符（EU 帮助页）；格式「小标题: 描述」 | 200–254 | 约 225 | 每条一个信息点（主题按产品定），条内分号，无 `.` |

## 2. 标题公式（关键词优先 + 最多 1 个最大卖点）

**人群词含则前置（仅当标题本身含 `Damen / Herren / Mädchen / Jungen / Kinder / Baby` 时放开头，不含则不硬凑）[2026-12-25 用户澄清] + 多个真实高热度主关键词（按重要/贴合度前置，逐款核实）+ 最多 1 个最大卖点**。关键词排序按该品类词池真实搜索热度与逐款实物核对结果动态判定，泛化氛围词往后放或舍弃。

- 最大卖点选谁按三步判据（v2.21.5，热度优先）：①词池真高热度、可独立成词的检索词 → ②同类竞品标题普遍缺失的差异点 → ③两者相当时才比类型（结构/版型 > 材质 > 风格）；面料词若为品类核心检索词（`Pailletten`/`Fleece`/`Samt`/`Leder`/`Kaschmir`）可靠前，非服装类目不做类型排序。旧固定排序「大码 > 领型/袖型/版型/结构 > 面料」已作废。每款仅 1 个，其余卖点全部移入亮点。
- **尺码体系词禁入标题（v2.21.6）**：`Große Größen` / `Grosse Groessen` / `Plus Size` / `Übergrößen` / `Uebergroessen` / `Kurzgröße` 一律不写进标题，无类目例外、无大码豁免；`Slim Fit` / `Oversize` 属版型不算尺码，可写。大码信息改走亮点短语（`Bis Größe 52` / `In Großen Größen`）+ 关键词与 250 词列 + 父子体尺码属性。脚本硬拦：`solve_title_hl.py`（剔除并提示）、`validate.py`（ERROR）、`audit_official.py`（BLOCKER）。
- **测量值与具体码号**：数字+`cm/mm/g/kg` 与 `XS–6XL`、欧码 32–60 都不进标题；测量值进亮点，码号进子体尺码属性，包装尺寸重量进产品表专用字段。
- **人群词由参数 `crowd` 决定**：女童 `Mädchen` / 男童 `Jungen` / 男女同款 `Kinder` / 婴童 `Baby` / 成人 `Herren`、`Damen`。**禁止把人群写死在脚本里**；男女童/Unisex 写 `Kinder`，不许为「更偏男童流量」改 `Jungen`。
- **品牌 `brand` 可选**：产品表没有品牌列就不写、不臆造；有品牌时必须放第一位并计入 75 字符（放不下按课件可省）。
- 标题只写真实匹配的同义/近义品类词，不跨类借词；父体标题不放颜色与尺码，不写 cm/克（放专用字段）。
- 禁止：促销语（kostenloser Versand、Rabatt、SALE、Angebot、gratis、100%ige Qualitätsgarantie…）、主观/绝对化词（Bestseller、Hot Item、Testsieger、Nr. 1、perfekt…）、限制短语（FSA/HSA eligible）、价格/RRP/库存、可单独购买的配件信息、他人品牌、特殊字符（见 §5）、同一单词 >2 次（冠词/介词/连词与品牌名同样受限）、全大写、英文 Title Case、非德语词、不适用关键词。
- **德语正字法大写**：名词/名词化形容词首字母大写，形容词、动词、介词、连词小写（`mit`、`für`、`und` 不大写）；禁止全句每个词首字母大写或整条 ALL CAPS。
- 阿拉伯数字（`2` 而非 `two`），计量单位可缩写（cm / kg / g），但尺寸/重量不写进标题（放专用字段）。

## 3. 亮点公式（官方 Item Highlights，逗号短语）

**110–125 字符、4–7 个逗号分隔短语、非完整句**，承载标题放不下的其余卖点（领型/袖型/版型/材质/工艺/风格/适用场景）。仅当标题 ≤75 字符时启用（标题超长报 100476 Item Highlight is currently unsupported）。

- **不整句复读标题**：允许与标题主词适度重合，但不得把标题整句换个顺序再抄。
- **无「以人群词开头」要求**：官方明文只要求「以逗号分隔的短语撰写，而非完整句子」（GYYX9DD4VB6XKQRC / 卖家大学 CN_GS_Listing_Basics）。
- **短语素材必须来自核对过的实物图 / 字段**（Step 1.6）：图上/源描述确认的才写。反例：图上是松紧褶皱裤脚就不能写 `gerippte Beinabschlüsse`；腰头被卫衣下摆遮住、源描述只有 elastic waistband 就不能写 `Kordelzug`。材质以 EU Material 字段为准（`Polyester` → `weichem Polyesterstoff`），英文描述里的 `cotton` 不可信。
- **语法**：1–9 写文字（`Zweiteiliges Set`，不写 `2-teiliges`）；保留德语变音字母；`&` 清零；无句末句号、无装饰标点（`!?_;:|~#<>` 禁用）；德语复合词连字符 `-` 放行。
- **季节词**（Frühling / Sommer / Herbst / Winter）与保暖表述（`Fleece-Innenfutter / isolierend`）只在实物绒面图 + 材质字段双支撑时用，薄款禁用。
- 防坑/免责词（`(Nur Hose)`、`ohne Schuhe`）不放亮点，放五点。

## 4. 五点（Bullets）

官方来源：Seller Central Europe《Bullet point guidelines / 商品要点要求》(GX5L8BF8GLMML6CX)、《完善商品详情》(G10521)、《特色要点》(200291790)、BISS EU Product Listing Guide、德国站上传模板字段说明。

- **条数与长度**：5 条（官方「至少 3 条」，最多 5 条）；**每条 200–254 字符**（官方 <255，200 为本链信息量下限）；合计 1024–1294；`<br><br>` 连接、4 处。
- **结构**：每条 = `小标题: 描述`（**半角冒号 + 空格**，不用【】）；句段式（sentence fragment）；**句末不加标点、条内也不出现句号**；一条内多个分句用 `; ` 隔开；首句大写，后续分句按德语正字法小写开头（名词/代词照常大写）；小标题大写开头、不超过 80 字符、不含冒号。
- **信息分工（官方只要求「每条只讲一条唯一信息、跨条不复述」，不规定主题顺序）**：按该产品真实卖点排序、挑最值得说的 5 点；下面只是常见参考分工，可换顺序也可替换主题：
  1. 版型/上身效果 + 腰头/闭合
  2. 材质与触感 + 属性
  3. 专属细节（口袋 / 门襟 / 蝴蝶结 / 印花 / 组成件等）
  4. 场景与搭配
  5. `Lieferumfang`：正面交付 1x 本品 + 按胸围/腰围核对尺码表 + 色差中性提示
- **意图长尾配额（v2.22 收敛版，校验层 WARN）**：建议**最多 2 条**五点正文承载场景/人群意图型长尾（`party*`、`silvester*`、`weihnachtsfeier*`、`hochzeit*`、`gala`、`cocktail*`、`büro*`、`alltag*`、`urlaub*`、`freizeit*`、`yoga`/`fitness`/`jogging`、`schwangerschaft*`/`umstands*`、`mollig*`/`curvy`/`Größe 44–56`），**单条最多 2 个归一词根**，**同一词根不跨条重复**，0 条合规（给 INFO）；**只统计正文，小标题不算埋词位**。已排除 `abend*`/`feier*`/`sport*`/`bewegungsfreiheit` 等高误报词；`solve_bullets.py` 保持稳定不作默认硬 FAIL 裁剪，`validate.py` 与 `check_copy_quality.py` 输出柔和 `WARN` + 复述标题 `WARN` + 0 条 `INFO`。
- **禁止重复专用字段**：面料成分、护理说明/洗涤保养、原产国（都有专属字段，不在五点重复）。
- **第 5 条统一写 Lieferumfang**：只写正面交付 1x 本品 + 按胸围/腰围核对尺码表 + 色差中性提示；**不点名本 ASIN 未包含的其他商品**；不写护理/包装清单。
- **分行靠 `<br><br>`，分号不换行**：`; ` 只是同一 bullet 内的句段分隔；合并成「五点描述(完整)」字段时 5 条之间用 `<br><br>` 连接（固定 4 处）；单条 `bullet_point` 字段内不放 `<br>`。
- **用词**：数字 1–9 写文字（名称、型号、测量值除外）；数字与单位间空格（`60 ml`）；禁缩写 `qty / pkg / w/ / approx.`；**禁绝对化/性能/对比承诺词**：`garantiert / Garantie / maximal* / hochwertig* / langlebig* / ideal* / stets / perfekt* / absolut / Bestseller / Testsieger / Nr. 1 / unschlagbar / beste*`。
- 仍禁：emoji、`™ ® © € … † ‡ ¢ £ ¥ ±` 等符号、占位符（`N/A`、`TBD`）、ASIN、退款/质保/无条件退货等保证语、公司信息/网址/联系方式、整条全大写、主观/性能/对比声明、与竞品比较、引用本 ASIN 未包含的其他商品、`&`、`【】`。
- **膝部卖点按原文/实物写**：源文 `Segmented split cutting, adds extra room at knees` 只能写 `Extra Platz am Knie` / `zusätzlicher Raum am Knie`，**不要写 `Knie-Einsätze`**；图上和描述都无膝部结构的款不写膝部卖点。
- **材质用词按品类身份**：Softshell 款写 `weichem Softshell-Material` / `Softshell`，不要因 材质品名=斜纹布 就写 `Twill`；`Twill` 只在非 Softshell 的斜纹梭织款用。商品名/描述写 `Fleece Lined / lined with fleece` 且用户确认的款，必须把 `Fleece-Innenfutter` 写进标题或亮点（秋冬核心词）；若 9 张图全是外观无内里实拍，交付时标注“建议补工厂内里实拍”。
- **尺码表异常必报**：发现 `Hip`（臀围）小于或接近 `Waist`（腰围）、缺 Hip / 缺 Waist 的链接，在交付说明单独列清单让工厂复测，**不改原表第 1–60 列**。
- 变体数据一致：父子行同文案。

## 5. 符号与用词

- `&` 在标题、亮点、五点中**全部清零**，改用 `und` 或逗号。
- 标题/亮点禁 `! $ ? _ { } ^ ¬ ¦ ~ # < > *`，以及 `™ ® © € … † ‡ ¢ £ ¥ ±`、emoji；`-` `–` `,` `(` `)` `/` 允许。
- 德语变音字母（ä/ö/ü/ß）原样保留，不转义。
- 不写推理过程、自我纠正、"等一下"等元话语。

## 6. 搜索词（250 词）

见 `amazon-de-250-words-backfill` 步骤 4（整词多格 + 词级规范化，每格 200–249 UTF-8 字节）。官方禁词：自有/他人品牌、ASIN、时效词（neu / aktuell / Angebot / Sale…）、主观词（beste / günstigste…）、亵渎冒犯词；单复数只取一种，已由规范化处理。

**合规体检分级**：官方搜索词帮助页把「避免重复词 / 单复数择一 / 避冠词介词短词」列入 **Tips（最佳实践）**，只有「他人品牌 / ASIN / 时效词 / 主观词 / 冒犯词」列入 **Prohibited（会被压制搜索或带来账户风险）**。故合规体检按三级出：
- **BLOCKER**：标题超 75 / 亮点超 125 / 五点单条 ≥255 或禁符、错人群、错品类、他人品牌、保证语、搜索词 Prohibited 词——必须改。
- **WARN**：搜索词格内重复词、单复数并存——属效率优化，非合规问题，可在交付说明提示但**不阻断上架**。
- **INFO**：与标题用词重复等提示。
体检报告需写明结论（如「重复词属效率优化、非合规问题，可直接上架」），不要把所有问题都报成红线。官方原文页：标题 GYTR6SYGFA5E3EQC、亮点 GYYX9DD4VB6XKQRC / 卖家大学 CN_GS_Listing_Basics、五点 GX5L8BF8GLMML6CX、搜索词 G23501 / G10471。

## 7. 剔除清单

内置兜底（`solve_copy.py` / `solve_bullets.py` / `validate.py` 同源）：

```
nike, adidas, champion, under armour, fruit of the loom,
geschenk, geschenkidee, geburtstag, weihnacht, einschulung, ostern, present, gift, gutschein, überraschung
```

- 礼物/节日类词（`geschenk…` 等）为用户 2026-12-15 口径：标题/亮点/五点一律不得出现。
- **错季/错品类/错误人群词按批用 `--banned-extra` 传**（不要写进全局 BANNED，否则做秋冬/加绒或换人群就自伤）：如夏装薄款批传 `winter,warm,warme,gefüttert`；女童批建议 `herren,damen,männer,men's,frauen`；男童批 `damen,frauen,herren,männer,men's`；婴童男童批再加 `mädchen`。脚本/校验命令保持一致。

## 8. 品类闸门

- 词表品类与产品品类必须一致。
- 不一致时 STOP 并询问用户，禁止自行把 herren 改成 Jungen 之类"修复"。

## 9. 材质如实

- 中文成分与英文成分冲突时，用保守表述 `weiches Material` / `weiche Mischfaser`。
- 不用无法证实的材质词（尤其 `Baumwolle` 只在确认为 100% 棉时用；化纤用 `Sweatstoff` / `Polyester` / `Mischfaser`）。
- 加绒/抓绒款才可用 `Fleece` / `Isoliert` / `warm`；薄款禁用。

## 10. 父子行规则

- 每个父体及其所有子体写入**完全相同**的文案（父体标题本身不含颜色/尺码）。
- 写入范围 = 父体行 + 子体行；按表头名定位列（见 SKILL.md Step 8）。

## 11. 高转化质量标准（v2.19）

除了合规 `BLOCKER=0` 之外，建议每批文案跑 `validate.py --score` 与 `check_copy_quality.py` 达成 **整批均分 ≥85 / 优秀款 ≥90（S 级）**：
- **同店防内耗**：同批 **0 组 100% 重复标题**；高相似（Jaccard≥0.70）控制在最小；非 `Lieferumfang` 小标题跨款重复率 **≤25%**。
- **移动端前 45 字符黄金区**：最高权重主词与最大差异属性必须压进前 45 字符，避免尾部堆 `Chic / Locker / Leger / Bequem` 凑字。
- **属性零矛盾 / 多色零串色**：严禁 `3/4-Arm` 与 `Halbarm` 等属性冲突；多色父体标题与亮点禁用德语具体颜色词及其形容词变格（如 `silberne`）。
- **正向痛点消除**：严禁裸写 `unelastisch` / `nicht dehnbar` / `steif` / `kratzig` 等负向劝退词（`vermeidet Kratzen` / `ohne steifes Gefühl` 等正向消除句豁免）。
- **低 AI 模板腔与紧凑五点**：每款 `sorgt für / bietet / kombiniert / verleiht` 总计 ≤2 次；默认 `solve_bullets.py --target 228` 控制紧凑度，拒绝无脑塞满 254 字符与 `einzeln verpackt geliefert` 注水尾句。
- 完整方法论、负向转正向重构表与 16 组轮换小标题库见 `references/copywriting_excellence.md`。
