# 求解器逻辑与调参（以 `口径.yaml` `_版本` 为准）

## 字符数求解原理

`solve_copy.py` 与 `solve_bullets.py` 都用 `itertools.combinations` / `product` 穷举词池子集，逐条计算 `len()`，只保留落在目标区间的候选。这是唯一可靠的字符数控制方式。

**禁止**用心算、估算或让模型自己"数一数"来控制字符数。实测中，手写 10 条有 8 条字符数虚报；模型自生成的第一批 26 条中，10 条标题和 25 条亮点不合规。

## 标题求解要点（关键词优先 + 最多 1 个最大卖点）

- 核心骨架：`[brand] {main_kw...} {main_sell} {extra_kw...}`；`main_kw` 按词池真实热度与贴合度前置，`main_sell` 最多 1 个（按三步判据：热度 → 差异度 → 同等时比类型〔结构/版型 > 材质 > 风格〕，面料词为核心检索词时例外；旧固定排序已作废）。**`main_sell` 不得是尺码体系词**：Große Größen / Plus Size / Übergrößen / Kurzgröße 会被 `fit_title` 前的兜底剔除并打印 `[params] ... 属尺码体系词` 提示，`title_valid` 亦整体拒绝此类标题，不预设固定人群/品类词/款型槽位（含非服装品类）
- 评分：`(词池热度覆盖, 长度逼近 72, -补充词数)` —— 先保高热度主词前置与贴合，再逼近 72 字符
- 候选即过滤：命中 BANNED、`--banned-extra`、官方禁符/促销/主观词/全大写/虚词首字母大写、同一单词 >2 次、`&` 的候选直接丢弃
- 标题长度硬上限 75（官方 2026-07-27 起，含空格；亮点 125，合计 200）；父体标题不放颜色与尺码，不写 cm/克
- **已知问题**：若不做专属词优先，求解器会把十几条标题尾部都填成同一组通用词，丢掉 Fleece / 5XL / Waffel / Cord 等真实卖点。当前评分已修复此问题。
- **词池不足**：`main_kw + extra_kw` 至少给 3–5 个词池真实词；凑不满 68 时补已核实的实物属性词，不臆造、不堆不适用词

## 亮点求解要点（逗号短语，非完整句）

- `hl_phrases` 给 4–7 个逗号分隔短语（素材取自已核实五点/实物图/材质字段），穷举组合卡进 **110–125 字符**
- 不整句复读标题、不要求人群词开头、无句末句号、无装饰标点（`!?_;:|~#<>` 禁用）
- 季节词（Winter/Herbst…）与保暖表述只在实物绒面图 + 材质字段双支撑时用，薄款禁用
- 短语素材必须来自 Step 1.6 实物核对；看不清或源数据没写就不写

## 五点求解要点（官方口径）

- 输入 schema v2：每条 `{h, c:[必选首句, 可选分句...]}`；组合 = `"{h}: " + "; ".join(subset)`，首句必选，其余分句按序可选
- 对每条穷举分句子集，保留 `item_min <= len <= item_max`（默认 200–254）的候选，取**最长**组合；全不达标就 FAIL 并打印可达长度 `attainable=[...]`，按提示给该条补/删分句
- 输出 `b1..b5` 单条 + `bullets` 合并串（**5 条之间用 `<br><br>` 连接，固定 4 处**）；单条 200–254、合计 1024–1294；分号只在条内，不换行，单条内不放 `<br>`
- 硬检查（`check_text`）：`"小标题: 描述"`（冒号+空格、小标题 ≤80 字符且不含冒号、大写开头）、正文大写开头、**条内无 `.`**、句末无标点、无 `&`、无 `【】`、无 bad symbols、无 banned/`--banned-extra`、无绝对化承诺词（`CLAIM_RE`：garantiert / Garantie / maximal* / hochwertig* / ideal* / langlebig* / stets / perfekt* / absolut / Bestseller / Testsieger / Nr. 1 / unschlagbar / beste*）
- 参数编写要点：每条分句的全组合要能超过 254（求解器会裁到 <255），且至少有一种组合 ≥200；后续分句小写开头；每条只讲一个信息点、不要跨条复述；**5 条的主题与顺序按产品实际卖点定，不固定模板**；第 5 条固定 `Lieferumfang` 正面交付
- 长度控制仍靠穷举，禁止心算；若某条卡在 198/255 这类边界，直接改该条分句的措辞/增删分句，而不是放宽阈值

## 校验器要点

`validate.py` 逐条检查：

- 标题/亮点字符区间（68–75 / 110–125）、标题同词 ≤2、亮点 4–7 个逗号短语、非完整句
- 官方合规：禁符 `! $ ? _ { } ^ ¬ ¦ ~ # < > * ™ ® © € … † ‡ ¢ £ ¥ ±`、`&`、emoji、促销/主观词、**绝对化/性能承诺词**（garantiert / maximal* / hochwertig* / langlebig* / ideal* / stets / perfekt* / beste* 等，与 `solve_bullets.py` 同源）、全大写词、英文式虚词首字母大写（标题/亮点）、占位符、ASIN、网址/邮箱/电话、保证语、对比语
- 五点：5 条；每条 `--item-min 200`–`--item-max 254`；合计 `--bulk-lo 1024`–`--bulk-hi 1294`；每条必须以 `小标题: 描述` 开头（半角冒号 + 空格，小标题 2–80 字符、无第二个冒号、大写开头；正文大写开头）；**条内无 `.`、句末无标点**；4 处 `<br><br>`；无重复条目；不重复面料成分/护理说明/原产国；第 5 条 `Lieferumfang` 正面交付、不点名未含商品；`【】` 一律报错
- 剔除词命中（含 `--banned-extra`）；`%` 成分百分比给 warning（需人工决定是否删除）
- copy 与 bullets 的 SKU 集合一致

任何 FAIL 都必须回参数阶段修正；不得人工"看着差不多"放行。

## 通过命令行覆盖默认值（v2.19）

```bash
python scripts/solve_copy.py p.json out.json --parent --banned-extra "herren,damen,männer,men's,frauen"
python scripts/solve_bullets.py p.json out.json --min 200 --max 254 --target 228 --banned-extra "herren,damen"
python scripts/validate.py copy.json bullets.json --parent --score --banned-extra "竞品词1,竞品词2"
```

### v2.19 / v2.20 / v2.21 高转化求解策略
- **`solve_copy.py` / `solve_title_hl.py`**：
  - **第一优先级 `title_candidates` 自然德语候选模式（v2.20）**：参数中提供自然流畅的完整德语标题候选（带 `mit` / `,` 节奏，零生造怪词），脚本只做硬规则过滤（68–75 字符、禁词、**同义词零重复**、属性零矛盾、全字段颜色校验、人群词含则前置）与跨 SKU 防重优选，不再暴力空格拼词。
  - 兼容旧 `main_kw + extra_kw` 模式：支持 `{"kw": "...", "vol": 12000}` 带权重对象、前 45 字符黄金区加权、尾词泛化废词轻罚及批量跨 SKU 自动避让（`--allow-dup-titles` 兼容旧行为）。
  - 亮点评分惩罚 **Title-Highlight 重叠率 >20%**、万金油废短语（`vielseitig kombinierbar`）与负向劝退短语（含 `ohne Stretch-Anteil`）。
- **`fill_copy.py`（v2.20 / v2.21）**：默认开启 **逐父体 SKU 动态打包 `250词`**（仅排除本款标题+亮点已覆词根、`--legacy-pool-st` 兼容旧整类轮询）；`v2.21` 升级为 **两段式满载补词**（自动加载词池下 `_st_extra.json` 或 `--extra-st-json`，优先本类词池，不足上限时补同品类扩展长尾词至 `230–249 UTF-8 字节`，支持 `--min-st-bytes 230` 强断言），并统一对单/多色父体剔除具体颜色词与裸欧码数字；`关键词`（`Modellname`）列在多色父体下自动过滤颜色与欧码词。
- **`audit_official.py` / `check_copy_quality.py`（v2.21）**：新增 `250词 < 230B` 自动告警（`WARN`）与字节分布统计表。
- **`pack_250_cells.py`（v2.20）**：新增 `--strip-colors-sizes`（严保 `回填关键词` 与 `_gjc.txt` 保留 `für/mit/for`）。
- **`solve_bullets.py`**：新增 `--target`（默认 `228`），优先选择无注水尾句、低 AI 模板腔、贴近目标长度的组合，同时输出同款高重叠与跨款小标题重复率 >25% 预警。
- **`validate.py`**：新增批量重复标题（默认 ERROR）/ 高相似 / 属性矛盾 / 多色串色 / 负向劝退（豁免痛点消除句）校验与 `--score` 0–100 评分卡。

若用户修改了字符区间/标点上限，优先用命令行参数覆盖，不要改脚本源码。
