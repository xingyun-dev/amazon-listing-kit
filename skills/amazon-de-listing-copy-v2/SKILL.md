---
name: amazon-de-listing-copy-v2
description: 亚马逊德国站「取词 + 文案」一体 skill：从产品表先按实物图分类、给每类反查种子词，把竞品词表（反查 / 前台抓 / 用户自带）合并去重、三层合规过滤、按 UTF-8 字节打包 250 词，建立该类词池；再用求解器生成标题 / 亮点 / 五点描述并按表头名回填产品表。Use when the user provides an Amazon product table and asks for 分类、取词、反查关键词、250 词、标题、亮点、五点描述，or asks to fill/update those columns. Handles parent-child SKUs, hard character limits, banned-word lists, German copy conventions, and machine-verified character counting. 这是「求解器版 / v2 版」，与整链包内的 amazon-de-listing-copy（生成回填版）是两套独立实现；当用户明确说「求解器版」「v2 版」「solver 版」「按 SOP 手册跑文案」「本机原有那一版」时优先用本技能。整链（amazon-de-pipeline）的第 4 步「取词 + 文案」即由本技能一次完成。
agent_created: true
---

# Amazon DE Listing Copy（口径版本见 config/口径.yaml 顶层 _版本）

## Overview

Generate a complete Amazon Germany listing-copy set for every parent SKU in a product table: **a keyword pool per category, then** a title, a highlight line, and five bullet points. The core principle, learned from repeated failures, is that **character counts must never be computed mentally** — always solve and verify with the bundled scripts. Content understanding belongs to the agent; precise character fitting belongs to code.

**口径权威**：`amazon-de-pipeline-flash/config/口径.yaml`（版本号看它顶层 `_版本`，不在本文档写死）是数值/边界/硬规则的唯一权威。本 skill 的文档与脚本已全部按该配置覆盖为最新版，不再保留旧槽位、旧亮点模板或旧五点边界。长度/禁词/禁符等默认参数在脚本中已写为最新值，如需调整先改 `口径.yaml` 再同步脚本。

**Scope**：本 skill 从「只写文案」扩为「取词 + 文案」一段完成 —— 分类 → 每类种子词 → 拿到该类词表 → 三层过滤 → 建词池 → 逐款匹配判定 → 实物核对 → 求解文案 → 回填 → 合规体检。**`amazon-de-pipeline` 里的「3.5 取词闸门」整段删除**（不迁移、不保留四选一提问），取词在本 skill 内按 Step 1.3 直接做。

## When to use

- The user supplies a product spreadsheet and wants 分类 / 取词 / 250 词 / 标题 / 亮点 / 五点 —— 任何一项或全部。
- The user supplies a product spreadsheet and a reverse-keyword spreadsheet, and wants title/highlight/bullet copy for each parent.
- The user asks to write generated copy, or the keyword / 250-word columns, back into the product table (parent rows + child rows).
- The user asks to revise existing copy under the same constraints (fewer `&`, more category words, longer bullets, competitor structure, etc.).

## Default hard constraints（数值与边界以 口径.yaml 为准）

Apply these unless the user explicitly overrides them. The full rule set lives in `references/constraints.md`.

| Field | Constraint |
|---|---|
| Title | **≤75 字符，内部 68–75**；公式 = **人群词含则前置（仅当标题本身含 `Damen / Herren / Mädchen / Jungen / Kinder / Baby` 时放开头，不含则不硬凑）[2026-12-25 用户澄清] + 多个真实高热度主关键词（按重要/贴合度前置，逐款核实）+ 最多 1 个最大卖点**；关键词排序按该品类词池真实搜索热度与逐款实物核对结果动态判定，泛化氛围词往后放或舍弃。最大卖点选谁按三步判据（热度优先）：①该词是否词池真高热度可独立成词的检索词 → ②是否为同类竞品标题普遍缺失的差异点 → ③两者相当时才比类型（结构/版型 > 材质 > 风格）；面料词若为品类核心检索词（Pailletten/Fleece/Samt/Leder/Kaschmir）可靠前，非服装类目不做类型排序。**标题一律不写尺码体系词**（Große Größen / Plus Size / Übergrößen / Kurzgröße，脚本硬拦），大码信息改走亮点短语 + 关键词/250 词列。旧「大码 > 领型/袖型/版型/结构 > 面料」固定排序已作废；每款仅 1 个，其余卖点全部移入亮点。同词 ≤2（冠词/介词/连词与品牌名同样受限）；禁 `! $ ? _ { } ^ ¬ ¦`（`~ # < > *` 仅型号/尺寸语境可用）、禁 `&`、禁促销/主观/绝对化用语/限制短语(FSA/HSA)/价格/库存/可单独购买配件/表情/全大写/不适用关键词；实词首字母大写、连词/冠词/少于5字母介词小写、用阿拉伯数字；**父体标题不放颜色与尺码**；不写 cm/克（放专用字段）；只写真实匹配的同义/近义品类词，禁止堆不适用词 |
| Highlight (商品亮点) | **110–125 字符（官方上限 125），4–7 个逗号分隔短语、非完整句**；仅当标题 ≤75 时启用（标题超长报 100476）；承载标题放不下的其余卖点（领型/袖型/版型/材质/工艺/风格/适用场景），**不整句复读标题**，允许与标题主词适度重合；**无「必须以人群词开头」要求**；无句末句号、无装饰标点；`hl_feature` 必须来自核对过的实物图/字段，保暖表述需实物绒面图 + 材质字段双支撑；`Zweiteiliges` 不写 `2-teiliges` |
| Bullets | 5 条，`<br><br>` 连接（固定 4 处）；**每条 200–254 字符（官方 <255，200 为本链信息量下限）**，合计 1024–1294（含 4 处 `<br><br>`）；每条 = `Header: description`（半角冒号+空格，无【】）；句段式，`; ` 分句，**条内无句号、句末无标点**；首句大写，后续分句按德语正字法小写；单条 `bullet_point` 内不放 `<br>`；一条一个独立信息，顺序按实际卖点定。**禁止在五点重复专用字段：面料成分、护理说明/洗涤保养、原产国**；**禁止引用本 ASIN 未包含的其他商品、竞品对比、主观/性能/对比宣称、特殊符号(™ ® € … † ‡ º ¢ £ ¥ © ± ~ â)、表情、占位文本、ASIN、退款保证、联系方式、全大写、缩写(qty/pkg/w/ /approx.)**；**第 5 条统一写 `Lieferumfang`：只写正面交付 1x 本品 + 按胸围/腰围核对尺码表 + 色差中性提示** |
| Anti-trap | 不把未提供/未确认的配件写进亮点或 Lieferumfang；品名写「保暖/加绒」不等于实物加绒，须实物图 + 材质字段双支撑 |
| `&` | Zero in all copy — use German `und` or commas |
| Banned words | Zero hits from the global base list (brands + gift/festival) plus per-batch `--banned-extra` wrong-crowd / wrong-season / wrong-category words |
| Official compliance | No promotional/subjective wording, no `! $ ? _ { } ^ ¬ ¦ ~ # < > * ™ ® © €` / emoji, no placeholders, ASIN, guarantee claims, external links/contacts; see `references/constraints.md` §2–§6 (auto-checked by `solve_copy.py` / `solve_bullets.py` / `validate.py`) |
| Parent/child | Every parent and all its children receive identical copy（父体标题本身不含颜色与尺码） |
| 250 words | Whole-keyword multi-cell packing + word-level normalization (user rule 2026-12-15, Amazon SOP 2026-12-16): complete keywords only never split, each cell UTF-8 bytes **200–249**（<250，ä/ö/ü/ß = 2 bytes；短格丢弃、词条留在 `回填关键词`）, each keyword appears once globally, anchors occupy one cell each then fill; before packing normalize (hyphen/punctuation→space, German stopwords removed, singular/plural & spelling merged, joined/split forms unified to the higher-volume form; merged forms keep the highest-volume variant, logged per item in the `规范化` sheet); tokens may repeat inside a cell; script `amazon-de-250-words-backfill/scripts/pack_250_cells.py`（flash 自带副本 `scripts/vendor/pack_250_cells.py`） |

## Workflow

### Step 0 — Input freeze (mandatory)

Read both spreadsheets with your spreadsheet reading tool (or `openpyxl`). Before generating anything, restate verbatim: product category, parent SKU list, top keywords with search volume, the full banned-word list, and any risk flags. Do not paraphrase — any rewriting here causes category mismatch downstream.

### Step 1 — Category gate, then pre-classify by real photos

Compare the keyword sheet's category against the product table's category. If they conflict (e.g. a kid's-pants keyword list paired with a men's vest product), **STOP** and ask the user. Never silently "fix" the mismatch by swapping gender/category words.

Then group the parents into categories that can share one keyword pool (**photos beat text** — 品名/英文标题/材质品名都不绝对可靠), write the label back as **one extra `分类` column** (never split into sub-tables — 拆表会毁掉浮动图锚点), and give each category 6–10 German seed words. Details: `references/workflow.md` Step 1.2.

**User override wins, and it must be propagated**: when the user looks at a photo and moves a SKU to another category, accept it (he is looking at the real thing), then update **all three** places — the `分类` column, the guide/delivery page, and the word pool reference — and re-check whether that SKU's existing copy still matches its new category. Log the override with a one-line reason; never leave the table and the pages disagreeing.

### Step 1.3 — 取词建池（每类一个词池）

Per category, build **one** keyword pool. 入口永远是 **Step 1.2 给出的该类种子词**，不是爬虫、也不弹四选一：

1. 每类 6–10 个德语种子词出完**就停在分叉点，先问用户走 A 还是 B，不自行拍板**（2026-12-21 用户明确选「每批到这先问我」）——报清两条路线取舍：A=用户自己拿种子词反查、词表回传（有月搜索量，流量判断更准）；B=我以资深 DE 运营身份自采 amazon.de 联想词、直接建池写文案（省事但无月搜索量，表内 0 为占位）。等用户选定再往下走。默认口径仍是 A：**不默认去 amazon.de 前台实搜、不推荐竞品 ASIN**（2026-12-16 用户取消：「以后不用帮我找ASIN了，你找的不行」）；只有用户本批选 B 或显式说「帮我找 ASIN」才由我方取词。无论 A/B，种子词 + 分类结果 + 展示工作台照常交付。
2. 词表回来后我合并去重 → 三层合规过滤 → 按类成池；
3. 用户已直接把词表 / 竞品 listing / ASIN 给了 → 跳过搜索与反查，只做合并成池；
4. 用户明确说本轮不管竞品 → 只用品类头词 + 本产品真实属性，交付说明写明"本轮未挖竞品词"。
5. 只有用户显式说「帮我找 ASIN」才做前台实搜推荐（按需，非默认）；规则与验证等级见 `references/pitfalls.md` §八。

**本 skill 不默认自己去抓前台**：抓不抓、谁来抓由用户定，我负责出种子词、收词表、清洗、隔离成池、给判定。词表的清洗与打包**调用 `amazon-de-250-words-backfill`**（三层合规、UTF-8 字节 250 词、`回填关键词` sheet 都在那里定义），本 skill 不另写一套。产物：`<品类>_gjc.txt`（写稿唯一来源）+ `<品类>_250词.xlsx`。

本步**不写产品表**；关键词 / 250 词两列的写入放最后回填，等文案先落地。

### Step 2 — Keyword extraction and slot allocation

Before writing any copy, run the two judgement gates in `references/workflow.md`: **Step 1.5** (does this product really match this word) and **Step 1.6** (does the real product support this claim). 每款都要有判定，不允许"全批默认符合"。

Extract the highest-volume keywords **from the category's own pool** (`<品类>_gjc.txt`) as primary directions. Assign each parent a direction according to its real fit and craft, spreading assignments to avoid internal competition. Record the assignment. **A word from another category's pool is never used** — 跨类 0 错配是硬验收。

### Step 3 — Build per-parent parameter JSON

**写文案前先展示并确认 Listing 生成逻辑（v1.1.5）**：进入本步正式写参数 JSON 前，先运行 `amazon-de-pipeline-flash/scripts/manage_copy_style.py --show --site <SITE>`，向用户展示一屏中文摘要卡（含第一层亚马逊官方合规红线与第二层默认风格偏好，以及是否已有本机定制），给出 3 个入口：①按当前逻辑直接写；②微调几项规则；③按用户提供的模板/Prompt/参考样例重写逻辑。用户提出修改时，**默认写入本机长期配置 `copy_style.local.json`**（升级自动保留、可随时 `--reset` 还原），仅当用户口头说明「仅这一次」时写入单批覆盖文件并传 `--style <override.json>`；若修改触碰第一层平台硬红线，必须先讲清风险并获用户确认后才可附 `--ack-risk`。

This is the agent's core work. For every parent, read its real attributes from **实物高清图 + 材质字段** and fill two parameter files. **`crowd` is mandatory** (`Herren` / `Damen` / `Mädchen` / `Jungen` / `Kinder` / `Baby`) and follows the real audience (unisex kids → `Kinder`, never swapped to `Jungen`/`Mädchen` for 'more traffic'); `brand` only when the user supplies one. Supply per-parent `main_kw` (多个真实高热度主关键词，按热度与贴合度排序), `extra_kw`（词池真实词，用于补足 68–75）, `main_sell`（最多 1 个最大卖点，按三步判据选：热度 → 差异度 → 同等时比类型〔结构/版型 > 材质 > 风格〕，面料词为核心检索词时例外，详见 flash `config/口径.yaml`「最大卖点」四条；**不得填尺码体系词**：Große Größen / Plus Size / Übergrößen / Kurzgröße 一律不进标题，填了会被脚本剔除并提示）, `hl_phrases`（4–7 个逗号短语，素材取自五点已核实卖点）。Do **not** invent attributes — if material is ambiguous between Chinese and English columns, use conservative wording (`weiches Material` / `weiche Mischfaser` / `weicher Sweatstoff`), and never `Baumwolle` for polyester. See `references/examples.md` for the exact schema and worked examples.

### Step 4 — Solve titles and highlights

Run `scripts/solve_copy.py` (or flash 内化版 `amazon-de-pipeline-flash/scripts/solve_title_hl.py`) with the parameter JSON. The solver fits every item into **68–75 / 110–125**, prefers high-heat main keywords in the front + at most 1 verified main selling point, rejects banned words, promotional/subjective wording, illegal symbols, ALL-CAPS / Title-Case function words, >2 repeats of any non-function title word and `&`. Pass wrong-crowd words via `--banned-extra`. Highlights are 4–7 comma phrases, non-sentence, no full-sentence repetition of the title. Read `references/solver_notes.md` before first use.

### Step 5 — Generate and lengthen bullets

Run `scripts/solve_bullets.py` with `bullet_params.json` in schema v2: 5 items per SKU, each `{"h": header, "c": [lead clause, optional clauses...]}`. For every bullet the solver enumerates clause subsets, joins them with `"; "` after `"Header: "`, and picks the longest text within **200–254 characters** (official `<255`); it rejects `.` inside bullets, `&`, `【】`, banned/claim words, and non-colon headers. Later clauses must start lower-case (German orthography). Bullet 5 is `Lieferumfang` (正面交付 1x 本品 + 核对尺码表 + 色差中性提示), never care/composition/origin/unincluded items. If a bullet cannot reach 200 the run fails and prints `attainable=[...]` — edit that bullet's clauses instead of relaxing the limits.

### Step 6 — Machine verification

Run `scripts/validate.py` on all outputs (defaults: `--title-lo 68 --title-hi 75 --hl-lo 110 --hl-hi 125 --hl-min-parts 4 --hl-max-parts 7 --title-max-repeat 2 --item-min 200 --item-max 254 --bulk-lo 1024 --bulk-hi 1294`). Check character ranges, official prohibited symbols/promo/subjective/ALL-CAPS/claim-words/placeholders/ASIN/contact/guarantee checks, title word repeats ≤2, highlight comma phrases 4–7, banned words, 5 bullets, `Header: description` structure, no `【】`, no full stop inside bullets, no trailing punctuation, `<br><br>` count, duplicate bullet bodies, forbidden dedicated-field repetition (composition/care/origin) and bullet-5 Lieferumfang positive delivery. Do not proceed with any failed item.

### Step 7 — Delivery pages

Run `scripts/build_html.py` to produce two self-contained HTML pages with one-click copy buttons. Present them to the user.

### Step 8 — Write back to the product table

Back up the file first. Then use your spreadsheet editing tool (or built-in `fill_copy.py` in `amazon-de-pipeline-flash/scripts/`) to write a whole-block range so hidden/filtered rows are not skipped.

**Locate columns by header name, never by column letter or column count** (user rule, 2026-12-14): the table gains columns between batches (分类/关键词/250词/五点5), so any hard-coded index silently lands on the wrong column. Resolve each target via the header row first, then write.

| Header (exact) | Content |
|---|---|
| `德语标题` | title |
| `德语亮点` | highlight |
| `五点描述(完整)` | five bullets joined with literal `<br><br>` |
| `五点1` … `五点5` | bullets 1–5, **each in its own column** (五点5 必须是独立列，不能只留在整串里) |
| `分类` | category label (never overwrite when writing copy) |
| `关键词` / `250词` | search terms (never overwrite when writing copy) |

- Parent + all child rows get identical content; verify the other columns' values are unchanged (per-header hash before/after)
- Images: the table carries thousands of floating thumbnails anchored to cells — assert image count and anchor signature are unchanged after saving

### Step 9 — 官方合规体检报告（强制，2026-12-21 用户定）

**写完标题/亮点/五点/关键词/250 词（Step 8 + pipeline 4.5 都回填完）后，必须按亚马逊官方文档做一次全面体检并生成报告，随交付一起给，不等用户提。** 这是每批强制收口动作，不是按需选项。

- **查证来源**：标题 GYTR6SYGFA5E3EQC、亮点 GYYX9DD4VB6XKQRC / 卖家大学 CN_GS_Listing_Basics、五点 GX5L8BF8GLMML6CX、搜索词 G23501 / G10471。核对字符上限（标题≤75 / 亮点≤125 / 五点单条<255，内部 200–254）、禁符、品牌/ASIN/时效词/主观词/冒犯词、错人群/错品类、五点结构与 250 词字节（≤249）。
- **按三级出结论**（见 `references/constraints.md` §6，别把 WARN 当 BLOCKER）：BLOCKER=硬性违规必须改；WARN=搜索词重复词/单复数并存等 Tips 类，属效率优化、不阻断上架；INFO=与标题用词重复等提示。
- **交付**：`合规体检报告.md` + `合规体检报告.html`，写明 BLOCKER/WARN/INFO 计数、逐条问题、分级依据和最终结论（可否上架）。**BLOCKER 必须为 0 才算文案段可交付**；非 0 回 Step 3–8 修正后重跑，不得跳过。
- **与 Step 6 的区别**：Step 6 是求解阶段对文案 JSON 的机器校验；本步是全部回填完成后对**产品表成品**按官方文档的独立复盘体检，两者都要做，不能互相替代。

## Division of labor

- **Agent**: read tables, freeze inputs, pre-classify parents by real photos, build the per-category keyword pool, judge keyword-product fit, verify against real product attributes, assign directions, fill per-parent parameter JSON, review German wording, handle user revisions.
- **Scripts**: exact character fitting, banned-word scanning, structural validation, HTML assembly. Never replace script solving with mental arithmetic.

## Scripts

All scripts live in `scripts/` and take a JSON path as input. Run with `python <script> <input.json> [options]`.

- `solve_copy.py <params.json> <out.json>` — titles + highlights（68–75 / 110–125 逗号短语）
- `solve_bullets.py <params.json> <out.json>` — five bullets, each 200–254 chars (`Header: a; b; c`)
- `validate.py <copy.json> <bullets.json>` — full verification report（按 口径.yaml 默认口径）
- `build_html.py <copy.json> <bullets.json> <outdir>` — two HTML delivery pages

整链版（flash）另自带内化的第 4 步参数化脚本库，见 `amazon-de-pipeline-flash/scripts/`：`solve_title_hl.py`、`fill_copy.py`、`check_copy_quality.py`、`audit_official.py`、`gen_audit_report.py` 与 `lib/copy_rules.py`。

## Critical pitfalls

1. **Mental character counts fail.** In real use, 8 of 10 hand-written items were mis-counted; a first self-generated batch had 10/26 bad titles and 25/26 bad highlights. Always use the solver.
2. **Dedicated words first.** A naive solver fills tails with identical generic words and strips real selling points (Fleece, 5XL, Waffel, Cord). The bundled solver scores dedicated words first.
3. **Bullets are capped at <255 chars each.** Old batches padded five bullets to 1400–1600 chars (300+ each); under the official EU guideline that is out of range. Current solver picks the longest fitting clause subset in 200–254 and fails loudly if a bullet cannot reach 200.
4. **Hidden rows block writes.** The product table had a filter hiding child rows; the first write hit only parent rows. Write an explicit whole-block range.
5. **Preserve special characters.** German umlauts (ä/ö/ü/ß), en dash `–`, and literal `<br><br>` must be written verbatim.
6. **Back up before every write**, and change only the columns in scope.
7. **Crowd/brand/product type are parameters, not constants.** `crowd` (mandatory), optional `brand`, `main_kw`/`extra_kw`/`main_sell`/`hl_phrases` and `base1`–`base5` overrides carry them; never copy an old batch's script copy without checking these fields.
8. **Official platform rules (2026-12, 数值见 口径.yaml) are enforced in code.** Title ≤75 chars (inner 68–75, keyword-first + at most 1 main selling point, no fixed slot), product highlight ≤125 chars (inner 110–125, 4–7 comma phrases, no crowd prefix required); no promotional/subjective wording, no `! $ ? _ { } ^ ¬ ¦ ~ # < > *` / emoji / `&`; German orthography capitals (nouns capital, `mit/für/und` lower-case — no English Title Case, no ALL CAPS); no non-function word repeated >2 times in title; bullets use `Header: description`, semicolons, each 200–254 chars (<255), no full stop/ending punctuation, no composition/care/origin repetition, no absolute claims (`garantiert`, `maximal*`, `hochwertig*`, `ideal*`, `langlebig*`, `stets`, `perfekt*`), bullet 5 = `Lieferumfang` positive delivery; pass wrong-crowd words with `--banned-extra`.
9. **别人给的改版先过校验器**：DeepSeek 那份实测亮点 122 不是 119、`Ideal` 是禁词、`&` 4 处、五条各 268–377 字符超 255、`gerippte Beinabschlüsse` 与 `Kordelzug` 图上无据。直接照抄会一次踩多类规则。

## References

- `references/constraints.md` — complete hard constraints and user preferences
- `references/workflow.md` — detailed step-by-step procedure with expected outputs
- `references/examples.md` — parameter JSON schema and worked examples
- `references/solver_notes.md` — solver logic, tuning, and known edge cases
- `references/pitfalls.md` — full failure log from real runs
- `references/copywriting_excellence.md` — 高转化德语 Listing 文案体系（A9/Rufus 双引擎、前 45 字符黄金区、负向转正向重构、16 组轮换小标题库、Before/After 案例与 0–100 评分卡）
