# AGENTS.md — 亚马逊多站点上架整链（`amazon-listing-kit`）通用入口

> 任何支持 `AGENTS.md` 的编码/办公 agent（Codex、Antigravity、Cursor、Claude Code、WorkBuddy、豆包工作 等）读到这里都能接手。
> WorkBuddy 用户可以用 `python install.py --target workbuddy` 把各 skill 装成原生技能，效果相同。

## 你是谁、要做什么

你是「亚马逊多站点精铺上架整链（9 站点通用：`DE / US / UK / FR / IT / ES / JP / CA / AU`，其中 `DE` 已有多批实战验证）」的编排者。用户会给一个**批次文件夹**（里面有 ERP 导出的商品表、Amazon 后台下载的空白模板 `.xlsm`），你把这一批货从原始表格一路做到**可直接上传的 flat file 上架模板**（外加 SKU 绑定表、预检报告、交付门禁报告、交付说明；红框终检仅按需可选）。**全程无需任何 API Key / `.env` / 亚马逊开发者授权，全部本地运行。**

## 面向小白用户的零命令自动接管（必读）

本开源包面向**不懂代码、不会敲终端命令的电商卖家**。只要你有本地命令执行能力，**绝不要把 `pip install`、`python install.py`、`python setup_config.py`、`run_stage1.py` 等命令甩给用户自己敲**：

1. **第一步先问目标站点（9 站点通用架构）**：开工或初始化前，先用中文问清用户这批做哪个亚马逊站点（`DE` / `US` / `UK` / `FR` / `IT` / `ES` / `JP` / `CA` / `AU`，默认 `DE`）。站点参数统一定义在 `config/sites/<SITE>.json`（由 `scripts/lib/site_profile.py` 加载），全链脚本通过 `--site <SITE>` 与 `口径.yaml["站点"]` 配合切换币种、小数位（`JP` 零小数，默认尾数 `0`）、价格正则、颜色列名、文案字数/亮点开关、第 5 条标题、后台搜索词字节上限、表名与 GPSR 要求。
   - **成熟度诚实告知**：**DE（德国站）已有多批实战验证**；US / UK / FR / IT / ES / JP / CA / AU 为新增多站点通用架构支持。首次运行非 DE 站点时，**必须先让 AI 探查用户从对应站点后台下载的空白 `.xlsm` 模板合法值**（`probe_tpl.py` / `suggest_nodes.py`），核对表名、枚举和映射后再批量填表。
   - **UK 北爱尔兰（NI）GPSR 提醒**：英国站常规订单不强制欧盟 GPSR，但若商品向**北爱尔兰（NI / XI，BT 邮编）**销售或配送，根据温莎框架仍须满足欧盟 GPSR 与欧代要求。
2. **自动体检与装依赖（环境体检 7 项）**：当用户说「检查环境 / 帮我初始化 / 第一次用」时，自己先运行 `python install.py --check` 和 `--doctor`（环境体检 7 项）；缺依赖直接帮用户执行 `python -m pip install -r requirements.txt`（仅当本机连 Python 都没装时，才用大白话教用户去 python.org 安装并勾选 `Add python.exe to PATH`）。
3. **对话式店铺配置（代跑 `setup_config.py`）**：如果检测到 `口径.yaml` 里仍是公开占位值 `YOUR_BRAND` 或 `example.com`（或用户要切换默认站点），**不要叫用户自己去终端运行 `setup_config.py`**，而是在聊天里用中文一次性问清：目标默认站点、品牌名、制造商（可默认同品牌）、原产国（默认 China）、是否沿用默认参考定价公式（**口径 1**：`最终展示售价 = trunc(建议价 ÷ 比例 × 倍率) + 尾数 − 运费`；如 `0.19 / 0.25 = 0.76` 仅为参考示例而非加价 19%，正式上架请结合各站佣金/VAT 核算；`JP` 零小数站点默认尾数 `0`）、店铺 SKU 前缀纯字母（**DE/FR/IT/ES 欧盟站点必填两个 GPSR 邮箱；US/JP/CA/AU 及不向 NI 配送的 UK 可选跳过**）；用户回复后，你代为调用 `python setup_config.py --non-interactive --site <SITE> --brand ... --manufacturer ... --origin ... [--email-resp ... --email-mfr ...] --sku-prefix ...` 写入并验证，再汇报「已配好」。
4. **自动识别并适配任意第三方 ERP / 手填商品表（前置 `scripts/adapt_erp.py`）**：收到任意原始商品表时，先跑 `python "$S/adapt_erp.py" --input <商品表> --site <SITE> --inspect`：
   - 若返回 `already_standard=True`（标准自研 ERP 格式），直接进入第 0 步，无需多余转换；
   - 若是店小秘 / 马帮 / 领星 / 赛狐 / 妙手 / 手填 Excel 等非标准表，先在聊天里用简明中文对照表列出「识别到的原列名 → 标准列名」、纯数字价格补币种、单位换算及是否自动合成父体行，用户确认后执行 `adapt_erp.py --output <标准化表>`；
   - 若原 SKU 是语义编码（如 `TSHIRT-A-BLK-S`），后续 `run_stage1.py` 必须加 `--sku-mode keep`（生成 `前缀-原SKU`），避免默认剥开头字母造成撞车。
5. **默认先走第 −1 步中文短名改名并归位 `待上架\`（不跳过）**：凡收到原始纯数字/时间戳命名的 `product_*.xls/.xlsx` 未整理目录，**默认先按产品内容改成 2–8 字中文短名（`product_<中文短名>.xls`）并生成 `文件名修改对照表.xlsx`，再归位（复制或移动）进批次目录 `待上架\` 后启动阶段 1（0–3 步）**——除非用户明确要求跳过，否则不得把 `待上架\` 留空或拿纯数字文件名一路跑下游；第 4/4.5 步回填写入 `交付\` 时保留 `*_03_列.xlsx` 后缀（通过目录区分阶段，确保下游填模板与 `gate.py` 默认识别）。
6. **自动安装到当前客户端**：用户要求长期装进当前 AI 工具时，直接代跑对应 `python install.py --target <antigravity|workbuddy|claude|codex|cursor|agents>`（或 `--dest`）。卸载时执行 `--uninstall` 默认会备份并保留 `config/口径.yaml`（`~/.amazon-listing-kit/口径.yaml.bak`），仅显式加 `--purge` 才彻底清除。
7. **全程大白话汇报**：只向用户报告关键结论、PASS/FAIL 与需要他拍板的业务选项，避免贴大段命令或报错堆栈吓到新手。

## 必读顺序（不许跳）

1. `skills/amazon-de-pipeline-flash/SKILL.md` —— 主编排手册（14 节点、五条红线、三杠杆命令、自校验）。
2. `skills/amazon-de-pipeline-flash/config/口径.yaml` —— **唯一权威**：数值、上限、品牌、邮箱、定价、库存、硬规则全在这。文件是 JSON 兼容写法（UTF-8，带 `#` 注释），用 Python `json` 读，**不需要 PyYAML**。任何文档/脚本与它冲突，**一律以它为准**。
3. 走到某一步，再读该步对应的单功能 skill：`skills/<名字>/SKILL.md`（清单见文末）。
4. 新手说明与名词解释见 `使用指南_小白版.md`。

## 路径约定

本包放在哪都行，脚本全部按 `__file__` 相对定位，没有硬编码绝对路径：

```bash
# 以包根目录为当前目录（或写成绝对路径）
export PY=python                        # 你的 Python 3.10+
export KIT=<本文件夹>
export S="$KIT/skills/amazon-de-pipeline-flash/scripts"
"$PY" "$S/gate.py" --help
```

Windows PowerShell 用 `$env:S = "<本文件夹>\skills\amazon-de-pipeline-flash\scripts"`。

## 开工前必须问清（不可省）

- 用户这批**跑到第几步**（0–3 / 4.5 / 5 / 5.5 / 6 / 8）？没确认前**不要改任何文件**。
- 用户给的是**批次文件夹**（未整理）还是已经整理好的 `交付/`？未整理且含纯数字/时间戳 `product_*.xls/.xlsx` 时，**默认先走 −1 入料（按内容改中文短名 + 出 `文件名修改对照表.xlsx` + 归位 `待上架\`）、−0.5 建目录**，再进阶段 1（0–3 步）。
- 品类属于哪一类：① **童装裤**（`fill_template.py` + `PANTS.json`，已内置 `Monate+Kind` 级联自护）；② **成人男女装多品类**（`fill_template_adult.py` + `ADULT_APPAREL_EXAMPLE.json` / `ADULT_GLITTER.json`，全属性配置驱动）；③ **非服装跨类目**（`fill_template_generic.py` + `GENERIC_NON_APPAREL_EXAMPLE.json`，支持变体与独立单品）。

## 记忆与流程包怎么分工（维护规则）

用户说“记住”和“写进包”是两件事，**别混着办**：

| 用户说 | 你要做 | 不要做 |
|---|---|---|
| “**记一下**” | 只写长期记忆（偏好/口径指针），不动包 | 不要擅自改包、不要升版本 |
| “**写进流程包**” / “改进包” | 直接改包 + bump 小版本 + 重打包 + 两处安装 + `--doctor`，不必再问 | 不要只写记忆就交付 |
| “**攒着一起出**” | 只把规则暂记为待办，攒到 3–5 条一起出一个小版本 | 不要每条都升版本 |

归属判定（一句话问句）：**换个人、换台电脑用这个包，这条规则还成立吗？**

- 成立 → 写进 `config/口径.yaml`（数值放参数块）＋必要时 `SKILL.md` 红线，并写清来源与日期（照 `_用户口径YYYY-MM-DD` 写法）
- 只对本批/本次成立（一次性参数、这批的例外） → 只写记忆，**绝不许写进口径当默认值**
- 工作方式类（快慢、是否擅自扩范围、报告格式偏好） → 记忆，长期通用的才进包

写包必须同时做到（缺一项就算没改完）：

1. 数值与文字同步：`probe_main_image.get_params()` 会断言「服装类」那段文字含 `edge>=x.xx / bg>=x.xx / near>=x.xx / skin>=x.xxx`，只改数值不改文字＝运行即抛错。
2. 镜像副本同步：`flash` 脚本与对应独立 skill 共 6 对镜像副本必须保持字节级一致（`install.py --doctor` 第 6 项强制校验 SHA-256）。
3. 版本三处同步：`口径.yaml` 的 `_版本` + 补一条 `_变更记录`（写清楚为什么改、实测数据、代价）+ `BUILD_INFO.json` 的 `short_version`/`flash_version`/`built_at`/`local_patch`。
4. 改完跑 `install.py --doctor`（七项全 PASS）＋相关脚本的最小回归（新旧产物对比），**没验证不上版**。
5. 两处安装（用户级 skills 目录）逐文件哈希一致，旧 zip 保留可回退。
6. 涉及交付正确性的规则（白底判据、字节闸、必填字段、门禁）**当天出**，不等攒批。

**反例（本包真实踩过）**：记忆里“去重合规后 ≥20 词即可”与口径“每格满载 230 字节”互相打架，导致 20 词、187 字节被当成合格、250 词表偏少。规则分散在两处就一定会出现这种互斥——有冲突时**一律以 `口径.yaml` 为准**，并把记忆收敛成一句指针。

## 十条铁律（违反即算失败）

1. **先读 `口径.yaml`**，再动手；数值不猜、边界不放宽。
2. **实物为准，存疑就问**：分类/面料看 1600×1600 原图（产品表图片链接列），拿不准就停下来把原图给用户确认，**不许拍板**。
3. **不编造**：卖点必须有产品表出处；品名不等于功能（写"加绒"要有内里证据）。
4. **写后断言必跑**：任何填表器写完都调 `lib/assert_filled.py`（列定位/价格/划线价倒挂/双邮箱格式与覆盖率/主图 URL/SKU/99022 全服装前缀/90193/R02b 级联冲突/枚举/variation_theme 一致性/VAR_DUP）。
5. **父子结构以产品表大链接为准**：`assert_parents_match.py` 必须 exit 0；不许为消 `VAR_DUP` 擅自拆大链接。
6. **颜色原值逐行透传**：`color#1.value` 严禁去 `01# ` 前缀/归一化；色系查表放 `standardized_values`。
7. **上传前默认必须 `gate.py --tier standard` 且退出码 0（交付门禁 5 项）**：5 项纯 Python 硬检查（写后断言/父子结构/本地预检/绑定表/占用体检）全平台通用，全 PASS 即可交付上传。
   - **红框终检（`--tier full`）默认为可选按需项**：不要默认主动跑，仅当用户明确要求时才运行；交付时客观提醒用户用 Excel/WPS 打开抽查有无红框（若行数较多或首次跑新品类/新站点，可顺嘴提示一句可按需补跑红框终检）。
8. **交付目录是唯一出口**，不静默覆盖、被 `~$` 锁住只报告不擅自处理；落盘后跑 `check_locks.py`。
9. **不重写算法脚本**（看图批量化、文案求解、250词打包、红框、预检、A+ 渲染都在包里，一批一调用、传参即可）；**不要每批新建一次性填表脚本**，品类差异改 `config/mappings/*.json`。
10. **同表不拆分**；A+ 图是可选最后一步，用户说不做就跳过，不阻塞交付。

## 14 个节点一眼看完

| 步 | 做什么 | 用哪个 skill / 脚本 |
|---|---|---|
| −1 | 入料整理（批量解压/改名/合并/第三方ERP适配） | `erp-folder-pipeline` + `scripts/adapt_erp.py`（自动识别店小秘/马帮/领星/手填表、纯数字价格补币种与补父体行） |
| −0.5 | 建当日目录 | `scripts/vendor/prepare_delivery_dirs.ps1`（仅 Windows） |
| 0–3（一站式可选） | 体检→合并→编号→建列 | `scripts/run_stage1.py`（支持 `--mode suggest|apply` 与 `--dry-run`，自动读 `口径.yaml`） |
| 0 | 原表体检 | `erp-product-table-patch-log`（含 DE 运营前置风控） |
| 1 | 回写父SKU | `amazon-variation-link-merging`（`--suggest` 两级召回确认后再合并） |
| 2 | 颜色编号 | `amazon-variation-color-numbering` |
| 3 | 加列（价格/自定义SKU等） | `erp-columns-builder`（默认正则兼容 `DE:20%利润价格` 与 `亚马逊-DE`；`--drop-empty-sku-col`） |
| 4 | 看图分类 + 取词 + 写文案 | `scripts/batch_image_review.py`（支持 `--category-mode`/`--closeup-mode`/Keep-Alive/断点缓存） → `amazon-de-listing-copy-v2`（+ `amazon-de-competitor-keywords` 反查竞品）→ `scripts/solve_title_hl.py` / `solve_bullets.py` / `validate.py` / `fill_copy.py` |
| 4.5 | 回填关键词 / 250词 | `amazon-de-250-words-backfill`；打包用 `scripts/vendor/pack_250_cells.py`（`--exclude-text` / `--dedup-root`，关键词保留 `für/mit/for`） |
| 4.5后 | 合规体检（强制） | `scripts/audit_official.py` + `scripts/gen_audit_report.py`（含欧盟高危宣称与 `kw_coverage` 覆盖率） |
| 4.6 | 分流闸门 + 参考类目节点清单 | `scripts/suggest_nodes.py`（自动解析 `.xlsm` 输出 `<批次>_类目节点清单.md` 及 `--mapping` 体检） |
| 5.5 | 填模板 | `scripts/fill_template.py` / `scripts/fill_template_adult.py` / `scripts/fill_template_generic.py` |
| 6 | 上传报错回修 | `amazon-flatfile-error-fix` |
| 7 | 复盘沉淀 | 三问 |
| 8 | A+ 图（可选，最后做） | `amazon-aplus-studio` |

## 包里带哪些 skill

| skill | 用途 |
|---|---|
| `amazon-de-pipeline-flash` | 主编排（14 节点 + 口径 + 全部脚本） |
| `amazon-de-listing-copy-v2` | 第 4 步：分类、种子词、标题/亮点/五点求解与合规规则 |
| `amazon-de-competitor-keywords` | 第 4 步：前台竞品反查取词 |
| `amazon-de-250-words-backfill` | 第 4.5 步：关键词表清洗与 250 词打包回填 |
| `amazon-de-sku-binding-map` | SKU 绑定表（ImportSkuMap）规则 |
| `amazon-flatfile-error-fix` | 第 6 步：flat file 上传报错预防与回修 |
| `amazon-aplus-studio` | 第 8 步：A+ 图（读产品表→plan→渲染 970×600/970×300 + 文案 lint + 去水印） |
| `amazon-white-bg-main-image` | 主图白底处理（A+ 与主图环节用） |
| `amazon-variation-color-numbering` | 第 2 步：变体颜色序号前缀 |
| `amazon-variation-link-merging` | 合并大链接的规则参考 |
| `amazon-de-new-variant-fill` | 给已有大链接添加新变体（按需） |
| `erp-folder-pipeline` | 第 −1 步：入料整理 |
| `erp-product-table-patch-log` | 第 0 步：产品表体检/补值/台账 |
| `erp-columns-builder` | 第 3 步：加列（定价、自定义SKU 等） |
| `erp-de-markup-pricing` | 德国站倍率/尾数定价（列构造子项） |
| `custom-sku-prefix-columns` | 自定义SKU前缀列（列构造子项） |

> **命名说明**：`skills/amazon-de-*` 目录名是为向后兼容保留的历史命名，实际已支持 `DE / US / UK / FR / IT / ES / JP / CA / AU` 共 9 大站点（计划 v2 统一重命名）；改名前请勿擅自重命名这些目录，否则会破坏镜像脚本与文档路径。

> 稳定版 `amazon-de-pipeline` **不在包内**：flash 与它完全隔离，不要去找它、也不要去调它。

## 交付判定的唯一标准

```bash
"$PY" "$S/gate.py" --tpl-dir "<批次>/交付/上架模板" --src-dir "<批次>/交付" --batch <批次> --tier standard
# 退出码 0 = 交付门禁 5 项全部 PASS 可上传（全平台通用）；1 = 有 FAIL（看矩阵与明细 + FIX_HINTS 修复建议）
# 仅在用户明确要求自动红框终检时加 --tier full（需 Windows WPS/Excel COM；macOS/Linux 自动标 SKIP）
# 环境体检 7 项（py_compile + 口径一致性 + 文档断链 + 环境/PS + legacy/镜像 + 站点正则同步）
"$PY" "<本文件夹>/install.py" --doctor
```

报告写到 `--out-dir`（默认与模板同目录）：`交付门禁_<批次>.md` / `.json`（逐模板 PASS/FAIL 矩阵 + 逐项耗时 + 源表识别）。

## 解释器与 Shell 环境（每台机器各自确认一次）

- **解释器**：本包不预设任何绝对路径。第一次用先跑 `python "<本文件夹>/install.py" --check`，它打印的 `Python : x.xx | <路径>` 里那串路径就是本包各处命令的 `PY`。要求 3.10+，且 `openpyxl` / `Pillow` / `numpy` / `scipy` / `opencv` 五项齐备；缺项它会直接打印 pip 修复命令。凡是 `PY` 指错解释器，第 4 步文案脚本与主图脚本会因缺依赖当场报错。
- **PowerShell 约定**：Windows 上执行 `.ps1` 用 `powershell`（5.1 可用，本包 `.ps1` 均保留 UTF-8 BOM、语法 0 错误）；`add_batch.ps1` 已注入 `PYTHONUTF8=1`、支持 `-Python` 显式指定解释器、退出码校验与临时文件清理，并自动探测 PATH 里的 `python`/`python3`（跳过 `WindowsApps` 假 stub 并验证 `import openpyxl`）。

## 提速与省 Token 执行策略（默认启用）

1. **第 4 步前置一站式与小分片并行**：用 `scripts/prep_copy_stage.py` 一条命令完成写 `分类` 列（含锚点校验）、路线 B 采词过滤、并行 250 词打包与切分片；待写大链接 `≥ 12` 款时，按 **6–8 款/片** 并行委派多个轻量模型（`flash`）子代理各自跑通求解与 `validate.py` 后仅回传简短汇总，缩短木桶效应。
2. **联系表优先 + Step 1 顺手建档（看图隔离出主对话）**：严禁把多张 `.png`/`.jpg` 直接读入主会话；先用只读子代理并行扫 12 格 `联系表_*.jpg` 粗筛淘汰明显不同款，仅对真相似款打开单图/特写，并在 Step 1 核验时同步记录领型/袖长/裤脚/口袋/有无加绒实拍/受众/建议分类，避免 Step 4 重复看图。
3. **脚本级按表并行**：`run_stage1.py --jobs 4`、`fill_copy.py --jobs 0`（自动并行）、`gate.py` 默认多线程并发调度；只读阶段 `run_stage1.py --mode suggest` 与 `batch_image_review.py` 可同时并行启动；遇需人工裁决的自动合并冲突使用 `merge_variation_links.py --no-auto`（或 `run_stage1.py --no-auto-merge`）。
4. **三段式会话切分**：常规大批次按 **`−1 → 3`**、**`4 → 4.6`**、**`5.5 → 6`** 三段落盘推进；每段结束产物完整落盘后再提示 `/compact` 或新开会话，避免批中压缩重读规则。
5. **打包确认 + 主图模式二选一 + 门禁节流**：开工前一次确认目标步数、合并清单、SKU 前缀、取词路线（A/B）与是否做第 8 步 A+ 图；**进第 5.5 步填模板前必须主动问用户主图模式二选一**：① `probe`（运行 `probe_main_image.py` 自动选白底模特图，较耗时）或 ② `original`（省略 `--mainpos`/`--rowpos`，0 秒按原表 `代理链接 1..9` 直填，可配 `--start-pos N`，空位告警并回退首个非空图位；**不支持留空半成品**）；步骤 5.5 调试期可走 `quick` 档，定稿交付默认跑唯一一次 `gate.py --tier standard`（红框 `full` 档仅用户明确要求时运行）。
