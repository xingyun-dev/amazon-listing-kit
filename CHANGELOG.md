# 变更日志（CHANGELOG）
> 自 `flash-v2.22` 起，`skills/amazon-de-pipeline-flash/config/口径.yaml` 中的历史 `_变更记录` 外置到本文件，避免每次会话加载近 40% 无运行价值的日志 Token。当前有效规则一律以 `口径.yaml` 为唯一权威。

## flash-v2.24-多站点通用架构升级 2026-12-26
- **升级为亚马逊 9 站点通用架构（DE/US/UK/FR/IT/ES/JP/CA/AU）**：
  - **核心站点层**：新增 `skills/amazon-de-pipeline-flash/config/sites/{DE,US,UK,FR,IT,ES,JP,CA,AU}.json`（30 项统一字段：域名、Marketplace ID、语种、币种、GPSR 开关、价格正则、颜色列名、文案字数/亮点开关、第 5 条标题、Search Terms 字节上限、模板表名/父子值/单位/变体词等）与纯标准库加载器 `scripts/lib/site_profile.py`。
  - **配置与体检**：`口径.yaml` 新增顶层 `站点` 与 `多站点配置`（默认仍为 `DE`，100% 向下兼容）；`setup_config.py` 新增 `--site` 与交互式站点选择，非 EU 站点 GPSR 邮箱改为可选，试算售价按站点币种展示；`install.py --doctor` 校验 `config/sites/*.json` 合法性与按站点条件校验 GPSR。
  - **上游与文案多站点适配**：`audit_table.py`、`build_erp_columns.py`、`run_stage1.py`、`prep_copy_stage.py`、`supplement_words_fast.py`、`pack_250_cells.py`（双镜像）、`solve_title_hl.py`/`solve_copy.py`（双镜像）、`solve_bullets.py`（双镜像）、`validate.py`（双镜像）、`fill_copy.py`、`lib/copy_rules.py` 新增 `--site` 支持与站点语种/字数/停用词适配（日本站 Search Terms 适配 500 字节上限）。
  - **下游模板与门禁多站点适配**：`probe_tpl.py`、`suggest_nodes.py`、`fill_template*.py`、`lib/assert_filled.py`、`assert_parents_match.py`、`precheck_flatfile.py`（双镜像）、`red_frame_*.py/.ps1`、`red_cols.py`、`gate.py` 支持多站本地化表名、父子字面值、单位、多币种及按站点条件校验 GPSR；新增美站占位映射示例。
  - **小白文档与美站演练示例**：升级 `README.md`、`使用指南_小白版.md`、`examples/README.md`（保持零命令风格）与 `AGENTS.md`，如实标注 DE 已有多批实战验证、其余 8 站为新增通用架构（首次运行需探查官方空白 `.xlsm` 合法值）；新增 `examples/04_美国站US_原始ERP入门演示.xlsx` 并在 CI 工作流追加 US 示例烟测。

## flash-v2.23-实战提速并行与五项缺陷封板 2026-12-26
- **来自 `261226DE_ceshi`（8 表 / 2,560 行 / 75 链接，跨成人女装亮片 + 童装工装/华夫格/月龄码 + 宠物野鸭玩具单品）全链实战验收**：
  - **修复 1 — `gate.py` 跨表撞车误拉源表**：`index_sources()` 跳过被合并的逗号空壳子父行；`resolve_sources()` 改为最小贪心集合覆盖，彻底消除因单 SKU 偶然撞车（如 `TTZ261128001` 与 `AQI261128001` 去掉前缀后均为 `SHOP261226shop261128001`）把无关大表拉入父子断言的假 FAIL。
  - **修复 2 — `PANTS.json` `Stil` 枚举修正与通用键扩充**：实核现版 `PANTS.xlsm` `Gültige Werte`，将过时的 `Cargo`/`Jogginghose` 统一改为合法值 `Sportlich`（消除 504 条填表告警），并补充 `KIDS_WAFFLE` / `KIDS_CARGO_JOGGER` / `KIDS_CARGO_WIDE` / `KIDS_FLEECE_CARGO` / `GIRLS_CARGO` 5 个通用语义分类键（保留原 `A..G` 兼容）。
  - **修复 3 — `fill_template.py` 新增 `--mapping`**：支持直接传入外部自定义映射 JSON，无需污染包内 `config/mappings/PANTS.json`。
  - **修复 4 — `lib/copy_rules.py` `UNINCLUDED` 连字符误杀**：边界改为 `(?<![a-zäöüß\-])...(?![a-zäöüß\-])`，修复 `Jungen-Workwear-Hose` 等复合裤名误报 `BLOCKER`。
  - **修复 5 — `merge_variation_links.py --no-auto` + `run_stage1.py --no-auto-merge`**：支持显式禁用自动合并、仅执行 `--extra` 确认组，告别自指防误并技巧。
  - **提速 1 — 新增 `scripts/prep_copy_stage.py`**：一站式串联写 `分类` 列（含锚点校验）、路线 B 并发采集 `amazon.de` 联想词与合规过滤、并行 `pack_250_cells.py` 打包及按 6–8 款均衡切分片。
  - **提速 2 — `run_stage1.py --jobs` 与 `fill_copy.py --jobs`**：按表多进程/线程池并行执行，大幅压缩多表 I/O 与 openpyxl 写盘等待。
  - **提速 3 — 执行策略升级**：更新 `AGENTS.md` 与主编排手册为 6–8 款小分片并发、先看联系表粗筛再开疑难单图、Step 1 核验顺手建档。

## flash-v2.22.1-十项实测小修封板 2026-12-26
- 修复 `_norm_intent_root` 先做 `ü→u` 导致 `Büro` 与 `Büroalltag` 无法跨条去重（`copy_rules.py` / 双端 `validate.py`）。
- 修复 `compliance_rules.py` 拆分连字符误杀 `t-shirt / v-ausschnitt / v-neck / a-linie / größe m` 等德语高频服装词。
- 修复 `merge_variation_links.py` `check_mat_same()` 把「不加绒」误判成「加绒」。
- 修复 `suggest_nodes.py` 8 个真实 DE `Gültige Werte` label 别名（`Abteilungsname / Geschlecht / Lifestyle / Sondergröße / Pflegehinweise / Wasserfestigkeitsgrenze / Artikeltyp – Name / Futtermaterial`）。
- 修复 `ADULT_APPAREL_EXAMPLE.json` 5 处枚举错值（`SHIRT_MEN` 显式覆写 `mat_map`，`PANTS_WOMEN` `style` 改 `"Klassisch"`）。
- 修复 `fill_template.py`（童装裤）逐行取主图、防 `main=None` `TypeError` 与中间空图位偏移。
- 修复 `fix_flatfile_errors.py` `--reuse-parent-image` 兼容 `inlineStr` 且禁止裸 `str.replace` 改坏 `r=/s=` 属性。
- 修复 `fill_copy.py --strict` 先写盘再断言，改为写盘前校验。
- 重写 `amazon-de-sku-binding-map/SKILL.md` 对齐真实 `gen_sku_map.py` CLI；清理 `口径.yaml` 五点残留 `v2.21.8` 描述、`250-words-backfill/SKILL.md` 步骤 6 旧反例与重复编号、`AGENTS.md` `.ps1`/镜像数量说明。
- 环境小修：`gate.py` 透传 `PYTHONUTF8=1`、`audit_table.py` 父体空壳不虚报缺码、`check_locks.py` 启用 `use_last_error=True`、`red_frame_batch.ps1` `$AuxCol` 动态防覆盖、`install.py` `IGNORE` 与统计跳过 `cache/` 消除本机假 WARN、`run_stage1.py` 剥离 `#` 注释。

## flash-v2.22-择优合并主图反查字节闸尺码禁词与瘦身 2026-12-26
- **底座策略**：以本机 `v2.21` 为底座，择优合并 `v2.21.9` 的有效能力，剔除 `solve_bullets.py` 带 bug 的默认硬 FAIL 意图改写并修复全部实锤缺陷。
- **标题硬禁尺码体系词（用户明确要求）**：`SIZE_SYSTEM_RE` 扩展补齐 `Großen Größen / Grossen Grössen / Big Size / Langgröße(n)`，四处闭环（`solve_title_hl.py` 剔除与拒收、`validate.py` ERROR、`copy_rules.py` BLOCKER、`audit_official.py` BLOCKER）；`Slim Fit / Oversize` 仍放行。
- **五点稳定性与收敛意图长尾校验**：保留稳定的 `solve_bullets.py`（v2.21）；在 `copy_rules.py` / `validate.py` 合入收敛且词根归一的 `INTENT_RE` 与 `_norm_intent_root`（去除 `abend\w*`/`feier\w*`/`sport\w*`/`bewegungsfreiheit` 高误报词，仅扫正文不含小标题，分级为 `WARN` / 0 条 `INFO`）；补齐 `check_copy_quality.py` 与 `copy_rules.py` D6 评分中漏传的 `title=t`。
- **主图探测合并与加固**：合入 `edge=0.55 / bg=0.30 / near=0.20` 交叉印证、两道肤色补算闸、报告四表附直达链接；修复 `is_wb()` 缺 `near` fail-open（改 fail-closed）、在 `scores` 与 `无纯白底候选` 表中输出 `near` 值、P2 补算验证图 `skin` 减少无效回退。
- **反查合并与 250 词打包修复**：合入 `merge_reverse.py` 的 `--window`、`--min-vol`、`命中竞品数`、`竞争密度`，并真正实现按「流量占比优先、同占比比月搜索量」去重；合入 `pack_250_cells.py` 230B 字节闸与 `--allow-short`，修复默认 `--allow-short` 仍 exit 4、多短格报错矛盾（改取 `max`）、以及人工放行单格短格误导提示；保留 `fill_copy.py` 两段式满载逻辑并在 `--strict` 时默认启用 `B250_LO=230`。
- **移植性与文档债清零**：合入去硬编码路径与 `AGENTS.md` 规则分工；强化 `install.py` `_check_abs_paths()`（支持带空格 Windows 路径、POSIX 路径、`python3.11.exe`/`pythonw.exe`、`.bat/.cmd/.sh` 并跳过 `CHANGELOG.md`）；强化 `add_batch.ps1` `Resolve-Python`（排除 `WindowsApps` stub、探测 `openpyxl` 依赖、增加 `$env:USERPROFILE\.conda\envs\amazon-de-flash` 候选）；清除 `BUILD_INFO.json` 写死的 `built_from`；修复 `README.md` `--in`、`examples.md` 旧示例、`competitor-keywords` 双默认冲突、`250-words-backfill` 步骤 4.5 缺失说明。
- **配置瘦身**：历史 `_变更记录` 迁入本文件，`口径.yaml` 体积从 `81.7 KB` 显著瘦身。

## flash-v2.21.9-移植性与文档债 2026-12-26
- 来历：用户让「看一下整个流程包还有没有什么值得优化的地方」，实读包内文件做审计后报了 7 条，用户选做 1–5（都是文档/小脚本级，不动口径数值与文案规则）
- ①移植性（高）：包里三处写死了作者机器专属的 conda 解释器绝对路径（~/.conda/envs/amazon-de-flash 下的解释器，指向别人电脑，本机不存在）—— flash/SKILL.md 三杠杆开头的 PY、AGENTS.md「本机 Antigravity 环境说明」、erp-folder-pipeline/scripts/add_batch.ps1 的 Resolve-Python。全部改成「跑 install.py --check，把它打印的解释器路径当 PY」；add_batch.ps1 优先级改为 -Python → PATH python → 豆包内置 runtime → 报错
- ①配套（高）：doctor [4/6] 原来只查「相对脚本路径」，查不出变量赋值里的绝对路径，所以换机即挂却每次 PASS。新增 _check_abs_paths()，扫全部 md/py/ps1/yaml/json/txt 里的绝对 python 路径，本机不存在即 FAIL，并入 [4/6]（标题改为「文档断链与写死路径」）；install.py --check 增一行提示「这一行路径就是本包各处命令里的 PY」
- ②文档矛盾（高）：amazon-de-competitor-keywords/SKILL.md 第 0 节还在引「与 pipeline 的 3.5 闸门完全一致」，而 3.5 闸门 2026-12-14 已整段删除；且该 skill 私有的「路线 A＝前台抓 / 路线 B＝卖家精灵反查」与口径正好反了（口径 A＝用户反查回传、B＝我方自采联想词）。改为引用口径「取词」段、按口径定义写，并写明走 flash 主流程时不在该处重复提问（口径分叉点是种子词出完后问一次）
- ③版本指针：listing-copy-v2/SKILL.md 5 处「v2.8」改为指向 口径.yaml 顶层 `_版本`，文档里不再写死版本号（以后不再靠人工同步）
- ④误导：使用指南_小白版.md 原写「豆包这类纯云端对话不直接摸你的硬盘，复制命令到终端回车」，与现在有本地环境能直读写矛盾，改为「带本地环境时它自己跑脚本、纯对话时才退化为给命令」，并指明 PY 来自 install.py --check
- ⑤死代码：solve_bullets.py 的 UNFIXABLE 在 v2.21.8 改成「配额优先直接 FAIL」后已无写入点（打印永远 0）。本版改为在 --allow-intent-overflow 回落原文时登记，WARN 才能如实点出哪几条是超配残留；镜像已字节级同步
- 实测：doctor 六项全 PASS（[4/6] 新增绝对解释器路径检查 0 处失效）；test_intent_quota 与 261223DE 现网函数级回归结果与 v2.21.8 一致（默认严格模式行为未变，新增登记只在显式放宽时出现）

## flash-v2.21.8-五点埋词落到生成层 2026-12-26
- 用户问「那就写好行吗」——v2.21.7 只加校验没改生成，现网 49 款一条仍塞 5–6 个场景词，本版把规则做进 solve_bullets.py
- 新增 trim_intent_clause()：把子句里并列罗列的意图词按「整项删」砍到 ≤2 个（识别 逗号 / und / oder / sowie / als auch，含可选冠词 den/die/das/dem/der；接缝两侧都是字母时补逗号防粘连如 BüroFreizeit）
- one_bullet 新增 forbid_roots / ban_all_intent / allow_overflow：跨条词根去重、承载超 2 条后整条禁带意图词；候选排序加「意图词超配数」一档
- 配额优先于长度：裁不干净或排不出版式时默认返回 None（FAIL 要求改写参数），不再回落原文静默超配；--allow-intent-overflow 才降为 WARN（旧批参数迁移用）
- 主流程加硬闸：carry > INTENT_BULLET_MAX 直接 FAIL，提示「小标题或子句里的场景词超了，删到 2 条以内」
- 口径收窄计数口径：**只统计正文（": " 之后），小标题不算埋词位**——否则现网风格化小标题（Vom Alltag bis zum Abend）会被误判，且 solver 无权重写小标题。copy_rules.count_intent_bullets / validate.py / solve_bullets.py 三处统一
- 新增「意图长尾-执行方式」写明参数写法：场景子句写成可整项删的并列列表（Für Büro und Alltag gut geeignet），不要写成嵌在句中的 schnell für den Alltag angezogen；小标题用 Anlass / Gelegenheit / Kombinieren
- 实测：合成用例（一条塞 6 个场景词）→ 自动裁成 2 个、语法零破损、2/2 达标；261223DE 现网 49 款重跑 → 承载>2 由 40 降到 30、单条>2 由 46 降到 29、跨条重复由 43 降到 26、语法破损 0；严格模式下 18 款明确报错要改参数（36→31 款可产出）。旧参数救不全是因为场景词嵌在句中，属参数写法问题，不返修旧批次
- 镜像 solve_bullets.py 已字节级同步；doctor 六项 PASS；文档同步 SKILL.md 第 4 步与 constraints.md

## flash-v2.21.7-四点埋词与竞争密度 2026-12-26
- 来历：用户发来外部经验帖《亚马逊高转化 Listing 编辑技巧——实操》，逐条对照后只吸收 3 条（其余如「直接上生成器整段直出」「把自然排名/转化率当筛选轴」明确不吸收——前者绕开双检、后者数据源无此列）
- 吸收①五点：新增「意图长尾配额」＝最多 1–2 条可带一个意图型长尾，0 条也合规（给上限不设下限，避免 v2.21.3 式为埋词硬塞废话）；新增「意图长尾词根」列明识别词根与判定档位
- 吸收②取词：新增「竞争密度」＝统计命中竞品数，≥2 硬仗词（进标题优先）、=1 空位词（进亮点与五点），把「大家都在抢/还空着」变成可算的列
- 吸收③取词：新增「时间窗」＝反查默认最近 30 天，季节业态必须显式确认窗口，禁止用全年累计把过季词带进 250 词
- 吸收③配套：「词级热度门槛」写明月搜索量只作排序权重与标记，要设阈值用 --min-vol 且只挪候选表、合并表留全量，不得用阈值替代补词
- 代码：lib/copy_rules.py 新增 INTENT_RE / INTENT_BULLET_MAX=2 / count_intent_bullets() 并挂进 check_bullets（>2 WARN、=0 INFO、整条复述标题 WARN）；validate.py 同步同类检查（新增 INFOS 输出段）；check_copy_quality.py 把标题传给 check_bullets；merge_reverse.py 新增 命中竞品数 / 竞争密度 / 反查窗口 三列与 --window / --min-vol（低量词只挪候选表）。镜像 validate.py 已同步
- 文档：listing-copy-v2/references/constraints.md 第 4 条五点补「意图长尾配额」；250-words SKILL.md 步骤 3 补三列附加量与两个新参数（顺带修掉该处「保留月搜索量最大的行」与步骤 5「保留流量占比最高」互相矛盾的旧笔误）

## flash-v2.21.6-尺码体系词不进标题 2026-12-26
- 用户定：标题一律不写尺码体系词（Große Größen / Plus Size / Übergrößen / Kurzgröße），无类目例外、无大码豁免；Slim Fit / Oversize 属版型不算尺码，保留可写
- 新增「尺码体系词禁入标题」与「大码信息归位」：大码信息改走亮点短语、关键词/250 词列、父子体尺码属性三处，标题省下的字符位放结构/版型/材质
- 改写「不写尺寸」：明确禁的是「具体测量值（数字+cm/mm/g/kg）」与「具体码号（XS–6XL、欧码 32–60）」，两类分别落亮点与子体尺码属性——修掉旧文「cm/克放专用字段」与用户口径「尺寸信息放亮点」的冲突
- 亮点段新增「尺码信息归属」：测量值与尺码体系词都进亮点，包装尺寸重量进产品表专用字段
- 代码首次为该规则加硬拦（三处）：lib/copy_rules.py + validate.py 新增 SIZE_SYSTEM_RE（标题命中→ERROR/BLOCKER）；solve_title_hl.py 的 title_valid 同拦，并在 main 里把 main_sell 命中的尺码体系词剔除并打印提示（避免全候选被拒后只剩一句 char-fit-or-rule）；镜像 solve_copy.py、validate.py 已字节级同步
- 回归：261223DE 现网 49 条标题实测 0 条含大码词，本版对该批零影响；doctor 六项 PASS；镜像 6/6 一致

## flash-v2.21.5-主卖点判据 2026-12-26
- 废掉「最大卖点」的固定类型排序（旧：大码 > 领型/袖型/版型/结构 > 面料），改为三步判据：热度 → 差异度 → 同等时比类型（结构/版型 > 材质 > 风格）
- 新增「最大卖点-例外」：面料词若为品类核心检索词（Pailletten/Fleece/Samt/Leder/Kaschmir）可占主卖点；非服装类目不做类型排序；无大码款跳过该档
- 新增「最大卖点-来源」区分用户原话（仅 1 个，2026-12-23）与本包细化（判据与例外），旧排序作废原因写入：与「主关键词原则」争同一字符位、把单批女装实例升成跨类目通用规则
- 新增「最大卖点-执行方式」明示代码不校验：solve_title_hl.py 仅插入 main_sell 文本，无自动分档，选谁是第 4 步人工判断项，validate.py 不代判——避免规则写在文档、执行时无人管
- 本次只改口径文字，脚本零改动：solve_title_hl.py / validate.py / fill_copy.py 与 lib/copy_rules.py 全部保持 v2.21.4 字节；回归＝口径 JSON 可解析 + doctor 六项 + 抽样标题重跑同分

## flash-v2.21.4-记忆与流程包分工 2026-12-26
- 用户定：说「记一下」只写长期记忆不动包；说「写进流程包」直接改包并 bump 小版本不再征询；说「攒着一起出」则攒 3–5 条规则一起出一个小版本
- 归属判定用一句话问句：换个人、换台电脑用这个包这条规则还成立吗——成立进本文件（数值进参数块＋写来源日期），只对本批成立的一律只进记忆，不得写成默认值（避免一次性参数污染通用包、随包带到别的机器上继续执行）
- 新增顶层「规则维护」段：写包必做五项（数值与文字同步 / 镜像副本字节级一致 / _版本＋_变更记录＋BUILD_INFO 三处同步 / --doctor 六项 PASS 与最小回归 / 两处安装哈希一致并留旧 zip），以及冲突仲裁＝以本文件为准并把记忆收敛成指针
- 包根 AGENTS.md 新增同名章节（含三档触发表、归属判定、写包十步以外的 6 条必做项、以及本包真实反例），放在「开工前必须问清」与「十条铁律」之间
- 反例记录：记忆「去重合规后 ≥20 词即可」与本文件「每格满载 230 字节」长期并存互斥，导致 20 词 187 字节被判合格、250 词表偏少；该记忆已收敛为指向本文件的指针

## flash-v2.21.3-250词词池字节闸 2026-12-26
- 用户指出：250 词偏少的根因是关键词少，应当先扩充关键词，而不是下调字节下限来迁就；本版把这句话做成脚本硬闸
- pack_250_cells.py 新增 --min-pool-bytes（默认 230＝口径单格满载下限）：打包后实际可入格字节不足即 exit 3，并打印现有词池字节、差多少字节、按本批平均字节/词约需再补几词、被删短格情况与补词顺序；0 格时 exit 4（空 250 词表不得回填/上传）
- 新增 --allow-short：仅当用户已拍板接受短格时放行，放行写入说明页「词池字节闸：人工放行」。--min-bytes 语义与默认值不变（不得用它绕过字节闸：实测 20 词池 187 字节，--min-bytes 120 仍被闸拦下）
- 口径新增「词池合格条件」（≥20 词 且 可入格字节 ≥230，双条件）与「补词顺序」（长尾 → 联想 → 竞品反查，约 24–28 词撑满一格），并把「打包」参数条补上字节闸与「--min-bytes 不是解法」
- 末格偏短提示：如整词模式末格或 --dedup-root 末格 <200 字节，脚本打印提示建议补 3–5 个长尾词（只提示，不改产物）
- 回归：真实词池 9 份（A–I_gjc，22–65 词 / 569–2216 字节）全部通过字节闸；A_gjc 在整词与 --dedup-root 两种模式下，新旧脚本产物四个工作表内容逐格一致（250词/打包明细/250词明细/回填关键词）

## flash-v2.21.2-肤色补算与报告链接固化 2026-12-26
- 缓存补算（probe_main_image.py）：新增 B2 全量补算——凡「白底判合格但缓存条目缺 skin」的候选一律补算肤色，不再只补平铺行的候选。老缓存(v2.17 及之前)无 skin 字段，缺字段被当 0 会把模特白底图降级成平铺，平铺分支再按 score 排序就会选到无人平铺图（261223DE 实测 KCX261009007PKL / BUS 两行错选，修后 2096 行带模特、平铺行由 12 降到 0）
- skin 与 edge/bg/near 同级：属判据必需字段，缓存缺失即视为未探测，缺则补算，禁止按 0 静默降级
- 补算两道闸实测：只用 B2（对本轮扫描行的白底候选补算）仍有 3 行漏网（CWX261210008PKM / HYI261123009GNL2 / KCX261009007BUS）——它们是同组 1-Shot 直通行，图位继承代表行但各 URL 是独立副本、skin 为空，全程没进过扫描行集合；故新增「末轮补算」在分类前兜底：该行白底候选全无 skin 达标且仍有缺失时，补算这 3 张后重分类，结果 2096 带模特 / 0 平铺 / 2 无白底，BUS 由错选 main=4 回到 main=2（skin 0.08447）
- 261223DE 全程实测：原始无 skin 旧缓存（5519 条）+ 新代码一次跑通 40.5s（含末轮补算 3 张），err=0
- 选图报告链接固化：主图选择报告必须逐张附图片直达链接（Markdown 链接列），所选图位表、无纯白底候选表、平铺待复核表、人工确认表都要能直接点开核验，禁止只给图位号与指标

## flash-v2.21.1-主图白底判据放宽与near降级 2026-12-26
- 用户 2026-12-26 定：主图白底仍「量背景」，不回升整图近白硬判；把阈值放宽以解决模特出画/裤脚贴边导致 edge 假阴性
- 参数：edge 0.70→0.55、bg 0.34→0.30，新增 near=0.20；服装类文字口径同步（get_params 一致性断言要求文字含 edge>=0.55 / bg>=0.30 / near>=0.20）
- near（整图 min>=235 近白占比）降级为交叉印证：near>=0.20 才进自动档，低于则不进自动选图、落人工确认清单；理由：near 不判中性白、不区分主体，会把米色墙与浅色背景图误判为白底（261223DE 实测），这也是 v2.7 废弃「整图近白>=0.30」的原因，本次不恢复该硬判
- bg 只统计与边缘连通的纯白区，中间白色产品不连通不计入，故放宽后仍不会被白衣服/白鞋抬高；非服装类（--mode general）不受影响，本就不看 edge/bg/near

## flash-v2.20-自然德语候选与逐SKU250词重构 2026-12-26
- solve_title_hl.py / solve_copy.py：新增第一优先级 title_candidates 自然德语候选模式（不再暴力空格拼词或生造怪词，仅做 68–75 字符、同义词零重复、属性零矛盾、全字段颜色校验、前 45 字符与跨 SKU 防重优选）
- lib/copy_rules.py / validate.py：新增 find_title_synonym_dups（拦截 3/4-Arm+Dreiviertelarm 等同义堆词）；COLOR_LEAK_RE 扩展 silberfarben*/goldfarben*/rosé*/bordeaux*/orange 等并覆盖多色父体标题+亮点+五点全字段；_NEG_FRAMING_RE 扩展 ohne Stretch(-Anteil)/nicht elastisch；D5 权重升至 20（纳入 title_cov/front_cov/total_cov/250词洁净度），硬伤封顶 79.9
- fill_copy.py：升级为默认逐父体 SKU 动态打包 250词（仅排除本款标题+亮点已覆词根、自动洗净颜色与裸欧码数字，--legacy-pool-st 兼容旧模式）；关键词（Modellname）列在多色商品下自动过滤具体颜色与裸欧码词，防止黑款写入 silber 型号名
- pack_250_cells.py（双镜像同步）：新增 --strip-colors-sizes 选项（严保 回填关键词 与 _gjc.txt 保留 für/mit/for）

## flash-v2.19-Listing高转化文案与6维评分 2026-12-26
- lib/copy_rules.py：新增属性自相矛盾检测、多色父体颜色变格泄露检测、负向劝退表述检测（豁免 vermeidet Kratzen / ohne steifes Gefühl 等正向痛点消除句）、AI 模板腔与注水尾句检测，以及 6 维 100 分转化质量评分引擎 score_listing_batch
- solve_title_hl.py / solve_copy.py：支持带权重 main_kw、移动端前 45 字符黄金区加权、属性矛盾过滤、多色颜色泄露拦截、批量跨 SKU 标题自动防撞车（--allow-dup-titles 兼容旧行为），以及亮点与标题重叠率惩罚
- solve_bullets.py：新增 --target（默认 228）替代盲目取 254 最长组合，防注水与模板腔；新增同 SKU 高重叠与跨 SKU 小标题重复率>25% 预警
- validate.py：新增批量重复标题（默认 ERROR）/ 高相似 / 属性矛盾 / 多色串色 / 负向劝退校验与 --score 0–100 评分卡；check_copy_quality.py 新增第六节「高转化文案质量评分与优化建议」
- 新建 amazon-de-listing-copy-v2/references/copywriting_excellence.md；install.py --doctor 新增 [6/6] 6 组镜像脚本 SHA-256 防漂移自动校验；6 组镜像全部字节级同步

## flash-v2.18-全链路加固与自动化 2026-12-26
- 上游 0→3 步（intake-prep）：修复全部 11 个 .py 与 4 个 .ps1 的 PS5.1/UTF-8/.xls实为.xlsx/OLE2 友好报错/锚点保护/列序置换问题；强化 DE 运营前置风控（audit_table/inspect_tables/verify_merge）；新增一站式 scripts/run_stage1.py；build_erp_columns.py 默认正则同时兼容 DE:20%利润价格 与 亚马逊-DE
- SEO/文案/合规 4→4.5 后（seo-copy）：消除 4 组镜像脚本漂移（SHA-256 字节级一致），统一人群词「含则前置、不含不硬凑」与复合词边界；pack_250_cells.py 新增 --exclude-text/--dedup-root/--min-bytes（严格保留 für/mit/for 在回填关键词与 _gjc.txt，仅 250词剔除停用词并满载 249B）；copy_rules/compliance_rules 强化欧盟高危宣称拦截与 100% 材质成分豁免；check_copy_quality/audit_official 新增 kw_coverage 覆盖率并消除 14 条 mit/für/for 误报
- 模板/预检/节点/门禁 4.6→6（template-gate）：堵住预检盲区（R02b 级联冲突、99022 全服装前缀、90193、list_price<our_price 倒挂、GPSR 双邮箱格式与覆盖率、主图 URL 合法性、variation_theme 一致性）；MD5 对齐 gen_sku_map.py 与 precheck_flatfile.py；新建 scripts/suggest_nodes.py 自动化 Step 4.6 并修复 ADULT_GLITTER.json 4 处枚举；gate.py 引入 --jobs 并行调度与 FIX_HINTS（261224DE quick 7.8–9.3s / standard 12.1–17.1s 提速约 1.85–1.88x）；修复 fill_template*.py、fix_flatfile_errors.py 与 fill_new_variants.py 边缘 bug
- 视觉与 A+（visual-aplus）：probe_main_image.py 与 batch_image_review.py 完善 HTTP/HTTPS Keep-Alive 复用池退出清理、指数退避重试与断点缓存，batch_image_review.py 新增 --category-mode/--closeup-mode/--cache-dir/--retries/--min-bytes/--verify-cache，主图选择报告补双候选复核表与直达链接；white_bg.py 透明图合白底；amazon-aplus-studio 全套修复 Windows 字体路径回退、read_product_table 表头别名与 lint_copy 欧盟反漂绿/医疗/促销及逐处 100% 判定
- 安装器与文档口径同步（docs-packaging）：install.py 新增 --doctor（含 --json）全包健康体检（环境/PS/依赖、70 个 .py py_compile、JSON 与 口径.yaml 一致性、文档断链、Skill 结构与锁文件）；升级本文件、AGENTS.md、README.md、SKILL.md、BUILD_INFO.json、使用指南_小白版.md 与子技能文档至 v2.18，补齐 fill_template_generic.py 与 opencv-python-headless

## flash-v2.17-跨平台便携包 2026-12-24
- check_locks.py：非 Windows 退化分支（不导入 ctypes.windll；try_exclusive 改 r+b 打开、office_windows 返回空），Windows 分支逻辑不变
- gate.py：新增 IS_WIN；非 Windows 的 full 档红框项标 SKIP（不伪装 PASS），报告加 skipped/deliverable，退出码 2=其余 PASS 但有跳过项；Windows 行为不变（261223DE full 46.3s 仍 exit 0、deliverable=true，quick 7.3s）
- red_frame_fast.py：非 Windows 直接报错退出并指路 gate --tier standard
- 新增跨平台便携包 dist/amazon-de-pipeline-flash-kit（+zip）：flash + 16 个依赖 skill、AGENTS.md 通用入口、install.py 安装器、requirements.txt、使用指南_小白版.md；口径新增「跨平台」节

## flash-v2.16-交付门禁与成人系列填表器 2026-12-24
- 用户 2026-12-24「按你的意思优化，别给我弄出新问题」；全链路审查后按 P0→P1 落地，所有改动带实测回归
- 新增 scripts/gate.py 交付门禁：一条命令跑 写后断言/父子结构/预检/红框含阳性对照/绑定表/占用体检，逐模板 PASS/FAIL 矩阵 + 交付门禁_<批次>.md/.json（含逐项耗时）；quick 7.6s / standard 15.5s / full 45.0s，261223DE 4 份 2088 行全 PASS；阴性对照（清空 1 个 Kind SKU）3 项 FAIL exit 1；源表按 SKU 交集自动识别（SHIRT 识别出 3 张表）
- gen_sku_map.py：--tpl 改为可多次（多模板并集一次校验，向后兼容单模板）；tpl SKU 读取改 iter_rows 顺序读，规避 read_only 随机访问 5 分钟级卡死
- 绑定表默认扫描目录纠正：当晚实测 待上架 只有加文案前旧版（保留1310/未命中778），交付目录才是最终版（2088/0）；gate 默认 --src-dir，口径注明扫待上架须显式 --waitdir
- 新增 scripts/fill_template_adult.py + config/mappings/ADULT_GLITTER.json：把 261223DE 491 行批次填表脚本提升为参数化成人系列填表器（两套填表器并列：童装裤 PANTS.json / 成人系列 profile）；4 份模板重跑与原脚本逐格 0 差异、zip 部件 0 差异，5.2s，写出自带 assert_filled；批次脚本归档 工作/_归档_批次脚本/
- 退役 scripts/flash.py（过时且无人引用，仍调逐格红框、无档位/无新检查）→ 项目 .workbuddy/backup/flash_retired_20261224/
- README.md 重写为 v2.16 现状（原为 12-22 五脚本时代）；SKILL.md 三杠杆/5.5/自校验/交接契约 同步 gate 与两套填表器；口径新增「交付门禁」「成人系列填表器」两节

## flash-v2.15-旧A+skill删除并内化lint与去水印 2026-12-24
- 用户问「旧 A+ skill 能否直接删、有无留的理由」，逐项核对后定：先搬 2 个零件再删
- 零件① 旧 builder text_lint → studio scripts/lint_copy.py：BANNED(绝对化/承诺/医疗/促销/认证/竞品/平台) + € + CJK + emoji，100% 仅当紧跟材质词豁免；aplus_studio.py 渲染前自动跑并写 out/_copy_lint.txt；独立 CLI 有命中 exit 1。阴性示例 campaign 83 条 0 命中；阳性夹具 8 命中(含「100% Polyester」正确豁免、单独「100% bequem」被拦)
- 零件② 旧 cn finalize.py → studio scripts/finalize.py：去内置生图工具「AI生成 WORKBUDDY」底部水印 + 按模块裁切(含 1464x600 Premium)，原样拷贝、--help 可跑
- 弃用：旧 builder spec_sheet 尺寸标注线/flood_bg/4 layout；旧 cn build_set+generate(GPTIMAGE_API_KEY)/online_link/crop_to_modules。两个旧目录已删除，备份 .workbuddy/backup/aplus-old-skills-20261224.zip(13 文件)
- studio SKILL.md 第5/6节补 lint 与 finalize 用法；flash SKILL.md 第8步去掉 fallback 句；口径 Aplus六图 主用skill 改唯一 skill、fallback 字段改为「内化能力（原旧包）」「已弃」；版本引用 v2.14→v2.15

## flash-v2.14-A+第8步改用amazon-aplus-studio 2026-12-24
- 用户收下新 skill 包 amazon-aplus-studio 并定「第 8 步改到新包，旧 builder 只留 fallback」；已安装到 ~/.workbuddy/skills/amazon-aplus-studio（10 脚本/9 references，依赖 Pillow+numpy+openpyxl）
- 对比实测：studio 直接读本批 ERP 表成功（14 色、代理链接 1/2 全、0 warnings），make_plan 判 apparel_adult 推 hero/trio/banner/colors/table；aplus_studio.py 5 模块+preview 渲染通过；旧 builder render_aplus.py 4 layout 亦通过
- 选型理由：studio 信息驱动 + 颜色阵列/参数表模块 + 统一 house style（Arial Black 大标题+落影+暖底），而 builder 无读表无 colors 仅 4 layout；但 studio 强依赖 AI 无字场景图（需人检），故 builder 留作纯实拍/需要 spec_sheet 尺寸标注线/qa_report 时的 fallback
- 口径 Aplus六图 节新增 主用skill/流程/模块/硬规则/自检/交付/fallback；SKILL 整链表第 8 行同步改为主用 amazon-aplus-studio

## flash-v2.13-父子结构硬断言 2026-12-24
- 用户澄清：『记住了，以后不要出现这种问题』指的是模板填写的父子结构——产品表已合并大链接、模板却按子款拆开（v2.12 把它误当 WPS 占用问题，占用体检降为顺带工程项，口径内已更正）
- 新增 scripts/assert_parents_match.py：拿产品表（父SKU 为空=父体，子体挂 自定义父SKU）逐父体比对模板 Vorlage 的父体集合与子体集合，差异逐条列（缺父体/多父体/少子体/多子体/挂错父）并 exit 1；逗号列举的汇总空壳行按填表器同一判据豁免并显式报数
- 新增『模板填写 > 父子结构硬断言』：填模板后（quick 档写后断言必带）/交付前/补检均必跑，fail 不许交付；阳性对照=把任一 Kind 行改 Eltern 清 parent_sku，必须报「模板多父体+父体少子体」
- 261223DE 实测 4 份模板全 OK：SKIRT 1父57子 / SWEATER 2父88子 / PANTS 10父385子 / SHIRT 38父1507子（51父 2037子 2088行），与交付产品表大链接 0 差异

## flash-v2.12-交付占用体检 2026-12-24
- 新增「交付占用体检」节 + scripts/check_locks.py：交付落盘后、回话前必跑，扫 ~$ 锁文件 + 对每个交付文件做独占打开测试；退出码 0 且「占用 0；锁文件 0」才算干净；检出占用只报告（文件名 + 窗口 PID/标题）不擅自关文档杀进程
- 起因：261223DE 交付后 PANTS 模板被 WPS 会话挂着（~$ 锁文件 + 独占被拒；17:11 新起 wps 进程的窗口标题即该模板）；用户要求「以后不要出现这种问题」。已用 COM Close(SaveChanges=false) 只关该工作簿并复核 30s 未重现，其余三份交付模板全程 FREE
- 归属判断写入口径：flash 脚本无 COM 调用，不得把用户/WPS 打开的移交窗口认作脚本残留；报告前先枚举 Workbooks 与进程 StartTime/MainWindowTitle 拿证据

## flash-v2.11-模板父子关系以产品表大链接为准 2026-12-24
- 新增「模板填写 > 父子关系」：父子结构以产品表父SKU/自定义父SKU 为准，不得为消 VAR_DUP 擅自拆大链接；仅当合并后确有 (颜色,尺码) 重复时才按子款前缀拆独立父体
- 起因：261223DE PANTS 早先颜色前缀被剥离产生 44 条 VAR_DUP，按方案 A 把 SPX261109006 / YLW261015019 拆成独立父体；颜色前缀原样透传后合并无重复，用户发现产品表已合并大链接，模板仍为 12 父体。复修后 PANTS 10 父体 / 385 子体 / 395 行，49 子体挂回 LZL/AMJ；预检 BLOCKER 0、红框 REDCOUNT 0、绑定表 2088 行 0 未命中

## flash-v2.10-A+图后置为最后一步 2026-12-24
- 节点顺序调整（用户 2026-12-24 定）：A+ 六图由第 5 步移到整链最后一步（第 8 步），填模板/上传/回修完成后才做；用户说不做可跳过，不阻塞 5.5/6；新增口径「Aplus六图 > 执行时机」
- SKILL.md 整链表同步移动 A+ 行并加节点顺序说明；5.5 编号沿用不改（历史叫法，避免连锁引用失效）

## flash-v2.9-红框批量公式终检与看图批量化 2026-12-24
- 红框终检提速：WPS 接管的 Excel.Application 为单实例 COM 串行，多进程并行反而更慢（2 进程 150.8s vs 串行 66s）；改为 red_frame_fast.py + vendor/red_frame_rules.py + red_frame_batch.ps1，按列把所有条件格式规则按 priority/stopIfTrue 完整复现为括号嵌套公式，一次性写入临时副本辅助列求 TRUE 候选，再对候选+阴性抽样格 DisplayFormat 复核。本批 4 份 2090 行 REDCOUNT=0、阳性对照恰好 2 格 PASS，总耗时 33.5s（原 898s，提速 26.8 倍）
- 第 4 步看图批量化：新增 scripts/batch_image_review.py，按父体锚点一次并发下载去重 1600x1600 原图，自动出联系表、多图位条与中心衣身 600x600 面料特写；脚本不给分类结论，细条灯芯绒/绒面等仍看特写，存疑附原图问用户
- 口径.yaml 新增「看图批量化」节；full 档红框耗时由 15m30s 修正为约 40s

## flash-v2.8-文案脚本库内化与v2口径覆盖 2026-12-24
- 消除口径冲突：amazon-de-listing-copy-v2 的 SKILL.md、references、scripts 已整体覆盖为本配置 v2.8 口径（标题关键词前置+最多1最大卖点、亮点110-125逗号短语、五点200-254、第5条Lieferumfang正面交付、禁重复专用字段），不再保留旧槽位/旧亮点模板/旧五点边界
- 第 4 步批次脚本内化进 flash/scripts/：solve_title_hl.py、solve_bullets.py、validate.py、fill_copy.py、check_copy_quality.py、audit_official.py、gen_audit_report.py 与 lib/copy_rules.py，全部参数化、口径读本文件，零外部 skill 依赖
- 4.5 回填 250 词字节上限统一为 <=249（与「表格结构 > 250词字节上限」一致）

## flash-v2.7-主图分品类两档 2026-12-24
- 主图：由服装类单一口径拆为 apparel / general 两档；服装类维持纯白底 edge>=0.70 且 bg>=0.34 + 带模特 skin>=0.005 优先、按 skin 排序；非服装类不强制白底、不按 skin 排序，按原图位顺序（默认图位 1）取主图并输出需人工确认清单
- 共同禁止项（叠加文字/尺寸标注/角标/面料微距/特写/尺码表拼图）两档均适用，脚本不自行用像素启发式拍板，存疑列清单给用户
- probe_main_image.py 新增 --mode apparel|general 与 --start-pos，参数见「主图 > 参数」；口径.yaml 参数与两档文字口径做一致性断言

## flash-v2.4-官方口径-亮点110-125 2026-12-23
- 亮点：按用户要求把一般长度定在 110–125 字符，逗号短语数由 3–5 放宽为 4–7（官方仅要求逗号分隔短语、不限数量），其余官方硬约束不变

## flash-v2.1-官方口径-关键词标题 2026-12-23
- 标题：改为以多个高热度主关键词为主 + 最多 1 个最大卖点，其余属性不再进标题（用户 2026-12-23 口径）
- 亮点：承接标题放不下的其余卖点，3–5 个逗号短语尽量用足 125 字符；不整句复读标题，允许与标题主词适度重合
- 保留 v2 全部官方硬约束（标题≤75/同词≤2/禁字符禁促销/父体不写颜色尺码；亮点≤125 非完整句；五点禁护理与禁未含商品）

## flash-v2-官方口径 2026-12-23
- 标题：补官方信息顺序、同词≤2、禁字符/禁内容、大小写数字、父体不写颜色尺码、热词优先且逐款核实
- 亮点：明确 ≤125 逗号分隔短语、非完整句、标题≤75 才启用、参与搜索索引、与标题核心词不重复
- 五点：明确禁止重复专用字段（面料成分/护理说明/原产国）与禁止引用 ASIN 未含商品；第5条改正面交付；作废 118–125 亮点下限与洗涤护理/点名未含商品旧规则
- 表格结构：250词字节上限 248→249（与 <250 打包口径一致）；『不改原有60列』改为『不改原有列』避免写死列数
- 模板填写：Highlight 明确对应 Item highlights 字段

## flash-v1 2026-12-22
- 初版（继承 2026-12-14 口径 + 12-21 流程项）
