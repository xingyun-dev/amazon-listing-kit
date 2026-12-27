---
name: amazon-de-pipeline-flash
description: 亚马逊多站点（DE/US/UK/FR/IT/ES/JP/CA/AU）精铺整链加速版（flash），覆盖服装与非服装跨类目。三根支柱：① config/口径.yaml 与 config/sites/*.json 唯一配置源；② scripts/ 参数化脚本库（含第三方 ERP 适配器 adapt_erp.py）；③ cache/ 探查缓存（跨批复用）。全链 14 节点零外部文件依赖。当用户说“用 flash 版跑”“快速版流程”“flash pipeline”或按站点批量上架时使用。
---

# 亚马逊 DE 整链加速版（flash）

稳定版 `amazon-de-pipeline` 已跑通、冻结不动。本 skill 是**完全独立的加速版**：同样产物、更快、更省 token。**彻底隔离**：flash 只读写自己的 `config/`、`scripts/`、`scripts/vendor/`、`cache/`，运行时不读取、不调用任何外部 skill 目录的文件，也绝不改稳定版脚本或旧批次产物。反过来，稳定版怎么改都不影响 flash——所有脚本都是 flash 自己的冻结副本。

## 三根支柱（与稳定版的本质区别）

1. **配置唯一权威**：`config/口径.yaml` 是数值/边界/硬规则的唯一来源，是 flash 自己的完整副本（历史口径已内化、覆盖项标 `_覆盖12-14`）。脚本一律 `load_cfg()` 读取，不写死品牌、定价、库存、字符上限。**找不到配置就报错，不猜**。运行时不读取工作区或其它 skill 的任何配置文件。
2. **参数化脚本库**：`scripts/` 里的脚本一批一调用，路径/品类/口径全走参数。品类差异抽到 `config/mappings/`：童装裤型 `PANTS.json`（配 `fill_template.py`）+ 成人系列 `ADULT_GLITTER.json` / `ADULT_APPAREL_EXAMPLE.json`（配 `fill_template_adult.py`）+ 非服装跨类目 `GENERIC_NON_APPAREL_EXAMPLE.json`（配 `fill_template_generic.py`，支持变体与独立单品）。**不再每批新建 fill/verify/map 脚本**。
3. **探查缓存**：`probe_tpl.py` 一次探查落盘 `cache/`（按 product type + 模板指纹），同模板跨批复用。子探查只回一行摘要，不把几百行明细塞进主对话。大表读取统一 `iter_rows(values_only=True)` 成 list。

## 开工前（不可省）

问清目标站点（`DE / US / UK / FR / IT / ES / JP / CA / AU`）与跑到第几步（0–3 / 4.5 / 5.5 / 6 / 8）。没确认不动文件。给的是未整理文件夹（尤其是纯数字/时间戳命名的 `product_*.xls/.xlsx`）时，**默认先走 −1 入料（按产品内容改 2–8 字中文短名 + 出 `文件名修改对照表.xlsx` + 归位到批次目录 `待上架\`）、−0.5 建目录**，不得把 `待上架\` 留空或跳过改名（除非用户明确要求）；第 4/4.5 步回填写入 `交付\` 时保留 `*_03_列.xlsx` 后缀以兼容下游填模板与 `gate.py`。**读 `config/口径.yaml`** 是第一步动作。

> **独立安装入口速查（多站点 / 第三方 ERP / FBA）**：即使未挂载包根 `AGENTS.md`，也必须按下面分支选参数：
> - **第三方 ERP / 纯数字价格 / 无父行 / 非标准表头**：先跑 `scripts/adapt_erp.py --input <原表.xlsx> --inspect --site <SITE>`，确认后再转成标准表。
> - **非 DE 站点**：全链脚本统一显式传 `--site <SITE>`（`run_stage1.py` / `audit_official.py` / `check_copy_quality.py` / `probe_tpl.py` / `fill_template*.py` / `precheck_flatfile.py` / `gate.py`），切勿依赖默认 `DE`。
> - **业务语义 SKU（如 `USHOP-MAT-GRY`）**：`run_stage1.py` / `build_erp_columns.py` 加 `--sku-mode keep`，保留原 SKU 防撞车。
> - **FBA 配送 / 划线价策略**：三套填表器均支持 `--fulfillment-channel AMAZON_EU|AMAZON_NA|AMAZON_JP`（选 `AMAZON_*` FBA 渠道时自动跳过 FBM 库存/备货期/运费模板字段）；`fill_template_generic.py` 另支持 `--list-price-mode same|blank`。

## 整链 14 节点（flash 编排方式）

| 步 | 做什么 | flash 怎么做（全部用 flash 自有脚本或独立功能 skill，不碰稳定版整链） | 产物 |
|---|---|---|---|
| −1 | 入料整理 | 独立功能 skill `erp-folder-pipeline` | 已合并/未合并 + 对照表 |
| −0.5 | 建当日目录 | **flash 自带 `vendor/prepare_delivery_dirs.ps1`** | 当日目录 |
| 0–3（一站式可选） | 体检→合并→编号→建列 | **flash 自有 `scripts/run_stage1.py`**（`--mode suggest|apply` / `--dry-run`），自动读 `口径.yaml` 串联下述单步并出汇总报告 | `<批次>_阶段1汇总报告.md` + 03列 |
| 0 | 体检原表 | 独立功能 skill `erp-product-table-patch-log`（含 `de_risks` DE 前置风控与 `--out-md`） | 体检 md |
| 1 | 回写父SKU | 独立功能 skill `amazon-variation-link-merging`（`--suggest` 两级召回确认后合并，不用 run_pipeline 验收） | 01合并 |
| 2 | 颜色编号 | 独立功能 skill `amazon-variation-color-numbering`（`--dry-run`/`--verify` 可省 `--output`） | 02编号 |
| 3 | 加列 | 独立功能 skill `erp-columns-builder`（参数读口径.yaml 定价 0.25/0.19/0.98/0；默认正则兼容 `DE:20%利润价格` 与 `亚马逊-DE`；支持 `--drop-empty-sku-col`） | 03列 |
| 4 | 看图判读 + 取词 + 文案 | **先跑 flash 自有 `scripts/batch_image_review.py`（支持 `--category-mode`/`--closeup-mode`/Keep-Alive/断点缓存）批量出联系表/多图位条/面料或细节特写，集中判读分类与实物（红线 2，脚本不自动分类、存疑附原图问用户）**；再走独立功能 skill `amazon-de-listing-copy-v2`（**其默认约束已整体覆盖为 flash `config/口径.yaml` 最新口径，显式覆盖任何旧默认值**；前置建类/采词/打包/切分片可用 `scripts/prep_copy_stage.py`，求解/回填/核验均用 flash 自有 `scripts/`，见下）；**种子词后停下问 A/B** | 看图材料 + 词池 + 文案列 |
| 4.5 | 回填关键词/250词 | 独立功能 skill `amazon-de-250-words-backfill`；**250词打包用 flash 自带 `vendor/pack_250_cells.py`**（`--exclude-text` / `--dedup-root` / `--min-bytes` / **`--min-pool-bytes` 词池字节闸（默认 230，不足 exit 3 提示补词、0 格 exit 4）**，严格保留 `回填关键词` 与 `_gjc.txt` 的 `für/mit/for`，仅 `250词` 剔除停用词并逼近 249B）；按表头名，字节≤249 | 关键词/250词列 |
| 4.5后 | 合规体检（强制） | flash 自有 `scripts/audit_official.py` + `scripts/gen_audit_report.py`（含 EU 高危宣称拦截、`100%` 材质豁免与 `kw_coverage` 关键词覆盖率）；BLOCKER=0 才交付 | 合规体检报告.md/.html |
| 4.6 | 分流闸门 + 参考节点清单 | **同表不拆分**；出分工清单问用户确认；**先跑 `scripts/suggest_nodes.py`** 自动解析空白 `.xlsm` 输出带 Browse Node ID 与模板复用分组的清单及 `--mapping` 体检，给用户去后台下载空白模板 | 分工清单 + `<批次>_类目节点清单.md` |
| 5.5 | 填模板 | **默认 quick 通道调试：flash 自有三套填表器——童装裤型 `fill_template.py`（`PANTS.json`）/ 成人系列 `fill_template_adult.py`（`ADULT_GLITTER.json` 等）/ 非服装跨类目 `fill_template_generic.py`（`GENERIC_NON_APPAREL_EXAMPLE.json`），均内置写后断言 `lib/assert_filled.py`（含 R02b 级联/99022/90193/划线价/GPSR/URL/变体主题校验）；交付前默认用 `gate.py --tier standard`（5 项纯 Python 全平台通用，`--jobs` 并行）收口，红框 `--tier full` 仅用户明确要求时按需可选**。详见「5.5 填模板检查模式」 | xlsm + 交付门禁报告（standard 附预检/绑定表） |
| 6 | 上传报错回修 | 独立功能 skill `amazon-flatfile-error-fix`（按三档只修真修档） | 修正表 + 错误汇总 |
| 7 | 复盘沉淀 | 三问；有教训落进 flash 自己的 references | 无产物 |
| 8 | A+ 图（可选·最后做） | **主用 `amazon-aplus-studio`**：读产品表出 profile/plan（`read_product_table.py` / `make_plan.py`）→ 备素材（AI 无字场景底图 + 真实实拍细节裁切 + 每色代理图 + 可选透明抠图）→ `campaign.json` → `aplus_studio.py` 渲染 970×600/970×300（Arial Black 大标题+落影）；**唯一 A+ skill**（已内置 `lint_copy.py` 图内文案禁用词机检/`_copy_lint.txt` 必须 PASS，以及 `finalize.py` 按模块裁切，默认 `--watermark none`）。**原第 5 步后置到最后**（填模板/上传/回修都完成后再做），用户说不做则直接跳过、不阻塞前面任何步骤 | `<SKU>_Aplus\` |

> **节点顺序说明（用户 2026-12-24 定）**：A+ 六图从第 5 步移到整链最后一步（第 8 步），不再卡在 4.6 与 5.5 填模板之间；`5.5` 编号沿用历史叫法不改。A+ 做不做都不影响模板填写与上传。

> **隔离边界说明**：稳定版整链 `amazon-de-pipeline` 本身**一步都不调**。上表里的"独立功能 skill"是各自独立发布的单项工具（入料/体检/加列/文案/A+ 等），它们不是稳定版整链，flash 直接调它们、不经过稳定版。模板段与建目录段的脚本则全部是 flash `scripts/` 与 `scripts/vendor/` 里的本地副本，**运行时零外部文件依赖**。

**算法密集步骤不重写**：看图批量化（`batch_image_review.py`）、文案求解与体检（`solve_title_hl.py` / `solve_bullets.py` / `validate.py` / `fill_copy.py` / `check_copy_quality.py` / `audit_official.py` / `gen_audit_report.py`，口径共用 `lib/copy_rules.py`）、250 词打包（flash 自带副本 `pack_250_cells.py`）、A+ 出图、**红框批量公式终检**（`red_frame_fast.py` + `vendor/red_frame_rules.py` + `vendor/red_frame_batch.ps1`；`vendor/red_frame_check.ps1` 逐格版仅留兜底）、预检（flash 自带副本 `precheck_flatfile`）——这些成熟算法脚本全部内化到 flash 自己目录，只做编排与传参。重写它们没有提速收益，只会引入新 bug。

**第 4 步口径覆盖声明**：`amazon-de-listing-copy-v2` 的文档与脚本已整体覆盖为 `config/口径.yaml` 最新口径（DE 站标题多主关键词前置 + 最多 1 个最大卖点且人群词「含则前置，不含不硬凑」、**硬禁尺码体系词**、亮点 110–125 逗号短语、五点 200–254 且第 5 条 Lieferumfang 正面交付、250 词 230–249 字节；非 DE 站点通过 `--site` 读取 `config/sites/<SITE>.json`）。若遇到两者不一致，一律以 flash `口径.yaml` 为准，不回退旧槽位/旧亮点模板/旧五点边界。

**改规则先看分工**：用户说「记一下」只写长期记忆、不动包；说「写进流程包」才改包并 bump 小版本；说「攒着一起出」则攒 3–5 条一起升版。归属判定＝换个人/换台电脑用这个包还成立吗？成立写 `口径.yaml`（数值进参数块＋写来源日期），只对本批成立的只进记忆。写包必做要求见包根 `AGENTS.md`「记忆与流程包怎么分工」与 `口径.yaml` 顶层「规则维护」，改完必须 `--doctor`（环境体检 7 项）全 PASS ＋最小回归才上版。

## 三杠杆具体用法

```bash
# 解释器：本包不写死任何绝对路径（换台电脑/换工作区照样能用）。
# 第一次用先跑一次自检，它打印的 "Python : 3.xx | <这串路径>" 里的路径就是 PY；依赖缺它会直接给 pip 命令
#   python "<kit>/install.py" --check
PY="<install.py --check 打印的解释器路径>"
S="<kit>/skills/amazon-de-pipeline-flash/scripts"

# ⓪ 阶段 1 一站式（Step 0 体检 → Step 1 suggest/apply → Step 2 颜色编号 → Step 3 建列）
"$PY" "$S/run_stage1.py" --in-dir <待上架目录> --out-dir <工作目录> --batch <批次> --mode suggest --dry-run
"$PY" "$S/run_stage1.py" --in-dir <待上架目录> --out-dir <工作目录> --batch <批次> --prefix SHOP260101 --mode apply

# ① 探查模板一次，落盘缓存（第二次 CACHE HIT，主对话只回一行）
"$PY" "$S/probe_tpl.py" --tpl <官方模板.xlsm> --product-type PANTS

# ①-b Step 4.6 自动化类目节点清单与 mapping 体检
"$PY" "$S/suggest_nodes.py" --tpl-dir <上传模板文件> --data-dir <交付> --batch <批次> \
  --mapping config/mappings/ADULT_GLITTER.json --out <工作/<批次>_类目节点清单.md>

# ② 参数化填模板（口径读 口径.yaml；省略 --mainpos/--rowpos 即走 original 0秒直填模式，可加 --start-pos N，默认 1）
# ②-a 童装裤型：品类映射读 mappings/PANTS.json
"$PY" "$S/fill_template.py" --tpl <模板.xlsm> --data <产品表.xlsx> \
  [--mainpos <主图位.json> | --start-pos 1] --out <输出.xlsm> --product-type PANTS --stats-out <stats.json>
# ②-b 成人女装系列：系列配置读 mappings/<系列>.json，一次可出多类型多模板
"$PY" "$S/fill_template_adult.py" --profile config/mappings/ADULT_GLITTER.json \
  --data-dir <交付> --tpl-dir <上传模板文件> --out-dir <交付/上架模板> \
  [--rowpos <工作/_tmp/white_bg_rows.json> | --start-pos 1] --type SHIRT,PANTS,SKIRT,SWEATER --stats-out <stats.json>
# ②-c 通用非服装跨类目：支持变体与独立单品
"$PY" "$S/fill_template_generic.py" --profile config/mappings/GENERIC_NON_APPAREL_EXAMPLE.json \
  --data-dir <交付> --tpl-dir <上传模板文件> --out-dir <交付/上架模板> [--rowpos <主图位.json> | --start-pos 1]

# ③ 绑定表（扫描整个待上架目录，与模板交叉校验 0 未命中）
"$PY" "$S/gen_sku_map.py" --waitdir <待上架目录> --tpl <成品.xlsm> --out <绑定表.xlsx> --batch <批次>

# ④ 主图一次探测（数值读 口径.yaml「主图 > 参数」）
"$PY" "$S/probe_main_image.py" --dir <产品表目录> --work <批次工作目录> --mode apparel
# 非服装类：不强制纯白底/不按 skin 排序，按原图位顺序取主图并出人工确认清单
"$PY" "$S/probe_main_image.py" --dir <产品表目录> --work <批次工作目录> --mode general --start-pos 1
# 输出 <work>/_tmp/white_bg_rows.json（填表器 --mainpos 的输入）+ image_metrics.json + 主图选择报告.md
# 旧缓存 white_bg_cache.json / skin_cache.json 自动吸收；强制重探加 --no-cache

# ⑤ 第 4 步看图批量化（Keep-Alive 复用 + 断点缓存 + 联系表 + 面料/细节特写，脚本不自动分类）
"$PY" "$S/batch_image_review.py" --dir <产品表目录> --out <工作目录>/_img_review --positions 1 --workers 24 --category-mode auto
# 需要判面料/内里时补 --positions 3，看 面料特写/<SKU>_p1_closeup.jpg；非服装走 --category-mode general 出 细节特写/
# ⑤-b 第 4.5 步 250 词打包（保留 回填关键词 für/mit/for，仅 250词 剔除停用词并逼近 249B）
"$PY" "$S/vendor/pack_250_cells.py" --xlsx <词池.xlsx> --out <打包.xlsx> --exclude-text <标题亮点.txt> --dedup-root
# 词池字节闸：可入格字节低于站点下限（DE 230 / JP 按 500B 联动）直接 exit 3 并提示缺多少字节/约需再补几词 → 回第 4 步补词（长尾→联想→竞品反查），
# 不许下调 --min-bytes 迁就；0 格 exit 4（空 250 词表不得回填/上传）；用户已拍板接受短格才加 --allow-short

# ⑥ 第 4 步文案参数化脚本库（口径读 口径.yaml + copy_style，零外部 skill 依赖）
# ★ 正式写文案前必先展示当前生效的 Listing 生成逻辑摘要卡，供用户 3 选 1（直接写 / 微调规则 / 按自定义模板或意见重写）
"$PY" "$S/manage_copy_style.py" --show --site <SITE>
# 用户提出修改时默认写入本机长期配置 copy_style.local.json（与 copy_style.default.json 同目录，说「仅这一次」则用 --scope batch --out <批次/copy_style.override.json>）
# 触碰第一层亚马逊硬红线（标题>75/亮点>125/五点>=255/&/官方促销主观词）会 exit 2 拦截；须先说明风险并获用户确认后再加 --ack-risk <id>
"$PY" "$S/solve_title_hl.py" <copy_params.json> <copy_out.json> --parent [--style <批次/copy_style.override.json>]
"$PY" "$S/solve_bullets.py" <bullet_params.json> <bullet_out.json> --target 228 [--style <批次/copy_style.override.json>]
# 意图长尾配额（校验层柔和 WARN）：建议最多 2 条五点正文承载场景/人群意图词、单条 ≤2 个归一词根、不跨条重复（0 条合规给 INFO）；
# 已移除 abend*/feier*/sport*/bewegungsfreiheit 等高误报词，只扫正文不含小标题；solve_bullets.py 保持稳定不作默认硬 FAIL 裁剪。
"$PY" "$S/validate.py" <copy_out.json> <bullet_out.json> --parent --score --banned-extra <错人群词> [--style <批次/copy_style.override.json>]
"$PY" "$S/fill_copy.py" --dir <待上架目录> --copy-json <copy_out.json> --bullets-json <bullet_out.json> \
  --pool-dir <词池目录> --class-col 分类
"$PY" "$S/check_copy_quality.py" --dir <产品表目录> --out <工作目录/文案达标核验报告.md> [--style <批次/copy_style.override.json>]
"$PY" "$S/audit_official.py" --dir <产品表目录> --out <工作目录/_audit_result.json> [--style <批次/copy_style.override.json>]
"$PY" "$S/gen_audit_report.py" --result <工作目录/_audit_result.json> --out-md <合规体检报告.md> --out-html <合规体检报告.html>

# ⑦ 可选增强 full 档（仅用户明确要求时跑）：红框批量公式终检（含阳性对照，4 份 2088 行约 30s，仅 Windows）
"$PY" "$S/red_frame_fast.py" --dir <上架模板目录> --workers 4 --positive-control --out <红框复核日志.txt>
# 禁用多进程逐格：WPS 单实例 COM 下并行更慢（实测 2 进程 150.8s vs 串行 66s）

# ⑧ ★ 交付门禁（默认 standard 5 项纯 Python 全平台通用，exit 0 即可交付；红框 full 档仅用户要求时加）
"$PY" "$S/gate.py" --tpl-dir <交付/上架模板> --src-dir <交付> --batch <批次> --tier standard
# quick≈7.8–9.3s（预览：写后断言+父子结构+占用） / standard≈12.1–17.1s（默认可上传：+预检+绑定表） / full≈45s（可选：+红框含阳性对照）
# 产出 交付门禁_<批次>.md/.json：逐模板 PASS/FAIL 矩阵 + 逐项耗时 + FIX_HINTS 修复建议；源表按 SKU 交集自动识别
```

新批次：童装裤型复制 `config/mappings/PANTS.json` → `<PRODUCT_TYPE>.json`；通用成人服装（男女装/中性/非亮片）复制 `ADULT_APPAREL_EXAMPLE.json` → `<系列>.json` 配 `fill_template_adult.py`；非服装大类（家居/户外/配件等）复制 `GENERIC_NON_APPAREL_EXAMPLE.json` → `<系列>.json` 配 `fill_template_generic.py`。均无需改脚本。

## 五条红线（提速也不能砍）

1. **写后静态断言必跑；默认 `standard` 交付门禁 5 项全 PASS 即可上传，`full` 红框终检改为按需可选**：`fill_template.py` 写出后自动调 `lib/assert_filled.py`（列定位失败抛错、同名 API 取第一个、价格/双邮箱非空、SKU 唯一、父体尺码全空、枚举合法、同父变体键无重复）；**任何填表器（含批次定制）都必须在 `fill_sheet()` 后调用 `assert_filled(out)`，或命令行 `python lib/assert_filled.py <模板.xlsm>`**。按 `口径.yaml`「分流与验收 > 填模板检查模式」：填模板调试期可用 `quick`（填表 + 断言，约 5s），**正式上传前默认必须跑通 `standard` 档（写后断言 + 父子结构 + 本地预检 `BLOCKER=0` + SKU 绑定表 + 占用体检，全平台通用）**。`full` 红框终检（`red_frame_fast.py` + 阳性对照）默认关闭，仅当用户明确要求时在 Windows 上按需补跑。
   - **GPSR 双邮箱逐列核验（欧盟站点 DE/FR/IT/ES 必填；UK 北爱尔兰 NI 配送同适用）**：`口径.yaml` 的 `GPSR_邮箱` 两个地址必须都出现在模板对应列——`dsa_responsible_party_address`（"E-Mail oder elektronische Adresse der zuständigen Person"）与 `gpsr_manufacturer_email_address`（"E-Mail-Adresse oder elektronische Adresse des Herstellers"）。后者 API 带 `[marketplace_id=...]` 且后缀为 `.gpsr_manufacturer_email_address`，按 `C("...#1.value")` 定位会静默返回 `None` 导致整列空；**必须按第 4 行 label 定位，填完按列统计取值确认两个邮箱各覆盖全部数据行**（模板自带示例行除外）。
2. **实物核对 / 存疑就问**：分类以高清实物图为主（`代理链接 1..9` 下载 1600×1600，缩略图只兜底）；品名与材质冲突按实物写并注明；实在无法确定主动问用户并附图，不自行拍板。flash 不因"省事"改成默认放行。
3. **今天新定三口径**：① 取词分叉点先问 A/B；② 合规体检报告强制出（BLOCKER=0 才交付）；③ 同表不拆分（一张表=一个上架单元，整表统一手动或模板）。
4. **颜色一切看原产品表，严禁剥离任何前缀**：产品表站点颜色列可能带 `01# `、`02# ` 等任意序号/标记前缀，用来在合并大链接后区分同父同名颜色（见 `amazon-variation-color-numbering`）。填模板时 `color#1.value`（Farbe）**必须逐行原样透传原产品表字符串，不做任何正则清洗、去前缀或归一化**，否则同父下同色撞键、变体散掉。`color#1.standardized_values#1`（Farbzuordnung）才用 `lib/common.py` 的 `color_family_of()` 查法定色系（先精确匹配原值，再按 `#` 后半段兜底，不假设数字前缀）。禁止在填表器里对颜色列做 `^\d+#\s*` 之类剥离后写 Farbe。
5. **主图按品类分两档，逐行判定、不自行拍板**：父体行与子体行、子体之间的 `代理链接 1..9` 互不相同，**禁止只探父体图位再套给全部子体**；必须逐行按该行自身图片集合选主图写 `main_product_image_locator`、其余顺延到附图位。探测统一用 `scripts/probe_main_image.py`（参数见 `口径.yaml`「主图 > 参数」，`workers=20 / timeout=15s / retries=2 / sibling_verify=sample`），一次下载同时算 `edge/bg/near/skin`，输出兼容 `white_bg_rows.json`：
   - **`--mode apparel`（服装类，默认）**：纯白底判据 = 主判 `bg>=0.30 且 edge>=0.55`（bg=与边缘连通的纯白区占比，中间白色产品不连通不计入；edge=外圈 3% 中性纯白占比，放宽至 0.55 以容忍模特出画/裤脚贴边），`near`（整图近白占比）**只作交叉印证**：`near>=0.20` 才进自动档，低于则不进自动选图、落人工确认清单；**不要用「整图近白>=0.30」硬判**（会把米色墙/浅色背景图误判为白底）；白底候选中优先带模特（`skin>=0.005`，按 skin 从高到低、同分按 `edge*0.65+bg*0.35`），仅无带模特白底时回退平铺；A 轮次命中即停、B 仅补扫平铺行。某行无白底候选时列冲突清单给用户，不自行拍板。
   - **`--mode general`（非服装类）**：**不套服装白底/模特口径**，允许场景背景；按产品表原图位顺序取主图（默认图位 1，`--start-pos` 可改），只下载起始图位并输出「需人工确认」清单；叠加文字/尺寸标注/角标、面料微距、特写、尺码表拼图等「共同禁止」项由人工逐图确认，脚本不自行用像素启发式判定、不自行拍板。
   - **缓存缺 `skin` 必须补算**：`skin` 与 `edge/bg/near` 同级属判据必需字段，老缓存没有该字段时视为未探测并补算，**禁止按 0 静默降级**——否则模特白底图会被判成平铺、再被平铺分支按 score 选成无人图。脚本内置两道补算：B2 对本轮扫描行的白底候选批量补算 + 分类前「末轮补算」兜底（该行白底候选全无 skin 达标且仍有缺失时补算后再分类；同组 1-Shot 直通行图位是继承的、URL 是独立副本，只靠 B2 会漏）。改缓存结构或扫描流程时不得绕开。
   - **报告必须带图**：`主图选择报告.md` 的每一张候选都要附**图片直达链接**，所选图位表、无纯白底候选表、平铺待复核表、人工确认表一律带链接列，能直接点开核验；禁止只给图位号与指标。
   - **主图模式二选一（`probe` / `original`）**：进第 5.5 步填模板前由 AI 主动请用户二选一——① `probe`（先跑 `probe_main_image.py` 选白底模特图，大表较耗时）或 ② `original`（省略 `--mainpos`/`--rowpos`，0 秒按原表 `代理链接 1..9` 直填，可指定 `--start-pos N`、默认 1，某行第 N 位为空时告警并回退首个非空图位；不支持留空半成品，交付时提醒抽查主图防 `100581`/`18027`）。

## 4.6 前：参考类目节点清单（强制，不等用户提）

进 5.5 填模板之前，先按本批产品实物品类整理一份**参考类目节点清单**给用户，方便去后台下载空白批量上传模板（用户 2026-12-23 要求，以后每批都要）：

- **格式与后台面包屑一致**：`Fashion › Damen › Bekleidung › Tops, T-Shirts & Blusen › Blusen & Tuniken › Blusen`，逐条一行；附 Browse Node ID 便于核对没选错。
- **每条标清**：对应的分类/款数/示例父 SKU、必要的备选细分节点，以及**哪些节点共用同一份产品类型模板**（如一份 SHIRT 模板合法值同时含 Blusen / T-Shirts / Tanktops & Träger-Tops 时，多款上衣可共用同一模板）。目的是让用户少下模板、一次下对。
- **依据必须核实，不凭记忆编**：官方分类树指南（BTG）/ 商品分类工具，或官方 flat file 模板 `Gültige Werte` 中带节点 ID 的推荐分类路径；前台显示名与模板合法值不同时以模板为准（如 `Tops` vs `Tanktops & Träger-Tops`）。拿不准的标为备选或问用户。
- **产物**：`<批次>/工作/<批次>_类目节点清单.md`，随交付一起给；拿到用户下载的 `.xlsm` 后先核对其中 `Gültige Werte` 是否含清单节点 ID 再填表。

## 5.5 填模板检查模式（默认 standard 可上传；红框 full 档按需可选）

填模板很快（约 3s）。默认交付门禁已调整为 **`standard` 档**（5 项纯 Python 检查，Windows / macOS / Linux 全平台通用，约 12–17s）；**红框终检（`full` 档）改为可选按需项，仅当用户明确要求时才运行**。三档定义以 `口径.yaml`「分流与验收 > 填模板检查模式」为准：

| 档位 | 步骤 | 实测耗时 | 产物与用途 |
|---|---|---:|---|
| `quick` | 填表 + 写后静态断言 | 约 5s | 仅 xlsm，调试预览，**不得直接上传** |
| `standard`（默认） | quick + 本地预检（`vals` 缓存）+ 绑定表 + 占用体检 | 约 14s | 加预检报告 + `ImportSkuMap`，**可上传**（`BLOCKER=0`；提示用户打开抽查红框） |
| `full`（按需可选） | standard + 红框批量公式终检（`red_frame_fast.py`）+ 阳性对照 | 约 40s | 仅 Windows 且用户明确要求时运行（适合大表或首次新品类/新站点兜底） |

- **写后断言在所有档位都保留**（约 2.5s），不得关闭；批次定制填表器同样必须调用。
- **补检/交付统一入口 `scripts/gate.py`**：`python scripts/gate.py --tpl-dir <上架模板目录> --src-dir <交付> --batch <批次> --tier standard`，一条命令依次跑 写后断言 → 父子结构（按 SKU 自动找源表）→ 本地预检 → 绑定表（多模板并集一次校验）→ 占用体检，输出逐模板 PASS/FAIL 矩阵 `交付门禁_<批次>.md/.json`（含逐项耗时），**exit 0 即可交付**；`--out-dir` 可把报告/预检/绑定表写到别处，模板本体只读不改。仅当用户明确要求自动红框终检时才加 `--tier full`。单项仍可单独跑：预检 `vendor/precheck_flatfile.py --tpl <模板.xlsm> --report <模板>_预检报告.xlsx --fail-on-blocker`；红框 `red_frame_fast.py --dir <上架模板目录> --workers 4 --positive-control --out <红框复核日志.txt>`；绑定表 `gen_sku_map.py --waitdir <扫描目录> --tpl <成品.xlsm> [--tpl 第二份] --out <绑定表.xlsx> --batch <批次>`（默认扫交付目录；待上架目录常有加文案前旧版，要扫须显式给）。
- **交付提示**：走完 `standard` 交付后提醒用户「默认已跳过红框终检，上传前打开表格抽查一眼有无红框；若行数较多或首次跑新品类/新站点，可回复『补跑红框终检』」。
- **父子结构硬断言（零容忍，填完即跑/交付前必跑，用户 2026-12-24 定）**：`python scripts/assert_parents_match.py --tpl <模板.xlsm> --src <产品表_03_列.xlsx> [--src 第二张 ...]`，exit 0 才算过——模板父体集合、每个父体下的子体集合必须与产品表大链接（父SKU 为空=父体，子体挂 自定义父SKU）完全一致，差异逐条列「缺父体/多父体/少子体/多子体/挂错父」。**产品表已合并大链接的，不得按子款前缀拆父体、不得漏挂**；逗号列举的汇总空壳行（尺寸/颜色含逗号）按填表器同一判据豁免并显式报数。阳性对照：副本任一 Kind 行改 `Eltern`+清 `parent_sku` 必须报「模板多父体+父体少子体」exit 1。口径见 `口径.yaml`「模板填写 > 父子结构硬断言」。

## 预检盲区（历史盲区已自动拦截，平台复审仍需关注）

`lib/assert_filled.py` 与双端同步 `precheck_flatfile.py` 已内置以下自动检查：级联属性冲突 `R02b`（月龄 `Monate` 配 `Kind`/`Erwachsener` 报 BLOCKER；`Jahr/Jahre` 配 `Baby` 报 WARN）、全服装尺码前缀 `99022` 半填、`90193`（`size == size_to`）、划线价倒挂 `list_price < our_price`、GPSR 双邮箱格式与覆盖率、主图 URL 合法性、父子 `variation_theme` 一致性（单维变化报 `VAR_THEME_OVERDECLARED` WARN）。本地预检仍管不到的仅剩平台侧复审项：`100521` 合规复审、`100632/100529` EPR 注册号、`100581/18027` 主图含文字。详见 `口径.yaml` 的"级联下拉冲突"节。

## 交接契约

- 只加列不改原格；列位按表头名，不按列号。
- 文案列先落（德语标题/亮点/五点整串/五点1–5），关键词/250词最后补；五点5 独立列。
- 模板只改 Vorlage（zip 级换 sheet5.xml）；父体骨架行成组属性（bottoms_size/apparel_size）整段留空防 99022。
- 绑定表在 `standard`/`full` 档模板落地即出，一批一份、扫全目录、与模板交叉校验 0 未命中（`quick` 档延后到补检时生成）。
- 父子结构以产品表大链接为准（`assert_parents_match.py` exit 0）：父体集合/每父体子体集合与产品表 `父SKU`/`自定义父SKU` 一一对应，不为消 VAR_DUP 擅自拆大链接、不漏挂子体。
- 交付目录唯一出口；被 `~$` 锁立刻报，不静默重试；交付落盘后、回话前必跑占用体检 `python scripts/check_locks.py --dir <交付目录>`（见下节）。

## 交付收尾：占用体检（强制，2026-12-24 用户定）

用户要求「以后不要出现这种问题」——交付文件不许再被 WPS 窗口挂着占住（留 `~$` 锁文件、别人再打开/写入被拒）。细则以 `口径.yaml`「交付占用体检」为准：

- **落盘后、回话前必跑**：`python scripts/check_locks.py --dir <交付目录>`（可多次 `--dir`，可加 `--json` 存报告）。退出码 **0** 且输出「占用 0；锁文件 0」才算干净；`LOCKED`=文件被 WPS/Excel 独占，`LOCKFILE`=目录里有 `~$` 残留。
- **检出占用只报告，不擅自处理**：脚本会从窗口标题匹配持有者的 PID/标题。把文件名 + 窗口标题告诉用户，请其关掉对应窗口/文档后重跑；**只有用户明确说「你关」**，才用 COM `wb.Close(SaveChanges=false)` 只关那一个工作簿并复核——绝不 `Quit` 用户常驻 WPS 实例，绝不杀 `wps/et` 进程。
- **先拿证据再认领归属**：flash 脚本不含 COM 调用；交付模板出现在 WPS 里是会话里被打开过（用户查看或 WPS 恢复）。判断前先 `GetActiveObject('ket.Application')` 枚举 `Workbooks`、再看 wps 进程 `StartTime` 与 `MainWindowTitle`，报告里写清依据，别把用户/系统打开的窗口说成「脚本没关」。
- **自开文档的硬约束**：以后任何脚本若用 COM 打开工作簿，必须 `try/finally` 只关自己打开的那一个（`Close(SaveChanges=false)`，仅 Close 不 Quit），关完再跑一次体检。

## 自校验（不依赖稳定版）

flash 每次跑完做**自校验**，全程不读取稳定版任何文件：
- `zip_diff_parts`（flash 自有 `lib/common.py`）：成品与官方空模板比对，只应有 `xl/worksheets/sheet5.xml` 不同；
- 内容自检：父体骨架行成组属性留空、SKU 唯一、变体键无重复、文案/价格/库存/图片逐行对齐源表、主图非空、本地预检 BLOCKER=0（按需补跑 `full` 时红框 `red_frame_fast.py` REDCOUNT=0 且阳性对照 PASS）；
- 第 4 步自检：`batch_image_review.py` 的看图判读清单与最终「分类」列一致，面料/内里存疑款均已看 1600 原图裁切特写；
- 绑定表自检：模板 SKU 与绑定表平台 SKU 交叉校验 0 未命中；
- 交付门禁自检：`python scripts/gate.py --tpl-dir <模板目录> --src-dir <交付> --batch <批次> --tier standard` 退出码 0（**交付门禁 5 项全 PASS**：写后断言/父子结构/预检 BLOCKER 0/绑定表 0 未命中/占用 0；红框 `--tier full` 仅按需可选）；
- 占用自检：交付目录 `python scripts/check_locks.py --dir <交付目录>` 退出码 0（占用 0、锁文件 0）；检出占用按「交付收尾：占用体检」节报告，不擅自关文档/杀进程；
- 父子结构自检：每份模板 `python scripts/assert_parents_match.py --tpl <模板> --src <其覆盖的产品表...>` 退出码 0（模板父体集合/子体集合与产品表大链接 0 差异；逗号列举汇总空壳行已豁免并报数）。

> 本包所有校验均以自校验为准，完全独立于任何外部或旧版脚本。

## 跨平台（便携包）

- 整链可整体打包跨平台用：`amazon-listing-kit/`（+ 同名 `.zip`），内含主流程与 15 个配套 skill（共 16 个）、`AGENTS.md`（通用 agent 入口：Antigravity / Cursor / Claude Code / Codex / WorkBuddy / 豆包 等读它）、`install.py` 安装器、`setup_config.py` 配置向导、`使用指南_小白版.md` 与 `examples/` 新手演练包。
- 平台差异：**Windows 全功能**（含可选红框终检 WPS/Excel COM、占用体检独占打开、`prepare_delivery_dirs.ps1`）；**macOS/Linux 默认 `standard` 档（交付门禁 5 项）完全可用并可直接交付上传**——仅当显式要求 `--tier full` 自动红框终检时，红框项标 `SKIP`（需 Windows 环境运行）；`check_locks.py` 退化为读写打开测试（探测不到 Office 共享锁），`.ps1` 不可用。
- 依赖：Python 3.10+，`pip install -r requirements.txt`（openpyxl / Pillow / numpy / scipy / opencv-python-headless）；`口径.yaml` 是 JSON 兼容写法，**不需要 PyYAML**；全包体检跑 `python install.py --doctor`。
- 命令里的 `$PY`/`$S` 只是占位：换机器后改成你本机的 `python` 与 `<安装目录>/scripts` 即可（脚本内部一律按 `__file__` 相对定位，无绝对路径）。

## 缓存失效

模板换版（改名/大小/mtime 变）→ 指纹变，自动重探查。`--force` 强制重探。品类属性变了改 `mappings/*.json`，不动脚本。
