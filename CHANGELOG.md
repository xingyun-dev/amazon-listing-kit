# 更新记录（CHANGELOG）

后续如有功能升级或修复，将从下一版本开始按版本号递增记录。

## v1.1.5（2026-12-27）

- **可自定义 Listing 生成逻辑（两层合规边界 + 三层配置叠加）**：
  - 新增 `skills/amazon-de-pipeline-flash/config/copy_style.default.json`、`scripts/lib/copy_style.py` 与 `scripts/manage_copy_style.py`（支持 `--show`、`--patch`、`--add-instruction`、`--clear-instructions`、`--reset`）。
  - 采用 `出厂默认 → 本机长期默认 copy_style.local.json（升级自动保留、.gitignore 忽略）→ 单批 --style <override.json>` 三层叠加，以及「结构化开关 + 自然语言指令」双轨配置；用户每次修改默认写入本机长期配置，仅口头说「仅这一次」才写单批临时覆盖。
  - 实行两层合规边界：第二层风格偏好（字数内限、人群前置、品牌进标题、大码体系词、亮点格式、五点小标题 `colon`/`bracket`/`none`、分句 `semicolon`/`sentence`、第 5 条 `lieferumfang`/`custom`/`free`、禁重复成分/洗护/原产国、增删禁词）100% 放开自定义；第一层亚马逊官方硬红线默认锁定并在保存时以 `exit 2` 拒绝，仅在用户显式确认风险并传入 `--ack-risk` 后于校验/体检层降级为 `WARN` 放行。
  - `solve_title_hl.py`（镜像 `solve_copy.py`）、`solve_bullets.py`（镜像）、`validate.py`（镜像）、`lib/copy_rules.py`、`audit_official.py`、`check_copy_quality.py` 统一接入 `copy_style`，保证 6 对镜像 SHA-256 零漂移。
  - `install.py` 在 `--force` 升级覆盖与默认卸载备份时同步保留 `config/copy_style.local.json`（仅 `--reset-config` / `--purge` 清除）。
  - `tests/test_v11_regression.py` 新增 `test_12_customizable_copy_style_profile_and_redline_guard` 端到端回归测试。

## v1.1.4（2026-12-27）

- **主图模式二选一（`probe` 白底探测 / `original` 0 秒直填）**：
  - `fill_template.py`、`fill_template_adult.py`、`fill_template_generic.py` 三套填表器统一将 `--mainpos` / `--rowpos` 设为可选，并新增 `--start-pos 1..9`（默认 `1`）；显式传入不存在的 JSON 路径立即报错退出。
  - 未传主图 JSON 时自动进入 `original`（零下载按原表 `代理链接 1..9` 顺序直填）模式；若某行第 `N` 位为空则告警并回退首个非空图位；终端与 `--stats-out` JSON 输出 `image_mode`、`start_pos`、`image_fallback_rows`，并在交付时提醒抽查主图防 `100581`/`18027`（不支持留空半成品，不改动 `gate.py`）。
  - 在 `AGENTS.md`、`skills/amazon-de-pipeline-flash/SKILL.md`、`config/口径.yaml` 明确进第 5.5 步填模板前由 AI 主动请用户二选一。
  - `tests/test_v11_regression.py` 新增 `test_11_fill_templates_original_image_mode_and_start_pos` 回归测试覆盖三套填表器。

## v1.1.3（2026-12-27）

- **固化入料改名与待上架归位默认规范**：
  - 在 `AGENTS.md`、`skills/amazon-de-pipeline-flash/SKILL.md`、`config/口径.yaml` 明确约定：收到原始纯数字/时间戳命名的 `product_*.xls/.xlsx` 目录时，默认先执行第 −1 步按产品内容改 2–8 字中文短名（`product_<中文短名>.xls`）、生成 `文件名修改对照表.xlsx` 并归位进批次目录 `待上架\` 后再跑阶段 1（0–3 步），避免 `待上架\` 留空或用纯数字文件名一路跑下游（除非用户明确要求跳过）。
  - 同时明确 `交付\` 成品保留 `*_03_列.xlsx` 后缀（通过目录区分阶段，兼容下游填模板与 `gate.py` 默认扫描规则）。

## v1.1.2（2026-12-27）

- **250 词合规防呆加固**：
  - `compliance_rules.py` 补齐德语免费/免邮促销词变格与复合词（`kostenlose` / `kostenloser` / `kostenloses` / `kostenlosen`、`kostenfrei` / `kostenfreie` / `kostenfreier` / `kostenfreies` / `kostenfreien`、`versandkostenfrei` / `versandkostenfreie` / `versandkostenfreier`），修复 `damen tshirt kostenloser versand` 等漏网问题。
  - `pack_250_cells.py`（含 `vendor/pack_250_cells.py` 镜像副本）默认自动加载并执行 `compliance_rules.check(kw, language=_LANG)`：违规词不进入 `250词`、`回填关键词` 与 `_gjc.txt`，而是写入新增的 `合规剔除` sheet 并在终端打印拦截摘要；新增 `--no-compliance` 开关用于特殊调试或已上游清洗场景。
  - `tests/test_v11_regression.py` 新增 `test_10_compliance_promo_inflections_and_pack_default_filter` 回归测试。

## v1.1.1（2026-12-27）

- **Windows 原生编码（无 `PYTHONUTF8=1`）全量修复**：
  - `gate.py`（并改 `↔` 为 `<->`）、`install.py`（`subprocess.run` 补 `encoding="utf-8"`）、`setup_config.py`（`U+2212 −` 改 ASCII `-`）、`fill_new_variants.py`、`make_plan.py`、`aplus_studio.py`、`analyze_keywords.py`、`build_html.py`、`white_bg.py` 及全部 6 对镜像脚本统一补齐安全 UTF-8 `stdout/stderr reconfigure`。
  - A+ 与配套脚本 JSON 读取统一改为 `utf-8-sig`，兼容 Windows PowerShell 5.1 输出的 UTF-8 BOM。
- **多服饰列、A+ 渲染与管道 P0/P1 修复**：
  - `lib/assert_filled.py` 与 `vendor/precheck_flatfile.py`（含镜像）改为扫描全部 `#1.size` / `#1.size_to` 列（按同前缀配对检 `90193`），修复 `SHIRT_MEN` 等上装填在 `shirt_size#1.size` 被空的 `bottoms_size#1.size` 误杀的 bug。
  - `amazon-aplus-studio/scripts/fit_modules.py` 修复无 ICC 普通 RGB JPG/PNG 退出 `with` 后触发 `AttributeError: 'NoneType' object has no attribute 'seek'`；`aplus_studio.py` 传入 `lang`（避免 JP 文案误杀）、基于配置文件目录解析相对 `plates`/`out`、宽表列宽等比缩放防负宽；6 个 A+ 渲染脚本补齐 Linux/macOS 常见 CJK 字体候选；`paper_studio.py` 改 `with Image.open()`。
  - `setup_config.py` 非交互切站未传 `--manufacturer` 时保留已有 `Hersteller`；`run_stage1.py --site JP` 未传 `--tail` 时默认使用 `0`（零小数币种）并在缺 `父SKU` 时提示先运行 `adapt_erp.py`；`fill_template_generic.py` 子行标题为空时回退父行标题。
  - `build_erp_columns.py` 用 `math.isfinite()` 拦截运费表 `NaN/Inf`；`patch_and_mark.py` 改为先写临时文件校验通过后再 `os.replace` 覆盖；`build_change_log.py` / `rename_products.py` 清洗非法字符。
- **多站点文案/反查词/修复工具增强**：
  - `merge_reverse.py` 修复德语千分位 `"1.299"` 解析与 `流量占比=1.0` 误放大 100 倍，默认 `--limit 249` 与 `check_250_bytes.py` 对齐。
  - `compliance_rules.py` 按 `language` 限定 DE 专属误杀规则并扩展多语种材质 `%` 豁免；`fill_keywords.py` 支持 `--site/--lang`（JP 不丢汉字 250 词行）；`supplement_words_fast.py` 非 DE 站同样执行合规检查并防空 `--plan {}` 崩溃；`check_250_bytes.py` 新增 `--site/--limit`（JP 默认 `500B`）。
  - `analyze_keywords.py` 兼容 JSON list 输入与 JP/FR/ES 分词；`fix_flatfile_errors.py` / `fix_parent_length_desc.py` / `fill_new_variants.py` / `inspect_tables.py` / `verify_merge.py` 增强多站点兼容、自闭合/省略空父格修复与德语逗号小数解析。
- **安装隔离与云端洁净实测基建**：
  - `install.py` 将 `solve_title_hl.py`、`validate.py`、`pack_250_cells.py` 纳入 `FALLBACK_SPEC_TARGETS`（**5/5 零漂移**）；`--uninstall` 按目标隔离备份至 `~/.amazon-listing-kit/backups/<target|dest-hash>.口径.yaml.bak`；独立运行缺少 `site_profile.py` 时向 `stderr` 输出 WARN。
  - 新增无 `.git/` 依赖的 `tests/test_cloud_e2e.py`（全量测试扩至 **24 项**）及 `.github/workflows/cloud-e2e.yml`（直接从 GitHub Releases 下载真实 `amazon-listing-kit.zip` 在 Ubuntu / Windows / macOS 原生编码环境下实测）。

## v1.1.0（2026-12-27）

- **多站点管道、FBA 与定价修复**：
  - `gen_sku_map.py`（含镜像）新增 `--site`、`resolve_sheet_name` 多语种表名回退与动态定位 `contribution_sku` 行，`gate.py` 自动透传站点参数。
  - `precheck_flatfile.py`（含镜像）修复 FBA（`AMAZON_*`）空库存误报 `MUST_EMPTY` 与千分位金额解析，写出报告前自动建目录；`assert_filled.py` 同步修复 `_to_float` 千分位、检出空 SKU 业务行并支持多语种 `R02b` 级联校验。
  - 8 个非 US 站点 `config/sites/*.json` 与 `build_erp_columns.py` / `audit_table.py` 负向先行断言补充 `US\$`，防 `19.99 US$` 串站误匹配；非 DE 站移除 `DE建议价` 候选；`build_erp_columns.py` 增加参数有限性与 `>0` 校验及临时文件原子写入。
  - `fill_template.py` / `fill_template_adult.py` 修复非 DE 站点列映射、按模板实际 label 动态查枚举、英文启发式词表与空 `面料大类` 误设默认 `"woven"`。
  - `adapt_erp.py` 防重名未映射列覆盖、保留自定义 `--map` 目标列、补单位词边界（修 `Frozen/Bulb Weight`）与欧式千分位；`site_profile.py` 改用 `utf-8-sig` 兼容 UTF-8 BOM；`run_stage1.py` 拦截重复 `stem` 并输出配置读取警告；`check_locks.py` 写报告前自动建目录。
- **安装器与配置向导护栏**：
  - `install.py --uninstall` 默认备份保留 `config/口径.yaml` 至 `~/.amazon-listing-kit/口径.yaml.bak`，仅加 `--purge` 彻底清除；展开 `--dest ~` 并拦截自嵌套复制；忽略 `.git/.venv/venv/dist/_tmp*` 且保留 `cache/README.txt`；补齐 `README.en.md` 校验与 `GB->UK` 归一化。
  - `setup_config.py` 用 `math.isfinite()` 拦截 `NaN/Inf`，拒绝 `--site ""`，并强化 `US↔DE`/`DE→US,JP`/`JP→非零小数站` 跨站切换提示与默认值清理。
- **多语种文案、合规与节点匹配修复**：
  - `copy_rules.py` / `solve_title_hl.py` / `solve_bullets.py` / `validate.py`（含全部镜像）统一多语种材质词与 `100%` 材质豁免（含 `recycled` 等前缀），`GRS/FSC/REACH` 同步、`antibac/eco` 降级为 WARN；按语种隔离 DE/EU 校验；补齐日文 2-gram 分词覆盖与全角冒号 `：`、拉丁重音词边界与品牌拦截（`C&A`/`Levi's`/`s.Oliver`）；`UNINCLUDED` 改为否定排除句式并补 `Elastan`。
  - `prep_copy_stage.py` 将 `--min-pool-bytes` 改为可选透传（保留 JP `420B` 门限），并为 `BANNED_SUBSTR` 加词边界（不再误杀 `wholesale bag` 等词）；`suggest_nodes.py` 补法语复数、日文全角括号、`niños->kinder` 与多语种枚举检查；`audit_official.py` / `gen_audit_report.py` 修正停用词范围、日文重叠检测与报告文案（`标题≤75字符时`）。
- **测试、CI/CD 与文档升级**：
  - 新增 `tests/test_v11_regression.py`（纯标准库 `unittest`，零 `scipy` 依赖），回归测试由 7 项扩展至 **16 项全绿**。
  - `.github/workflows/release.yml` 升级 `softprops/action-gh-release@v3`（Node 24），支持 `workflow_dispatch.inputs.tag` 与 `git ls-remote` / `BUILD_INFO.json` 一致性校验，打包排除 `.github`。
  - `.github/workflows/doctor.yml` 改用 `${RUNNER_TEMP}`、扩展为 5 腿矩阵（`ubuntu-latest` 3.10/3.11/3.12 + `windows-latest` 3.11 + `macos-latest` 3.11）并新增 `examples/02_` 与 `examples/03_` 两条烟测。
  - 新增深浅自适应矢量流程图 `docs/assets/workflow.svg` 与 `SECURITY.md`，`README.md` / `README.en.md` 补充 `Release` 徽章与星云文档 7 篇深度专栏链接。

## v1.0.0（2026-12-27）

- **版本号规范化**：采用语义化版本，`口径.yaml` 的 `_版本`、`BUILD_INFO.json` 的 `short_version` 与 Git 标签 `v1.0.0` 保持一致；口径数值与硬规则相对「首个公开版」无变化。
- **自动发布**：新增 `.github/workflows/release.yml`，推送 `v*` 标签（或手动触发）后依次跑 `install.py --doctor` 与回归测试，全绿后打包 `amazon-listing-kit.zip`、生成 `SHA256SUMS.txt` 并发布 GitHub Release。
- **独立回归测试**：doctor CI 内联的近 200 行回归脚本抽离为 `tests/test_regression.py`（纯标准库 `unittest`，Windows / Linux 通用，保留全部 7 个断言），CI 改为 `python -m unittest discover -s tests -v`。
- **英文入口**：新增 `README.en.md`（含 9 站点成熟度说明、3 步上手与目录结构），`README.md` 顶部增加中英切换链接。
- **命名说明**：在 `AGENTS.md` 与 `CONTRIBUTING.md` 中说明 `skills/amazon-de-*` 为向后兼容的历史目录名，实际已支持 9 大站点，计划 v2 统一重命名。

## 首个公开版（2026-12-26）

- **全平台零命令小白上手**：下载解压后交给任意 AI 工具（Antigravity / WorkBuddy / Cursor / Claude Code / Codex / 豆包工作），通过自然语言对话完成环境检测、店铺配置、表格体检、文案撰写、关键词打包与模板填写。
- **亚马逊多站点通用架构**：内置 `DE / US / UK / FR / IT / ES / JP / CA / AU` 共 9 大站点配置（`config/sites/*.json`）与纯标准库加载层（`lib/site_profile.py`）。
  - **DE（德国站）**：已有多批真实商品全链实战验证。
  - **US / UK / FR / IT / ES / JP / CA / AU**：通用多站点架构支持，按站点自动切换币种、建议价正则、标题/亮点/五点规则、搜索词字节上限（`JP=500B`，其余 `249B`）、模板工作表名、父子字面值与单位；EU 四国（DE/FR/IT/ES）强校验 GPSR 双邮箱，非 EU 站点可选。
- **万能第三方 ERP 自动适配**：新增 `scripts/adapt_erp.py`，自动识别店小秘/马帮/领星/赛狐/妙手/手填 Excel 常见中英文表头别名、将纯数字价格补上站点币种、自动换算 `kg/mm/inch` 单位、拆分单列多图、自动为「仅子体 + SPU」合成标准父体行；`build_erp_columns.py` 与 `run_stage1.py` 新增 `--sku-mode keep` 保留语义原 SKU 不撞车；新增 `examples/05_通用第三方ERP_纯数字价格无父行演示.xlsx`。
- **交付门禁与红框策略**：默认门禁设为 **`standard` 档**（5 项纯 Python 检查，Windows / macOS / Linux 全平台通用，PASS 即可交付上传）；红框终检（`full` 档）调整为可选按需项，仅在用户明确要求时运行，既降低跨平台门槛又保留大表/新品类兜底能力。
- **配套工具与示例**：包含 16 个模块化 skill、中文交互式店铺配置向导 `setup_config.py`、全包 7 项健康体检 `install.py --doctor`（含脱敏残留与旧包名检查）、DE/US/第三方 ERP/非服装家居收纳脱敏离线演练包 `examples/`（`01`–`06`）、初始产品表标准模板 `templates/初始产品表_标准模板.xlsx` 与双端自动体检 CI。
