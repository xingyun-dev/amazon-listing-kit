# 更新记录（CHANGELOG）

后续如有功能升级或修复，将从下一版本开始按版本号递增记录。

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
