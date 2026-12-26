# 更新记录（CHANGELOG）

后续如有功能升级或修复，将从下一版本开始按版本号递增记录。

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
