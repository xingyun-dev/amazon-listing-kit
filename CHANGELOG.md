# 更新记录（CHANGELOG）

后续如有功能升级或修复，将从下一版本开始按版本号递增记录。

## v1.0.0（2026-12-27）

首个统一整理的亚马逊多站点 AI 自动化上架流程包正式版（纯本地运行，零 API Key / `.env` / 开发者授权，面向零代码卖家与主流 AI Agent）：

- **多站点统一配置架构**：
  - 支持 `DE / US / UK / FR / IT / ES / JP / CA / AU` 共 9 大站点（统一由 `config/sites/<SITE>.json` 与 `lib/site_profile.py` 驱动；`DE` 德国站经多批真实上架实战验证，其余 8 站支持通用架构并须首次探查官方空白 `.xlsm` 合法值）。
  - 全链路兼容多币种（含 `JP` 零小数币种与欧式/美式千分位）、`FBA` 空库存防误报、多语种 `color` / `size` 列与 `GPSR` 欧盟双邮箱校验。
- **万能 ERP 适配与入料自动整理**：
  - `adapt_erp.py` 自动识别店小秘 / 马帮 / 领星 / 赛狐 / 手填 Excel，支持纯数字价格补币种、无独立父体行按 `SPU` 自动合成父行、重名列保护与 `--sku-mode keep` 保留原始语义 SKU。
  - 收到纯数字/时间戳命名的原始 `product_*.xls/.xlsx` 文件夹时，默认先执行第 −1 步按产品内容改成 2–8 字中文短名、生成 `文件名修改对照表.xlsx` 并归位进批次目录 `待上架\`；下游 `交付\` 成品保留 `*_03_列.xlsx` 后缀兼容填模板与门禁。
- **可自定义 Listing 生成逻辑（两层合规边界 + 三层配置叠加）**：
  - 新增 `config/copy_style.default.json`、`scripts/lib/copy_style.py` 与 `scripts/manage_copy_style.py`（`--show` / `--patch` / `--add-instruction` / `--clear-instructions` / `--reset`）。
  - 支持 `出厂默认 → 本机长期默认 copy_style.local.json（.gitignore 忽略，升级/默认卸载自动保留）→ 单批 --style <override.json>` 三层叠加与「结构化参数 + 自然语言指令」双轨配置；Step 4 写文案前先展示一屏中文摘要卡供三选一。
  - 第二层风格偏好（字数内限、人群前置、品牌进标题、大码体系词、亮点格式、五点小标题 `colon`/`bracket`/`none`、分句 `semicolon`/`sentence`、第 5 条 `lieferumfang`/`custom`/`free`、禁重复成分/洗护/原产国、增删禁词）100% 开放自定义；第一层亚马逊官方硬红线默认 `exit 2` 拦截，仅经 `--ack-risk` 确认风险后在校验与体检层降级为 `WARN`。
  - `solve_title_hl.py`（镜像 `solve_copy.py`）、`solve_bullets.py`（镜像）、`validate.py`（镜像）、`lib/copy_rules.py`、`audit_official.py`、`check_copy_quality.py` 全部统一接入。
- **250 词默认合规防呆**：
  - `compliance_rules.py` 覆盖德语免费/免邮促销词变格（`kostenlose/r/s/n`、`kostenfrei*`、`versandkostenfrei*`）及多语种合规词规则。
  - `pack_250_cells.py`（含 `vendor/` 镜像副本）默认执行合规过滤，拦截词单独记录到『合规剔除』sheet 并在终端打印摘要，避免违规词混入 `250词`、`回填关键词` 与 `_gjc.txt`；另保留 `--no-compliance` 调试开关。
- **主图模式二选一与三套模板填表器**：
  - `fill_template.py`、`fill_template_adult.py`、`fill_template_generic.py` 统一支持 `probe`（自动下载探测白底模特图）与 `original`（省略 `--mainpos` / `--rowpos`，0 秒按原表 `代理链接 1..9` 顺序直填，新增 `--start-pos 1..9`，空位自动回退首个非空图位），显式传不存在路径立即报错；终端与 `--stats-out` 输出 `image_mode`、`start_pos`、`image_fallback_rows`。
- **交付门禁与跨平台工程化**：
  - 默认 `standard` 档 **5 项纯 Python 交付门禁**（写后断言、父子结构、本地预检、SKU 绑定表、占用体检），Windows / macOS / Linux 全平台通用；`red_frame_fast.py` 红框终检按需可选（仅 Windows）。
  - 全链路补齐 Windows 原生编码（无 `PYTHONUTF8=1`）UTF-8 安全输出与 `utf-8-sig` JSON 读取；`install.py --doctor` 执行 **7 项全包体检**（含 6 对镜像脚本 SHA-256 与 5 处站点回退正则同步、脱敏残留扫描），升级与默认卸载同时保留 `config/口径.yaml` 与 `copy_style.local.json`。
  - 随包提供 **6 套 100% 脱敏离线演示表**、标准产品表模板、`docs/assets/workflow.svg` 深浅自适应流程图、中文小白使用指南与名词速查手册、`SECURITY.md`、中英文入口文档，以及 **27 项独立 `unittest` 回归测试**与 `doctor.yml` / `release.yml` / `cloud-e2e.yml` 三套自动化工作流。
