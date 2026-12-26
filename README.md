# amazon-de-pipeline-flash-kit

![Version](https://img.shields.io/badge/version-v2.23-blue)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB)
![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
![Doctor CI](https://github.com/xingyun-dev/amazon-de-pipeline-flash-kit/actions/workflows/doctor.yml/badge.svg)

亚马逊德国站（Amazon DE）「精铺整链」跨平台 AI Agent 流程包（flash 版，口径 **`v2.23`**）。
把一批 ERP 原始商品表，从入料体检、合并大链接、德语文案、250 词满载回填一路做到**可直接上传 Amazon 后台的 `.xlsm` 模板**，附带 SKU 绑定表、本地预检报告、红框终检日志、合规体检报告与 6 项交付门禁。

> 零基础新手直接看 → [`使用指南_小白版.md`](使用指南_小白版.md) · 10 分钟离线演练 → [`examples/README.md`](examples/README.md) · Agent 入口 → [`AGENTS.md`](AGENTS.md)

```text
原始 ERP 产品表 ──▶ 体检 / 合并大链接 / 颜色编号 / 加列
                       │
                       ▼
          看图分类 → 德语文案求解 → 250词满载打包 → 合规体检
                       │
                       ▼ (列出类目节点清单 → 你从后台下载空白 .xlsm 模板)
          自动填官方模板 ──▶ 6 项交付门禁 (full) 全 PASS ──▶ 可直接上传
```

---

## 3 分钟极速上手（新手 4 步走）

### 第 1 步：获取流程包
- **方式 A（推荐小白）**：去 GitHub **Releases** 页面下载最新 `amazon-de-pipeline-flash-kit_v2.23-universal.zip` 并解压到固定目录（如 `D:\tools\`）。
- **方式 B（Git 克隆）**：
  ```bash
  git clone https://github.com/xingyun-dev/amazon-de-pipeline-flash-kit.git
  cd amazon-de-pipeline-flash-kit
  ```

### 第 2 步：安装依赖并做环境自检
```bash
python -m pip install -r requirements.txt
python install.py --check
python install.py --doctor
```
看到 `[1/6]`–`[6/6]` 全部 **`PASS`** / **`ALL PASS`** 即代表环境就绪（`口径.yaml` 为 JSON 兼容写法，**不需要 PyYAML**）。

### 第 3 步：1 分钟配置你自己的店铺参数（重要）
公开仓库内不含任何真实店铺品牌或邮箱（默认占位为 `YOUR_BRAND` / `example.com`）。运行中文交互式向导即可自动校验并写入配置：
```bash
python setup_config.py
```
向导会逐项引导填写：品牌名、制造商、原产国、2 个欧盟 GPSR 邮箱、德国站定价公式参数（实时试算售价）与 SKU 前缀字母示例。

### 第 4 步：接入你的 AI 工具并试跑演练包
```bash
python install.py --target antigravity   # 按你使用的平台二选一或替换，见下表
```
接入后新开会话，把下面这句话复制发给 AI 即可完成第一次演练：
> 「请先读 `amazon-de-pipeline-flash-kit/AGENTS.md`，然后用 `examples/01_原始ERP产品表_入门演示.xlsx` 带我只读跑一遍 Stage 1 体检和合并建议（`--mode suggest`）。」

---

## 全平台一键接入表

| AI 客户端 / 工具 | 一行安装 / 接入命令 | 接入后怎么开跑 |
|---|---|---|
| **Antigravity** | `python install.py --target antigravity`（整包复制到 `~/.gemini/config/skills/`） | 新会话发送 `/amazon-de-pipeline-flash-kit 跑这批：<路径>` |
| **WorkBuddy** | `python install.py --target workbuddy`（项目共用用 `--target project`） | 重启一次后说「用 flash 版跑这批，批次目录：<路径>」 |
| **Cursor** | `python install.py --target cursor`（装到 `~/.cursor/skills/`） | 让它先读 `AGENTS.md` 再按流程跑 `<路径>` |
| **Claude Code** | `python install.py --target claude`（装到 `~/.claude/skills/`） | 同上 |
| **Codex CLI** | `python install.py --target codex`（装到 `~/.codex/skills/`） | 同上（也可 `--dest <你的仓库>` 并 `@amazon-de-pipeline-flash-kit/AGENTS.md`） |
| **通用 Agent Skills** | `python install.py --target agents`（装到 `~/.agents/skills/`） | 同上 |
| **豆包工作 / 任意仓库** | `python install.py --dest <你的工作区路径>`（或直接上传解压包） | 让它读包根 `AGENTS.md` 执行 |

> 核心原理：所有脚本均按 `__file__` 相对定位，**零绝对路径硬编码**。只要 AI 读到 `AGENTS.md`（再顺着读 `SKILL.md` 与 `口径.yaml`）就能接管整链。

---

## 仓库目录结构

```text
amazon-de-pipeline-flash-kit/
├─ README.md                  ← 本文件（GitHub 首页与技术速览）
├─ 使用指南_小白版.md          ← 零基础新手保姆级手册（流程/FAQ/名词表）
├─ AGENTS.md                  ← 通用 AI Agent 入口（必读顺序/十条铁律/14 节点）
├─ SKILL.md                   ← 单 skill 路由入口（供 Antigravity 等识别）
├─ setup_config.py            ← 店铺首次配置中文交互向导（纯标准库）
├─ install.py                 ← 全平台安装器与 6 项健康体检（--check / --doctor）
├─ requirements.txt           ← Python 依赖清单
├─ LICENSE                    ← MIT 开源协议
├─ CONTRIBUTING.md            ← 贡献与新品类映射扩充指南
├─ CHANGELOG.md               ← 历史版本变更日志
├─ BUILD_INFO.json            ← 版本、skill 清单与文件数元数据
├─ examples/                  ← 100% 脱敏离线演练包（演示ERP表/词表/文案样例/话术卡）
├─ templates/
│  └─ 初始产品表_标准模板.xlsx ← 给首次使用用户的初始 ERP 标准模板与防报错清单
├─ .github/
│  ├─ workflows/doctor.yml    ← GitHub Actions 自动体检（Windows + Ubuntu）
│  └─ ISSUE_TEMPLATE/         ← Bug 反馈与新品类映射申请模板
└─ skills/                    ← 16 个模块化 skill（含主编排 amazon-de-pipeline-flash）
   ├─ amazon-de-pipeline-flash/
   ├─ amazon-de-listing-copy-v2/
   ├─ amazon-de-competitor-keywords/
   ├─ amazon-de-250-words-backfill/
   ├─ amazon-de-sku-binding-map/
   ├─ amazon-flatfile-error-fix/
   ├─ amazon-aplus-studio/
   ├─ amazon-white-bg-main-image/
   ├─ amazon-variation-color-numbering/
   ├─ amazon-variation-link-merging/
   ├─ amazon-de-new-variant-fill/
   ├─ erp-folder-pipeline/
   ├─ erp-product-table-patch-log/
   ├─ erp-columns-builder/
   ├─ erp-de-markup-pricing/
   └─ custom-sku-prefix-columns/
```

---

## 平台能力矩阵

| 能力 | Windows | macOS / Linux |
|---|---|---|
| Stage 1 体检 / 合并建议 / 颜色编号 / 加列 | ✅ | ✅ |
| 第 4 步看图批量化 / 德语文案求解 / 合规体检 | ✅ | ✅ |
| 第 4.5 步 250 词满载打包（230–249 UTF-8 字节） | ✅ | ✅ |
| 第 5.5 步三套填表器（童装裤 / 成人服装 / 非服装通用） | ✅ | ✅ |
| 第 8 步 A+ 图渲染（970×600 / 970×300） | ✅ | ✅ |
| 写后断言 / 父子结构 / 本地预检 / SKU 绑定表 | ✅ | ✅ |
| **红框终检**（WPS / Excel COM 条件格式求值） | ✅ | ❌ `gate.py` 标 `SKIP`，退出码 `2` |
| **占用体检独占打开 + 窗口匹配** | ✅ | ⚠ 退化为读写打开测试 |
| 建目录 `prepare_delivery_dirs.ps1` | ✅ | ❌ 手动建目录 |

**交付门禁 `gate.py` 退出码约定**：
- `0`：6 项全 PASS，可直接上传 Amazon 后台；
- `1`：存在 FAIL，阻断交付并附修复提示；
- `2`：其余 PASS 但存在跳过项（例如在 macOS/Linux 上缺红框终检），不可直接上传，须到 Windows 补跑 `--tier full`。

---

## 常用核心命令速查

```bash
PY=python
S="skills/amazon-de-pipeline-flash/scripts"

# 环境自检 / 全包体检 / 店铺配置状态
python install.py --check
python install.py --doctor
python setup_config.py --show

# Stage 1 一站式（体检 → 合并建议 → 编号 → 加列）
"$PY" "$S/run_stage1.py" --in-dir <批次/待上架> --out-dir <批次/工作> --batch <批次> --mode suggest

# 第 4 步前置一站式（写分类列 / 路线 B 采词 / 并行 250 词打包 / 切分片）
"$PY" "$S/prep_copy_stage.py" --help

# 第 4.6 步自动生成类目节点清单与 mapping 体检
"$PY" "$S/suggest_nodes.py" --tpl-dir <批次/上传模板文件> --data-dir <批次/交付> --batch <批次>

# 第 5.5 步填模板（按品类选用）
"$PY" "$S/fill_template.py" --help         # 童装裤（支持 --mapping）
"$PY" "$S/fill_template_adult.py" --help   # 成人男女装多品类
"$PY" "$S/fill_template_generic.py" --help # 通用非服装跨类目

# 交付门禁（一条命令跑 6 项硬检查，上传前必跑）
"$PY" "$S/gate.py" --tpl-dir <批次/交付/上架模板> --src-dir <批次/交付> --batch <批次> --tier full
```

---

## 隐私与安全说明

- 本仓库已完成全量脱敏，不包含任何真实品牌、制造商、GPSR 邮箱、店铺 SKU 前缀或内网图床地址。
- `.gitignore` 默认忽略 `skills/amazon-de-pipeline-flash/cache/*.json`、临时目录与本地备份，建议在使用前不要把含真实客户/店铺数据的批次文件夹提交到公开仓库。
- **定价公式说明**：`口径.yaml` 内默认保留 `0.25 / 0.19 / 0.98 / 0` 作为公开参考公式示例（`截断(DE建议价 ÷ 0.25 × 0.19) + 0.98`），请通过 `python setup_config.py` 按你自己的利润率与汇率规则调整。

## 贡献与开源协议

- 欢迎提交 Issue 与 Pull Request（尤其是新增类目 mapping JSON），详情见 [`CONTRIBUTING.md`](CONTRIBUTING.md)。
- 版本历史见 [`CHANGELOG.md`](CHANGELOG.md)。
- 本项目基于 [MIT License](LICENSE) 开源。
