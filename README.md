# amazon-listing-kit

中文 | [English](README.en.md)

![Marketplaces](https://img.shields.io/badge/marketplaces-DE%20%2B%208%20sites-008060)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB)
![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
[![Release](https://img.shields.io/github/v/release/xingyun-dev/amazon-listing-kit)](https://github.com/xingyun-dev/amazon-listing-kit/releases/latest)
![Doctor CI](https://github.com/xingyun-dev/amazon-listing-kit/actions/workflows/doctor.yml/badge.svg)

这是一个面向**亚马逊多站点卖家**的 **AI 自动化上架流程包**（原名 `amazon-de-pipeline-flash-kit`）。
你**完全不需要懂代码，也不用敲任何命令行**，而且**无需任何 API Key / `.env` / 亚马逊开发者授权，全部本地运行**——只要把文件夹交给你的 AI 工具，复制下面几句话发给它，它就会把你的原始 ERP 商品表一路整理成**可直接上传亚马逊后台的 `.xlsm` 表格**，并替你跑完 **「交付门禁 5 项」**（默认 `standard` 档纯 Python 自动防报错检查）。

> 详细保姆级手册 → [`使用指南_小白版.md`](使用指南_小白版.md) · **不懂跨境黑话先看 → [`跨境电商名词速查手册_小白版.md`](跨境电商名词速查手册_小白版.md)** · 没真表格先练手 → [`examples/README.md`](examples/README.md) · 标准商品表模板 → [`templates/初始产品表_标准模板.xlsx`](templates/初始产品表_标准模板.xlsx)

![amazon-listing-kit 四阶段自动化上架流程图](docs/assets/workflow.svg)

---

## 支持站点与成熟度说明（诚实透明）

| 站点 | 域名 | 币种 | 欧盟 GPSR 邮箱 | 标题范围 / 亮点 | 成熟度状态 |
|---|---|---|---|---|---|
| **DE 德国站** | `amazon.de` | EUR | 必填（2 个） | 68–75 字符 / 启用亮点 | **已有多批实战验证（最稳）** |
| **US 美国站** | `amazon.com` | USD | 不需要 | 140–200 字符 / 无亮点 | 新增多站点通用架构支持 |
| **UK 英国站** | `amazon.co.uk` | GBP | 不需要 | 68–75 字符 / 启用亮点 | 新增多站点通用架构支持 |
| **FR / IT / ES** | `amazon.fr/.it/.es` | EUR | 必填（2 个） | 68–75 字符 / 启用亮点 | 新增多站点通用架构支持 |
| **JP 日本站** | `amazon.co.jp` | JPY | 不需要 | 60–120 字符 / 无亮点 / 500B 搜索词 | 新增多站点通用架构支持 |
| **CA / AU** | `amazon.ca/.com.au` | CAD / AUD | 不需要 | 140–200 字符 / 无亮点 | 新增多站点通用架构支持 |

> **诚实提醒**：德国站（DE）已经过多批真实商品全链实战打磨；其余 8 个站点（US / UK / FR / IT / ES / JP / CA / AU）为本包新增的多站点通用架构支持。**第一次跑非德国站时，AI 会先自动探查你从后台下载的官方空白 `.xlsm` 模板合法值**，确认类目与枚举无误后再批量填表，切勿跳过首次探查。

---

## 小白三步上手（不用敲一行命令）

### 第 1 步：下载并解压
点本页面右侧的 **[Releases](https://github.com/xingyun-dev/amazon-listing-kit/releases/latest)**，下载最新的 **`amazon-listing-kit.zip`**，解压到一个你找得到的固定文件夹（例如桌面或 D 盘）。

### 第 2 步：把文件夹交给你的 AI 工具
用你平时顺手的任意一款 AI 工具即可，只需要让它**能读到这个文件夹**：

| 你用的 AI 工具 | 怎么把流程包交给它 |
|---|---|
| **Antigravity / Cursor / Claude Code / Codex** | 直接用该工具打开解压后的 `amazon-listing-kit` 文件夹（或把它拖进工作区） |
| **WorkBuddy / 豆包工作** | 直接把解压后的文件夹上传进工作区，或在聊天里告诉 AI 这个文件夹的位置 |
| **想长期自动记住** | 直接跟 AI 说：「帮我把这个流程包安装到当前 AI 工具里，以后我说跑这批就能直接用」 |

### 第 3 步：直接复制下面 3 句话发给 AI

**① 第一次使用（只说这一次）：选站点 + 自动装环境（环境体检 7 项）+ 填店铺信息**
```text
请先读这个流程包里的 AGENTS.md。帮我自动检查电脑环境、安装需要的依赖并做一次全包环境体检（7 项）；然后先问我主要做哪个亚马逊站点（DE/US/UK/FR/IT/ES/JP/CA/AU），再一步一步用中文问我店铺品牌、定价公式和 SKU 前缀（如果是欧盟站点再问我两个 GPSR 邮箱），拿到我的回答后帮我自动写好配置。不要让我自己敲命令。
```

**② 没真表格先练手（可选，5 分钟看懂全流程）**
```text
请用流程包 examples/ 里自带的演示表（德国站 01 或美国站 04）带我试跑一遍前期体检和合并建议，用大白话告诉我结果。
```

**②-b 第三方 ERP / 手填表练手（可选，纯数字价格 + 无父体行）**
```text
请按美国站（US）先自动识别并适配 examples/05_通用第三方ERP_纯数字价格无父行演示.xlsx（临时文件放临时目录，别改 examples），用大白话告诉我表头映射结果和补齐了几个父体，再试跑一遍前期体检和合并建议。
```

**②-c 非服装家居收纳练手（可选，US 站单维变体 + 独立单品）**
```text
请按美国站（US）先自动适配 examples/06_非服装家居收纳_多站点入门演示.xlsx（临时文件放临时目录，别改 examples），保留原始 SKU 跑一遍前期体检和建议，用大白话告诉我纯数字美元价是否认全、有没有误合并或误按服装查尺码。
```

**③ 正式开工跑你的新品表**
```text
请按这个流程包帮我跑这批新产品，目标站点是 <DE/US/UK/FR/IT/ES/JP/CA/AU>，商品表在 <把你的文件夹或表格拖到这里>。
先帮我做体检、列出哪些款可以合并大链接给我确认；确认后再写对应站点文案和关键词，到需要亚马逊后台空白模板时告诉我该下哪几个类目。
```

---

## 全流程你只需要做 4 件小事

其余 90% 的改表、算价、查违禁词、填模板和核对校验，**全部由 AI 自动完成**：

1. **发你的原始商品表**：**任意 ERP 导出表**（店小秘 / 马帮 / 领星 / 赛狐 / 妙手 / 自研 ERP）或手填 Excel 都能直接拖给 AI（它会自动识别表头、纯数字价格与无父体行并跟你核对一次），也可参考 [`templates/初始产品表_标准模板.xlsx`](templates/初始产品表_标准模板.xlsx)（记得先关掉 Excel/WPS）。
2. **拍板几个业务选择**：确认目标站点、哪些款要合并大链接、拿不准面料的款看一眼 AI 给的高清图、选一下词表方向。
3. **去后台下一次空白模板**：AI 写完文案后，会把推荐的类目路径和节点编号整理成清单给你，你去亚马逊对应站点后台下空白 `.xlsm` 发回来（非德国站首次运行 AI 会先帮你探查模板合法值）。
4. **看到全绿报告后上传**：AI 给你跑完 **「交付门禁 5 项」**（默认 `standard` 档全平台自动防报错终检），全部绿灯（`PASS`）后，打开模板抽查一眼有无红框（大表或首次跑新品类可按需让 AI 补跑自动红框终检），再上传两份文件：**`上架模板\*.xlsm`** 和 **`ImportSkuMap_*.xlsx`**。

---

## 流程包里给你准备了什么

| 文件 / 文件夹 | 是什么（人话版） |
|---|---|
| `跨境电商名词速查手册_小白版.md` | **纯新手必看**：大白话讲透 SKU / ASIN / Listing / GPSR / 250 词 / 红框与报错代码 |
| `使用指南_小白版.md` | 从零到一的保姆级说明书、多站点对照、常见问答与名词小词典 |
| `examples/` | 100% 虚构的德国站、美国站、第三方 ERP 与非服装家居收纳（`06`）演示表格、原始表→成品对照表、反查词表、文案样例和话术卡 |
| `templates/初始产品表_标准模板.xlsx` | 初始商品表该长什么样、哪些列必填、怎么避免报错 |
| `AGENTS.md` | 给 AI 看的总指挥手册（你不用看，让 AI 读就行） |
| `skills/` | 流程包自带的 16 个功能模块与 9 份站点配置（AI 会自己按步骤调用） |

## 深度专栏文档（星云文档）

想了解背后的设计思路、14 节点算法与避坑实战，可查阅配套的 7 篇在线专栏（全篇开源免费）：

1. [项目总览：amazon-listing-kit 亚马逊 9 站点 AI 自动化上架技能包](https://xingyun-dev.github.io/docs/amazon-listing-kit/)
2. [【1】架构设计与 16 个 Skill 拆解：为什么不用纯大模型硬改表](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E6%9E%B6%E6%9E%84%E8%AE%BE%E8%AE%A1%E4%B8%8E16%E4%B8%AASkill%E6%8B%86%E8%A7%A3.html)
3. [【2】零命令小白上手指南：3 步配置与 6 套脱敏演练表实战](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E9%9B%B6%E5%91%BD%E4%BB%A4%E5%B0%8F%E7%99%BD%E4%B8%8A%E6%89%8B%E4%B8%8E%E6%BC%94%E7%BB%83%E6%8C%87%E5%8D%97.html)
4. [【3】全流程 14 节点拆解：万能 ERP 适配、变体合并、定价与 250 词满载](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E5%85%A8%E6%B5%81%E7%A8%8B14%E8%8A%82%E7%82%B9%E4%B8%8E%E6%A0%B8%E5%BF%83%E7%AE%97%E6%B3%95%E8%A7%A3%E6%9E%90.html)
5. [【4】交付门禁 5 项、模板填表器与十条铁律：如何少传几回废表](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E4%BA%A4%E4%BB%98%E9%97%A8%E7%A6%81%E4%B8%8E%E6%A8%A1%E6%9D%BF%E5%A1%AB%E8%A1%A8%E9%98%B2%E8%B8%A9%E5%9D%91.html)
6. [【5】跨境电商名词与亚马逊上传报错代码速查手册（小白版）](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E8%B7%A8%E5%A2%83%E7%94%B5%E5%95%86%E5%90%8D%E8%AF%8D%E4%B8%8E%E6%8A%A5%E9%94%99%E4%BB%A3%E7%A0%81%E9%80%9F%E6%9F%A5.html)
7. [【6】坦诚聊聊局限、适用边界与 v1.0.0 开源演进复盘](https://xingyun-dev.github.io/docs/amazon-listing-kit/%E5%AE%9E%E6%88%98%E5%B1%80%E9%99%90%E8%BE%B9%E7%95%8C%E4%B8%8E%E5%BC%80%E6%BA%90%E6%BC%94%E8%BF%9B%E8%B7%AF%E7%BA%BF.html)

---

## 电脑系统小提醒

- **Windows / 苹果 Mac / Linux 全平台通用**：默认整套流程（含 **「交付门禁 5 项」**，与初始化时的 **「环境体检 7 项」** 不同）在三大系统都能完整跑通并直接交付上传。
- **可选的「自动红框终检」**：默认关闭（平时人工打开模板抽查一眼即可）；只有当你主动要求时才运行，该项仅支持安装了 WPS/Excel 的 Windows 电脑（适合上千行大表或首次跑新品类时兜底）。

## 常见问题

- **我不会装 Python / 依赖怎么办？** 直接把上面第 ① 句话发给 AI，它会自己检查并帮你装；如果电脑连 Python 都没有，它也会一步步用大白话教你怎么点。
- **需要注册 API Key 或亚马逊开发者账号吗？** **不需要！** 无需任何 API Key、`.env` 文件或亚马逊开发者授权，表格整理、算价、查重、填模板和 5 项交付门禁全部在你自己电脑本地运行。
- **我的店铺隐私会泄露吗？** 本开源版里没有任何真实店铺信息（品牌和邮箱都是占位符）。你第一次让 AI 配好的品牌、邮箱和定价只保存在你自己的电脑上；后续卸载（`--uninstall`）或重装升级时，也默认备份并保留你的 `config/口径.yaml` 不丢失（仅显式加 `--purge` 才彻底清除）。安全边界详见 [`SECURITY.md`](SECURITY.md)。
- **跑一半关掉了，明天还能接着做吗？** 可以，每一步做完的结果都保存在文件夹里，第二天直接告诉 AI「继续跑昨天的批次，文件夹在 xxx」就行。

---

<sub>开源协议：[MIT License](LICENSE) · 版本记录：[`CHANGELOG.md`](CHANGELOG.md) · 安全策略：[`SECURITY.md`](SECURITY.md) · 开发/进阶用户如需查看底层脚本清单、命令行参数或参与贡献，请参阅 [`AGENTS.md`](AGENTS.md) 与 [`CONTRIBUTING.md`](CONTRIBUTING.md)。</sub>
