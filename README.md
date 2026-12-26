# amazon-de-pipeline-flash-kit

![Version](https://img.shields.io/badge/version-v2.23-blue)
![Python](https://img.shields.io/badge/python-3.10%2B-3776AB)
![License](https://img.shields.io/badge/license-MIT-green)
![Platform](https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-lightgrey)
![Doctor CI](https://github.com/xingyun-dev/amazon-de-pipeline-flash-kit/actions/workflows/doctor.yml/badge.svg)

这是一个专为**亚马逊德国站（Amazon DE）卖家**准备的 **AI 自动化上架流程包**（`v2.23`）。
你**完全不需要懂代码，也不用敲任何命令行**——只要把文件夹交给你的 AI 工具，复制下面几句话发给它，它就会把你的原始 ERP 商品表一路整理成**可直接上传亚马逊后台的 `.xlsm` 表格**，并替你跑完 6 项上线前防报错检查。

> 详细保姆级手册 → [`使用指南_小白版.md`](使用指南_小白版.md) · 没真表格先练手 → [`examples/README.md`](examples/README.md) · 标准商品表模板 → [`templates/初始产品表_标准模板.xlsx`](templates/初始产品表_标准模板.xlsx)

```text
你的 ERP 原始商品表 ──▶ AI 自动体检 / 合并大链接 / 编号 / 算售价
                                │
                                ▼
        AI 看图分类 → 写德语文案 → 塞满 250 词 → 合规体检
                                │
                                ▼（AI 给你类目路径，你去后台下载空白模板发回来）
          AI 自动填进官方模板 ──▶ 6 项终检全绿 ──▶ 你直接上传
```

---

## 小白三步上手（不用敲一行命令）

### 第 1 步：下载并解压
点本页面右侧的 **[Releases](https://github.com/xingyun-dev/amazon-de-pipeline-flash-kit/releases/tag/v2.23)**，下载最新的 **`amazon-de-pipeline-flash-kit_v2.23-universal.zip`**，解压到一个你找得到的固定文件夹（例如桌面或 D 盘）。

### 第 2 步：把文件夹交给你的 AI 工具
用你平时顺手的任意一款 AI 工具即可，只需要让它**能读到这个文件夹**：

| 你用的 AI 工具 | 怎么把流程包交给它 |
|---|---|
| **Antigravity / Cursor / Claude Code / Codex** | 直接用该工具打开解压后的 `amazon-de-pipeline-flash-kit` 文件夹（或把它拖进工作区） |
| **WorkBuddy / 豆包工作** | 直接把解压后的文件夹上传进工作区，或在聊天里告诉 AI 这个文件夹的位置 |
| **想长期自动记住** | 直接跟 AI 说：「帮我把这个流程包安装到当前 AI 工具里，以后我说跑这批就能直接用」 |

### 第 3 步：直接复制下面 3 句话发给 AI

**① 第一次使用（只说这一次）：自动装环境 + 填你的店铺信息**
```text
请先读这个流程包里的 AGENTS.md。帮我自动检查电脑环境、安装需要的依赖并做一次全包体检；然后一步一步用中文问我店铺品牌、两个 GPSR 邮箱、德国站定价公式和 SKU 前缀，拿到我的回答后帮我自动写好配置。不要让我自己敲命令。
```

**② 没真表格先练手（可选，5 分钟看懂全流程）**
```text
请用流程包 examples/ 里自带的演示表带我试跑一遍前期体检和合并建议，用大白话告诉我结果。
```

**③ 正式开工跑你的新品表**
```text
请按这个流程包帮我跑这批新产品，商品表在 <把你的文件夹或表格拖到这里>。
先帮我做体检、列出哪些款可以合并大链接给我确认；确认后再写德语文案和关键词，到需要亚马逊后台空白模板时告诉我该下哪几个类目。
```

---

## 全流程你只需要做 4 件小事

其余 90% 的改表、算价、查违禁词、填模板和核对校验，**全部由 AI 自动完成**：

1. **发初始 ERP 商品表**：按 [`templates/初始产品表_标准模板.xlsx`](templates/初始产品表_标准模板.xlsx) 准备好表格交给 AI（记得先关掉 Excel/WPS）。
2. **拍板几个业务选择**：确认哪些款要合并大链接、拿不准面料的款看一眼 AI 给的高清图、选一下词表方向。
3. **去后台下一次空白模板**：AI 写完文案后，会把推荐的类目路径和节点编号整理成清单给你，你去亚马逊后台下对应空白 `.xlsm` 发回来。
4. **看到全绿报告后上传**：AI 给你跑完 6 项防报错终检，全部绿灯（`PASS`）后，你只需上传两份文件：**`上架模板\*.xlsm`** 和 **`ImportSkuMap_*.xlsx`**。

---

## 流程包里给你准备了什么

| 文件 / 文件夹 | 是什么（人话版） |
|---|---|
| `使用指南_小白版.md` | 从零到一的保姆级说明书、常见问答与名词小词典 |
| `examples/` | 一套 100% 虚构的演示表格和话术卡，没有真货也能先体验 |
| `templates/初始产品表_标准模板.xlsx` | 初始商品表该长什么样、哪些列必填、怎么避免报错 |
| `AGENTS.md` | 给 AI 看的总指挥手册（你不用看，让 AI 读就行） |
| `skills/` | 流程包自带的 16 个功能模块（AI 会自己按步骤调用） |

---

## 电脑系统小提醒

- **Windows 电脑**：支持全部流程，包括上传前最关键的「红框终检」。
- **苹果 Mac / Linux 电脑**：前面整理表格、看图分类、写德语文案、塞满 250 词、填进官方模板都能正常跑；只是上传前最后一步「红框终检」依赖 Windows 版 WPS/Excel，AI 会提醒你把填好的表格放到 Windows 电脑上补检一次再上传。

## 常见问题

- **我不会装 Python / 依赖怎么办？** 直接把上面第 ① 句话发给 AI，它会自己检查并帮你装；如果电脑连 Python 都没有，它也会一步步用大白话教你怎么点。
- **我的店铺隐私会泄露吗？** 本开源版里没有任何真实店铺信息（品牌和邮箱都是占位符）。你第一次让 AI 配好的品牌、邮箱和定价只保存在你自己的电脑上。
- **跑一半关掉了，明天还能接着做吗？** 可以，每一步做完的结果都保存在文件夹里，第二天直接告诉 AI「继续跑昨天的批次，文件夹在 xxx」就行。

---

<sub>开源协议：[MIT License](LICENSE) · 版本记录：[`CHANGELOG.md`](CHANGELOG.md) · 开发/进阶用户如需查看底层脚本清单、命令行参数或参与贡献，请参阅 [`AGENTS.md`](AGENTS.md) 与 [`CONTRIBUTING.md`](CONTRIBUTING.md)。</sub>
