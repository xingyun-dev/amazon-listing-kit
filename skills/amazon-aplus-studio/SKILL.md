---
name: amazon-aplus-studio
description: 做亚马逊 A+ 模块图（德国站为主，970×600 / 970×300 Basic A+ 尺寸），适用于任何品类——服装、配饰、围裙、家居、宠物、电子、玩具等。流程是「读产品表事实 → 按品类选真实使用场景 → 按数据选模块（首屏/三列卖点/横幅/颜色阵列/尺码或参数表）→ AI 生成无字场景底图 + 真实实拍细节 → 脚本 aplus_studio.py 排版（Arial Black 大标题 + 落影 + 暖底）」。当用户说"做 A+ 图""给这个产品出 A+ 图""A+ 图文""EBC""详情页配图"，或上传 ERP 产品表 / 产品白底图要求做 A+ 模块图时使用。纯白底商品主图不在本技能内（走 amazon-white-bg-main-image）。
---

# 亚马逊 A+ 工作台（通用 · 产品信息驱动）

**核心：不是套模板，是从产品事实出发。** 同一套视觉 house style（大字、落影、暖底、橙线），但**场景、卖点、模块数量、表格内容全部按产品变**：先读 ERP 产品表的标题/亮点/五点/颜色/尺码/材质，再决定这个产品该拍什么、拍几张、图上写什么。

服装类的「户外运动真人场景五模块」只是 `apparel_kids` 的一个定稿实例（详见 `references/outdoor-5-module.md`）；围裙进厨房、猫投影仪拍猫追光斑、帽子拍佩戴——由 `references/product-playbooks.md` 的品类配方决定。

## 交付物（张数按数据定，3–6 张）

| 文件 | 尺寸 | 内容 |
| --- | --- | --- |
| `01.jpg` … `0N.jpg` | 首屏 970×600 · 三列 970×600 · 横幅 970×300 · 颜色 970×600 · 表格 970×600 | 按 `campaign.json` 的 `modules` 顺序编号 |
| `_preview.jpg` | 970 × 动态 | 全部竖排预览 |
| `说明.md` | — | 模块清单、每个卖点的文案依据、素材来源、表格口径 |
| `A+图内文案.md` | — | 图内德文原文 + 中文对照 |

模块类型（可组合、可缺省，别为凑数出空模块）：
- `hero` 首屏（必出）：真实场景 + 左侧大标题组
- `trio` 多列卖点（必出）：2–4 列白卡，选 3 个最可视化的卖点；细节图必须用真实实拍裁切
- `banner` 横幅（必出）：970×300，左侧白字 + 左侧压暗
- `colors` 颜色/款式阵列：有 ≥3 个颜色才出；数量自动排 2–6 列（8 色=4×2，6 色=4+2）
- `table` 表格：有尺码表 → `Größentabelle`；无尺码但有材质/重量/规格 → `Produktdetails` 参数表；可带左侧透明抠图，也可不要图整幅居中

已否决的旧模块（不要默认加）：面料微距单独一屏、四格细节、对比图；旧白底竞品风/纸面海报只在用户明确要求时用。

## 工作流

### 1 · 读产品表，出计划

```bash
python scripts/read_product_table.py "product_xxx.xlsx" --parent <父SKU> --out profile.json
python scripts/make_plan.py profile.json --main-color <主推色> --out plan.json
```

- `read_product_table.py`：按表头列名取数，输出标题、亮点、五点1–5、材质/成分、每色 `link1`/`link2`、尺码表行（腰围/臀围/裤长/脚口+重量）；缺链接进 `warnings`
- `make_plan.py`：判品类原型（apparel_kids / apparel_adult / headwear_accessory / kitchen / home / pet / electronics / toy / generic）、给场景配方、拆五点成 `features`、按数据推荐 `recommended_modules` 与 `table`（尺码或参数）
- **一定要看产品实物图**（产品表内嵌图 / `代理链接 1` 白底主图）：确认颜色、结构、口袋位置/数量；英文标题与五点不可全信；没有后袋就不写后袋
- 品类识别不对就以你读到的事实为准（手改 plan 或增补 `make_plan.py` 的关键词表）
- 多父体表：每个父体各跑一遍、各写一套文案，不共用

### 2 · 定模块 + 写 campaign.json

读 `references/product-playbooks.md`（场景配方 + 模块选择 + 非服装示例）和 `references/campaign.example.json`（真实可跑的 v13 结构），复制一份改：

- `out` / `plates` / 可选 `accent`
- `modules`: 按 `plan.recommended_modules` 排（通常 hero → trio → banner → colors → table）
- 每个模块的文案按第 5 节规则从五点压缩重写，不照抄长句
- `colors.items`: 每色 `{name, file:"colors/<名>.jpg"}`
- `table`: 直接用 `plan.table` 的 cols/rows；有透明抠图就加 `image:"hero_cut.png"`（左侧），没有就不加
- 表格列数、颜色数量、三列/四列都不用改代码，渲染器自动适配

### 3 · 备素材 plates/

| 素材 | 来源 |
| --- | --- |
| `colors/<颜色名>.jpg` | 产品表每色第一行（最小码）的 `代理链接 2`，用 Python urllib 并发下载；下完拼索引图目检 |
| `_probe/link1.jpg` | 主推色的 `代理链接 1` 详情图：看细节格、当参考图、当抠图源 |
| `trio_1/2/3.jpg` | 从详情图裁 **真实** 750×750 特写：材质纹理 / 结构（腰头、抽绳、拉链、口袋、绑带、接口…）；不让 AI 画结构 |
| `sport_blur` 类空镜 / 场景底 | 文生图：与品类匹配的虚化场景，无人物无字（只给 trio / colors / table 当浅色底） |
| `hero_run.jpg` 类首屏场景 | 图像编辑生成（见第 4 步） |
| `band_run2.jpg` 类横幅场景 | 图像编辑生成，宽幅 ~2.35:1 |
| `hero_cut.png` | `代理链接 1` 白底主图 → `byted-mediakit-image` 的 `remove-image-background`（scene=human 或通用），返回 24h 透明 PNG URL 立刻下载；只有 table 需要左图时才用 |

### 4 · 生成真实使用场景（关键，不违和）

- 参考图 = 本品白底实拍上传后的 URL；prompt = **产品身份锁** + 场景配方 + 构图 + 无字要求
- 产品身份锁（每张照抄）：颜色、材质纹理、部件位置与数量、有无 logo / 有无某个口袋；例：军绿华夫格、白色抽绳、宽松直筒、大腿两侧翻盖贴袋、**无后袋、无 logo**
- 场景：按 `plan.playbook.scene`——人穿/人用/宠物互动，产品必须参与场景，绝对不能只是把白底产品图贴到空镜上（用户明确说"很违和"）
- 构图：主体在右半，左侧 55% 干净留白；全身/全物入画、头顶留天空；横幅同场景、左侧留空
- 末尾写死：`画面中不得出现任何文字、字母、数字、水印或 logo`
- 生成后目检：产品有没有被换色/改结构、多出手脚、头脚被裁；错了只重生成那一张（历史经验：1 次 1 张、不批量串味；遇限流先等再试）
- 换品类时场景完全换：围裙→明亮厨房系着切菜；猫投影仪→猫在客厅追光斑；帽子→户外佩戴半身；家居→客厅使用中；电子→桌面开机

### 5 · 排版（脚本，不进模型）

```bash
python scripts/aplus_studio.py campaign.json --out "D:\...\成品_v14"
```

- 输出 `01.jpg`…按 `modules` 顺序 + `_preview.jpg`；单张 ~90–180 KB
- 字体/落影/安全区全内置：Arial Black 标题 48–76 自动缩号、落影 `(dy, alpha, blur)`、正文 15–17、小字 ≥12.5；整体 3× 超采样
- 文字可读性：首屏左侧白雾 `xscrim`；横幅左侧压暗；三列照片裱白卡；表格深橄榄表头 + 隔行浅底
- 改字只改 campaign.json 重跑，底图不动
- 渲染前自动跑文案机检 `scripts/lint_copy.py`（禁用词/绝对化/促销€/中文/emoji；100% 仅材质成分豁免），写 `out/_copy_lint.txt`；可单独跑 `python scripts/lint_copy.py campaign.json`（有命中 exit 1）
- 旧入口 `scene_studio.py` 仍可用（自动转 new modules；`m01..m05` 旧格式兼容）

### 6 · 自检 + 交付

- 尺寸：首屏/三列/颜色/表格 970×600，横幅 970×300，RGB，单张 <2 MB
- `_copy_lint.txt` 必须 `RESULT: PASS`（机检拦禁用词/价格/中文/emoji；拼写与事实仍人工逐字看）
- 逐字读德文：拼写、变音符、破折号；无价格/折扣/星级/认证/竞品/中文/emoji
- 每个卖点都有产品表出处；表格数字与 profile 逐项一致；无编造（身高区间、洗涤温度、后袋…）
- 场景图与白底主图并排看：颜色/结构/口袋一致
- 八项外观 rubric（商品崩坏/人脸/手/肢体/文字/光影/边缘/合规）见 `references/qa.md`
- AI 场景底图若带平台水印（内置生图工具底部「AI生成 WORKBUDDY」），先 `python scripts/finalize.py raw.png --module header --out plates/xxx.jpg` 去水印并按 970×600 裁切（`--watermark none` 用于无平台水印的 API 路线；也支持 `--size 1464x600` 等 Premium 尺寸）
- 交付：全部 jpg + `_preview.jpg`（一次给全组）+ `A+图内文案.md` + `说明.md`；回复三行 QA（产品身份 ✔/✘ · 平台规格 ✔/✘ · 文字拼写 ✔/✘）+ 模块↔卖点↔文件对应表

## 文案规则（德语，通用）

- 只用产品表已有事实（标题/亮点/五点/尺码/材质）；可自造复合词但语义必须来自事实；不写「Waffel-Cargo」这类没验证的词
- 首屏：眉标 `<受众> · <品类/系列> · <尺码/规格>`；主标题短词/复合词（≤470 宽）；副标 `<品类> für <受众>`；正文两行各 ≤46 字符；参数行 `触感 · 结构 · 颜色数/尺码`
- 三列：每列 标题 ≤16 字母 + 两行说明（每行 ≤34 字符），优先选「材质/结构/功能」三个可视化卖点
- 横幅：两行大白字（动感或场景收益）+ 两行小说明
- 颜色：标题 `Acht Farben, ein Schnitt.` 式，色名照产品表原文
- 表格：字段名与数字照产品表；注脚说明测量口径（如 Bundweite 半围、Gewicht laut Hersteller）
- 标题不写尺寸（放亮点/尺码表）；标题/亮点少用标点；图内文字控制精简
- 图内不出现：价格、折扣、运费、星级、评语、认证徽章、竞品、二维码、水印、中文、emoji

## 硬规则

- 图内文字一律脚本排，AI 只出无字底图
- 文字要大、要立体：不要回到 11px 小注；标题 Arial Black + 落影
- 服装类**主图**必须纯白底且不能叠字（A+ 图文不受此限）
- 没有白底参考图就不生成真人/实景图：先要图
- 一套图只用主推色出外景；其他颜色只在 colors 模块出现
- 多父体：每个父体独立 profile → plan → campaign → 成品目录
- 用户否决清单与服装实例细节见 `references/outdoor-5-module.md` 第 7 节
- 写含 `C:\Users\...\AppData\Local\...` 的脚本/文件时注意本机 Write 工具可能把路径改写，写完 `Test-Path` 校验一下

## 参考文件

- `references/product-playbooks.md` — **通用决策手册**：品类原型场景配方、模块选择、文案规则、非服装示例
- `references/campaign.example.json` — v13 真实可跑的新版 `modules` 配置
- `references/outdoor-5-module.md` — 服装类（apparel_kids）定稿实例：槽位文案、字号落影表、素材要求、踩坑
- `references/qa.md` — 验收八项
- `references/modules.md` — 全尺寸预设
- `references/de-copy.md` — 德语文案口径
- `references/prompt-blocks.md` — 产品身份锁 / 场景 prompt 块
- `references/type-system.md`、`references/reference-styles.md` — 历史字体系统与竞品版式（参考）
- `scripts/aplus_studio.py` — **通用渲染器**（hero / trio / banner / colors / table，全参数化）
- `scripts/read_product_table.py` — ERP 产品表抽事实 → profile.json
- `scripts/make_plan.py` — profile.json → 品类原型 + 场景配方 + 模块推荐 + 表格 plan.json
- `scripts/scene_studio.py` — 旧入口兼容层
- 旧版脚本：`paper_studio.py`（白底竞品版）、`poster.py`（纸面海报）、`render_spec.py`（参数页）、`render_type.py`、`compose_grid.py`、`fit_modules.py` — 仅特定要求时用