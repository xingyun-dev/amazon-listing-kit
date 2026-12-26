# 服装 · 户外运动真人场景五模块（apparel_kids 定稿实例，2026-12）

> 通用决策看 `product-playbooks.md`。这里记录 **童装类**（archetype = `apparel_kids`）的定稿实例与细节：不是所有品类都套这套场景，但大字/落影/暖底/真实实拍细节这些 house style 全品类通用。

v12（Jogger 长裤）+ v13（Cargohose 工装裤）两套实拍定稿沉淀。核心思路：**不是把产品图贴到空镜上，而是让真人穿着产品在真实户外运动场景里动起来**，文字全部脚本排版、带落影、放大字号。

参考实现的最终版本：`成品_v12/_v12.py`、`成品_v13/_v13.py`（历史项目目录）。可复用渲染器：`scripts/aplus_studio.py`（旧入口 `scene_studio.py`）+ `references/campaign.example.json`。

---

## 1. 五模块总表（每套 5 张）

| 文件 | 尺寸 | 内容 | 底图来源 |
| --- | --- | --- | --- |
| `01.jpg` | 970×600 | 首屏：真人穿本品户外奔跑 + 左对齐大标题组 | AI 生成 `hero_run.jpg`（参考白底主图） |
| `02.jpg` | 970×600 | 三列卖点：组标题 + 3 张白卡方图（真实实拍特写）+ 列标题 + 两行说明 | 虚化球场 `sport_blur.jpg` + 3 张 750×750 特写 |
| `03.jpg` | 970×300 | 跑道横幅：左侧两行白字大标题 + 两行说明 | AI 生成 `band_run2.jpg`（宽幅） |
| `04.jpg` | 970×600 | 8 色实物：4×2 白卡 + 色名 | 同上 `sport_blur.jpg`（flip）+ 8 张白底色卡 |
| `05.jpg` | 970×600 | Größentabelle：左产品透明抠图 + 右圆角表格 | 暖白渐变底 + `hero_cut.png` |

**已删掉的旧模块**：面料微距单图（用户："没啥用"）→ 删除。四格细节、对比图、参数页不再默认出现。

**`_preview.jpg`**：五张竖排（970 × 2780，间隔 20px 灰底），交付时一起给。

---

## 2. plates 素材清单

| 文件 | 要求 | 来源 |
| --- | --- | --- |
| `hero_run.jpg` | 横图，人物全身在右半、头顶留空、左侧 55% 干净可压字；同款裤子 | 图像编辑/生成，参考 `代理链接 1` 白底模特实拍 |
| `band_run2.jpg` | 宽幅 ≥ 970×300（最好 ~2.35:1），人物在右，左侧跑道留空；全身完整、头顶留空 | 同上 |
| `sport_blur.jpg` | 虚化水泥球场/运动场空镜，无人物无字，色调偏暖浅 | 文生图 |
| `trio_1.jpg` `trio_2.jpg` | 750×750 面料华夫纹、抽绳腰头实拍特写，暖罩，方图 | 详情实拍/旧素材 |
| `trio_3.jpg` | 750×750 **真实**口袋实拍（侧插袋 or 大腿翻盖袋） | 从 `代理链接 1` 详情图的细节格裁出来，**不是 AI 生成** |
| `colors/<名>.jpg` | 8 张白底色卡（正面模特/平铺） | 每色第一行（最小码）的 `代理链接 2` |
| `hero_cut.png` | 透明底模特抠图，站立、全身完整 | `代理链接 1` 白底主图 → Mediakit 抠图 |

关键原则：
- **身份锁**：`hero_run` / `band_run2` 的参考图必须传入本品白底实拍，prompt 里锁死颜色、华夫格、白抽绳、宽松直筒、真实口袋位置。**没有后袋就说死"no back pockets, only side pockets / thigh cargo flap pockets"**，别让模型自由发挥。
- 生成 prompt 写死：全身入画、头顶留天空、脚下地面完整、画面无任何文字/字母/水印/logo。
- 细节格（`trio_3`）**必须用真实产品图裁切**：AI 画口袋容易画成后袋 / 画错结构，被用户纠过。
- 每张生成图落地后**目检**：裤色是否对、腰头抽绳在不在、口袋位置对不对、头脚有没有被裁。
- 生成失败/限流可稍等重试；同一套图不要频繁换参考图。

### 抠图（05 用）

走 `byted-mediakit-image` 的 `remove-image-background`（scene=human，输入本地路径或 URL）→ 返回 24h 有效透明 PNG URL，**立刻下载**到 `plates/hero_cut.png`。下载用带 UA 的请求（直连 CDN 可能 302 空文件）。

### 8 色图下载

ERP 表每色 `代理链接 2` 的 URL 示例格式为 `https://example.com/images/...` ；Python urllib 并发下载，超时的单独补下。下完做 1 张索引图目检颜色是否对应，再进 04 排版。

---

## 3. 文案槽位与口径

文案改写自产品表 `德语标题` / `德语亮点` / `五点1–5`，**不编无依据的卖点**。图上文字：德语，短句，无价格/折扣/星级/认证/竞品/中文。

### 01 首屏
- 眉标（F_SB 15，字距 +0.18）：`JUNGEN · <品类> · 120–170`（产品线 · 品类 · 尺码范围）
- 主标题（Arial Black 76，自动缩号，最大宽 470）：4–6 个字母为主，可自造复合词，例：`Waffelweich`
- 副标题（Segoe UI Bold 38，最大宽 474）：`<品类> für Jungen`，例：`Cargohose für Jungen`
- 橙色短线（62→140，高 6）
- 正文 2 行（Regular 17，lead 1.5）：从五点第一条/亮点提炼，两行各 ≤ 46 字符，例：
  `Weich gestrickt, lässig weit, mit Kordelzug und`
  `Cargotaschen – für Schule, Spielplatz und Ausflüge.`
- 参数行（Semibold 13，字距 +0.14）：`WEICH · <口袋/结构> · 8 FARBEN`

### 02 三列
- 组标题：`Drei Dinge`（Black 52）+ `, die zählen.`（Bold 36 接在同一行）
- 三列：每列 = 1 张真实特写 + 列标题（Bold 23，≤ 16 字母）+ 两行说明（Regular 16，lead 1.45，每行 ≤ 34 字符）
- 三列固定逻辑：**面料 / 腰头抽绳 / 口袋**（口袋按本品实际：侧插袋 Seitentaschen，或大腿翻盖工装袋 Cargotaschen）
  - `Waffelstruktur` — `Feine Stege, die Luft durchlassen` / `und trotzdem warm halten.`
  - `Kordelzug` — `Gummizug mit weichem Band –` / `sitzt, ohne zu drücken.`
  - `Seitentaschen` — `Zwei Seitentaschen –` / `für Fundstücke und kalte Hände.`（或 Cargo 版文案）

### 03 横幅
- 两行白字大标题（Black 54，每行最大宽 560）：`Bewegungsfrei` / `Den ganzen Tag`（或 `<动感词>` / `<场景词>`）
- 两行说明（Regular 15，lead 1.45，每行 ≤ 46 字符），例：
  `Leicht, luftig, mit Klapptaschen für alles –`
  `gemacht für Pause, Sport und Toben.`

### 04 8 色
- 标题：`Acht Farben`（Black 48）+ `, ein Schnitt.`（同字号同色）
- 副标（Regular 15.5）：`Alle Farben der Serie – gleicher Stoff, gleicher Schnitt. Größen 120–170.`
- 8 个色名（Semibold 14，居中）：按产品表原文，与色卡一一对应
- 注脚（Regular 12.5）：`Farben können je nach Bildschirm leicht abweichen.`

### 05 尺码表
- 标题 `Größentabelle`（Black 54），副标 `Alle Maße in cm – gemessen am liegenden Produkt.`
- 表头 6 列（Semibold 15 / 小字 12）：`Etiketten-/größe`、`Alter`、`Bundweite /cm`、`Hüftumfang /cm`、`Länge /cm`、`Gewicht /ca.`
- 行字号 19.5 / 16.5：`120 | 5–6 J. | 46 | 75 | 82 | 275 g` … `170 | 14–15 J. | 64 | 98 | 100 | 330 g`
- 数据只取产品表 `尺码表` 列 + `重量(g)`；**不写身高区间、不写洗涤温度**
- 注脚：`Bundweite = halber Umfang, flach gemessen. Gewicht laut Hersteller.`

---

## 4. 字号 / 落影 / 配色（v12 → v13 用户调大后的口径）

用户反馈过"文字太小、不够立体、小的看不清"→ 全局放大并全部加柔和落影：

| 元素 | 字体 | 字号 | 落影 (dy, alpha, blur) |
| --- | --- | --- | --- |
| 01 眉标 | Segoe UI Semibold | 15 | (1.5, 55, 2.0) |
| 01 主标题 | Arial Black | 76（自动缩到 ≤470 宽） | (6.0, 128, 3.6) ink (20,16,10) |
| 01 副标 | Segoe UI Bold | 38 | (4.0, 105, 2.6) |
| 01 正文 | Segoe UI Regular | 17 | (1.5, 48, 2.0) |
| 01 参数行 | Segoe UI Semibold | 13 | (1.2, 40, 1.5) |
| 02 组标题 | Black 52 / Bold 36 | — | (4.5, 95, 3.5) |
| 02 列标题 | Segoe UI Bold | 23 | (3.0, 88, 2.2) |
| 02 列正文 | Segoe UI Regular | 16 | (1.5, 42, 2.0) |
| 03 标题白字 | Arial Black | 54 | (4.0, 165, 4.0) ink (10,12,8) |
| 03 正文白字 | Segoe UI Regular | 15 | (2.0, 140, 2.5) |
| 04 标题 / 副标 / 色名 / 注脚 | 同款式 | 48 / 15.5 / 14 / 12.5 | 标题 (4.5, 95, 3.5)，小字 (1.2, 38, 1.5) |
| 05 标题 / 副标 / 表头 / 行 / 注脚 | 同款式 | 54 / 14.5 / 15+12 / 19.5+16.5 / 12.5 | 标题 (4.5, 88, 3.5)，副标 (1.2, 40, 1.5) |

- 字体文件（Windows）：`ariblk.ttf` / `segoeuib.ttf` / `seguisb.ttf` / `segoeui.ttf`
- 主色：`INK (22,22,22)`，橙线 `ORANGE (240,160,60)`，表头深橄榄 `(45,58,44)`，隔行 `(244,245,240)`
- 所有图片内部按 3× 超采样（NR=3）再缩回 970 宽，小字不发虚
- 尺寸坐标方法见 `scene_studio.py` 的 `m01..m05`，不要靠肉眼改到溢出

---

## 5. campaign.json（scene_studio.py 输入）

完整示例：`references/campaign.example.json`（v13 工装裤真实数据）。字段：

```
out / plates            输出目录、素材目录（绝对路径）
hero / band / blur / cutout   素材文件名（缺省 hero_run.jpg / band_run2.jpg / sport_blur.jpg / hero_cut.png）
m01 {eyebrow, title, subtitle, body[2], meta}
m02 {title, title_tail, cols[3]{img, head, body[2]}}
m03 {line1, line2, body[2]}
m04 {title, title_tail, subtitle, footnote, colors[8]{name, file}}
m05 {title, subtitle, cols[6][2], widths[6], rows[6][6], footnote}
```

运行（Python 需要 Pillow + numpy）：
```
python scripts/scene_studio.py campaign.json
python scripts/scene_studio.py campaign.json --out "D:\...\成品_v14"
```
输出 01–05.jpg + `_preview.jpg`，单张 90–180 KB，远低于 2 MB。

---

## 6. 从 ERP 表到开跑

1. `python scripts/read_product_table.py <product.xlsx> --parent <父SKU> --out profile.json`
   - 得到标题、亮点、五点、材质、每色 link1/link2、尺码行（Waist/Hip/Length/Leg opening + 对应重量）
   - 缺链接会在 warnings 里列出来
2. 每色下载 `link2` → 8 张白底色卡（按颜色名存 `plates/colors/<名>.jpg`）
3. 下载 `link1`（主推色）→ `plates/_probe/link1.jpg`，看详情图：
   - 找「Side Pockets / Flap Cargo Pockets / Waffle / Drawstring」等实拍格，裁 750×750 → `trio_*.jpg`
   - 白底主图作为 `hero_run` / `band_run2` 参考图上传
4. 生成 `hero_run.jpg`、`band_run2.jpg`，文生图生成 `sport_blur.jpg`
5. 抠 `hero_cut.png`
6. 写 `campaign.json`，跑 `scene_studio.py`
7. 目检 5 张 + `_preview.jpg`：
   - 人物穿戴是否是本品（色、口袋、抽绳）
   - 图内德文逐字读一遍（拼写、破折号、变音符）
   - 标题不压人脸、不溢出画布
   - 颜色名与色卡对应
   - 尺码表数字与产品表逐项一致
8. 交付：5 张 jpg + `_preview.jpg` + `说明.md` + `A+图内文案.md`（逐字德文原文 + 中文对照，便于复制到后台）

---

## 7. 用户明确否决过的做法（别再犯）

- 纯 PIL 拼图无场景；纸面海报 / Impact 风；纯白底竞品风；暖渐变纯色底
- 只换背景、产品图不参与场景（"不觉得违和吗"）→ 必须真人穿产品在场景里
- AI 画口袋微距（容易画成后袋/结构不对）→ 用真实实拍裁切
- 单独一屏面料微距 → 删
- 字太小、无立体感 → 用上表大字号 + 落影
- 写没有依据的卖点（如"Waffel-Cargo"、身高区间、后袋）
- 服装类**主图**必须纯白底且不能叠任何文字——这条只管主图，A+ 图文不受限