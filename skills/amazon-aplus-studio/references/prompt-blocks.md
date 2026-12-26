# Prompt 积木：两把锁 + 四个模板

prompt 永远是四段拼接，顺序不变：

```
[模块模板] + [产品身份锁] + [活动风格锁] + [无字要求 + 留白位置]
```

模型对"最前面的模块意图"和"最后面的约束"最敏感，所以模块写在头、无字要求写在尾。
**默认不往图里写字**：文字交给 `render_type.py` / `compose_grid.py` / `render_spec.py` 排，
字距、层级、基线才可控，改文案也不用重生成（系统见 `type-system.md`）。

## 一、产品身份锁

先看图写，写完和原图逐条对一遍。原则：**只描述能看见的**。

```text
产品身份锁（不得更改）：
- 品类与版型：男童华夫格针织长裤，宽松直筒，松紧腰，裤长至脚踝
- 颜色与工艺：军绿（#5A6B4A）华夫格织纹，腰头白色扁平棉绳
- 部件：两侧插袋，裤脚罗纹收口，无后袋
- 标识：无 logo，无印花，无吊牌
- 不得出现：拉链、翻盖袋、加绒、成人比例模特、任何未要求的文字
```

写锁的三个技巧：

- **量化替代形容词**："裤脚距画面底边留 5%"比"全身入画"有效十倍
- **写死反面**："无 logo"要单独列，否则模型爱送一个假标
- **比例优先**：先说"宽松直筒"，再说细节；只写细节，模型会把裤腿画细

## 二、活动风格锁

六个槽位，一次定死，六张共用：

```text
活动风格锁：
色板 #F2EDE4 米白 / #5A6B4A 军绿 / #2E2A26 深棕
光线 45° 侧逆光，柔和长投影，无高光过曝
背景 浅米灰墙面 + 浅木地板，干净真实居家，无道具堆积
字体 几何无衬线，标题粗体、字距略开，深棕或米白
镜头 50mm 平视，浅景深，产品在中景
氛围 克制的温暖日常，不摆拍、不广告腔
```

配色推导：产品主色当强调色，背景取主色的互补低饱和版，文字用最深的那一阶。深浅对比不够就换背景，别改产品色。

### 默认走「编辑风」，不要走「样机风」

纯墙 + 居中站姿 + 无衬线粗标题 = 一眼看出的样机图，用户会嫌"朴素"。同一张照片，换成下面这套就贵一档：

| 维度 | 样机风（别用） | 编辑风（默认） |
|---|---|---|
| 场景 | 空白墙、无道具 | 灰泥墙 + 亚麻窗帘 + 橡木地板 + 窗格斜切光条 + 空气微尘 |
| 人物 | 正面居中站直、看镜头 | 侧身、手插兜、重心在单腿、望向光、不看镜头、低机位微仰 |
| 版式 | 一句粗体标题居中 | 超大字距小眉标 + 高对比衬线大标题 + 60px 1px 细横线，全部左对齐 |
| 色调 | 平光、正白 | Portra 胶片味、暖高光冷阴影、细腻颗粒、浅景深 |
| 深色模块 | 浅色卡片墙 | 深棕黑 #211D19 哑光墙 + 米白字 + 细线，面料才是主角 |

编辑风风格锁模板：

```text
活动风格锁（编辑风）：
色板 #EDE6DA 米白 / #6B7A52 军绿 / #211D19 深棕黑
光线 亚麻窗帘过滤的斜切日光，墙上有窗格光条，柔和不硬
背景 灰泥墙 + 浅橡木地板，仅一株绿植虚影，无其他道具
字体 眉标极小号、超大字距、全大写无衬线；标题大号高对比衬线体；标题下 60px 宽 1px 细横线
镜头 35mm，腰高机位微仰，浅景深，Portra 色调，细腻颗粒
氛围 克制的温暖日常，不摆拍
```

版式三件套一起写，缺一个就回到样机感（**这三件事只写进 prompt 当构图约束，实际排版由脚本完成**）：

```text
版式：左侧三分之一保持干净墙面（不放道具、不站人），供后期排字；
光条与人物主体落在中右侧；深色模块底色 #211D19，照片边缘干净无渐变蒙版。
```

## 三、四个模块模板

### 01 Header（970×600，横版）

```text
亚马逊 A+ 首屏视觉，横版 970×600。
画面：<男孩侧身站在窗边，自然光从左侧来，全身入画，裤腰上沿距画面顶 8%，裤脚距画面底 6%>
左侧 40% 保持干净墙面（人物与光条都在中右侧），供后期排字。
[产品身份锁] [活动风格锁]
画面中不得出现任何文字、字母、数字、标签、水印或 logo。
```

### 02 三格卖点（3×300×300 或合成 970×600）

```text
亚马逊 A+ 三格卖点图，三格等大、同一背景与光线，深色哑光底 #211D19。
每格一个主体特写：<腰头抽绳> / <侧插袋> / <华夫格面料微距>；格与格之间留干净的深色间隙。
每格照片占满该格、边缘干净，不要在图里加标题、编号或说明文字。
[产品身份锁] [活动风格锁]
画面中不得出现任何文字、字母、数字、标签、水印或 logo。
```

### 03 场景横幅（970×300，横长条）

```text
亚马逊 A+ 场景横幅，横长条 970×300，浅景深。
画面：<孩子背身走向街道深处，裤腿自然垂下>，左侧 30% 干净石墙放标题。
[产品身份锁] [活动风格锁]
画面中不得出现任何文字、字母、数字、标签、水印或 logo。
```

### 04 四格细节（4×220×220 或合成 970×300 横排）

```text
亚马逊 A+ 四格细节图，四块等大方图横排，微距质感，深色底衬托面料。
每格唯一主体：<华夫格织纹> / <腰头抽绳> / <侧缝双道针脚> / <裤脚罗纹>
不要出现完整人物、不要出现其他衣物、不要出现白底图那种平铺。
[产品身份锁] [活动风格锁]
画面中不得出现任何文字、字母、数字、标签、水印或 logo。
```

## 四、负面清单（每次都带）

```text
禁止：价格、折扣、促销语、运费承诺、星级评分、用户评语、认证或奖项徽章、
竞品品牌与 logo、二维码、水印、边框、emoji、中文、任何未列出的文字、
多余的手指、扭曲的肢体、模糊的产品主体。
```

## 五、失败重试话术

| 症状 | 加进 prompt 的话 |
|---|---|
| 产品被换掉 | 「产品必须与参考图完全一致：同颜色、同版型、同部件。只允许改环境与光线。」 |
| 文字拼错 | 「文字必须与引号内容逐字一致，包括变音符号（ä ö ü ß），不得改写、不得缩写、不得补充。」 |
| 标题断行难看 | 「标题分两行，第一行「X」，第二行「Y」，不在其他位置换行。」 |
| 文字压在产品上 | 「文字只出现在<左上>干净区域，不得覆盖产品主体。」 |
| 像贴图、不像实拍 | 「真实室内自然光摄影，柔和阴影，轻微景深，不要平面拼贴感、不要渐变蒙版。」 |
| 产品被裁 | 「产品完整入画：<部位>距画面顶 8%，<部位>距画面底 6%，左右各留 10%。」 |
| 画面太花 | 「背景留白 ≥45%，不放任何道具，只有墙面与地面。」 |
| 太像样机图、不够贵 | 换编辑风风格锁（见第二节）；"正面居中、看镜头"改成"侧身、手插兜、望向光"，加亚麻帘与光条 |
| 生成比例与目标差得多，切头切脚 | 生成尺寸贴近目标：970×600 → 1536×944；970×300 → 1536×480。裁切只允许切左右；真要补宽用墙面横向延伸（拉伸右缘 24px + 窄幅羽化），不要镜像 |
| 标签与画面对不上 | 标签是承诺：写 `SAUBERE NÄHTE` 就必须出现双道针脚；写不出就换标签，不许拿褶皱冒充走线 |

## 六、文字：默认脚本排，模型写字只作兜底

**默认路线**

1. prompt 结尾写死「画面中不得出现任何文字、字母、数字、标签、水印或 logo」，同时给留白位置
2. 生成 → `fit_modules.py` 裁到目标像素
3. `render_type.py` 排字（照片类模块）/ `compose_grid.py` 拼格排队（多格模块）/ `render_spec.py --editorial` 出参数页
4. 排字前先测文字区亮度再定深浅色，别让字压在亮帘或暗墙上"消失"

**兜底路线**（只有客户硬要模型随图文字、或极小面积嵌字时才用）

同一张图连错两次字，就说明这张不适合模型直出，回到默认路线。

---

## 网络通行提示词结构（2026-12 整理，可直接套）

三种被反复验证的写法，按可靠性排序：**只生成环境、产品靠合成 > 无字底图 + 脚本排字（我们的做法）> 让模型直接出带字信息图**。不要把 5–7 个模块塞进一条 prompt。

### 结构 1 · 亚马逊官方 Gen AI 公式

`主体描述 + 背景环境 + 细节元素 + 风格调性 + 主题`

配套 6 条写作纪律：用描述性陈述不用祈使句；短句；用形容词交代氛围；**只写正向，不写"不要有 X"**；多换说法反复试；每轮都是独立生成，改图要把完整信息重写。

### 结构 2 · 电商五层

`图片类型 → 材质级主体描述 → 场景与语境 → 镜头/光线参数 → 情绪与品牌调性`

### 结构 3 · 参考图编辑四段

`Subject + Task + Preserve（形状/比例/颜色/标签/缝线逐项点名）+ Output（比例、留白位、no text）`

`Preserve` 是抑制产品漂移最有效的一句。

### 六个模块模板（英文出图，德文脚本排字）

**A. 970×600 首屏**
```
Photorealistic lifestyle photograph for an Amazon A+ hero module.
A child aged 6-10 wearing [garment color + type] stands in a warm beige plaster room,
one hand in the pocket, relaxed posture. Soft afternoon sunlight from a window on the right
casts long diagonal light patches on the wall. Large clean empty wall area on the LEFT third
for headline text. [Fabric] texture clearly visible, correct length to the ankle.
Shot on 85mm, f/2.8, eye-level, warm neutral palette. Absolutely no text, letters, numbers,
labels, logos or watermarks. Wide horizontal composition, 970x600.
```

**B. 970×300 场景条**
```
Cinematic wide lifestyle banner 970x300. A boy seen from behind walking down a narrow
European old-town street, [garment] visible from waist down, stone facades both sides,
soft morning haze, shallow depth of field. Subject on the RIGHT third, clean wall on the LEFT
for a two-line headline. Muted olive-sage and warm stone palette, 35mm, f/4.
No text, no readable signage, no logos, no watermark.
```

**C. 三/四格细节（一次生成全部格子，否则色温必飘）**
```
Four macro product photographs arranged as a 2x2 grid with even gutters on a neutral seamless
background, each cell one detail: 1) waffle knit texture, raking side light 2) drawstring bow at
waistband 3) flat pocket seam 4) ribbed elastic waistband. Consistent light from upper left in
all cells, same color temperature, macro lens f/5.6. No text, no labels, no watermark.
```

**D. 材质故事**

```
Premium still life of [garment] fabric folded on pale linen, small ceramic dish and dried
eucalyptus beside it, soft window light from the left, warm off-white palette, weave at 45°,
shallow depth at the back. Editorial catalogue, 85mm f/2.8. No text, no logos.
```

**E. 白底主图（合规）**

```
Product-only photo of [garment] on pure white (RGB 255,255,255), fills ~85% of square frame,
centered, even shadow-free studio lighting, accurate color, no props, no text, no watermark.
```

**F. 参数页底图**

```
Clean minimal layout background, 970x600, warm off-white paper (#F4EEE4), thin hairline dividers,
empty left column for text, full-height product photo column on the right, no text, no icons.
```

### 用的时候记四条

1. 英文出图、德文排字；模型对 ä/ö/ü/ß 与长复合词不可靠
2. 一套图共用同一段"风格尾巴"（镜头、光线方向、色板、no text），这是最省事的一致性手段
3. 产品身份锁写在最前：颜色（Armeegrün）、款式（直筒/抽绳/侧插袋）、材质（Waffelstrick）、长度（到脚踝）
4. 留白位必须写进 prompt（LEFT third / RIGHT third），否则字没地方放

### 实操补记（2026-12 华夫格长裤 v5）

- **面料肌理必须在 prompt 里点名反面**：只写 "waffle knit" 模型常给平纹或灯芯绒。实测有效写法是 `The fabric MUST show a clearly visible waffle-grid knit texture (small square cells), especially at thigh and knee, NOT plain or corduroy-like`，加上这一句后网格才出来。
- **留白位要写"三分之二"而不是"三分之一"**：写 LEFT two-thirds 时人物才会真正让到右边，留出排两行大字的整片墙。
- **亮墙要换深墨字**：底图墙面亮度 >150 时改用 `#2A241E` + 橄榄 `#6E7A56` 副行；米白字在亮墙上会糊。
- **浅色照片压不住字时用 `poster.py` 的 `scrim` 图层**：单侧渐变压暗，`{"type":"scrim","box":[0,0,0.66,1],"dir":"right","color":"#161310","alpha":[148,0]}`。alpha 首端 140–165、宽度 0.55–0.66 比较自然，超过 0.7 会看出明显的竖条。
