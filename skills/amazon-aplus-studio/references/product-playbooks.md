# 产品信息 → 拍摄/排版计划（通用决策手册）

**一句话原则**：先读产品事实（profile.json），再决定「这个产品该在什么真实场景里、给谁用、拍哪三个卖点、有没有颜色阵列/尺码表」，最后写文案和 campaign.json。版式样式（大字、落影、暖底、橙线）是全品类统一的；**模块内容、场景、文案全部随产品变**。

---

## 1. 先跑数据

```bash
python scripts/read_product_table.py product_xxx.xlsx --parent <父SKU> --out profile.json
python scripts/make_plan.py profile.json --main-color <主推色> --out plan.json
```

`plan.json` 会给出：`archetype`（品类原型）、`playbook.scene`（拍什么）、`features`（五点拆出的标题+首句）、`recommended_modules`、`table`（尺码表或参数表）、`colors`、`warnings`、`prompt_outline`。

**Agent 必须自己核对的事实**：
- 产品实物长什么样：看产品表内嵌图 / `代理链接 1` 白底主图；英文标题和五点不能替代目检
- 卖点与实物矛盾时以实物为准（例：没有后袋就不写后袋；口袋是大腿翻盖还是侧插袋要看清）
- 缺素材/缺颜色（warnings）要补链接或明确标出，不能假装齐全

---

## 2. 品类原型 → 场景配方（`plan.playbook`）

| archetype | 典型品 | 首屏拍什么 | 横幅拍什么 | 第三列/细节主角 |
| --- | --- | --- | --- | --- |
| `apparel_kids` | 男童裤、卫衣、外套 | 7–9 岁儿童穿本品在室外球场/跑道奔跑，全身入画，左侧留白 | 同场景跑道宽幅，人物偏右 | 面料 / 腰头抽绳 / 口袋（真实实拍） |
| `apparel_adult` | 成人裤、上衣、外套 | 成人模特街头/公园自然行走或运动 | 同场景宽幅 | 面料 / 版型 / 做工五金 |
| `headwear_accessory` | 帽、围巾、手套、背包、围裙式配饰 | 儿童或成人佩戴本品半身特写，产品占主体 | 同场景宽幅 | 面料 / 车线 / 扣具/帽檐 |
| `kitchen` | 围裙、厨房小物 | 成人在明亮厨房系着/使用本品 | 厨房台面宽幅 | 防水面料 / 口袋尺寸 / 绑带 |
| `home` | 抱枕、毯、灯、收纳 | 真实客厅/卧室，使用中 | 同空间宽幅 | 材质 / 做工 / 配件 |
| `pet` | 猫投影仪、猫窝、玩具 | 猫/狗在客厅与产品互动 | 客厅宽幅 | 效果 / 材质 / 尺寸 |
| `electronics` | 小电器、灯具、配件 | 桌面/客厅，产品开机使用中 | 同场景宽幅 | 接口 / 功能 / 配件 |
| `toy` | 拼图、积木、玩具 | 儿童在儿童房玩本品 | 同场景宽幅 | 材质 / 零件 / 尺寸 |
| `generic` | 其他 | 手部入镜或产品使用中特写 | 同场景宽幅 | 材质 / 结构 / 尺寸对比 |

`make_plan.py` 的规则只基于德语关键词粗分；**如果品类识别不对，以你自己读到的产品事实为准**，直接手写 `plan.json` 或改 `make_plan.py` 的 `ARCHETYPES`。

### 场景生成硬规则（所有品类通用）
- 产品必须**参与场景**：人穿着 / 手在操作 / 宠物在互动，不是把白底图贴在空镜上（用户明确说过"很违和"）
- 首屏构图：主体在右半，**左侧 55% 干净留白**（浅色/虚化）给文字；全身/全物入画、头顶留天空、脚下/底部完整
- 横幅构图：宽幅 ~2.35:1，产品偏右、左侧留空；脚本会在左侧压暗 + 白字
- 生成 prompt 必须带**产品身份锁**（颜色、材质纹理、部件位置、数量；无后袋就写 no back pockets；无 logo 就写 no logo）
- 生成 prompt 末尾写死：`画面中不得出现任何文字、字母、水印或 logo`
- 参考图：本品白底实拍（`代理链接 1` 上传成 URL）；一套图只用同一张参考图
- 生成后目检：产品是否被换色/换结构、人物手脚、头脚有没有被裁；错了只重生成那一张
- **细节特写永远用真实实拍裁切**（`代理链接 1` 详情图里的细节格），不让 AI 画口袋/接口/五金
- 非服装没有"人物穿着"时，用"手在操作/产品在运行/宠物在互动"制造真实使用感（例：猫咪投影仪 → 猫在客厅追墙上光斑）

---

## 3. 模块选择（由数据决定，不固定 5 张）

| 模块 type | 尺寸 | 什么时候出 | 关键字段 |
| --- | --- | --- | --- |
| `hero` | 970×600 | **必出**（第 1 张） | bg 场景图；eyebrow/title/subtitle/body[2]/meta |
| `trio` | 970×600 | **必出**（3 个主卖点；也可 2 列或 4 列） | title/title_tail；cols[2–4]{img, head, body[2]} |
| `banner` | 970×300 | **必出**（场景/场合横幅） | bg；line1/line2；body[2] |
| `colors` | 970×600 | 有 ≥3 个颜色/款式才出（2–6 列自动排，4 个=单排，8 个=4×2） | items[{name,file}]；title 不写自动生成「Acht Farben」式标题 |
| `table` | 970×600 | 有尺码表 → `Größentabelle`；没有尺码表但有材质/重量/规格 → `Produktdetails` 参数表 | title/subtitle；cols（可为 ["主词","单位"]）；rows；可选 image 透明抠图 |

`recommended_modules` 决定顺序；渲染器按 `modules` 数组顺序编号 `01.jpg`、`02.jpg`…，数量 3–6 张都可以。常见组合：
- 服装有尺码有 8 色：`hero, trio, banner, colors, table`（5 张，即 v12/v13 定稿）
- 小件配饰只有 2–3 色且有尺码：`hero, trio, banner, table`
- 单色家居/电子无尺码：`hero, trio, banner, table(Produktdetails)`（4 张）
- 颜色很多但没有可用参数表：`hero, trio, banner, colors`（4 张）

**不要为了凑数出空模块**；也不要回到已否决的面料微距单屏 / 四格细节 / 对比图。

---

## 4. 文案规则（德语，德国站）

- 只写产品表里有的东西：`德语标题` / `德语亮点` / `五点1–5` / `尺码表` / 材质成分。不新增卖点、不造词（可自造复合词但语义必须来自事实）
- 五点是长句，必须压缩：三列每列 = 标题（≤ 16 字母）+ 两行说明（每行 ≤ 34 字符）
- 首屏：
  - 眉标：`<受众> · <品类/系列> · <尺码段>`，例 `JUNGEN · CARGO · 120–170`
  - 主标题：Arial Black 76，≤ 470 宽；用短词或复合词，例 `Waffelweich`、`Bewegungsfrei`、`Küchenliebe`
  - 副标：`<品类> für Jungen/Damen/Herren` 或 `<品类>`，38 号 Bold
  - 正文两行：从五点第 1 条 + 亮点提炼，两行各 ≤ 46 字符
  - 参数行：`<触感> · <结构/口袋> · <颜色数/尺码>`，如 `WEICH · CARGO-TASCHEN · 8 FARBEN`
- 横幅：两行大白字（动感/场景收益），下面两行小说明
- 颜色阵列：标题 `Acht Farben, ein Schnitt.` 类；色名严格照产品表原文
- 表格：表头与数字来自产品表；**不写没有依据的身高区间、洗涤温度、认证**
- 标题不写尺寸；尺寸只放亮点/尺码表；标题与亮点少用标点
- 不出现：价格、折扣、星级、评价、认证徽章、竞品品牌、二维码、水印、中文、emoji
- 图内文字一律脚本排（AI 只出无字底图）；字体层级/落影用统一的 house style

---

## 5. 统一视觉 house style（所有品类共用）

- 主色 `INK (22,22,22)`，强调色橙 `(240,160,60)`（可在 campaign.json `accent` 换），暖调底
- 标题 Arial Black 48–76 + 柔和落影 `(dy, alpha, blur)`；正文 Segoe UI 15–17 + 轻落影；小字不低于 12.5
- 2×/3× 超采样（NR=3）再缩到 970 宽
- 首屏左白雾 `xscrim`；横幅左压暗 132→0；三列白卡 250px；表格深橄榄表头 `(45,58,44)` + 隔行 `(244,245,240)`
- 字号、坐标、落影已写在 `scripts/aplus_studio.py` 的模块里，不需要每次重调；要调只改脚本常量，或换模块参数（列数/颜色数/表格宽度自动适配）

---

## 6. 两个非服装走查示例（写 campaign 时照着套）

### 例 A：厨房围裙（6 色，有参数无尺码）
- archetype `kitchen`；主推色选最上镜的一色
- 01 hero：妈妈在明亮厨房系着围裙切菜，右侧人物，左侧留白；眉标 `DAMEN · SCHÜRZE · EINHEITSGRÖSSE`，标题自造复合词，副标 `Küchenschürze für Damen`，正文来自五点（防水/大口袋/可调节）
- 02 trio 三列：`Wasserabweisend`（防水面料实拍）/ `Grosse Taschen`（口袋实拍）/ `Verstellbar`（绑带实拍）
- 03 banner：厨房台面宽幅，`Bleib sauber` / `Den ganzen Tag`，一句使用场景
- 04 colors：6 色 → 自动 4 列 2 行（第二行 2 个）
- 05 table → `Produktdetails`（无尺码）：Merkmal/Detail 两列：Material、Zusammensetzung、Gewicht、Farben、Größe；无透明抠图则整幅居中，或放一张抠好的围裙图
- 场景生成参考：参考围裙白底主图，锁颜色/口袋位置/绑带/长度

### 例 B：猫咪投影仪（单色/两色，无尺码）
- archetype `pet`
- 01 hero：猫在温馨客厅追墙上的光斑/看到投影，产品在画面右侧桌面；眉标 `KATZEN · PROJEKTOR`；标题写效果（如 `Lichtspass`），副标 `Katzenprojektor`
- 02 trio：`LED-Licht`（投影效果实拍）/ `Einfach einstellen`（支架/旋钮实拍）/ `Sicher & leise`（只写五点里有的）
- 03 banner：客厅宽幅，猫偏右
- 04 若只有 1 色 → 跳过 colors；改用 4 张？不加空模块，4 张：hero/trio/banner/table
- 05 table → `Produktdetails`：Material、Größe、Gewicht、Lieferumfang（只写五点里明确列的配件）、Stromversorgung

---

## 7. 通用自检清单

- [ ] 每个模块的文案都能在产品表里找到出处
- [ ] 场景图里产品结构/颜色与白底主图一致（对白底图并排看）
- [ ] 细节特写是实拍裁切，不是 AI 生成
- [ ] 颜色名 ↔ 色卡对应；数量与 `colors` 一致
- [ ] 表格数字与 profile 逐项一致；没有编造字段
- [ ] 张数按数据来的（3–6 张），每张都有存在意义
- [ ] 尺寸 970×600 / 970×300，RGB，单张 <2 MB
- [ ] 文案里无价格、无认证、无竞品、无中文
- [ ] 多父体表：每个父体单独 profile → plan → campaign → 成品目录，不共用文案