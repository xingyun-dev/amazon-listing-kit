---
name: amazon-de-competitor-keywords
description: 写亚马逊德国站 Listing 之前，先从前台竞品里挖关键词并产出竞品词表：按品类词在 amazon.de 搜索、抓 ASIN/标题/五点、统计单词·双词·三词长尾、补齐搜索下拉长尾（尺码型/图案型/材质型/颜色型），输出「竞品清单 + 关键词表 + 长尾词表」三张表，供 amazon-de-listing-copy 取词。当用户说"参考竞品写标题""先挖关键词再写文案""这批产品没有竞品词表""竞品词表怎么来的"，或 pipeline 走到文案步但手上还没有竞品表时使用。
---

# 亚马逊德国站竞品关键词挖掘

产出物只有一个用途：让 `amazon-de-listing-copy` 有词可挑。**不是**抄竞品文案——只借词与排序，不借参数。写完交给文案步，文案步自己再按产品事实改写。

## 0. 先过闸门，再判断要不要跑

**只在独立使用本 skill 时问一次**；走 flash 主流程第 4 步时不要在此再弹一次提问——口径「取词.分叉点」已经规定提问时机是「每类 6–10 个德语种子词出完后，先问走 A 还是 B」。

- `我自己有，关键词表 / 竞品 listing 一起给你`
- `你帮我在浏览器前台抓（我跑本 skill 的四路取词）` ← 独立调用时默认
- `我自己用卖家精灵反查后，把词表给你`
- `不用了，直接下一步`

> **口径依据（别再引已删的步骤）**：flash `config/口径.yaml`「取词」段——旧的「3.5 取词闸门四选一」2026-12-14 已整段删除，取词并入第 4 步由 `amazon-de-listing-copy-v2` 一次完成。整链里的两条路线是：**路线 A＝用户自己反查、词表回传**（有月搜索量，整链推荐默认）；**路线 B＝我方自采 amazon.de 联想词建池**（省事但无月搜索量）。本 skill 的「前台四路」就是路线 B 的自采变体（仅在独立调用本 skill 且用户未提供词表时作为默认动作），两者不要混叫。「不推荐 ASIN」= 不默认去 amazon.de 实搜、不推荐竞品 ASIN（2026-12-16 用户已取消），反查由用户自己在卖家精灵悬浮球完成，我方只出 ASIN 清单 + 合并去重。

用户没选、没回、只说了别的 → **默认按第 2 项前台抓**，继续跑，不追问第二遍。已有同品类词表且未跨月、参数没变 → 直接复用，不问。

| 情况 | 动作 |
|---|---|
| 用户自带关键词表 / 竞品 listing 表 / 截图 / ASIN 清单 | 直接用，补一步词频统计，不重新搜；只给关键词清单就跳过词频，直接产出 |
| 默认前台抓（或手上没有竞品表且要写标题/亮点/五点） | 跑本 skill 四路，出三张表 |
| 用户自己用卖家精灵反查（口径路线 A） | **不跑本 skill 的前台四路**；按用户回传的反查表走 `amazon-de-250-words-backfill` 的合并去重与打包；按表头找「产品名称」列定品类，每品类挑 4–6 个竞品 ASIN 合并去重；反查失败/插件没登录 → 停下告知，不降级成前台抓 |
| 不用了 / 只是改现有文案的一两个词 | 不跑；后者直接查已有 `<SKU>_竞品关键词.xlsx`；明确说本批不需要词表时，告知文案只用品类头词与本产品参数 |

同一品类一批产品（如 5 款童卫衣）**共用一份词表**，不要一个 SKU 搜一遍；同品类不同季节/结构（拉链款 vs 套头款）另加一份。

## 1. 取词四路（按可靠性排序）

**① 前台搜索结果页（拿 ASIN + 标题 + 评分）**

用 bu 浏览器（独立浏览器，语法见 `browser-use-automation` skill）打开 `https://www.amazon.de/s?k=<品类词>`，等加载完再取 DOM：

```js
[...document.querySelectorAll('div[data-asin]')]
  .filter(d => d.getAttribute('data-asin'))
  .slice(0, 30)
  .map(d => { const h = d.querySelector('h2'); return { asin: d.getAttribute('data-asin'),
     title: h ? h.textContent.trim() : '', text: d.innerText.slice(0, 200) }; })
```

品类词给 **3–6 组**、彼此错开：`kapuzenpullover mädchen` / `mädchen sweatshirt` / `hoodie mädchen` / `kapuzenjacke mädchen` / `mädchen pullover glitzer`。每组取前 10–15 个，挑 10–12 个进入下一路（同一品牌多链接只留一条）。

**② 商品页（拿完整五点）**

`https://www.amazon.de/dp/<ASIN>` → 等加载 → 取：

```js
const t = document.querySelector('#productTitle');
// 五点：新版页面 #feature-bullets 常为空，必须按区块标题定位后回退
const sec = [...document.querySelectorAll('h2,h3,.a-text-bold')]
  .find(e => /Info zu diesem Artikel|Produktbeschreibung|Über diesen Artikel/i.test(e.textContent));
const box = sec ? sec.closest('div').parentElement : document;
({ title: t && t.textContent.trim(),
   bullets: [...box.querySelectorAll('li')].map(li => li.innerText.trim()).filter(s => s.length > 20).slice(0, 6) })
```

取不到就退到 `#productOverview_feature_div` 的表格行（参数区）当补充，别空手。

**③ 搜索下拉长尾（最省事的真实长尾来源）**

本地 `requests` 直连会被 503，**必须走 bu 浏览器的 http_get**：

```
https://completion.amazon.de/api/2017/suggestions
  ?mid=A1PA6795UKMFR9&alias=aps&prefix=<url编码的词>&event=onKeyPress&limit=11
```

返回 `suggestions[]` 全是德国买家的真实补全词。对 5–8 个 seed 各拉一次（`kapuzenpullover mädchen`、`mädchen sweatshirt`、`hoodie mädchen`、`kapuzenjacke mädchen`、`<图案词> pullover mädchen`、`<材质词> bluse damen`），seed 里再挂一次尺码（`... 140`）能翻出更多。

**④ 第三方词工具（卖家精灵 / ABA）**：能用就用（月搜索量、竞品数），但登录态在用户自己的 Chrome 里，bu 浏览器没有 cookie —— 拿不到就别硬钻，前 3 路已够写文案。

## 2. 语料落盘格式

```json
{"items": [{"asin": "B0XXXXXXX", "title": "...", "bullets": ["...", "...", "...", "...", "..."]}]}
```

一家一个对象，**原句原样存**，不改写、不翻译、不截断五点。

## 3. 词频统计

```bash
python3 scripts/analyze_keywords.py --corpus 竞品语料.json --out 关键词表.csv \
    --top 200 --min-docs 2 --max-gram 3
```

输出列：类型（单词/双词/三词）/ 关键词 / 出现竞品数 / 总次数 / 建议位置 / 备注。

口径三条，写死不改：

- **按「出现竞品数」排，不按总次数**——同一条五点里堆同一个词会让总次数虚高，家数才代表共识。
- **`--min-docs 2`**：只出现 1 家的词是那家的个人写法，不是品类共识。
- **品牌词自动标「品牌词·禁用」**（nike/adidas/tommy/marco polo 等）：竞品品牌写进后台 Search Terms 有侵权风险，写进标题会被判误导。`--brands` 可追加。

## 4. 长尾词表（跟单词表分开，因为落点不同）

长尾**不进标题**——标题只有 65–75 字符，塞 1–2 个头词就满了。按类型分落到不同位置：

| 类型 | 例 | 落点 |
|---|---|---|
| 尺码型 | `kapuzenpullover mädchen 140` / `mädchen sweatshirt 158` | **五点尺码段 + 后台 Search Terms**（德国妈妈按尺码搜，这一排每档都有独立下拉） |
| 图案型 | `pullover mädchen glitzer engel flügel hoodie` | 标题副词（1 个）或亮点，其余进五点/ST |
| 材质型 | `kapuzenpullover mädchen baumwolle` | 标题材质段，**只有本产品真是该材质才能用** |
| 颜色型 | `samt bluse damen schwarz` | 后台 ST；标题最多带主推色 |
| 场景型 | `... herbst winter` / `... schule` | 标题尾词或五点场景段 |
| 结构型 | `... mit reißverschluss` / `... mit taschen` | 标题副词，**结构必须真有** |

表里每行带「来源（下拉/语料）+ 竞品覆盖家数 + 适用产品 + 建议位置」，让别人一眼能用。

## 5. 三张表交付结构

一个 xlsx，三 sheet：

1. `竞品清单`：ASIN / 标题 / 评分 / 评论数 / 价格 / 形态备注 / 是否参考；
2. `关键词表`：第 3 步的词频 CSV；
3. `长尾词表`：第 4 步，列 = 长尾词 / 类型 / 来源 / 竞品覆盖(家) / 适用产品 / 建议位置。

命名与落点：中间语料、CSV 放 `工作\`；交付件 `交付\竞品关键词_<品类>.xlsx` 或 `<主SKU>_竞品关键词.xlsx`（一个 SKU 单独做时）。跟 pipeline 的交接就是这份 xlsx —— 文案步读它取词，不再重新搜。

## 6. 交付时必须说明的几句话

- 这批竞品**评论数多少**（9 / 26 / 36 条那种）→ 词频可参考，**销量不可据此判断**，别说"这词能爆"；
- 哪些词**本产品参数不支持**（竞品写 100 % Baumwolle，本款 Polyester → 该词弃用，写进说明）；
- 品牌词已剔除，列出剔了哪些；
- 长尾里哪些是**尺码型**（这批量最大、最该进五点）。

## 7. 坑

- 本地 `requests` 打 completion 接口 **503**，只能走 bu 浏览器的 http_get；
- `#feature-bullets` 在新版德国站多为空，按「Info zu diesem Artikel」区块标题定位再回退，别直接判"竞品没有五点"；
- 搜索页价格显示 **CNY**（配送地设成中国），与文案无关，别当成欧元报价；
- bu 浏览器与用户 Chrome **不共享登录态**：卖家精灵/ABA 用不上就退回前台三路；
- 抓 30 条结果里同一品牌占一半很正常（Amazon Essentials 之类），**去重按品牌+款式**，不要按 ASIN 数量当竞品家数，否则词频覆盖家数失真；
- 别把竞品原句搬进自己文案：句法可以像，**参数、材质、数量、绝对化用语一律不许抄**（beste / Nr.1 / 100 % 都是文案步的拦截项）；
- **闸门别问两遍**：同品类第二个 SKU 起直接复用词表；用户已上传竞品材料时不弹题，直接用已有材料；不答复就按前台抓取自动推进，别卡流程。
