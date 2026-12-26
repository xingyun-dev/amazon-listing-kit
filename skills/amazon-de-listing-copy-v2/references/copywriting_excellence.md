# 亚马逊德国站高转化 Listing 文案体系（v2.19）

本手册解决的问题只有一个：**如何从「合规及格线（ALL PASS）」跃升到「高点击、高转化、低退货、零同店内耗（90+ 分 / S 级）」。**

---

## 一、A9/A10 + Rufus/COSMO 双引擎逻辑

德国站搜索与推荐已同时受两套机制驱动：
- **A9/A10 检索权重**：优先看 **Title 前 45 字符**（移动端折叠线前）、完整 Title、Item Highlights（≤125 字符，已纳入索引）、Bullet Points 与 249 字节后台 Search Terms。
- **Rufus / COSMO 语义意图引擎**：不再只匹配死板词根，而是理解 **受众 × 场合 × 解决痛点 × 搭配方式 × 体感体验**。堆砌同义词与泛化废词（`Chic / Locker / Leger / Bequem`）既拉低点击率，又稀释语义精度。

黄金分工矩阵：

| 字段 | 核心职责 | 严禁犯的错 |
|---|---|---|
| **Title (68–75 字符)** | 抓搜索流量 + 移动端首屏 45 字符一眼看懂是什么 | 属性矛盾（`3/4-Arm`+`Halbarm`）、尾词凑字、同店撞车 |
| **Highlights (110–125 字符)** | 补齐 Title 没放下的 **差异化卖点**，词重叠建议 ≤25% | 复读 Title、写多色串色词（如 `silberne`）、负向劝退 |
| **Bullets (5×200–254 字符)** | 打消疑虑 + 场景画面 + 痛点消除 + 正面交付预期 | 无脑拉满 254 注水、39 款共用同一小标题、AI 模板腔 |
| **Search Terms (≤249 UTF-8 B)** | 覆盖 Title/Highlights 没覆盖的长尾词与同义词 | 重复前台已有词根、混入 `für/mit/for` 停用词 |

---

## 二、75 字符标题移动端「前 45 字符黄金区」公式

手机端搜索结果页通常只展示 **前 40–48 字符**，核心品类词和最大区分度属性必须压在这个窗口内：

- **通用公式**：`[人群词(含则前置)] [最高热度主品类词] [1个核心区分属性] [关键结构/领袖型] [场景/同义长尾]`
- **四类德语高转化范式**：
  1. **女装亮片/礼服**：`Damen Pailletten Bluse Chiffon 3/4-Arm Schlitzärmel V-Ausschnitt Gala`（前 45 字符已锁住：人群 + 品类 + 面料 + 袖型 + 细节）
  2. **功能/家居服**：`Damen Jogginghose Weit Baumwolle Hoher Bund Seitentaschen Freizeit`
  3. **户外/防风装备**：`Herren Softshelljacke Wasserabweisend Kapuze Reißverschluss Wandern`
  4. **非服装配件/家居**：`Vakuumbeutel Handpumpe Kompression Platzsparend Reise Kleiderschrank`

> **避坑**：绝不为凑 72 字符在末尾硬塞 `Chic`、`Locker`、`Leger`、`Bequem`、`Toll`。字不够时优先补 **真实结构词**（如 `Schlitzärmel`、`Wickeloptik`、`Tunika`、`Gummibund`）或 **精准场景词**（`Cocktail`、`Dinner`、`Büro`、`Silvester`、`Urlaub`）。

---

## 三、125 字符亮点增量矩阵 + 负向属性转正向卖点表

**目标**：标题-亮点非功能词重叠率 **≤25%**，4–7 个逗号短语，多色父体 **0 具体颜色词（含变格）**。

### 8 组「负向劝退 → 正向卖点」重构对照表（德语原生表达）

| 原负向劝退写法（降低转化） | 重构为正向 / 客观专业表达 | 适用场景 |
|---|---|---|
| `unelastischer Chiffonstoff` | `luftig fallender Chiffonstoff` / `leichter gewebter Chiffon` | 梭织雪纺/缎面 |
| `nicht dehnbar` | `formstabiler Webstoff, lockere Mehrweite für Bewegung` | 无弹面料（同时在五点 5 提醒按胸围/腰围选码） |
| `kratzt nicht` / 裸写 `kratzig` | `glatte Innenseite vermeidet Kratzen` / `weiches Futter schützt die Haut` | 亮片/蕾丝/羊毛 |
| `steifes Gefühl` | `weicher Fall ohne steifes Gefühl` | 亮片/硬挺梭织 |
| `fällt klein aus` | `Maße vorab anhand der Größentabelle abgleichen` | 偏修身版型 |
| `eng geschnitten` | `körpernahe Passform, für lockeren Sitz eine Größe höher prüfen` | 修身款 |
| `ohne Verschluss`（孤立写） | `schnell überzuziehen ohne Reißverschluss` | 套头款 |
| `dünner Stoff` | `federleichter Stoff für warme Abende und Lagenlook` | 薄款网纱/夏装 |

---

## 四、五点 FAB + 痛点狙击架构与 16 组轮换小标题库

**原则**：不追求 254 字符上限，使用 `solve_bullets.py --target 228` 控制紧凑度；**同一批非 `Lieferumfang` 小标题重复率必须 ≤25%**。

### 推荐 5 条信息分工（主题随卖点灵活调整）
1. **核心差异与第一眼视觉**（FAB：结构特色 → 显瘦/光泽/垂坠效果）
2. **领型/袖型/版型与穿脱便利**（如 `Schlitzärmel`, `Wickeloptik`, `Bindeband`）
3. **体感与痛点消除**（重点打消顾客退货顾虑：内衬防刮、透气不闷、无静电/垂感）
4. **具体场景与穿搭公式**（精确到下装 + 鞋履 + 外套，帮德国买家在脑中完成搭配）
5. **`Lieferumfang`**（正面交付 `1x` 本品 + 明确写 `Größentabelle` 或 `Maßtabelle` + 中性色差提示）

### 16 组轮换德语小标题库（告别 39 款全叫 `Anlässe und Kombination`）

| 类别 | 轮换小标题（可直接选用并微调） |
|---|---|
| 视觉/版型 | `Schimmernde Linie für den Abend` / `Fließende Silhouette` / `Dezenter Glanzakzent` / `Klare Schnittführung` |
| 细节/穿脱 | `Offener V-Ausschnitt und Schlitzärmel` / `Variabler Kragen mit Knöpfen` / `Schneller Schlupf ohne Verschluss` / `Individueller Kordelzugbund` |
| 体感/里衬 | `Glattes Futter auf der Haut` / `Angenehmer Sitz beim Tanzen` / `Leichtes Tragegefühl in Räumen` / `Weiche Abseite unter dem Besatz` |
| 场景/搭配（重点轮换） | `Vom Dinner bis zur Tanzfläche` / `Stylen für Büro und Cocktail` / `Modische Outfits für Feiern` / `Solo oder unter dem Blazer` |

### AI 模板腔 vs 德语原生高转化表达替换字典

| 少用 AI 模板腔（每款合计 ≤2 次） | 替换为德语原生动作/画面表达 |
|---|---|
| `sorgt für einen eleganten Look` | `setzt einen ruhigen Akzent bei Dinner und Empfang` |
| `bietet hohen Komfort` | `lässt Schultern und Arme beim Tanzen frei` |
| `verleiht jedem Outfit das gewisse Etwas` | `passt zu schlichter Stoffhose und Pumps` |
| `kombiniert Stil mit Bequemlichkeit` | `trägt sich wie ein Jersey-Shirt, wirkt wie eine Bluse` |
| `überzeugt mit feiner Verarbeitung` | `sauber versäuberte Nähte an Saum und Ausschnitt` |
| `einzeln verpackt geliefert`（注水尾句） | 删除，换成真实场景或尺码核对利益（如 `passend für S bis XXXL`） |

---

## 五、同店防内耗差异化排布规则

同一批次多款同类商品（如 33 款亮片上衣）若共用一套词，会互相争抢同一搜索词导致广告 CPC 抬高、自然位内耗：
1. 按 **领型 × 袖长 × 面料 × 版型 × 主场景** 切出差异标签，确保 `solve_title_hl.py` 默认开启跨 SKU 防撞车（`0` 组 100% 重复标题，尽量控制 Jaccard `< 0.70`）。
2. 为每款指定 `main_kw` 时支持带搜索量权重：`[{"kw": "Damen Pailletten Shirt", "vol": 14800}, ...]`；把同池不同高潜副词（`Abendtop`、`Partyshirt`、`Glitzerbluse`、`Tunika`、`Ausgehtop`）轮换分配给不同 SKU。

---

## 六、3 个真实案例 Before / After 精修对照（来自 `261224DE`）

| SKU | 问题（Before） | 精修核心动作（After） | 提升点 |
|---|---|---|---|
| **`LKK261106007`** | 与 `JYY261126007`、`YAH261102003` 标题 **100% 相同**；尾句 `einzeln verpackt geliefert`；`Anlässe und Kombination` 39x 撞车 | 标题差异化聚焦 `Abendshirt / Glitzer Tunika / Rundhals / Gala`，五点换用独立小标题与具体搭配画面 | 消除同店内耗，S 级 |
| **`RMY261103006`** | 多色父体亮点泄露 **`silberne`**；直写 **`unelastischer Chiffonstoff`** 与 **`nicht dehnbar`** 双负向劝退 | 删去颜色词改为 `feine Glitzer-Patchwork-Optik`，负向词重构为 `luftig fallender Chiffonstoff` + `formstabiler Webstoff mit lockerer Mehrweite`，五点 5 补齐 `Größentabelle` | 消除串色与劝退，S 级 |
| **`MMQ260908006`** | 标题属性自相矛盾：**`3/4-Arm` 与 `Halbarm` 并存**；`Anlässe und Kombination` 雷同 | 去掉 `Halbarm`，补入真实区别卖点 `Chiffon / Locker / Dinner`，亮点与五点拉开增量重叠 ≤20% | 消除矛盾属性，S 级 |
