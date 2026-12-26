# 参数 JSON Schema 与样例（以 `口径.yaml` `_版本` 为准）

## copy_params.json

每款一个对象：

| 字段 | 含义 | 示例 |
|---|---|---|
| sku | 父体 SKU | CCL260812010 |
| name | 中文品名（仅用于交付页展示） | 女童圆领卫衣阔腿裤套装 |
| crowd | **必填**：人群词（Herren/Damen/Mädchen/Jungen/Kinder/Baby） | Mädchen |
| brand | 可选：品牌（用户给了才填；放第一位并计入长度） | — |
| main_kw | **多个真实高热度主关键词**（按热度与贴合度排序，来自该类词池） | ["Damen Glitzer Bluse", "Damen Pailletten Oberteil", "Langarm"] |
| extra_kw | 词池真实补充词（用于补足 68–75 字符，不臆造） | ["Glitzerbluse", "Rundhals"] |
| main_sell | **最多 1 个最大卖点**（按三步判据：热度 → 差异度 → 同等时比类型〔结构/版型 > 材质 > 风格〕，面料词为核心检索词时例外；**硬禁尺码体系词** Große Größen / Großen Größen / Plus Size / Big Size / Übergrößen / Kurzgröße / Langgröße，大码信息进亮点） | Paillettenbesatz |
| hl_phrases | **4–7 个逗号分隔短语**（标题放不下的其余卖点，素材取自已核实五点） | ["feine Glitzerpunkte", "lockere Passform", "weicher Baumwollstoff", "für Freizeit und Abend"] |

### 样例（女上衣）

```json
[
  {
    "sku": "TEST_A_001",
    "name": "亮片长袖上衣",
    "crowd": "Damen",
    "main_kw": ["Damen Glitzer Bluse", "Damen Pailletten Oberteil", "Langarm"],
    "extra_kw": ["Glitzerbluse", "Rundhals"],
    "main_sell": "Paillettenbesatz",
    "hl_phrases": ["Große Größen", "feine Glitzerpunkte", "lockere Passform", "Rundhalsausschnitt", "weicher Baumwollstoff", "für Freizeit und Abend"]
  }
]
```

产出示例：

- 标题（71 字符，68–75）：`Damen Glitzer Bluse Pailletten Oberteil Langarm Paillettenbesatz Tunika`（按真实热度前置 + 1 个最大卖点，不含尺码体系词）
- 亮点（114 字符，110–125）：`Große Größen, feine Glitzerpunkte, lockere Passform, Rundhalsausschnitt, weicher Baumwollstoff, Freizeit und Abend`（逗号短语、非完整句、不整句复读标题）

> 校验规则详见 `constraints.md` §2–§3：标题同词 ≤2、禁促销/主观/特殊符号、父体不放颜色尺码；亮点 4–7 短语、110–125 字符、无「人群词开头」要求。

## bullet_params.json（schema v2）

每款一个对象，5 条，每条 `{h, c}`：

| 字段 | 含义 |
|---|---|
| sku | 父体 SKU |
| bullets | 长度 5 的数组；每项 `{"h": "小标题", "c": ["首句", "可选分句", ...]}` |

- `c[0]` 必选（**大写开头**），其余分句按顺序用 `"; "` 连接；后续分句按德语正字法**小写开头**（名词/代词照常大写）。
- 求解器对每条穷举 `c` 的组合，取长度落在 `[--min, --max]`（默认 200–254）内**最长**的组合；因此参数要写到「全组合 >254」让求解器裁，同时至少有一种组合 ≥200（否则 FAIL 并打印 `attainable=[...]`）。
- 每条只讲一个信息点（官方要求），**主题与顺序按产品实际卖点定，不固定**；第 5 条固定 `Lieferumfang`（正面交付 1x 本品 + 核对尺码表 + 色差中性提示），不点名未含商品、不写护理/成分/原产国。各条 `h` 不重复，正文不复述其他条的信息。
- 禁 `garantiert / Garantie / maximal* / hochwertig* / ideal* / langlebig* / stets / perfekt*` 等承诺词；条内不能有 `.`（用 `; `）；`h` 不含冒号；不用 `【】`。
- 输出仍是 `{sku, bullets, b1..b5}`，与原交付结构兼容。

### 样例（女上衣）

```json
[
  {
    "sku": "TEST_A_001",
    "bullets": [
      {"h": "Lockere Passform und Rundhals", "c": [
        "Die Bluse für Damen überzeugt mit einem runden Halsausschnitt und einem lockeren Schnitt",
        "der Saum fällt ruhig bis zur Hüfte und bietet bei Bewegung viel Freiheit",
        "geeignet für Freizeit und besondere Anlässe"]},
      {"h": "Feine Glitzerpunkte", "c": [
        "Kleine Glitzerpunkte sind gleichmäßig über Vorderteil und Ärmel verteilt",
        "sie fangen das Licht dezent ein und geben dem Oberteil einen festlichen Akzent",
        "das Muster bleibt ruhig und lässt sich vielseitig kombinieren"]},
      {"h": "Weicher Baumwollstoff", "c": [
        "Der weiche Baumwollstoff liegt angenehm auf der Haut",
        "die Oberfläche ist geschmeidig und der Schnitt bleibt den ganzen Tag bequem",
        "so lässt sich das Oberteil auch über längere Zeit angenehm tragen"]},
      {"h": "Vielseitig kombinierbar", "c": [
        "Zu einer Stoffhose und Pumps entsteht ein stimmiges Outfit für den Abend",
        "mit Jeans und Sneakers trägt sich das Shirt unkompliziert im Alltag",
        "so begleitet es unterschiedliche Gelegenheiten"]},
      {"h": "Lieferumfang", "c": [
        "Geliefert wird eine Bluse für Damen in der gewählten Größe und Farbe",
        "bitte prüfen Sie vor dem Kauf den Brustumfang anhand der Größentabelle",
        "Farbabweichungen durch Bildschirmeinstellungen sind möglich"]}
    ]
  }
]
```

## 运行命令

```bash
python scripts/solve_copy.py copy_params.json copy_out.json --banned-extra "herren,damen,männer,men's,frauen"
python scripts/solve_bullets.py bullet_params.json bullet_out.json --banned-extra "herren,damen,männer,men's,frauen"
python scripts/validate.py copy_out.json bullet_out.json --banned-extra "herren,damen,männer,men's,frauen"
```

## 输出格式

`solve_copy.py` 输出：

```json
[{"sku":"...", "title":"...", "highlight":"...", "title_len":72, "highlight_len":122, "crowd":"Damen", "brand":""}]
```

`solve_bullets.py` 输出：

```json
[{"sku":"...", "bullets":"Lockere Passform und Rundhals: ...<br><br>Feine Glitzerpunkte: ...<br><br>...",
  "b1":"...","b2":"...","b3":"...","b4":"...","b5":"..."}]
```
