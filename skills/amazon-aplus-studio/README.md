# amazon-aplus-studio

亚马逊 A+ 模块图工作台（德国站为主，970×600 / 970×300 Basic A+）。**通用、产品信息驱动**：读 ERP 产品表 → 判断品类原型 → 选真实使用场景 → 按数据决定模块（首屏 / 多列卖点 / 横幅 / 颜色阵列 / 尺码或参数表）→ 脚本排版（Arial Black 大标题 + 落影 + 暖底）。

## 包含内容

```
amazon-aplus-studio/
├── SKILL.md                     技能主入口（AI 读取的执行手册）
├── README.md                    本文件
├── requirements.txt             Python 依赖
├── references/
│   ├── product-playbooks.md     通用决策手册：品类场景配方、模块选择、文案规则、非服装示例
│   ├── campaign.example.json    可直接跑的 campaign 示例（v13 童装配置）
│   ├── outdoor-5-module.md      服装童装（apparel_kids）定稿实例与踩坑
│   ├── qa.md / modules.md / de-copy.md / prompt-blocks.md / type-system.md / reference-styles.md
└── scripts/
    ├── read_product_table.py    ERP 产品表 → profile.json
    ├── make_plan.py             profile.json → plan.json（品类原型 + 场景 + 推荐模块 + 表格）
    ├── aplus_studio.py          通用渲染器（hero / trio / banner / colors / table）
    ├── scene_studio.py          旧入口兼容层
    └── （旧版 poster / paper_studio / render_spec / render_type / compose_grid / fit_modules）
```

## 安装

1. 把整个 `amazon-aplus-studio/` 文件夹放进平台的 skills 目录（豆包办公本地：`.../workspace/.user_skills/`；其他平台按其 Skill 目录约定放置，保持文件夹名 `amazon-aplus-studio`）。
2. 确保运行环境有 Python 3.10+ 并安装依赖：

```bash
pip install -r requirements.txt
```

3. 字体：脚本自动在 Windows（Segoe UI / Arial Black）、macOS（Arial）、Linux（DejaVu / Liberation）中挑选可用字体；也可用环境变量 `APLUS_FONT_BLACK` / `APLUS_FONT_BOLD` / `APLUS_FONT_REGULAR` / `APLUS_FONT_SEMIBOLD` 指定 ttf 文件。

## 在对话里怎么用

对支持 Skill 的 AI 助手说：

> 用 amazon-aplus-studio 给这个产品做 A+ 图，产品表在 `xxx.xlsx`，父 SKU 是 `AGX...`，主推色 `Armeegrün`。

助手会按 `SKILL.md` 执行：读产品表 → 出计划 → 备素材 → 生成无字场景图 → 跑脚本出 `01.jpg…` + `_preview.jpg` + 文案文档。

## 手动跑（不依赖 Agent）

```bash
cd amazon-aplus-studio

# 1) 从产品表抽事实
python scripts/read_product_table.py "product_xxx.xlsx" --parent AGX261124006 --out profile.json

# 2) 出拍摄/排版计划
python scripts/make_plan.py profile.json --main-color Armeegrün --out plan.json

# 3) 准备 plates/ 素材（颜色实拍、真实细节特写、无字场景图、透明抠图），写 campaign.json
#    可从 references/campaign.example.json 复制改文案与路径

# 4) 渲染
python scripts/aplus_studio.py campaign.json --out "D:/output/成品_v14"
```

输出：`01.jpg`…（按 `modules` 顺序）+ `_preview.jpg`（竖排预览）。

## campaign.json 结构速查

```json
{
  "out": "输出目录（绝对路径）",
  "plates": "素材目录（绝对路径）",
  "accent": [240, 160, 60],
  "modules": [
    {"type": "hero",   "bg": "hero_run.jpg", "eyebrow": "...", "title": "...", "subtitle": "...", "body": ["...","..."], "meta": "..."},
    {"type": "trio",   "bg": "sport_blur.jpg", "title": "...", "title_tail": "...", "cols": [{"img":"...","head":"...","body":["...","..."]}]},
    {"type": "banner", "bg": "band_run2.jpg", "line1": "...", "line2": "...", "body": ["...","..."]},
    {"type": "colors", "bg": "sport_blur.jpg", "title": "...", "title_tail": "...", "subtitle": "...", "footnote": "...", "items": [{"name":"...","file":"colors/xxx.jpg"}]},
    {"type": "table",  "title": "...", "subtitle": "...", "cols": [["表头","单位"], "..."], "rows": [["..."]], "widths": [..可选..], "footnote": "...", "image": "hero_cut.png（可选，放左侧透明抠图）"}
  ]
}
```

- `trio` 支持 2–4 列；`colors` 支持 2–6 列自动排列（不写 `title` 会按数量自动生成 "Sechs Farben" 等德语标题）；`table` 有无图片均可，列宽不填则自动计算。
- 旧版 v12/v13 的 `m01..m05` 结构仍然兼容（自动转换成 `modules`）。

## 注意事项（跨平台）

- 本 Skill 不包含任何图片素材或产品数据；颜色图、细节图、场景图、透明抠图都由使用方根据产品表现场准备（见 `SKILL.md` 第 3–4 步）。
- 场景图生成、图片抠图依赖平台自身的图像生成 / 图像编辑 / 背景移除工具；没有这些工具时，可手工准备无字场景图与透明抠图后直接跑第 4 步渲染。
- 品牌合规、德语拼写、尺码数字需按卖家自己的产品表核对后再上传。