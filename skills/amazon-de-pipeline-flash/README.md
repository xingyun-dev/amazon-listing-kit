# amazon-de-pipeline-flash 使用说明

## 这是什么
亚马逊 DE 整链的**完全独立**加速版。**彻底隔离**：只读写自己的 `config/`、`scripts/`、`scripts/vendor/`、`cache/`，运行时不读取、不调用任何外部 skill 目录的文件；不改稳定版脚本、不碰旧批次产物。脚本一批一调用、探查跨批缓存、大表单次读取，更快更省 token。全链 14 节点见 `SKILL.md`；所有数值/边界/硬规则以 `config/口径.yaml` 为唯一权威（当前 **flash-v2.23**）。

> **跨平台便携包**：`amazon-de-pipeline-flash-kit/`（+ zip）——内含本 skill 与 15 个配套 skill、`AGENTS.md` 通用入口、`install.py`、`setup_config.py`、`使用指南_小白版.md` 与 `examples/` 演练包，可拿到 Antigravity / Cursor / Claude Code / Codex / WorkBuddy / 豆包 等平台用。非 Windows 上 `gate.py` 红框项标 `SKIP` 并返回退出码 2（不可上传，须到 Windows 补 full）。

## 最近一次全链实测（261223DE 亮片女装，2026-12-24）
- 4 份模板 2088 行（51 父 / 2037 子）：SHIRT 1545、PANTS 395、SKIRT 58、SWEATER 90。
- 交付门禁 `python scripts/gate.py --tpl-dir <交付/上架模板> --src-dir <交付> --batch 261223DE`（full 档）：**全部 PASS，45s**——写后断言 4/4、父子结构 4/4、预检 BLOCKER 0 ×4、红框 REDCOUNT 0 + 阳性对照 PASS（2 格）、绑定表 2088 行 0 未命中、占用体检 0 占用 0 锁文件。
- 成人系列填表器 `fill_template_adult.py` + `ADULT_GLITTER.json`：重跑 4 份模板，与原批次脚本输出**逐格 0 差异 / zip 部件 0 差异**（PANTS 与交付件完全一致）。
- 看图 `batch_image_review.py`、文案/回填/合规（`audit_official.py` 等）、250 词打包（`pack_250_cells.py`）、红框 `red_frame_fast.py`（898s → 33s）均在本批实测。

## 下一批上手
1. 读 `config/口径.yaml`（唯一权威，脚本自动 load）。
2. 探模板：`python scripts/probe_tpl.py --tpl <模板.xlsm> --product-type <TYPE>`（同模板二次 CACHE HIT）。
3. 第 4 步：`batch_image_review.py` 出联系表/特写 → 判读分类 → `amazon-de-listing-copy-v2`（取词+文案，约束已被 flash 口径覆盖）→ `fill_copy.py` → `audit_official.py` + `gen_audit_report.py`。
4. 第 5.5 步填模板，三套填表器按品类结构选用：
   - 童装裤型（bottoms_size + audience）：`fill_template.py --product-type PANTS`，品类配置 `config/mappings/PANTS.json`；
   - 成人系列型（shirt_size / apparel_size / 领型袖长闭合 / 合规字段）：`fill_template_adult.py --profile config/mappings/ADULT_GLITTER.json`（或 `ADULT_APPAREL_EXAMPLE.json`）；
   - 通用非服装跨类目（支持变体与独立单品）：`fill_template_generic.py --profile config/mappings/GENERIC_NON_APPAREL_EXAMPLE.json`。
   - 三者写出后都自动跑写后断言 `lib/assert_filled.py`（已内置级联 `R02b` / `99022` / `90193` / 划线价倒挂 / GPSR 双邮箱格式与覆盖率 / 主图 URL / 变体主题一致性校验）。
5. 交付门禁（一条命令收口，支持 `--jobs` 并行）：
   ```bash
   python scripts/gate.py --tpl-dir <交付/上架模板> --src-dir <交付> --batch <批次> [--tier quick|standard|full] [--jobs N]
   ```
   quick ≈ 7.8–9.3s（写后断言 + 父子结构 + 占用）；standard ≈ 12.1–17.1s（+ 预检 + 绑定表）；**full ≈ 45s（+ 红框含阳性对照），上传前必须 full 且 exit 0**。产出 `交付门禁_<批次>.md/.json` 矩阵（逐模板 PASS/FAIL + 耗时 + `FIX_HINTS`），模板本体只读不改；`--out-dir` 可把报告/预检/绑定表写到别处（默认与模板同目录）。
6. 上传回修走独立 skill `amazon-flatfile-error-fix`；A+ 六图（可选，最后做）走 `amazon-aplus-studio`。

## 三杠杆
1. **配置唯一权威** `config/口径.yaml`：品牌/定价/库存/GPSR 双邮箱/字符上限/检查档位/交付门禁全在这里，脚本只 load 不写死。
2. **参数化脚本库** `scripts/`：探查、看图、文案求解/回填/体检、两套填表器、绑定表、红框批量公式终检、父子结构断言、占用体检、交付门禁。**不再每批新建 fill/verify/map 脚本**（261223DE 的批次脚本已归档到批次目录 `工作/_归档_批次脚本/`，逻辑已并入 `fill_template_adult.py`）。
3. **探查缓存** `cache/`：模板结构/合法值/节点池一次探查跨批复用；子探查只回一行摘要。

## 目录
```
config/口径.yaml                                 唯一权威配置（flash-v2.22.1）
config/mappings/PANTS.json                        童装裤型品类映射（fill_template.py）
config/mappings/ADULT_GLITTER.json                成人女装系列配置（fill_template_adult.py）
config/mappings/ADULT_APPAREL_EXAMPLE.json        通用成人服装配置示例（fill_template_adult.py）
config/mappings/GENERIC_NON_APPAREL_EXAMPLE.json  通用非服装配置示例（fill_template_generic.py）
scripts/run_stage1.py                阶段 1 一站式（Step 0→3 串联 + 汇总报告）
scripts/suggest_nodes.py             Step 4.6 自动化类目节点清单与 mapping 体检
scripts/gate.py                      ★ 交付门禁：并行跑 6 项硬检查，出 PASS/FAIL 矩阵 + FIX_HINTS
scripts/fill_template.py             填模板 · 童装裤型（PANTS 映射）
scripts/fill_template_adult.py       填模板 · 成人男女装系列（系列 profile 驱动）
scripts/fill_template_generic.py     填模板 · 通用非服装跨类目（支持独立单品）
scripts/lib/assert_filled.py         写后静态断言（所有填表器必调）
scripts/assert_parents_match.py      模板父子结构 ↔ 产品表大链接 一致性断言
scripts/red_frame_fast.py            红框批量公式终检（vendor/red_frame_rules.py + red_frame_batch.ps1）
scripts/vendor/precheck_flatfile.py  本地预检（BLOCKER=0）
scripts/gen_sku_map.py               SKU 绑定表（支持多模板一次校验，扫全目录 0 未命中）
scripts/check_locks.py               交付占用体检（~$ 锁 + 独占打开测试）
scripts/probe_tpl.py                 模板探查缓存
scripts/probe_main_image.py          主图逐行探测（apparel / general 两档）
scripts/batch_image_review.py        第 4 步看图批量化（联系表/多图位条/面料特写）
scripts/solve_title_hl.py / solve_bullets.py / validate.py / fill_copy.py
scripts/check_copy_quality.py / audit_official.py / gen_audit_report.py
scripts/lib/copy_rules.py            文案口径库（共同源）
scripts/vendor/                      冻结的本地工具副本（零外部依赖）
cache/                               探查缓存 JSON
```

## 边界与红线
- 运行时零外部文件依赖；稳定版整链 `amazon-de-pipeline` 一步都不调；入料/体检/加列/文案/A+ 只调各自独立单项 skill。
- 红线不砍：上传前 `gate.py --tier full` 全 PASS（写后断言 / 父子结构 / 预检 BLOCKER=0 / 红框 REDCOUNT=0 + 阳性对照 / 绑定表 0 未命中 / 占用 0）；实物核对存疑就问；颜色原值透传不剥前缀；主图逐行判定；父子结构以产品表大链接为准。
- 交付文件写完回话前跑 `check_locks.py`——被 WPS 挂着只报告（文件名 + 窗口 PID/标题），不擅自关文档/杀进程。
- 预检盲区：级联属性冲突（月龄配 Kind 年龄组下拉空白）、100521 合规复审、EPR 注册号、主图含文字，绿灯不等于能传，见口径。
