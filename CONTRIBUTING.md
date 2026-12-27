# 贡献指南（CONTRIBUTING）

感谢关注和改进 `amazon-listing-kit`！

## 1. 提交前必做（30 秒）

```bash
python install.py --doctor
```
确保**环境体检 7 项**（`[1/7]` 到 `[7/7]`）全部 **`PASS`**，特别是：
- **第 4 项**：无文档断链、无写死的本机 Python 绝对路径；
- **第 6 项**：6 对镜像脚本 SHA-256 字节级一致；
- **第 7 项**：回退站点正则与 `config/sites/*.json` 同步。

> **命名说明**：`skills/amazon-de-*` 目录名是为向后兼容保留的历史命名，实际已支持 DE/US/UK/FR/IT/ES/JP/CA/AU 共 9 大站点（计划 v2 统一重命名）。请勿在普通 PR 中单独重命名这些目录。
>
> **回归测试**：`python -m unittest discover -s tests -v`（纯标准库 `unittest`，与 CI 一致）。

## 2. 隐私红线（PR 必审）

**请勿提交以下内容到公开仓库**：
- 真实品牌名、制造商名称、欧盟 GPSR 真实邮箱；
- 真实店铺 SKU 前缀、客户订单、采购成本或内部图床内网 IP；
- 包含真实商品信息的批次 Excel 表或 `.xlsm` 模板；
- 本机个人长期文案风格配置 `copy_style.local.json`（已加入 `.gitignore`，请勿强制提交）。

新增示例请统一放在 `examples/`，使用 `YOUR_BRAND`、`example.com`、`DEMO260101` 等虚构占位符。安全边界与漏洞反馈渠道见 [`SECURITY.md`](SECURITY.md)。

## 3. 常见贡献方向

- **新增品类映射（最推荐）**：复制 `skills/amazon-de-pipeline-flash/config/mappings/ADULT_APPAREL_EXAMPLE.json` 或 `GENERIC_NON_APPAREL_EXAMPLE.json`，核对官方模板 `Gültige Werte` 合法值后提交。
- **修复多站点合规、风格引擎或词规则**：改动 `validate.py` / `solve_bullets.py` / `solve_title_hl.py` / `pack_250_cells.py` 时，记得同步对应的镜像脚本副本并跑通 `install.py --doctor`；调整默认 Listing 写稿规则请改 `skills/amazon-de-pipeline-flash/config/copy_style.default.json` 与 `scripts/manage_copy_style.py`。
- **更新文档与示例**：同步修改后在 `README.md` / `使用指南_小白版.md` 验证无断链且保持 0 个非 `text` 命令行代码块。
