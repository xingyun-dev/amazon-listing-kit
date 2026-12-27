# 安全策略与隐私说明（SECURITY）

感谢你关注 `amazon-listing-kit` 的安全性与数据隐私保护。

## 1. 本地离线运行边界

本流程包面向亚马逊多站点卖家，**默认全部在你自己的电脑本地执行**：

- **零外部凭据**：无需任何 API Key、`.env` 密钥文件或亚马逊 SP-API 开发者授权。
- **零遥测与上传**：本包自带的 Python / PowerShell 脚本不包含任何数据上报、埋点或远程上传逻辑，也不会主动连接你的店铺后台。
- **模型调用边界**：仅当你通过自己选择的 AI 工具（如 Antigravity / Cursor / Claude Code / Codex / WorkBuddy 等）要求 AI **读图分类**或**撰写多语种文案**时，对应图片/文本会按该 AI 工具自身的隐私策略发送给你所选的模型服务商；本地表格整理、合并、算价、填表、250 词打包与交付门禁 5 项均纯本地完成。
- **本地配置持久化**：首次初始化写入的店铺品牌、邮箱、SKU 前缀与定价参数仅保存在本地 `skills/amazon-de-pipeline-flash/config/口径.yaml` 中。执行 `install.py --uninstall` 卸载时默认会将其备份并保留（备份至 `~/.amazon-listing-kit/口径.yaml.bak`），仅显式加 `--purge` 时才会彻底删除。

## 2. 隐私脱敏红线（PR / Issue / 示例必读）

在提交 Pull Request、Issue、复现截图或新增示例表格前，**严禁包含以下真实信息**：

- 真实品牌名、制造商名称、欧盟 GPSR 负责人或制造商真实邮箱；
- 真实店铺 SKU 前缀、ASIN、订单号、采购成本、利润率或运费明细；
- 内网 IP 地址、内部图床域名或带鉴权参数的图片链接；
- 含有真实商品信息的业务 Excel 表或后台导出的 `.xlsm` 模板。

新增或引用示例数据时，请统一使用 `YOUR_BRAND`、`example.com`、`DEMO260101` 等虚构占位符。提交前建议运行一次 `python install.py --doctor`（第 7 项会自动扫描 `examples/` 与 `templates/` 中的脱敏残留）。

## 3. 漏洞反馈方式

如果你发现了脚本安全隐患（例如命令注入、路径穿越、不安全的文件覆盖或脱敏规则漏检）：

1. **推荐渠道（私密）**：使用 GitHub 的 [Private Vulnerability Reporting](https://github.com/xingyun-dev/amazon-listing-kit/security/advisories/new) 提交安全通告，避免在公开渠道暴露可利用细节。
2. **常规渠道（脱敏）**：若仅是一般性的校验逻辑缺陷或脱敏规则漏检，可在 [GitHub Issues](https://github.com/xingyun-dev/amazon-listing-kit/issues) 提交说明，但务必先移除全部真实店铺数据与隐私字段。

反馈时请尽量附带：复现步骤、涉及的脚本路径、操作系统与 Python 版本，以及预期/实际行为。

## 4. 相关文档

- 开源协议：[`LICENSE`](LICENSE)
- 贡献指南：[`CONTRIBUTING.md`](CONTRIBUTING.md)
- Agent 执行规范：[`AGENTS.md`](AGENTS.md)
