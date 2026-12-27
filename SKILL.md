---
name: amazon-listing-kit
description: 亚马逊多站点上架整链（DE/US/UK/FR/IT/ES/JP/CA/AU，DE 已多批实战验证）跨平台便携包。内含主编排 skill amazon-de-pipeline-flash 与 15 个配套 skill、统一入口 AGENTS.md、安装器 install.py、小白使用指南。把整个文件夹丢进任意 agent 工作区即可用；WorkBuddy 请用 python install.py --target workbuddy 安装为原生 skills。当用户说「用 flash 版跑这批」「跑整链」时使用。
---

# amazon-listing-kit（多 skill 合集入口）

这个文件夹是**便携包**，不是一个单 skill。真正的入口在：

1. 先读 `AGENTS.md`（通用 agent 入口，含必读顺序、十条铁律、14 节点速查）。
2. 再读 `skills/amazon-de-pipeline-flash/SKILL.md` 与 `skills/amazon-de-pipeline-flash/config/口径.yaml`。
3. 各单功能 skill 在 `skills/<名字>/SKILL.md`。

安装（任选）：

```bash
python install.py --check                        # 环境自检
python install.py --doctor                       # 全包健康体检（py_compile/口径/断链/环境/跨平台）
python install.py --target workbuddy             # WorkBuddy：装到 ~/.workbuddy/skills（每个 skill 独立可见）
python install.py --dest D:\work\my-agent        # Codex / Antigravity / 豆包：整包拷到工作区，让 agent 读 AGENTS.md
```

当前状态：**v1.1.3（亚马逊多站点通用开源版）**。新手请直接看 `使用指南_小白版.md`，更新记录见 `CHANGELOG.md`。
