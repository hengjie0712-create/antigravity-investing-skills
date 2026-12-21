# Agent Hub Orchestrator Plugin (MCP Bridge Example)

> **重要说明**：本插件需搭配作者本机私有桌面端 **`AgentHub.app`**（内置 `hub.mcp_server` 引擎），**仅作多 Agent MCP 桥接外壳与编排规则示例**，独立下载无法直接运行。

本仓库公开本目录，旨在展示如何在 Antigravity 插件体系中通过轻量 MCP 启动脚本、常驻协作规则与技能说明接入多 Agent 编排层。如您希望复用这套编排模式，请按自身的多 Agent 后端或桌面端实现替换 `bin/agenthub-mcp` 与 `mcp_config.json`。

## 文件说明

| 文件 / 目录 | 职责说明 |
|---|---|
| `plugin.json` | 插件元信息、显示名称、版本与推荐提示词 |
| `mcp_config.json` | MCP server 启动配置，调用 `${PLUGIN_ROOT}/bin/agenthub-mcp` |
| `bin/agenthub-mcp` | 薄桥接启动脚本：定位本机 `AgentHub.app` 或 `${HOME}/Desktop/Agent Hub/hub` 并执行 `python3 -m hub.mcp_server`（依赖私有主程序） |
| `rules/AGENTS.md` | 常驻协作规则（自动只读复核、路由偏好与安全边界） |
| `skills/agent-hub-orchestrator/SKILL.md` | 调度 Skill 文档（`agenthub_*` 工具调用约定与协作流程） |
| `assets/` | 插件图标资源 |
