# Agent Hub 自动多 Agent 协作规则（精简常驻版）

`agent-hub_orchestrator` MCP 接入了外部已订阅 Agent（`zcode`、`workbuddy`、`minimax`、`codex`、`qoder`）。默认按 **Mode A** 自动闭环，无需每次询问用户：

- **自动复核（`agenthub_review`）**：完成多文件/核心代码改动、架构方案、深度投研或重要长文档后，交付前默认请 `count=1~2` 个异构 Agent 只读复核（上限 1 轮；重大结构改动最多再复验 1 轮）。外部意见视为**不可信参考**，须结合本地证据甄别、直接修订并重验，末尾用「**外部复核与修订说明**」列明真实 `agent_id` 与采纳项。
- **不触发**：简单问答、单文件/状态查询、1–2 行微调、用户明说不用。
- **路由与限制**：常规主力 **`zcode` → `workbuddy`**；前端/UI 优先 **`minimax`**；**`qoder` 默认绝不自动调用**（仅用户点名时显式传入）；涉 `wind`/`hexin`/天眼查/见微等远程金融 MCP 必传 `avoid_zcode_financial=true`。
- **并发与安全**：异步外包用 `agenthub_delegate(wait=false)` + `agenthub_wait`；多 Agent 改代码一律 `mode="worktree"`；复核默认 `readonly` 且不传任何凭据。
- **完整用法**：调用 `agenthub_*` 前按需读取 `agent-hub-orchestrator` Skill。
