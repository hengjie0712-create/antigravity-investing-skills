# Antigravity Investing Skills & Plugins

本仓库是 **Antigravity 自研（手搓）投研技能、编排插件与规则体系** 的统一版本备份仓，用于重大版本升级前的基线冻结、跨设备恢复与历史回溯。

> **隐私与安全**：已排除第三方技能/插件（如 `alphapai-research`、`browser-use`），并严格剔除 `.venv/`、`.env*`、`__pycache__/`、`.DS_Store` 及任何凭据文件。

> **数据接口备注**：部分数据 MCP 接口是付费的信息源，实际下载者可以按自己的需求或数据管线现况进行修正。

---

## 一、收录资产清单（共 7 项核心手搓资产 + 规则）

| 类别 | 仓库路径 | 源路径 | 说明 |
|---|---|---|---|
| **核心投研技能** | `skills/stock-rating/` | `01_公司研究/.agents/skills/stock-rating/` | 全行业三维股票评级与四引擎活公式估值闭环（当前基线 **v4.0.1**，变更见 `skills/stock-rating/CHANGELOG.md`） |
| **逆向估值技能** | `skills/reverse-dcf/` | `01_公司研究/.agents/skills/reverse-dcf/` | 业务视角逆向 DCF 与现价隐含预期拆解（支持 5Y/10Y Fade/金融 RI/周期资源） |
| **三表建模技能** | `skills/cas-3-statement-model/` | `01_公司研究/.agents/skills/cas-3-statement-model/` | 独立 CAS 三表联动 Excel 模型与会计准则差异口径 |
| **财报跟踪技能** | `skills/earnings-and-thesis/` | `01_公司研究/.agents/skills/earnings-and-thesis/` | A/H 股业绩前瞻、财报点评与 KD 核心逻辑跟踪 |
| **行业可比技能** | `skills/sector-and-comps/` | `01_公司研究/.agents/skills/sector-and-comps/` | 行业深度、竞争格局与 Trading Comps 活公式可比表 |
| **周期模式技能** | `skills/industry-cycle-pattern-recognition/` | `02_专题研究/投资模式识别研究/03_模式识别框架技能/` | 双周期（移动互联网 × 新能源）大产业周期模式识别框架技能；内置 `01–04` 信号库与反例库可独立运行（原始百页逐案报告为作者私有扩展归档），输出**板块配置强度（超配/标配/低配/回避）**，不含个股仓位建议 |
| **多 Agent 插件** | `plugins/agent-hub/` | `~/.gemini/config/plugins/agent-hub/` | **需搭配本地私有桌面端 `AgentHub.app`（`hub.mcp_server`），仅作桥接示例，无法独立运行**（含 MCP 入口、规则、技能与图标；详见 `plugins/agent-hub/README.md`） |
| **全局/项目规则** | `rules/global_GEMINI.md`<br>`rules/workspace_01_company_GEMINI.md` | `~/.gemini/config/GEMINI.md`<br>`01_公司研究/GEMINI.md` | HTML 默认本地预览、按需加载、Skill 唯一路由表与交付规范 |

---

## 二、不可变历史版本冻结（`releases/`）

| 版本标签 | 冻结目录 | 日期 | 备注 |
|---|---|---|---|
| **`stock-rating-v4.0`** | `releases/stock-rating-v4.0_2026-12-21/` | 2026-12-21 | 四引擎统一 v4.0 + `fair_value_anchor` + 治理折价 + `rating_evidence` + Red Team + 黄金回归测试集（10/10 PASS） |
| **`stock-rating-v3.6`** | `releases/stock-rating-v3.6_2026-12-21/` | 2026-12-21 | 升级 v4.0 前的完整基线快照（含 v3.5 与 v3.6 两轮评估报告） |

> **历史评估文档说明**：`releases/*/evaluation_docs/` 为对应大版本发布前的架构评估与设计蓝图归档（其中 AI 工程打分仅作内部重构自检清单参考，不代表外部实证检验）；正式已发布变更请查阅 [`skills/stock-rating/CHANGELOG.md`](skills/stock-rating/CHANGELOG.md)。

---

## 三、大版本备份 SOP（每次大版本更新后执行）

```bash
# 1) 仅同步并推送最新活跃态
./scripts/sync_and_backup.sh

# 2) 大版本发布：同步 + 冻结 releases/<版本>_YYYY-MM-DD/ + 自动 commit + tag + push
./scripts/sync_and_backup.sh stock-rating-v4.0
```

脚本内置安全检查：自动排除 `.DS_Store`、`__pycache__`、`.venv`、`.env*`，并执行疑似凭据正则扫描；发现异常立即中止提交。

---

## 四、跨设备恢复指引

1. 克隆仓库：
   ```bash
   git clone https://github.com/hengjie0712-create/antigravity-investing-skills.git
   # 或 SSH：
   git clone git@github.com:hengjie0712-create/antigravity-investing-skills.git
   ```
2. 将 `skills/stock-rating`、`skills/reverse-dcf` 等 5 个投研技能复制或软链至 `<工作区>/01_公司研究/.agents/skills/`；
3. 将 `skills/industry-cycle-pattern-recognition` 复制回专题研究目录；
4. 将 `plugins/agent-hub` 复制至 `~/.gemini/config/plugins/agent-hub`；
5. 根据本机路径重建 `.venv`（注：不要在同步盘中跨机共用 `.venv`）。
