---
name: reverse-dcf
description: >-
  Business-first Reverse DCF and Expectations Investing (逆向 DCF / 现价隐含业务预期拆解)
  workflow for listed companies (A-share / HK / US). Translates the current stock price into
  plain-language business expectations: segment-by-segment growth (detailed Year 1–3 + outer
  CAGR), segment margins & price-war discount pricing, 3-tier real asset floor prices (pure net
  cash / haircut liquidation value / BVPS), and a 5-point cash-flow & liquidity crash test
  (guarding against real-estate-style value traps). Automatically selects 5Y explicit (mature)
  vs 10Y two-stage fade (high-growth), plus Reverse Residual Income (financials) and Commodity
  Reverse (cyclicals). Outputs a clean, offline interactive HTML report with a business-first
  summary at the top and collapsible financial appendix. Use whenever the user asks "逆向DCF",
  "当前股价隐含了什么预期", "市场在定价什么业务假设", "现在贵不贵/有没有打满价格战预期",
  or "Expectations Investing".
---

# 逆向 DCF · 业务视角市场预期拆解工作流 (`reverse-dcf`)

本技能将**当前股价翻译成一眼看懂的业务语言**，重点回答投资者最关心的三个问题：
1. **业务增长与利润率预期**：公司有哪几块核心业务？现价分别定价了它们**近 3 年逐年的收入增速、毛利率与营业利润率**（反映竞争格局演变），以及**第 4–5 年模糊年化**和**按竞争地位锚定的 5 年后永续增速**？是否已经定价了**价格战毛利下滑**？
2. **实在资产底价与现金流排雷**：公司真实家底有多厚、扣除负债和水分后的**实在底价**是多少？重点排查**现金流造血与“类房企式资金链断裂”风险**（防止出现账面净资产很低估、但现金流断裂依然破产的价值陷阱）。
3. **直观、去黑话的业务表达**：HTML 首屏必须用**业务发展视角**直接讲清“买在今天这个价格，市场在赌什么”，把 `PGM/EM`、`WACC 矩阵`、`SSV/FGV`、`MICAP` 等专业金融参数收纳进底部可折叠附录。

> **核心纪律**：
> - **禁止心算反解**：所有分部反解、价格战利润率折让、挤水分清算底价与现金流排雷由 [scripts/reverse_dcf_engine.py](./scripts/reverse_dcf_engine.py) 精确求解；
> - **严格归档**：遵守工作区 `GEMINI.md`——先扫 `01_公司研究/` 根目录，已有公司文件夹直接归档入 `<公司名>/`，无对应目录自动新建 `<公司名>/`，中间 JSON 放 `<公司名>/_data/`；
> - **图优先 → 表其次 → 文殿后**：交付单文件离线交互式 HTML + 单源真值 JSON 底稿。

---

## 目录与配套文件

- **逆向建模与自动选型细则**：[references/methodology.md](./references/methodology.md)（5Y vs 10Y 淡出自动选型、金融/周期分流、SSV/FGV、五档判定）
- **EV 桥接、资产底价与智堡取数规范**：[references/data-and-bridge.md](./references/data-and-bridge.md)（分部数据结构、挤水分清算底价与现金流排雷字段、`model.json` 复用、智堡 MCP 规范）
- **数值求解引擎**：[scripts/reverse_dcf_engine.py](./scripts/reverse_dcf_engine.py)（支持 `auto` / `ufcf_5y` / `ufcf_10y_fade` / `financial_ri` / `commodity_reverse` 与 `--from-model-json`）
- **交互 HTML 生成器**：[scripts/render_reverse_dcf_html.py](./scripts/render_reverse_dcf_html.py)（自动内联 `resources/echarts.min.js`，输出单文件离线交互 HTML）
- **业务视角看板模板**：[resources/reverse-dcf-template.html](./resources/reverse-dcf-template.html)

> **跨目录调用提示**：下文命令默认工作目录为 `01_公司研究/`；若在其他目录或跨 Agent 环境下运行，将 `.agents/skills/reverse-dcf/scripts/...` 替换为本 `SKILL.md` 同级 `scripts/` 目录路径即可。

---

## 五阶段执行流程

### Phase 0：目录归档与模式自动判定
1. **自动匹配公司目录**：扫描 `01_公司研究/` 根目录（核对中英文简称/全称别名）：
   - 已有文件夹 → 进入 `<公司名>/`，优先检查 `<公司名>/_data/model.json`、最新 `数字底稿.md` 与财报底稿。
   - 无对应文件夹 → 自动新建 `01_公司研究/<公司名>/` 与 `<公司名>/_data/`。
2. **锁定最新完整收盘价与汇率**（多地上市明确主定价币种与股本口径）。
3. **企业类型、久期、折现率与 5 年后永续增速硬规则**：
   - **银行 / 保险 / 券商** → 强制 `financial_ri`（逆向剩余收益 / 隐含长期 ROE），禁止套用 UFCF；
   - **强周期资源 / 航运** → 优先 `commodity_reverse`（反解隐含长期中枢商品价）；
   - **一般非金融企业** → 默认 `horizon_mode: "auto"`（成熟稳态 5 年 `ufcf_5y`，高成长爬坡 10 年淡出 `ufcf_10y_fade`）；
   - **默认折现率（WACC）**：统一默认按 **`10.0%`** 计算（横向可比的买方门槛回报率，消除 Beta/Rf 主观差异；CAPM WACC 仍保留在折叠附录供参考，若确需切换可设 `wacc_override` 或在 HTML 沙盘拖动）；
   - **5 年后永续增速（`competitive_position`）**：
     - **行业龙头（`leader`）**：统一取 **`2.0%`**；
     - **非行业龙头（`non_leader`）**：统一取 **`1.0%`**。

### Phase 1：分部业务 + 资产负债表 + 现金流多源取数
详细字段见 [references/data-and-bridge.md](./references/data-and-bridge.md)。
1. **优先复用既有模型**：若 `<公司名>/_data/model.json` 已存在，先用 `--from-model-json` 导出 `reverse_dcf_input.json`，随后**必须补齐两类关键数据**：
   - **分部近 3 年逐年增速 + 毛利率/营业利润率路径**（必须显式填入 `gross_margin_path` 与 `ebit_margin_path`，反映近 3 年竞争状态是价格战恶化、筑底还是修复）；
   - **资产负债表与现金流排雷字段**（`balance_sheet`：总资产、总负债、归母净资产、应收账款、存货、固定资产、应付账款及合同负债、受限资金；`cashflow_history`：近 3~5 年 OCF、CapEx、净利润）。
2. **独立取数（含智堡 MCP）**：
   - **一手财报/公告**：最新年报 + 最新季报/中报，提取分部营收与毛利率、资产负债表核心科目、近 3~5 年 OCF 与 CapEx。
   - **智堡 MCP**（若会话已挂载 `wisburg`）：
     - `list-company-reports` + 精选 3~5 篇 `get-report-detail(category="company")` → 提取分部近 3 年一致预期、毛利率假设与多空核心争议（如价格战幅度）；
     - `list-earning-calls` + `get-report-detail(category="ec")` → 核对管理层各业务指引、价格策略与 CapEx 规划；
     - `list-macro-series` → 核对无风险利率。
3. 固化输入至 `<公司名>/_data/reverse_dcf_input.json`。

### Phase 2：Python 分部反解与现金流排雷计算
```bash
# 从 reverse_dcf_input.json 运行求解
python3 .agents/skills/reverse-dcf/scripts/reverse_dcf_engine.py \
  <公司名>/_data/reverse_dcf_input.json \
  -o <公司名>/_data/reverse_dcf_result.json

# 或先从 stock-rating 的 model.json 转换出 input 再补齐资产负债表字段后运行
python3 .agents/skills/reverse-dcf/scripts/reverse_dcf_engine.py \
  --from-model-json <公司名>/_data/model.json \
  --dump-input <公司名>/_data/reverse_dcf_input.json \
  -o <公司名>/_data/reverse_dcf_result.json
```

核查引擎输出的四大关键结果：
1. **近 3 年核心经营假设与量价联合剧本（`near3y_pnl_summary`）**：核查公司整体及各分部近 3 年逐年 **收入增速 + 毛利率 + 营业利润率**（对照 `基准/卖方预期`、`现价量价联合剧本`、`纯价格战利润率底线`），以及 5 年后永续增长锚定依据（`terminal_growth_meta`）。
2. **价格战利润率压力（`margin_pressure_analysis`）**：若营收按基准/指引实现，现价相当于把整体稳态营业利润率压低多少 pct；若全部由第一大业务承担，相当于定价了该业务毛利率/利润率下滑多少 pct。
3. **三层实在底价（`asset_floor_and_cashflow.floors_per_share`）**：纯净现金底价、挤水分清算底价（对存货/应收/固资打折并 100% 扣全部总负债）、账面归母净资产 BVPS。
4. **五维现金流与类房企爆雷体检（`asset_floor_and_cashflow.checks`）**：现金短债比、净现金/市值、OCF/净利含金量、FCF 造血与现金跑道、广义负债与应付挤兑风险 → 给出 🟢 / 🟡 / 🔴 综合风险灯。

### Phase 3：用纯业务语言撰写 `<公司名>/_data/reverse_dcf_narrative.json`
**严禁在首屏照搬枯燥的金融术语**！必须把计算结果翻译成基金经理一眼能懂的业务判断，写入 `reverse_dcf_narrative.json`：
- `one_line_business_conclusion`：一句话讲清“扣除净现金后主业卖多少钱、现价相当于在赌各业务怎么发展、有没有计入价格战和断流风险”。
- `segment_narratives`（数组，按每个业务板块逐一填写）：
  - `name`（须与 `segments` 名称一致）
  - `gross_margin_text` / `ebit_margin_text`（该业务当前与预期毛利率/营业利润率）
  - `pricing_view`（大白话：近 3 年及远期市场定价它怎么走）
  - `margin_pricing_view`（直接回答：是否已定价价格战/毛利率下滑、或隐含了多高的盈利改善）
- `margin_pressure_note`：总结价格战与盈利底线测算。
- `falsification_triggers`：3~5 条未来 2~4 季度可观测的硬业务证伪指标（出货量、单价、毛利率红线、季度 OCF/应收变化）。

### Phase 4：生成单文件离线交互式 HTML
```bash
python3 .agents/skills/reverse-dcf/scripts/render_reverse_dcf_html.py \
  --result <公司名>/_data/reverse_dcf_result.json \
  --narrative <公司名>/_data/reverse_dcf_narrative.json \
  -o <公司名>/<公司名>_逆向DCF预期拆解.html
```

交付物清单（全部归入 `01_公司研究/<公司名>/`）：
1. `<公司名>/<公司名>_逆向DCF预期拆解.html`（单文件离线可用，首页内置业务摘要快照 + 分部预期卡片 + 实在底价与现金流排雷 + 业务沙盘 + 底部可折叠专业金融附录）
2. `<公司名>/_data/reverse_dcf_input.json`、`reverse_dcf_result.json`、`reverse_dcf_narrative.json`（如另跑了 CAPM 对照，可留 `reverse_dcf_input_capm.json` / `reverse_dcf_result_capm.json`）

> **临时文件纪律（产出物保持干净）**：HTML 只用单文件离线版；预览走内置浏览器或本地临时 `http.server`，预览结束即关闭服务与标签。不得在公司目录或 `_data/` 下遗留截图、临时 PDF/PNG、`*.pyc` / `__pycache__`、`.DS_Store` 等过程文件。`_data/` 只保留单源真值 JSON 底稿与必要取数脚本；若同时做了 Word 报告目检，其 `_data/qa/` 同样即用即删。

### Phase 5：交付前自检
- [ ] **业务表达一眼可读**：打开 HTML 首屏 10 秒内就能看懂「有哪几块业务、近 3 年及远期定价怎么走、价格战打进了多少、底价是多少、有没有现金流断裂风险」，无金融黑话堆砌。
- [ ] **现金流防雷无遗漏**：已核查受限资金、短期有息负债、OCF/FCF 与经营性应付/存货占款，绝不把高杠杆价值陷阱错判为低估。
- [ ] **闭环校验精确**：反解误差 < 0.1%，拖动业务沙盘滑块可实时重算合理股价并联动等现价红线图。
- [ ] **交付目录干净**：`<公司名>/` 顶层只留 HTML 与既有正式交付物；`_data/` 无截图、临时 PDF/PNG、`__pycache__`；本地预览服务已关闭。
