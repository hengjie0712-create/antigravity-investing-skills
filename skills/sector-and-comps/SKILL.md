---
name: sector-and-comps
description: "A/H-share and global sector deep-dive overview, competitive landscape mapping (2x2 matrix, competitor deep-dives, strategic decks), and institutional live-formula comparable company valuation (Trading Comps Excel, EV bridge, 申万/中信同行口径, A/H premium). Triggers on \"行业深度\", \"行业全景\", \"板块深度\", \"竞争格局\", \"竞品分析\", \"可比公司\", \"可比估值\", \"sector overview\", \"competitive landscape\", \"benchmark peers\", or \"trading comps\". Excludes quick daily market commentary; for single-stock DCF valuation and 3D rating use `stock-rating`."
---

# 行业深度、竞争格局与可比估值工作流 (`sector-and-comps`)

统一承接**行业全景深度研究、竞争格局拆解与机构级可比公司估值表（Trading Comps）**，融合原 `competitive-analysis` 与中英文 `comps-analysis` / `sector-overview` 的核心方法论（原外部插件已归档停用）。

> **职责与写权限边界**：
> - 负责**多公司横向对比、行业/赛道格局与独立相对估值倍数表**（注：若作为单公司轻量化五件套研究内的可比估值子章节，由 `stock-rating` 内部完成）。
> - 单公司深度 DCF 建模、三维股票评级（`S/A/B/C × 1-5 × K/M/D`）与轻量化五件套交付转交 `stock-rating`；现价隐含预期反解转交 `reverse-dcf`。
> - **对 `stock-rating` 核心资产严格只读**：不得覆盖 `01_公司研究/<公司名>/_data/model.json`、`数字底稿.md`、官方 DCF/评级快照。

## 配套参考

- **可比公司 Excel 与 A/H·美股口径规范**：[references/comps-excel-standard.md](./references/comps-excel-standard.md)（5-10 原则、EV 桥接、A+H 合并市值、非自然财年对齐、剔除异常值规则、蓝灰公式表布局与 LibreOffice 审计）
- **竞争格局分析框架与图表 Schema**：[references/competitive-frameworks.md](./references/competitive-frameworks.md)（行业 2×2 矩阵坐标轴、并购交易表、情景分析表、PPT 页面结构、产业链/政策周期核查）

## 数据源（自适应当前环境）

优先使用当前会话已挂载的可用数据源（连接失败或 `429/403` 时如实记录缺口并回退）：
- **`wisburg` MCP**：行业专题/卖方机构研报（`list-institutional-reports`）、宏观序列（`list-macro-series`）、央行/监管/IMF/BIS 权威文献（`list-archive-reports`）与电话会纪要；先列表精准筛选，仅精调 3–5 篇防 `429`，禁调机构专属 `list-report-images`；
- **`alphapai-research` Skill**：行业与公司公告、卖方研报、同业对比数据与 PaiWork A2A 综合检索；
- **已接入的终端 MCP**：若会话挂载了 `wind` / `hexin` 等分项 MCP 则并用；**未挂载的 MCP 跳过不探测**（借外部 Agent 调远程金融 MCP 时按 `AGENTS.md` 走 `agenthub_delegate(..., avoid_zcode_financial=true)`）；
- **官方与行业源**：巨潮资讯 / HKEX / SEC 一手财报、国家统计局 / 海关总署、行业协会（中汽协、乘联会、CRU、硅业分会等）及 `search_web`。

## 三大工作模式（可单用或组合）

### Mode A：可比公司估值表（Trading Comps）
1. **筛选可比池（典型 6–12 家）**：同申万/中信行业、相似商业模式/成长阶段、体量可比（通常 ±3x 市值参考）；**A 股须剔除 ST/*ST，标注科创/创业/北交/港股/美股差异**。
2. **统一基准与日历化**：对齐同一最新完整收盘日与汇率、统一财年口径（LTM / FY+1E / FY+2E，港美股非自然财年须做月度加权或注明对应日历期，non-GAAP 口径双列注明）；明确 `A+H` 双地上市采用**合并市值**计算 EV 与 PE。
3. **构建全活公式 Excel（推荐 `Comps_<行业或标的>_<YYYY-MM-DD>.xlsx`）**：
   - 严格遵守 [references/comps-excel-standard.md](./references/comps-excel-standard.md)：所有衍生指标（毛利率、EV、PE、PB、PS、EV/Sales、EV/EBITDA、中位数/75分位/25分位/均值）**一律写 Excel 公式**，绝不硬编码；
   - 每个硬编码输入单元格附来源批注；
   - 经 LibreOffice 重算（或调用 `${STOCK_RATING_PY:-.venv/bin/python3} .agents/skills/stock-rating/scripts/audit_xlsx.py <输出文件>.xlsx --recalc --sanitize`）确认 0 公式报错。
4. **输出洞察摘要**：解释标的相对中位数**溢价/折价的真实驱动**（增速/ROE/壁垒/流动性/国企折价/题材），给出隐含估值区间（25 分位 – 中位数 – 75 分位）。

### Mode B：竞争格局与定位分析（Competitive Landscape）
两阶段推进（大型 Deck / 多页 PPT 务必先确认大纲再生成）：
1. **Phase 1 — 锁定范围**：关键维度不确定时用 `ask_question` 一次性确认（单主角 vs 多公司并列、竞品名单、受众深度、是否需要牛熊情景与路标）。
2. **Phase 2 — 先出大纲、获批再建**：拟定页面标题（标题必须是**洞察结论**而非标签）与要点获确认后再出 `.pptx` / `.docx` / `.html` / Markdown。
3. **分析硬标准**：
   - 同财年对齐、同指标定义、缺失值标 `-` / `N/A`、预测值标 `[E]`；
   - 选用恰当可视化（[references/competitive-frameworks.md](./references/competitive-frameworks.md) 中的 2×2 矩阵 / 雷达 / 梯队图）；
   - 评级与对比**必须带真实量化值**（如 `●●● 营收 1,200 亿`），监控路标必须量化（如 `毛利率 <40%` 而非「毛利率下滑」）。

### Mode C：行业深度概览（Sector Overview）
1. **界定范围与核心问题**：明确市场（A/H 股或全球）、周期阶段（导入 / 成长 / 成熟 / 出清）。
2. **市场规模与渗透率**：TAM / SAM、自下而上量×价拆解、历史与预测 CAGR。
3. **产业链与利润池**：上中下游议价能力、成本传导、毛利与 ROE 分布。
4. **供需周期与政策环境**：产能扩产/出清节奏、国产替代/出海、监管与补贴/集采/关税变量。
5. **龙头梯队与估值映射**：衔接 Mode A/B，梳理 3–5 家核心观察标的（若需对某家深入建模评级，引导转入 `stock-rating`）。

## 交付前自检
- [ ] 同业池筛选逻辑清晰（已剔除 ST / 明显不同商业模式标的；异常倍数已标 `NM` 或解释原因；未覆写 `stock-rating` 核心文件）
- [ ] Excel 中零硬编码衍生值，统计行（Max / 75% / Median / 25% / Min）与公司数据之间空 1 行，且经 LibreOffice 重算 0 错误
- [ ] 竞争格局/行业分析所有数据同口径对齐、带来源与日期、标题均为结论句
- [ ] **规范归档**：单公司对比归 `01_公司研究/<公司名>/`，行业横向专题归 `01_公司研究/<行业名>_行业深度/`（或用户指定的行业目录），**严禁散落在 `01_公司研究/` 根目录**
