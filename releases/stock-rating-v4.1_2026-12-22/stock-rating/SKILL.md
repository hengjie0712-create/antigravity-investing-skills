---
name: stock-rating
description: >-
  End-to-end single-stock deep research, valuation modeling, and 3D stock rating
  workflow (三维股票评级体系: S/A/B/C × 1-5 × K/M/D). Automatically trigger whenever
  the user asks in Chinese or English to rate, research, or value a listed company —
  including phrases like "给XX公司评级", "帮我给XX评级", "XX公司评级", "股票评级",
  "研究XX公司", "深度研究XX", "一键研究公司", "给XX做DCF/估值/rNPV/SOTP模型",
  "更新XX评级或估值", initiate coverage, or update a stock rating. Delivers the
  streamlined v4.0 suite: unified 4-engine live-formula multi-tab XLSX with
  segment/pipeline deep dives and trading comps band, enriched offline interactive
  ECharts HTML dashboard with Reverse DCF & Variant Perception, objective rating
  derivation (`rating_evidence` + `governance_scorecard`), Phase 2.5 Red Team
  review, global ratings ledger/backtest, rating snapshot, key-driver tracker,
  and datasheet gate (no Word DOCX report, no position sizing).
---

# 三维股票评级 · 一键公司研究工作流 (`stock-rating` v4.1)

面向 A/H/美全行业上市公司的标准化深度投研闭环：**三通道深度取数 → Phase 1.5 商业本质前置审视 → 8 大原型 × 4 大引擎统一 `v4.0` 门禁（L0 R1–R8 + 坐标级 L1–L6/L6b/L6c 审计）→ Phase 2.5 独立反方审查（Red Team）→ 客观化三维股票评级（`rating_evidence` + `governance_scorecard` + `--kline` 动量与自适应红线 + 全局台账）→ 轻量化五件套（`.xlsx` + 增强版 `.html` + 3 份 MD 底稿，无 Word `.docx`）**。

> **核心纪律**：
> 1. **先业务后财务**：禁止对核心分部拍单一增速或对金融/创新药/控股地产硬套工业 DCF；先锁原型与估值方法，完成口径裁定与底层拆解再出估值。
> 2. **单源真值 & 纯股票评级**：以 `数字底稿.md`、`model.json`、`dcf_result.json`、`rating_result.json` 为唯一真值派生全部交付物；缺失数据显式标「未找到」；**只做纯股票研究评级与信号判断，绝不输出任何仓位比例或建仓批次建议**。
> 3. **统一运行环境 & 自检**：开工前可运行 `scripts/doctor.py` 检测 `.venv`、`LibreOffice (soffice)`、`AlphaPai` 环境与 GitHub 备份仓状态；全部脚本优先通过环境变量或相对路径调用（`STOCK_RATING_PY`、`SOFFICE_BIN`、`ALPHAPAI_PY`）。

---

## 一、三种执行模式路由

| 模式 | 触发场景 | 执行范围 |
|---|---|---|
| **`full_research`**（首次覆盖标准交付） | 根目录无 `<公司名>/` 或用户要求完整首次覆盖 | 完整执行 **Phase 0 → Phase 5**，交付核心双件套（活公式 `.xlsx` + 业务深拆增强版离线 `.html`）+ 轻量追踪档案（`评级快照` + `key-driver.md` + `数字底稿.md`）；**不产出 Word `.docx` 报告** |
| **`update`**（跟踪更新） | 已有 `<公司名>/` 及既有 `_data/model.json` / 历史快照 | 读取既有 `model.json`、最新 `评级快照` 与 `key-driver.md` 做期际对照，增量更新财报/行情/预期后重跑 **Phase 2 → Phase 5** |
| **`valuation_only`**（仅建模与审计） | 用户仅要求估值建模、敏感性测算或财务模型更新 | 执行 **Phase 0 + Phase 1（财务/驱动最小集）+ Phase 2**（产出 `model.json`、`dcf_result.json`、活公式 `.xlsx` 并过 L0–L5 审计；可选补跑 `rating_engine.py`） |

---

## 二、按需加载索引（控制上下文开销）

按当前阶段与行业原型**只读相关文档章节**，不整包通读：

| 阶段 / 场景 | 按需加载文件 | 核心内容 |
|---|---|---|
| Phase 0–1 原型锁定与业务拆解 | [references/business-modeling-guide.md](./references/business-modeling-guide.md) | 8 大原型拆解契约、商业本质铁律、Alibaba 14-Sheet 深拆范式与防呆表 |
| Phase 1 三通道权威取数 | [references/research-sourcing-guide.md](./references/research-sourcing-guide.md) | Alpha派 PaiWork A2A（专用 3.12 venv）/ 智堡 MCP / 公开白名单与 R7 反注水规范 |
| Phase 1 挂载 `wisburg` MCP | [references/wisburg-mcp-guide.md](./references/wisburg-mcp-guide.md) | 电话会纪要、卖方研报、宏观序列调用与防限流纪律（未挂载时跳过） |
| Phase 2 建模、公式与审计 | [references/dcf-audit-standard.md](./references/dcf-audit-standard.md) | 4 大引擎统一 `v4.0`、10 种驱动、L0 R1–R8 分档硬门禁、`fade_years` / `trading_comps`、L1–L6 审计 |
| Phase 3 股票三维评级 | [references/rating-framework.md](./references/rating-framework.md) | `fair_value_anchor` 主锚、`governance_scorecard` 净现金折价、`rating_evidence`、`--kline` 动量与自适应红线（样例见 [examples.md](./references/examples.md)） |
| Phase 4–5 交付与排版 | [references/report-structure.md](./references/report-structure.md) | 轻量化五件套（`.xlsx` + 增强版 `.html` + 3 份 MD 档案）、HTML 全量内嵌 DCF 深拆与同业分位带、图优先→表其次→文殿后 |

**原型 → 估值方法与覆盖边界速查**：
- `supply_demand` / `resource_mining` / `consumer_retail` / `internet_platform` / `hardtech_orders` → `dcf`（`coverage_status: full`）
- `financials` → `residual_income`（`bank`: `full`；`insurer`/`broker`: **`limited`**，置信度封顶 `medium`）
- `biotech_pipeline` → `rnpv`（`full`，全周期延展至 LOE 后，无会计预测时 `NI/EPS=None`）
- `sotp_rnav` → `sotp`（控股/含 `dev_cashflows` 地产 `full`；静态 `property_rnav` **`limited`**）

---

## 三、六阶段命令闭环

> 命令默认在 `01_公司研究/` 执行；其他目录请替换 `.agents/skills/stock-rating/scripts/` 为本技能绝对路径。

### Phase 0：建档、模式判定与口径锁定
1. 扫描 `01_公司研究/` 匹配既有公司文件夹（核对中英文别名），判定 `full_research` / `update` / `valuation_only`；首次覆盖新建 `<公司名>/`，所有过程脚本与 JSON 归入 `<公司名>/_data/`。
2. 锁定元数据写入 `数字底稿.md`：标的/上市地（多地上市配 `dual_listing`）、最近完整收盘日与汇率、财务截止期与审计状态、最新股本、行业原型与 `valuation_method`。

### Phase 1：三通道权威取数与单源真值底稿（`数字底稿.md`）
1. 按 [references/research-sourcing-guide.md](./references/research-sourcing-guide.md) 协同取数：**Alpha派**（`alphapai-research/.venv/bin/python3`，分析检索走 `a2a task-send`、公告原文下 Markdown）＋ **智堡 MCP**（外资研报/电话会/宏观）＋ **公开 Tier 1 白名单**（监管/协会/临床/竞品财报）。
2. 覆盖 **5 类标准信源**至少 **4/5 类**（**必含 `公告/财报`、`行业数据`、`竞品/同业`**），去重有效条数单业务 **≥15 条**、多业务集团/药企 **≥25 条**（禁止重复名称凑数或 4+ 券商打包 1 条）。
3. 汇总 `<公司名>/数字底稿.md`：口径裁定表、3~5 年历史与自由现金流、近期行情筹码、一致预期（`consensus`/`ytd_bridge`）、冲突清单与「已确认未找到」缺口，标注 `S0~Sn`（含 URL/检索号）。

### Phase 1.5：商业本质与竞品前置审视卡口（写 `model.json` 前必过）
在 `数字底稿.md` 中先落盘 4 张简表，再开始搭建模型：
- **逐分部商业本质剖析**：这笔收入的定价权、成本结构与天花板到底来自哪里？
- **核心竞争对手清单**：国内外主要对手的份额、定价、临床疗效或毛利率对标；
- **驱动选型裁定**：明确为何选用某驱动（如可灵 AI 必须用 `composite_streams` 而非单一 `user_funnel`；药企必附 `pipeline_catalog` 禁打包二梯队）；
- **5 类信源盘点表**：逐类核对是否达到 R7 硬门槛。

### Phase 2：全行业业务驱动建模与 L0–L6 硬门禁审计
1. 构建 `<公司名>/_data/model.json`（**`"schema_version": "4.0"`**）：满足底层驱动、核心分部/管线 ≥70% 配有效 `deep_dive`、Biotech 必配完整 `pipeline_catalog` 且禁打包 >10%；建议同时填齐 **`governance_scorecard`**（8 项 0–2 分联动净现金折价 `≤6→30% / 7–11→10% / ≥12→0%`）、**`rating_evidence`**（客观推导 `S/A/B/C × 1–5`）与可选 **`trading_comps`** / **`fade_years`**；与 Non-IFRS 卖方对比时须补充 `sbc_addback` / `model_adjusted_ni`（严禁把 SBC 加回 UFCF）；触发极端偏离时必填 `variant_perception`。
   - **判断优先于门禁**：`governance_scorecard`、`trading_comps`、`fade_years` 建议在深度首次覆盖中启用；轻量级跟踪更新可按需留空，避免沦为填表式研究。
2. **估值计算与 L0 硬门禁（R1–R8）**（四大引擎统一 `v4.0`，**要求 ≥7/8 且 R1/R2/R6/R7/R8 全过**；失败直接 `exit 2` 不落盘）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/dcf_engine.py \
     <公司名>/_data/model.json -o <公司名>/_data/dcf_result.json \
     --strict-rigor --strict-depth --strict-variant
   ```
   核查输出：`fair_value_anchor`（分歧 >25% 自动切回主估值 M1）、`terminal_fade_check`、`comps_band`、`governance_summary`、盈利质量体检、跨口径与 R8 预期差提示。
3. **联动 `reverse-dcf` 生成业务视角现价隐含预期简版**（`rnpv` / `sotp` 安全跳过，`residual_income` 自动走 `financial_ri`）：
   ```bash
   .venv/bin/python3 .agents/skills/reverse-dcf/scripts/reverse_dcf_engine.py \
     --from-model-json <公司名>/_data/model.json \
     --from-dcf-result <公司名>/_data/dcf_result.json \
     -o <公司名>/_data/reverse_dcf_brief.json
   ```
4. **生成活公式工作簿 + 12 列同口径一致预期 + 可选 `可比估值` 表 + 坐标级清单**：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/build_dcf_xlsx.py \
     <公司名>/_data/model.json -o <公司名>/<公司名>_DCF模型.xlsx \
     --manifest <公司名>/_data/audit_manifest.json
   ```
5. **L1–L6 坐标级、重算、深度、预期差与版面审计**（0 错误、0 循环、100% 缓存、L1 <0.1%、R7/R8 PASS、L6 = 0 溢出）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/audit_xlsx.py \
     <公司名>/<公司名>_DCF模型.xlsx --recalc --sanitize \
     --strict-rigor --strict-depth --strict-variant --strict-layout \
     --mirror <公司名>/_data/dcf_result.json \
     --manifest <公司名>/_data/audit_manifest.json
   ```

### Phase 2.5：独立反方审查（Red Team & Pre-mortem，D3=A）
在估值审计通过、正式定级前，调用本机 `agenthub_review`（`review_type="analysis"`, `count=1~2`, 只读模式，默认 `zcode`/`workbuddy`）审阅 `model.json` 与 `dcf_result.json`，扮演空方寻找高估 30%+ 路径及 18 个月后判断失败的 Top-3 原因。将结果落盘 `<公司名>/_data/red_team.md`，逐条标注：`[已反驳 + 证据]` / `[已纳入 + 修改参数]` / `[接受为红线 + 同步至 key-driver.md]`。若临时跳过，后续评级与校验须显式传 `--skip-red-team`（置信度自动封顶 `medium`）。

### Phase 3：三维股票评级、动量与台账（纯评级，无仓位）
按 [references/rating-framework.md](./references/rating-framework.md) 走完决策树（`v4.1` 默认锚定 `fair_value_anchor`，全局启用 `≤-20% / 下行≥35%且上行≤-10% / major 否决 → D` 护栏，解绑 `C 档` 强降 `D` 并允许 `C*M`，`K` 档下行上限按公司档位区分 `S/A ≤20% / B ≤15%`，数值/轴覆写 `--override-rationale` 与 D 护栏豁免 `--d-override-rationale` 已隔离，`bear_above_price` 与 `TV/EV>85%` 自动封顶 `medium`），必传 `--model` 与 `--dcf`（推荐同时传 `--kline` 与 `--ledger`）：
```bash
.venv/bin/python3 .agents/skills/stock-rating/scripts/rating_engine.py \
  --model <公司名>/_data/model.json \
  --dcf <公司名>/_data/dcf_result.json \
  --kline <公司名>/_data/kline.json \
  --company A --size 4 --strategy M --confidence medium \
  --resonance-dims valuation=1,sector=1,catalyst=0.5,momentum=1 \
  --catalyst-ok false \
  --ledger _ratings_ledger.csv \
  --json -o <公司名>/_data/rating_result.json
```

### Phase 4：生成轻量化核心交付物（`valuation_only` 模式跳过；不产出 `.docx`）
严格遵循 [references/report-structure.md](./references/report-structure.md)（图优先 → 表其次 → 文殿后）：
1. `<公司名>/评级快照_YYYY-MM-DD.md` 与 `<公司名>/key-driver.md`（与 `rating_result.json` 和 `model.json` 100% 同源）。
2. `<公司名>/<公司名>_核心结论.html`（内置 `fair_value_anchor` 主锚标注、治理折价与衰减终值徽标、足球场区间矩形图〔双色加粗端线 + 中枢菱形 + 独立「可比同行估值」行〕，以及完整分部/管线深拆交互 Tab）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/render_core_html.py \
     --model <公司名>/_data/model.json \
     --dcf <公司名>/_data/dcf_result.json \
     --rating <公司名>/_data/rating_result.json \
     --content <公司名>/_data/html_content.json \
     --kline <公司名>/_data/kline.json \
     --reverse-dcf <公司名>/_data/reverse_dcf_brief.json \
     -o <公司名>/<公司名>_核心结论.html
   ```

### Phase 5：全链路一致性门禁、目录卫生与版本备份
1. **跨交付物单源真值门禁**（校验现价/基准日/主锚/评级一致 + 0 违禁词 + 底稿/Red Team/工作簿/目录卫生，须 `exit 0`）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/consistency_check.py \
     --model <公司名>/_data/model.json \
     --dcf <公司名>/_data/dcf_result.json \
     --rating <公司名>/_data/rating_result.json \
     --snapshot <公司名>/评级快照_YYYY-MM-DD.md \
     --key-driver <公司名>/key-driver.md \
     --html <公司名>/<公司名>_核心结论.html \
     --datasheet <公司名>/数字底稿.md \
     --red-team <公司名>/_data/red_team.md \
     --workbook <公司名>/<公司名>_DCF模型.xlsx \
     --manifest <公司名>/_data/audit_manifest.json \
     --check-dir-hygiene
   ```
2. **执行纪律与清理**：临时 PDF/PNG 仅放 `<公司名>/_data/qa/`，目检后立即 `rm -rf <公司名>/_data/qa`。
3. **季度回测与大版本备份 SOP**：
   - 季度评级命中率回测：`.venv/bin/python3 .agents/skills/stock-rating/scripts/backtest_ratings.py --ledger _ratings_ledger.csv`
   - 每逢重大技能版本发布（通过 `unittest` 后），运行 `_antigravity-investing-skills/scripts/sync_and_backup.sh <release-name>` 同步冻结并推送至公开备份仓 `https://github.com/hengjie0712-create/antigravity-investing-skills`。
