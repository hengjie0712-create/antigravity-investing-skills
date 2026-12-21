---
name: stock-rating
description: >-
  End-to-end single-stock deep research, valuation modeling, and 3D stock rating
  workflow (三维股票评级体系: S/A/B/C × 1-5 × K/M/D). Automatically trigger whenever
  the user asks in Chinese or English to rate, research, or value a listed company —
  including phrases like "给XX公司评级", "帮我给XX评级", "XX公司评级", "股票评级",
  "研究XX公司", "深度研究XX", "一键研究公司", "给XX做DCF/估值/rNPV/SOTP模型",
  "更新XX评级或估值", initiate coverage, or update a stock rating. Delivers the
  streamlined v3.6 suite: live-formula multi-tab XLSX with segment/pipeline deep
  dives, enriched offline interactive ECharts HTML dashboard with brief Reverse DCF
  expectations & Variant Perception check, rating snapshot, key-driver tracker,
  and single-source-of-truth data sheet (no Word DOCX report, no position sizing).
---

# 三维股票评级 · 一键公司研究工作流 (`stock-rating` v3.6)

面向 A/H/美全行业上市公司的标准化深度投研闭环：**三通道深度取数（Alpha派 / 智堡 / 公开权威源）→ Phase 1.5 商业本质前置审视 → 8 大原型 × 4 大引擎 + Alibaba/MiniMax 极致收敛分部深拆页（L0 R1–R7 硬门禁 + 坐标级 L1–L6/L6b/L6c 审计，`Sources` 永久置底）→ 纯粹三维股票评级与轻量化核心双件套（`.xlsx` + 业务增强版 `.html`，不再产出 Word `.docx` 报告）**。

> **核心纪律**：
> 1. **先业务后财务**：禁止对核心分部拍单一增速或对金融/创新药/控股地产硬套工业 DCF；先锁原型与估值方法，完成口径裁定与底层拆解再出估值。
> 2. **单源真值 & 纯股票评级**：以 `数字底稿.md`、`model.json`、`dcf_result.json`、`rating_result.json` 为唯一真值派生全部交付物；缺失数据显式标「未找到」；**只做纯股票研究评级与信号判断，绝不输出任何仓位比例或建仓批次建议**。
> 3. **统一运行环境**：全部脚本调用统一使用工作区 `.venv/bin/python3` 与 `/Applications/LibreOffice.app/Contents/MacOS/soffice`。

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
| Phase 2 建模、公式与审计 | [references/dcf-audit-standard.md](./references/dcf-audit-standard.md) | 4 大引擎、10 种驱动、L0 R1–R7 硬门禁（`--strict-depth`）、L1–L6 审计 |
| Phase 3 股票三维评级 | [references/rating-framework.md](./references/rating-framework.md) | S/A/B/C × 1~5 × K/M/D 决策树、固定内部锚赔率通道、结构化四维共振、置信度与作废红线 |
| Phase 4–5 交付与排版 | [references/report-structure.md](./references/report-structure.md) | 轻量化五件套（`.xlsx` + 增强版 `.html` + 3 份 MD 档案）、HTML 全量内嵌 DCF 深拆规范、图优先→表其次→文殿后守则 |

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
1. 构建 `<公司名>/_data/model.json`（**`"schema_version": "3.6"`**）：满足底层驱动、核心分部/管线 ≥70%（按营收或 `|rNPV|`/`|attr_val|`）配有效 `deep_dive`（≥20 字 `business_essence` + 竞品对标 + ≥2 条前瞻判断；**单一主业多产品公司同样强制逐板块配齐，严禁仅留总览**）、Biotech 必配完整 `pipeline_catalog` 且禁打包 >10%；`consensus` 须补齐 `broker_forecasts` 激活「口径与卖方预期」tab，与 Non-IFRS 卖方对比时须补充 `sbc_addback` / `model_adjusted_ni` 对齐口径（严禁把 SBC 加回 UFCF）；触发极端偏离时必填 `variant_perception`。
2. **估值计算与 L0 硬门禁（R1–R8）**（v3.6 要求 **≥7/8 且 R1/R2/R6/R7/R8 全过**；失败直接 `exit 2` 不落盘）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/dcf_engine.py \
     <公司名>/_data/model.json -o <公司名>/_data/dcf_result.json \
     --strict-rigor --strict-depth --strict-variant
   ```
   核查告警：`method_divergence_pct > 25%`、终值稳态、盈利质量体检、跨口径与 R8 预期差提示。
3. **联动 `reverse-dcf` 生成业务视角现价隐含预期简版**（供 HTML 第五节直观展示）：
   ```bash
   .venv/bin/python3 .agents/skills/reverse-dcf/scripts/reverse_dcf_engine.py \
     --from-model-json <公司名>/_data/model.json \
     --from-dcf-result <公司名>/_data/dcf_result.json \
     -o <公司名>/_data/reverse_dcf_brief.json
   ```
4. **生成活公式工作簿 + CJK 自适应排版 + 坐标级清单**：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/build_dcf_xlsx.py \
     <公司名>/_data/model.json -o <公司名>/<公司名>_DCF模型.xlsx \
     --manifest <公司名>/_data/audit_manifest.json
   ```
5. **L1–L6 坐标级、重算、深度与版面防裁切审计**（0 错误、0 循环、100% 缓存、L1 <0.1%、R7 PASS、L6 = 0 溢出）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/audit_xlsx.py \
     <公司名>/<公司名>_DCF模型.xlsx --recalc --sanitize \
     --strict-rigor --strict-depth --strict-layout \
     --mirror <公司名>/_data/dcf_result.json \
     --manifest <公司名>/_data/audit_manifest.json
   ```

### Phase 3：三维股票评级与四维共振（纯评级，无仓位）
按 [references/rating-framework.md](./references/rating-framework.md) 走完决策树（K 档上行固定锚定内部模型中枢、下行固定锚定内部悲观情景估值；悲观高于现价时下行自动记 `0%` 并触发 R8），**必传 `--model` 与 `--dcf` 自动锁定赔率**（确需手动覆写须附 `--override-rationale`），调用引擎校验并产出 `rating_result.json`：
```bash
.venv/bin/python3 .agents/skills/stock-rating/scripts/rating_engine.py \
  --model <公司名>/_data/model.json \
  --dcf <公司名>/_data/dcf_result.json \
  --company A --size 4 --strategy M --confidence medium \
  --resonance-dims valuation=1,sector=1,catalyst=0.5,momentum=1 \
  --catalyst-ok false \
  --json -o <公司名>/_data/rating_result.json
```

### Phase 4：生成轻量化核心交付物（`valuation_only` 模式跳过；不产出 `.docx`）
严格遵循 [references/report-structure.md](./references/report-structure.md)（图优先 → 表其次 → 文殿后）：
1. `<公司名>/评级快照_YYYY-MM-DD.md` 与 `<公司名>/key-driver.md`（与 `rating_result.json` 和 `model.json` 100% 同源）。
2. `<公司名>/<公司名>_核心结论.html`（先用 `--init-content` 生成 `html_content.json` 骨架并填定性内容；渲染器自动将 DCF 工作簿全部 `分部_*`/`管线_*` 深拆、行业口径裁定、`SOTP交叉验证` 与卖方券商明细完整内嵌进「四、业务 / 资产驱动与核心预测」交互卡片栏，无需再另出 Word 报告）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/render_core_html.py \
     --model <公司名>/_data/model.json \
     --dcf <公司名>/_data/dcf_result.json \
     --rating <公司名>/_data/rating_result.json \
     --content <公司名>/_data/html_content.json \
     --reverse-dcf <公司名>/_data/reverse_dcf_brief.json \
     -o <公司名>/<公司名>_核心结论.html
   ```

### Phase 5：一致性门禁与目录清理（必做）
1. **跨交付物单源真值门禁**（校验现价/基准日/评级/中枢一致 + 0 违禁品牌与仓位词，须 `exit 0`）：
   ```bash
   .venv/bin/python3 .agents/skills/stock-rating/scripts/consistency_check.py \
     --model <公司名>/_data/model.json \
     --dcf <公司名>/_data/dcf_result.json \
     --rating <公司名>/_data/rating_result.json \
     --snapshot <公司名>/评级快照_YYYY-MM-DD.md \
     --key-driver <公司名>/key-driver.md \
     --html <公司名>/<公司名>_核心结论.html
   ```
2. **执行纪律与清理**：目检每件交付物最多 1 轮（HTML 浏览器实景与 Excel 关键页 PDF 抽检），临时 PDF/PNG 仅放 `<公司名>/_data/qa/`，完成后立即 `rm -rf <公司名>/_data/qa`，确保公司顶层仅留干净五件套（`.xlsx` + `.html` + 3 份 `.md`）、无 `__pycache__`/`.DS_Store`/多余 DOCX/PDF/PNG。
