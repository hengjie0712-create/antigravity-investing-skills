---
name: cas-3-statement-model
description: "Standalone integrated three-statement Excel model (Income Statement, Balance Sheet, Cash Flow) following Chinese Accounting Standards (CAS) and institutional Excel engineering standards. Triggers on \"A股三表模型\", \"三表建模\", \"CAS 3-statement model\", or \"独立三表 Excel 模型\". Note: for full single-stock deep research, Commando 3D rating, and DCF deliverables, use `stock-rating` instead."
---

# CAS 三表财务建模工作流 (`cas-3-statement-model`)

用于为非金融 A 股（并兼容 H/US 口径对照）上市公司构建**独立、活公式、可审计的三表联动 Excel 模型**（利润表 / 资产负债表 / 现金流量表）。**不适用于银行、保险、券商等金融企业**（不适用常规 DSO/DIO 与 Debt 附表）。

> **职责与写权限边界**：
> - 本技能专注**独立三表 Excel 建模**与 **CAS 会计准则差异口径**（[references/cas-accounting-differences.md](./references/cas-accounting-differences.md) 可供 `stock-rating` 与 `reverse-dcf` 复用）。
> - **只要任务包含 DCF 估值、目标价或三维评级（`S/A/B/C × 1-5 × K/M/D`），一律交由 `stock-rating` 执行**。
> - **对 `stock-rating` 核心资产严格只读**：不得覆盖 `01_公司研究/<公司名>/_data/model.json`、`数字底稿.md`、官方 DCF/评级快照。

## 配套参考

- **CAS 会计科目与差异对照表**：[references/cas-accounting-differences.md](./references/cas-accounting-differences.md)（利润表/资产负债表/现金流量表核心科目、常见陷阱及对 US-GAAP/IFRS 校正）
- **Excel 工程与公式配平规范**：[references/excel-standards.md](./references/excel-standards.md)（蓝黑绿配色、核心钩稽公式、配平校验、信用指标阈值与 LibreOffice 重算审计）

## 数据源（自适应当前环境）

优先使用当前会话已挂载的可用数据源（连接失败或 `429/403` 时如实记录缺口并回退）：
- **`wisburg` MCP**：公司研报与电话会纪要（先列表精准筛选，仅精调 3–5 篇防 `429`；`category` 与来源列表一致；禁调机构专属 `list-report-images`）；
- **`alphapai-research` Skill**：A/H 股公告、研报、纪要、点评与金融数据查询；
- **已接入的终端 MCP**：若当前会话已挂载 `wind` / `hexin` 等分项 MCP 则并用；**未挂载的 MCP 跳过不探测**（借外部 Agent 调远程金融 MCP 时按 `AGENTS.md` 走 `agenthub_delegate(..., avoid_zcode_financial=true)`）；
- **最高真值**：巨潮资讯 (`cninfo.com.cn`) / 上交所 / 深交所 / HKEX 一手财报 PDF 与用户提供的 Excel/PDF 原件（美股 SEC 文件在无直连通道时回退 `search_web` 或用户原件）。

## 五阶段执行流程

### Phase 0：锁定口径与模型结构
1. 明确会计准则（**CAS** / HKFRS / US-GAAP）、财年截止日（A 股普遍 `12-31`）、合并口径与币种单位（核实原文是**元 / 千元 / 万元 / 亿元**，全表统一为同一量级）。
2. 明确历史期（通常 3–5 年年报 + 最新 YTD）与预测期（通常 3–5 年），以及是否分情景。
3. 建议 Sheet 组织：`假设与目录(Assumptions)` → `利润表(IS)` → `资产负债表(BS)` → `现金流量表(CF)` → `营运资本(NWC)` → `资产与折旧摊销(D&A)` → `有息负债与利息(Debt)` → `校验与信用指标(Checks)`。

### Phase 1：采集历史三表与附注校验
1. 从一手财报提取完整历史三表及附注：分部收入/毛利、所得税有效税率（高新技术企业 `15%` 等）、非经常性损益、受限货币资金、应收票据/款项融资、存货跌价、在建工程转固节奏、借款期限与利率、租赁负债、盈余公积/分红与回购。
2. 对照 [references/cas-accounting-differences.md](./references/cas-accounting-differences.md) 校验重分类口径。

### Phase 2：构建驱动假设与辅助附表
1. **收入与毛利**：按分部量/价或核心经营驱动拆分，毛利率使用 `(营业收入 - 营业成本) / 营业收入`。
2. **期间费用**：区分销售、管理、研发（若披露大额开发阶段资本化，单列核查其对利润与无形资产的影响）、财务费用（拆出利息收入与利息支出）；**禁止将增值税混入营业收入或税金及附加**。
3. **辅助附表联动（防重复计算与防循环引用）**：
   - `NWC`：应收账款/票据、存货、预付、应付账款/票据、合同负债（预收款），按 `DSO / DIO / DPO` 驱动；
   - `D&A`（**防双计 CapEx**）：`在建工程 = 期初 + CapEx - 转固`；`固定资产原值 = 期初 + 转固 - 处置`（直接购置固定资产单独列行）；同步覆盖无形资产/开发支出与使用权资产摊销；
   - `Debt`：`短期借款 + 一年内到期非流动负债（拆出并去重长期借款/债券/租赁部分）+ 长期借款 + 应付债券 + 租赁负债`；默认以**期初余额**算利息且**以现金为 BS 配平 plug**（不设循环贷），彻底避免循环引用。

### Phase 3：三表联动与强制配平
严格遵循 [references/excel-standards.md](./references/excel-standards.md)：
- `净利润 (IS) → 经营活动现金流起点 (CF 间接法)`
- `期末未分配利润 (BS) = 期初未分配利润 + 归母净利润 - 提取法定盈余公积(通常为归母净利10%，累计达注册资本50%可停提) - 宣告的归母现金股利`（盈余公积单列滚存）
- `期末现金余额 (CF) + 受限资金桥接项 = 货币资金 (BS)`
- `资产总计 - 负债和所有者权益总计 = 0`（每一历史期与每一预测期均须 = 0）
- 在 `Checks` 表设置 **BS 配平 / 现金勾稽 / 未分配利润滚存 / 借款勾稽 / 递延税核对** 五项自动校验。

### Phase 4：生成 Excel 与 LibreOffice 重算审计
1. 使用工作区 `.venv/bin/python3` + `openpyxl` 生成全活公式 `.xlsx`：**硬编码输入蓝字（附来源批注）、同表公式黑字、跨表链接绿字**。
2. **强制重算与零错误校验**：
   - 优先调用：`.venv/bin/python3 /Users/hengjie/Documents/投研工作台/01_公司研究/.agents/skills/stock-rating/scripts/audit_xlsx.py <输出文件>.xlsx --recalc --sanitize`；
   - 或调用 `/Applications/LibreOffice.app/Contents/MacOS/soffice --headless --convert-to xlsx --outdir <独立临时目录> <输出文件>.xlsx`（不可同目录同名覆盖），再扫描确认 `0` 个 `#REF! / #DIV/0! / #VALUE! / #NAME? / #N/A` 且所有 `Checks = 0`。
3. 命名规范：`[公司简称或代码]_三表模型_[YYYY-MM-DD].xlsx`（若已建档归入 `01_公司研究/<公司名>/`，不得覆盖既有 `*_DCF模型.xlsx`）。

### Phase 5：交付前自检
- [ ] 非金融企业适用性确认；全表单位统一，未混用元/千元/万元/亿元
- [ ] 无硬编码推导值，所有原始输入已标来源批注；未覆写 `stock-rating` 核心文件
- [ ] 历史与预测每一期 `Assets - Liabilities - Equity = 0`，未分配利润已单列盈余公积与分红
- [ ] 在建工程转固与 CapEx 无重复计算；受限资金差异已桥接
- [ ] 经 LibreOffice 重算，缓存值完整、公式零报错、零未声明循环引用
