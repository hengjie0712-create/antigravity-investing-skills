# 智堡（Wisburg）MCP 取数与使用规范 (`wisburg-mcp-guide`)

> **定位**：当环境中已挂载 `wisburg` MCP 时，默认将其纳入 `stock-rating` 的 **Phase 1 多源取数** 与 **跟踪更新增量扫描**，作为「卖方研究观点、财报电话会纪要、行业专题与宏观序列」的标准信息源。

---

## 一、信息源优先级与交叉验证纪律

1. **财务数字以一手公告为最高真值**：公司三表、分部收入、现金流、股本与资本结构**必须优先核对年报/季报/20-F/6-K 原文**；智堡返回的卖方研报与电话会纪要用于补充管理层口径、一致预期、盈利预测分歧与催化剂，不得用卖方二手转述替代财报原文。
2. **明确区分口径标签**：在 `数字底稿.md` 与报告附录一 `表 A1-3` 来源索引中，所有引自智堡的条目须注明：
   - 工具名 + 报告/指标 ID + 发布日期（例如：`智堡 MCP · list-company-reports #116078，2026-11-18`）
   - 属性标签：`[电话会纪要]`、`[卖方摘要]`、`[投行行业]`、`[政策文献]`、`[宏观数据]`
3. **优雅降级**：若当前环境未连接 `wisburg` MCP，或遇网络异常 / `403` / `429`，在 `数字底稿.md` 的数据缺口说明中注明原因，并平滑回退至其他公开信息源，不得中断研究流程。

---

## 二、研究环节 → 智堡 MCP 工具映射表

| 研究环节 | 首选工具 | 详情/续查工具 | 典型用途 |
| :--- | :--- | :--- | :--- |
| **管理层指引与业绩会原话** | `list-earning-calls` | `get-report-detail(category="ec")` | 获取近 2~4 季财报电话会纪要、CapEx/毛利率指引、管理层问答原话 |
| **卖方一致预期与多空分歧** | `list-company-reports` | `get-report-detail(category="company")` | 汇总海外投行 + 国内券商近 6~12 个月个股研报、目标价调整与核心假设 |
| **行业景气度与策略专题** | `list-institutional-reports` | `get-report-detail(category="ib")` | 拉取行业供需、竞争格局、产业链与大类资产卖方观点 |
| **监管政策与央行/智库口径** | `list-archive-reports` | `get-report-detail(category="archive")` | 检索央行报告、监管政策文件及 IMF/BIS 等公开权威文献 |
| **近期催化与事件归因** | `list-feed`、`list-market-daily` | `get-report-detail`（按需） | 梳理近 30~180 天事件流与市场定价变化；`list-feed` 自带 300 字正文，适合快速扫盘 |
| **宏观锚点与 WACC 校验** | `list-macro-series`、`list-macro-release-calendar` | `get-macro-series-detail`、`list-macro-series-values` | 拉取无风险利率、CPI、PMI、社融等宏观序列与未来发布日程，校验周期定位与折现率 |
| **深度背景与市场观察** | `list-articles`、`list-mikko-logs` | `get-article-detail`、`get-mikko-log-detail` | 补充宏观/主题深度分析与实时市场短评（按需使用，非必选） |
| **图表素材参考** | `list-images` | — | 获取行情与宏观信息图直链（仅作辅助参考，报告核心图表仍基于单源真值自绘） |

---

## 三、参数规范与避坑清单

1. **先列表筛选，再按需读详情（防 `429` 限流）**：
   - 智堡存在隐性速率限制（触发返回 `429`），**禁止对列表结果无差别全量调用 `get-report-detail`**。
   - 标准动作：先用 `query` + `startTime` + `first: 10~20` 精准检索 → 按标题、机构多样性与时效性精选最相关的 **3~5 篇**（涵盖多空不同视角）调用详情。
2. **时间参数带 `+08:00` 时区偏移**：
   - `startTime` / `endTime` 统一使用如 `2026-06-01T00:00:00+08:00` 格式，避免纯日期按 UTC 00:00 解析造成 8 小时偏差。
3. **`get-report-detail` 必传 `category` 与 `kind`**：
   - `category` 严格与来源列表一致：`ib`（投行研报）、`company`（企业研究）、`archive`（公开文献）、`ec`（电话会纪要）。
   - 若列表条目返回了 `kind`（`report` / `broker_industry` / `broker_equity`），调详情时须**原样透传**，避免相同数字 ID 命中错误券商报告。
4. **检索关键词技巧**：
   - 港美股与跨市场标的建议同时留意中文简称与常用代码/别名（如先搜中文简称 `腾讯`、`英伟达`、`长飞光纤`，结果偏少时再补搜英文简称或行业关键词）。
   - `query` 传入时按相关度排序，省略时按发布时间倒序；跟踪更新（自上次 `评级快照` 日期起）建议结合 `startTime` 精确划定增量窗口。
5. **宏观序列查询两步法**：
   - 先 `list-macro-series` 找 `series_id`（`ser_` 开头）→ 再用 `get-macro-series-detail` 看定义与最新日期 → 如需历史趋势再调 `list-macro-series-values`（显式指定 `from`/`to` 与 `measure`，如 `native`/`yoy`/`mom`）。

---

## 四、账号权限边界（当前为智堡 AI 会员）

- **可用**：上述表格中全部 16 个工具（含个股/投行/文献/电话会列表与 Markdown 详情、资讯流、日报、文章、Mikko 日志、4 个宏观数据工具、`list-images`）。
- **不可用（仅机构账号）**：
  - **`list-report-images`**：默认不调用（AI 会员调用返回 `Institutional account required`）。
  - **报告原始 PDF 直链（`URL`）**：仅获授权机构账号返回；AI 会员读取 Markdown 摘要即可。
