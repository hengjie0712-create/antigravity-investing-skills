---
name: earnings-and-thesis
description: A/H-share earnings preview, post-earnings review (业绩预告/快报/正式财报), and ongoing thesis / key-driver tracking (KD1-KDn, redlines, catalyst calendar). Triggers on "财报前瞻", "业绩前瞻", "财报点评", "业绩点评", "业绩预告点评", "业绩快报点评", "持仓逻辑跟踪", "KD复盘", "earnings preview", "earnings review", or "thesis check". Only for drafting analysis/tracking (searching existing brokerage commentary routes to `alphapai-research`); read-only on stock-rating model/rating core files.
---

# 财报跟踪与投资逻辑复盘工作流 (`earnings-and-thesis`)

覆盖上市公司**「业绩前瞻 → 业绩点评 → 持仓核心假设（KD）跟踪与日历滚动」**全周期跟踪，与 `stock-rating`（首次覆盖、模型更新、重评）严格分工、共享底稿。

> **⚠️ 文件写权限铁律（防状态污染）**：
> - **对 `stock-rating` 核心资产严格只读**：读取 `01_公司研究/<公司名>/数字底稿.md`、`_data/model.json`、`评级快照_*.md` 作为基线锚点。
> - **默认写入落点**：新建 `<公司名>/财报跟踪_<期别或KD复盘>_<YYYY-MM-DD>.md`（如 `财报跟踪_2026Q4前瞻_2026-12-21.md`、`财报跟踪_2026Q3点评_2026-10-28.md`、`财报跟踪_KD复盘_2026-12-21.md`）；仅在确认 `notes.md` 非其他流程状态文件时可追加带日期日志；**`key-driver.md` 仅在用户明确要求更新时才允许编辑**。
> - **绝对禁止修改**：`_data/model.json`、官方 DCF 目标价、康曼德三维评级（`S/A/B/C × 1-5 × K/M/D`）。**一旦业绩或新事实触发模型更新（`model-update`）或评级/作废红线，必须输出 [references/thesis-tracking-template.md](./references/thesis-tracking-template.md) 第四节的「交回 `stock-rating` 重评触发单」交回 `stock-rating` 执行！**

## 配套参考

- **A/H 股财报口径、披露窗口与点评规范**：[references/a-share-earnings-conventions.md](./references/a-share-earnings-conventions.md)（A 股法定披露期与 H 股差异、单季拆分、扣非拆解、方差表、强引用纪律与公司行动日历）
- **持仓逻辑跟踪与重评触发单模板**：[references/thesis-tracking-template.md](./references/thesis-tracking-template.md)（KD1–KDn 核对、升降级与作废红线、硬事件日历滚动、重评触发单）

## 数据源（自适应当前环境）

优先使用当前会话已挂载的可用数据源（连接失败或 `429/403` 时如实记录缺口并回退）：
- **`wisburg` MCP**：电话会纪要（`list-earning-calls` + `get-report-detail`，`category` 必须与来源列表一致，`kind` 原样透传）、卖方研报点评与目标价（`list-company-reports`）、资讯流（`list-feed`）与**宏观**发布日历（`list-macro-release-calendar`，不含公司解禁/除权/财报窗口）；先列表精准筛选，仅精调 3–5 篇防 `429`，禁调机构专属 `list-report-images`；
- **`alphapai-research` Skill**：最新财报公告、业绩预告/快报、券商点评、路演纪要与金融数据；
- **已接入的终端 MCP**：若会话挂载了 `wind` / `hexin` 等分项 MCP 则并用（数值型一致预期优先取此或 `alphapai-research`，取不到时显式标注 `[未获取财报前一致预期]`）；**未挂载的 MCP 跳过不探测**（借外部 Agent 调远程金融 MCP 时按 `AGENTS.md` 走 `agenthub_delegate(..., avoid_zcode_financial=true)`）；
- **最高真值**：巨潮资讯 (`cninfo.com.cn`) / 上交所 / 深交所 / HKEX 正式公告 PDF（数字精确到原文单位）及 `search_web`。

## 三大工作模式（自动识别其一执行）

### Mode A：财报前瞻（Earnings Preview）
1. 读取基线（如已在 `01_公司研究/<公司名>/` 建档，先读 `评级快照_*.md`、`key-driver.md` 与 `model.json` 当前期预期）。
2. 拉取财报前数值型一致预期（如有）、前季指引、高频指标（批价/销量/渗透率/开工率等）及卖方分歧点。
3. 构建 **三情景预期框（Beat / In-line / Miss）**：量化收入、毛利率、归母/扣非净利润区间及市场预期反应。
4. 列出本次财报最关键的 3–5 个观测量（挂钩 KD 编号）与电话会必问清单；若涉及关键预期重大变化，文末附重评触发单。
5. 输出归档至 `<公司名>/财报跟踪_<期别>前瞻_<YYYY-MM-DD>.md`。

### Mode B：财报点评（Earnings Review）
适用范围：**业绩预告、业绩快报、正式季报 / 中报 / 年报**（原则上 24–48 小时内完成；若滞后须显式注明）。
1. **先做单季拆分与口径对齐**：按 [references/a-share-earnings-conventions.md](./references/a-share-earnings-conventions.md) 拆出单季数据（警惕追溯重述），区分**归母净利**与**扣非归母净利**、双列披露股权激励等调整项。
2. **结论前置 + 量化方差表**：第一行标题直述「超预期 / 符合预期 / 低于预期」；表格列全 `实际 vs 财报前一致预期 vs 模型基准(如有) vs YoY vs QoQ vs Beat/Miss%`（缺失一致预期标 `[未获取财报前一致预期]`，严禁编造）。
3. **拆解核心驱动**：收入量价与分部 → 毛利率/费用率/减值与汇兑 → 资产负债表（合同负债/应收/存货/有息负债/商誉）→ 现金流（收现比、OCF/归母净利、CapEx/FCF）。
4. **强引用纪律**：核心数字与管理层原话须标具体文件/纪要名、日期与出处（有 URL 时用 Markdown 可点击链接）。
5. **对接 KD 与重评判定**：核对是否命中 `key-driver.md` 证伪阈值；若**归母净利偏离模型基准 >10%**（或命中任意红线），文末附「交回 `stock-rating` 重评触发单」。
6. 输出归档至 `<公司名>/财报跟踪_<期别>点评_<YYYY-MM-DD>.md`。

### Mode C：持仓逻辑与 KD 复盘（Thesis & Key-Driver Check）
1. 只读读取 `<公司名>/key-driver.md`、`评级快照_*.md`，锁定上次基线日期 `T0`。
2. 增量扫描 `T0` 至今的新公告、纪要、卖方报告与行业高频数据（`wisburg` 可传 `startTime` 拉增量）。
3. 按 [references/thesis-tracking-template.md](./references/thesis-tracking-template.md) 逐条给 `KD1–KDn` 打交通灯状态（`✅兑现 / ⚠️承压 / 🔴证伪`），检查 `key-driver.md` 定义的升降级条件与作废红线（优先看跌破悲观情景底线、重大政策/分红/监管公告及按板块波动率参数化的破位条件，而非机械套用「上涨 ±5% 即作废」）。
4. 在新生成的 `<公司名>/财报跟踪_KD复盘_<YYYY-MM-DD>.md` 中输出**滚动更新后的未来 6–12 个月硬事件日历**（仅当用户明确指示时才回写 `key-driver.md`）。
5. 给出唯一动作结论：**「维持跟踪」** 或 **「触发 `stock-rating` 模型更新 / 重评」**（附重评触发单）。

## 交付前自检
- [ ] 已读取既有基线目录（若有），文件统一按 `财报跟踪_<期别或KD复盘>_<YYYY-MM-DD>.md` 归档，未散落根目录
- [ ] 未改动 `_data/model.json`、官方目标价、三维评级或未授权的 `key-driver.md`
- [ ] 结论前置且量化，无空话；单季拆分已核对追溯重述；扣非与归母未混淆；一致预期为财报前口径
- [ ] 所有核心数字均标注来源与日期，缺失数据显式标注
- [ ] 命中红线或归母净利偏离模型基准 >10% 时已附统一「交回 `stock-rating` 重评触发单」
