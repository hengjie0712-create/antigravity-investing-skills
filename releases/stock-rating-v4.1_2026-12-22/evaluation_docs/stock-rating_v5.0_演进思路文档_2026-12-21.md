# `stock-rating` v5.0 演进思路文档（季中低耗增量更新与全生命周期评级系统）

> **编制日期**：2026-12-21
> **前序基线**：`stock-rating v4.0`（已全量落地验收并推送至公开仓 `https://github.com/hengjie0712-create/antigravity-investing-skills`，`main @ ca1b9ea`，Tag `stock-rating-v4.0`）
> **v5.0 定位**：**仅思路草案，供讨论确认**——在不动任何现行源码的前提下，规划从「**单次深度覆盖（v4.0）**」进化为「**全生命周期低耗事件驱动评级系统（v5.0）**」的核心架构。

---

## Executive Summary · 为什么需要 v5.0？

v4.0 已经解决了「**评得准、口径通、门禁严、可回归**」（四引擎统一 v4.0、`fair_value_anchor`、治理折价、`rating_evidence`、`--kline` 自适应红线、Red Team、全局台账与 10/10 单测）。

但在真实日常投研跟踪中，出现了一个新的效率瓶颈：**「纯文字跟踪（`earnings-and-thesis`，不改模型和评级）」与「全量重评（`stock-rating`，从头拉 25+ 条信源 + 重建全套模型与报告）」之间，缺乏一个低耗的中间齿轮。**

**v5.0 一句话目标**：借助 v4.0 已经固化的代码化推导引擎，引入 **「L0–L3 四级变速 + 1–2KB 基线摘要卡 + 声明式 JSON Patch + 防漂移强制升档闸门 + 全池零 Token 每日雷达」**，让季中 90% 的日常信息更新 **节省 70%–92% Token**，且保证模型不漂移、归因可追溯。

---

## 第一章 · 痛点拆解与 L0–L3 四级变速体系

### 1.1 四级更新路由对照表

| 档位 | 名称 | 典型触发场景 | 读取上下文体积 | 增量信源 | 修改范围 | 是否重绘 `.xlsx` / Red Team | 预估 Token | 省 Token |
|---|---|---|---|---|---|---|---|---|
| **L0** | 纯事件笔记 | 无关痛痒的行业新闻、券商复述老观点 | < 1 KB | 0 | 仅追加 `key-driver.md` 观察日志 | 否 / 否 | ~2k | **~97%** |
| **L1** | **极速行情/催化刷新** *(Mark-to-Market)* | 股价触碰波动率红线、均线动量切换、挂日期催化兑现、一致预期微调 | ~1 KB 摘要 | 0–1 条 | 仅刷新 `current_price`/`price_date`/`kline.json`（及可选 `catalyst_ok`）→ 脚本重算评级/HTML/台账 | 默认否（Q1 待定） / 否 | ~6k–8k | **~90%** |
| **L2** | **事件驱动增量补丁** *(Delta Patch)* | 月度销量/订单/MAU、单管线临床读出、价格战/关税影响 1–2 个分部假设、回购/融资改净现金 | ~1.5 KB 摘要 + 新事件文本 | 1–3 条 | AI 仅输出 ~30 行 `delta_patch.json` → `apply_patch.py` 无损合并、重算、产 Diff 卡与瀑布归因 | 是 / 默认否（撞红线例外） | ~15k–22k | **~75%** |
| **L3** | **季报/重大变局大重评** *(Full Quarterly Reset)* | 正式季报/中报/年报发布、重大并购分拆，或命中**第四章防漂移硬闸门** | 全量重拉 | 15–36 条 | 完整重跑 `stock-rating` Phase 0–5 + Red Team，重置基线并清零补丁计数 | 是 / 是 | ~80k–120k | 基线 (0%) |

### 1.2 核心架构要点
- **权限边界不变**：`earnings-and-thesis` 仍保持「只读核心模型」，若事件影响估值或评级，只需吐出标准化事件草案交由 `stock-rating --incremental`（L1/L2）或全量重评（L3）执行，**严禁绕过 L0/L1/R8 审计门禁**。
- **为什么 v4.0 是前提**：因为 v4.0 已把 `fair_value_anchor`、`governance_scorecard`、`rating_evidence`、`--kline` 动量与波动率红线全部代码化，L1/L2 才能「改几个字段 → 确定性算出新中枢、新评级、新信号」，而不需要大模型重新主观评一遍。

---

## 第二章 · 季内 90 天生命周期与省 Token 双杀手锏

### 2.1 典型已覆盖标的的 90 天更新节奏
- **Day 0（L3 季报大重评）**：三季报落地，建立完整基线 `baseline_v4`（`base_reset_date = Day 0`，`patch_count = 0`）。
- **Day 14（L1 极速刷新）**：股价单日波动触碰 `2.5×σ_60d` 红线，脚本刷行情与 K 线并重算赔率/评级，AI 仅写 3 行变化摘要。
- **Day 32（L2 Patch #1）**：月度销量/AI 调用量超预期，补 1 条公告信源，输出 `delta_patch.json` 更新 1 个分部参数。
- **Day 58（L2 Patch #2）**：竞品降价引发局部毛利假设调整，补 2 条信源，输出 Patch #2 并生成估值归因瀑布。
- **Day 75（L1 极速刷新）**：股价放量突破 MA20/MA60，动量分自动切为 `1.0`，重算四维共振与 `action_signal`。
- **Day 92（L3 下季财报大重评）**：正式财报发布（或接近 95 天超期阈值），全量重跑重置基线并清零补丁计数。

### 2.2 真正砍掉 75%–92% Token 的两个工程组件

| 组件（规划新增） | 输入 | 输出 | 工程契约 |
|---|---|---|---|
| **`scripts/extract_digest.py`** | 70KB `model.json` + `dcf_result.json` + `key-driver.md` | **1–2KB `baseline_digest.json`**（0 Token） | 仅保留：元信息、各分部名称与数组索引映射、当前主锚价/评级、KD1–KDn、最大 `S` 编号、`patch_count` 与距上次 L3 天数 |
| **`scripts/apply_patch.py`** | 原 `model.json` + `patches/YYYY-MM-DD_事件.patch.json` | 新 `model.json` + `history/` 旧版快照 + 单变量归因 JSON | 严格校验路径合法性、类型与边界（防负门店/负递延）；合并前自动归档旧版至 `_data/history/`；自动执行 `dcf_engine → rating_engine → HTML Diff` |

### 2.3 `delta_patch.json` Schema 草案

```json
{
  "patch_id": "2027-01-22_ai_pricing_update",
  "base_reset_date": "2026-12-21",
  "update_tier": "L2",
  "trigger_event": "公司公布 2026Q4 AI 产品月度调用量与 API 降价公告",
  "new_sources": [
    {
      "id": "S37",
      "title": "2026Q4 AI 视频月度调用量经营公告",
      "category": "公告/财报",
      "url": "https://example.com/announcement-20270122"
    }
  ],
  "market_refresh": {
    "price_date": "2027-01-22",
    "current_price": 26.80,
    "fx_rate": 0.92
  },
  "ops": [
    {
      "op": "replace",
      "path": "segments[3].substreams[1].volume[0:2]",
      "value": [24.0, 38.0],
      "reason": "API 日均调用量较基线提前 1 季度达标（S37）"
    },
    {
      "op": "replace",
      "path": "segments[0].gross_margin[0]",
      "value": 0.555,
      "reason": "短期补贴微压 0.5pct 毛利率（S37）"
    }
  ],
  "rating_hints": {
    "catalyst_ok": true,
    "catalyst_note": "2027-03 财报将验证 API 收入环比加速"
  }
}
```

---

## 第三章 · 估值归因瀑布与增量 Diff 交付形态

### 3.1 交付形态对照表

| 交付物 | L1 极速刷新 | L2 事件驱动补丁 | L3 季报大重评 |
|---|---|---|---|
| **HTML 首屏** | 新增可折叠「**本次刷新 Diff 条**」（仅 1 行：现价、动量、主锚空间、评级变化） | 新增可折叠「**本次变更 Diff 卡 + 单变量归因瀑布图**」 | 全新完整基线页，清空上一季度 Patch 链 |
| **`评级快照`** | 头部加血统标签 `L1-mtm (base=YYYY-MM-DD)`，正文聚焦赔率与动量变化 | 头部加血统标签 `L2-patch#N (base=YYYY-MM-DD)`，附补丁摘要表 | 重建正式 `L3-full` 快照，归档旧版 |
| **`.xlsx` 模型** | 默认跳过重绘（见 Q1） | 补丁合并后自动重算 `.xlsx` 并过 `audit_xlsx --manifest` | 全量重建 + 全层审计 |
| **`_ratings_ledger.csv`** | 新增 `update_tier=L1`、`base_reset_date`、`patch_id`、`anchor_delta_pct` | 新增 `update_tier=L2`、`base_reset_date`、`patch_id`、`anchor_delta_pct` | 新增 `update_tier=L3`、`base_reset_date=today`、`patch_id=""` |

### 3.2 为什么归因瀑布和分层台账很有价值？
- **一眼看清“为什么估值变了”**：`apply_patch.py` 可对每个 `op` 做独立单变量重算（O(k) 次毫秒级本地调用），精确算出「净现金/汇率贡献 +0.85、AI 分部增速上修 +4.20、核心毛利下修 -1.60、WACC 微调 -0.45」，杜绝黑盒调参。
- **区分「深研能力」与「季中调参能力」**：季度回测 `backtest_ratings.py` 可按 `update_tier` 拆开统计——L3 基线本身的 3M/6M 胜率是多少？季中 L2 补丁是带来了正超额还是追涨杀跌？

---

## 第四章 · 防模型漂移硬闸门与全池零 Token 每日雷达

### 4.1 4 条防模型漂移强制升档 L3 硬规则（Anti-Drift Guard）

| # | 硬规则 | 默认阈值 | 触发后动作 |
|---|---|---|---|
| **G1** | **时间超期** | 距 `base_reset_date` **> 95 天** | 强制拒绝 L1/L2，自动升级 **L3 季报级全量重评**（对齐最新财报） |
| **G2** | **补丁次数上限** | 同一基线上累计 **L2 补丁 ≥ 4 次** | 强制升级 **L3 全量重评**，防止补丁叠补丁导致模型结构撕裂 |
| **G3** | **估值/策略跳变** | 单次或累计补丁使**主锚变动 > ±20%** 或**策略跨档**（如 `M→K` / `K→D`） | 强制升级 **L3**（或见 Q3：允许 L2 + 局部定向 Red Team） |
| **G4** | **门禁/红线击穿** | 补丁**首次触发 R8 极端预期差** 或 **击穿 `key-driver.md` 预设红线** | 强制触发 **局部或全量 Red Team 审查**，严防顺着市场情绪滑坡 |

### 4.2 全池零 Token 每日巡检雷达（`watchlist_radar.py`，规划）
- 每天收盘后由本地 Python 脚本（可挂 `/schedule`）零 Token 扫描全部已覆盖公司：
  - 对比最新收盘价 vs `invalidation_levels.daily_move_pct / cum_move_pct`；
  - 检查 `MA20/MA60` 动量状态是否发生切换；
  - 检查 `key-driver.md` 挂日期催化是否临近/到期（≤7 天）；
  - 检查 `base_reset_date` 是否接近 95 天超期。
- **典型漏斗效应**：50 只已覆盖标的 → 纯脚本筛查出 3–5 只触发提醒 → 仅 1–2 只真正进入 AI L1/L2 更新，实现**大覆盖池、极低成本、实时鲜活**。

---

## 第五章 · 分阶段实施路线与待讨论问题（Q1–Q4）

### 5.1 三阶段路线建议

| 阶段 | 核心交付 | 预估工作量 | 验收标准 |
|---|---|---|---|
| **Phase 1（MVP 省 Token 核心）** | `extract_digest.py` + `apply_patch.py` + `stock-rating --incremental`（L1/L2 闭环 + `_data/history/` 快照链） | 1 天 | 在快手/长飞上实测跑通 1 次 L1 与 1 次 L2，单测覆盖路径合法性/回滚/省 Token 对比 |
| **Phase 2（可视化与防漂移）** | HTML「变更 Diff 卡 + 归因瀑布图」+ 4 条 Anti-Drift Guard 强制升档 + `评级快照` 血统头 | 0.5–1 天 | 单变量归因误差 `<0.01%`，命中 G1–G4 自动拦截并提示升档 |
| **Phase 3（全池雷达与分层回测）** | `watchlist_radar.py` 每日零 Token 巡检 + `_ratings_ledger.csv` 新增 4 列 + `backtest_ratings.py` 分层归因 | 0.5 天 | 模拟 10 只标的池巡检 JSON/通知输出准确，回测能区分 L1/L2/L3 收益贡献 |

### 5.2 待你拍板的 4 项设计问题（Q1–Q4）

| # | 设计问题 | 推荐默认方案（A） | 备选方案（B） | 影响 |
|---|---|---|---|---|
| **Q1** | **L1 极速行情刷新是否重绘 `.xlsx`？** | **(推荐) L1 默认跳过重绘 `.xlsx`**（仅刷 JSON/评级/HTML/台账，秒级完成），仅 L2 参数变更时重绘 Excel | L1 也同步更新 `Assumptions` 现价并重跑 LibreOffice（慢 ~10 秒/只） | L1 更新速度与 Excel 现价实时性 |
| **Q2** | **防漂移闸门阈值设置** | **(推荐) `95 天 / 4 次 L2 / ±20% 主锚变动`** | 更宽松（`120 天 / 6 次 / ±25%`）或更严格（`90 天 / 3 次 / ±15%`） | 模型鲜活度 vs 季中重评频率 |
| **Q3** | **中枢变动 `>±20%` 或策略跨档时的处置** | **(推荐) 允许「L2 补丁 + 局部定向 Red Team」先落盘，并标提醒**；仅超 95 天/≥4 次强制 L3 | 只要跳变 `>±20%` 或跨档一律硬阻断，强制升级 L3 全量重评 | 敏捷性 vs 极值防错强度 |
| **Q4** | **全池零 Token 每日巡检雷达（`watchlist_radar.py`）节奏** | **(推荐) 纳入 v5.0 Phase 3 一并落地**（脚本轻量，纯标准库零依赖） | 先专注做好单股增量更新（v5.0），全池雷达留到 v5.1 | 覆盖池自动化程度 |

> **下一步**：请告诉我你对 **Q1–Q4** 的想法（或直接回复哪些地方想调整），确认后我再起草 `stock-rating v5.0` 的正式代码级更新蓝图。
