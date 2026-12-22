# 全行业估值建模与七层验证金字塔 v4.1 (`dcf-audit-standard`)

> **v4.1 核心原则**：100% 向下兼容 v1/v2/v3.x/v4.0 `model.json`（数据契约 `schema_version` 维持 `"4.0"`，旧模型默认沿用 `R1–R6` 不回归）；新模型（`schema_version >= "4.0"` 或显式 `--strict-rigor --strict-depth --strict-variant`）强制启用 **L0 R1–R8 硬门禁**，要求 **≥ 7/8 且 R1/R2/R6/R7/R8 全过**；统一通过 **L0 硬门禁 + 坐标级 L1 (`--manifest`) + L2–L5 重算审计 + L6/L6b/L6c 防裁切与紧凑度审计 (`--strict-layout`)**。

---

## 一、四大估值引擎与自适应活公式工作簿架构

单命令入口：`build_dcf_xlsx.py <model.json> -o <xlsx> --manifest <audit_manifest.json>`（主 DCF 与 5 类经营原型动态前置 Sheet，内部路由 `xlsx_alt_builders.py` 构建金融 RI / 创新药 rNPV / 集团地产 SOTP 活公式工作簿并同步写入坐标级 `audit_manifest.json`）。

### 1. 八大原型 → 估值方法 → 覆盖状态与动态工作表映射表

**估值方法推断优先级 `resolve_valuation_method(m)`**：①显式 `m["valuation_method"]`（`dcf|residual_income|rnpv|sotp`）→ ② `m.get("archetype")` 或 `industry_model.archetype`（`financials→residual_income`、`biotech_pipeline→rnpv`、`sotp_rnav→sotp`）→ ③存在 `financials_model`/`rnpv_model`/`sotp_model` → ④默认 `"dcf"`。若原型与方法非白名单组合（如 `financials` 强跑 `dcf`）且无 `method_override_rationale`，写入告警并在 `--strict-rigor` 下拦阻。

| # | `archetype` | `valuation_method` | `coverage_status` | 主工作簿动态前置 / 核心 Sheet 架构 |
|---|---|---|---|---|
| 1 | `supply_demand`（周期供需） | `dcf` | `full` | `行业供需与价格` + DCF 标准表 |
| 2 | `resource_mining`（资源矿产） | `dcf` | `full` | `行业供需与价格` + DCF 标准表 |
| 3 | `consumer_retail`（消费连锁） | `dcf` | `full` | `行业盘子与门店渠道`（行业 TAM + `store_rollforward` 开闭店与新店折扣全活公式 + 残差校验）+ DCF 标准表 |
| 4 | `internet_platform`（互联网/游戏/SaaS） | `dcf` | `full` | `行业盘子与用户变现`（行业 TAM + `user_funnel` 漏斗与递延全活公式 + 残差校验）+ DCF 标准表 |
| 5 | `hardtech_orders`（硬科技制造） | `dcf` | `full` | `下游渗透与订单份额`（下游销量×渗透率×份额×ASP年降 + 残差校验）+ DCF 标准表 |
| 6 | `financials`（银行/保险/券商） | `residual_income` | 银行 `full`；保险/券商 **`limited`** | `导读` / `金融核心驱动与ROE` / `Assumptions` / `权益与剩余收益` / `估值汇总` / `Sensitivity` / `Scenarios` / [`一致预期与校验`] / `历史数据` / `Sources` |
| 7 | `biotech_pipeline`（创新药管线） | `rnpv` | `full` | `导读` / `研发管线与rNPV` / `Assumptions` / `估值汇总` / `Sensitivity` / `Scenarios` / [`一致预期与校验`] / `历史数据` / `Sources` |
| 8 | `sotp_rnav`（综合集团/地产开发） | `sotp` | 控股/含 `dev_cashflows` `full`；静态 `property_rnav` **`limited`** | `导读` / `分部SOTP与RNAV` / `Assumptions` / `估值汇总` / `Sensitivity` / `Scenarios` / [`一致预期与校验`] / `历史数据` / `Sources` |

*注*：v1 旧模型（既无 `industry_model` 又无 `store_rollforward`/`user_funnel`）不建前置表，保持 10-Sheet 零回归。

### 2. DCF 标准表清单（10~12 Sheet 自适应）
1. `导读`：封面说明、颜色规范、核心估值速览、**L0 建模扎实度 8 项仪表面板**、双重上市对比与现价隐含预期摘要。
2. **动态前置业务/行业表** *(按 5 类经营原型动态命名)*：口径裁定 + 行业需求/供给/价格指数或门店滚动/用户漏斗与递延全活公式 + 外部锚点残差校验。
3. `Assumptions`：全模型唯一硬编码蓝色输入区（资本结构、CAPM/双重上市、分部驱动参数与逻辑/来源列、毛利/费用/D&A/CapEx/NWC、终值参数）。
4. `Income Forecast`：全 10 种分部驱动活公式（含绿色跨表直连前置表）；Bottom-Up 模式推导 `分部营收 → 分部毛利 → ≥2 项不同费用 → EBIT → NOPAT → 财务费用/非经营/税/少数股东 → 归母净利润 / EPS / 隐含 PE`。
5. `UFCF`：自适应资产滚动法 D&A vs 收入比例法、余额法 NWC vs 增量法、过渡年 `base_is_transition` 与年中精确折现 `stub_fraction`。
6. `WACC`：CAPM 股权成本 `re`、税后债务成本、单上市或 `dual_listing` 合并市值权重、完整净负债桥接。
7. `DCF`：PGM（主估值）+ EM（交叉校验）双方法桥接、终值占比与稳态校验、方法分歧告警、**现价隐含预期**（Python 求解值明确标注 `[外部反推快照]`）。
8. `Sensitivity`：PGM `WACC × g` 与 EM `WACC × Exit Multiple` 两组全活公式二维敏感性网格。
9. `Scenarios`：乐观 25% / 基准 50% / 悲观 25% 真实驱动三情景活公式（无禁用 `growth_scale`）。
10. `一致预期与校验` *(有有效 `consensus` 或 `ytd_bridge` 时生成)*、`历史数据`、`Sources`。

---

## 二、DCF 十种分部经营驱动模式选型表

> 核心分部（占基期营收 **≥ 70%**）必须从以下 **9 种结构化驱动（1~9）**中选择，填写 `rationale`（≥ 10 字）与真实存在于 `sources[].id` 的 `source_ids` 外键；模式 10（`growth`）仅限尾部小分部（< 30%）或 v1 兼容。

| # | `driver_type` | 核心公式（与 Excel 活公式 1:1 对拍） | 适用行业与场景 |
|---|---|---|---|
| 1 | `volume_price` | `Rev[t] = volume[t] × price[t] × scale_factor` | 销量与均价清晰披露的制造、商品、大单品消费 |
| 2 | `index_index` | `Rev[t] = base_revenue × volume_index[t] × price_index[t]`（可 `link_industry_price_index: true`） | 周期供需型核心产品（光棒光纤、化工、航运） |
| 3 | `capacity_util_price` | `Rev[t] = capacity[t] × utilization[t] × price[t] × scale_factor` | 产能约束明确的资源矿产、晶圆代工、重资产化工 |
| 4 | `tam_share` | `Rev[t] = tam[t] × share[t] × price_or_take_rate[t] × scale_factor`（可 `link_industry_demand`） | 广告/电商大盘份额、车载零部件/硬科技渗透率驱动 |
| 5 | `driver_product` | `Rev[t] = (∏ factor_i[t]) × scale_factor / divisor`（单因子可标 `role: "price"` 联动 `unit_cost`） | 多因子乘积：整车销量×渗透率×份额×ASP、矿石量×品位×回收率×金属价 |
| 6 | `factor_growth` | `Rev[t] = Rev[t-1] × ∏(1 + factor_i.growth[t])`（**至少 2 个有效因子**才计入结构化驱动） | 多因子增速乘积（客流量增速×客单价增速等） |
| 7 | **`store_rollforward`** *(v3.1 加固)* | `opening_stores[t] = closing_stores[t-1]`；`closing_stores[t] = opening_stores[t] + new_openings[t] − closures[t]`（**若 `closures[t] > opening_stores[t] + new_openings[t]` 直接抛 `ValueError`**）；`avg_stores[t] = opening_stores[t] − (1 − closure_maturity) × closures[t] + new_store_maturity × new_openings[t]`；`effective_stores[t] = (opening_stores[t] − (1 − closure_maturity) × closures[t]) + new_store_maturity × new_store_sales_ratio × new_openings[t]`；`Rev[t] = effective_stores[t] × store_sales[t] × scale_factor`（默认 `closure_maturity=0.5`, `new_store_maturity=0.5`, `new_store_sales_ratio=1.0`） | **消费连锁 / 餐饮 / 零售品牌首选**（同步校验期初门店×单店年销×换算系数与 `base_revenue` 偏差） |
| 8 | **`user_funnel`** *(v3.1 加固)* | `paying = mau × pay_rate`（`pay_rate > 1` 截断并告警），`bookings = paying × arppu × periods_per_year × scale_factor / divisor`；递延模块支持 `base_deferred_months_remaining` 自动推首年确认率，`Rev[t] = def_open[t] × opening_recog_rate[t] + bookings[t] × recog_rate_current[t]`，`def_close[t] = def_open[t] + bookings[t] − Rev[t]`（**若 `def_close < −1e-6` 抛 `ValueError`**），输出 `delta_deferred_revenue[]` 提示防与 NWC 重复计算 | **互联网平台 / 游戏 / SaaS 首选** |
| 9 | **`composite_streams`** *(v3.2 新增)* | `substreams[]` 各子流独立选用 1~8 任一结构化驱动与毛利/单位成本参数，递归汇总营收与毛利（支持 `substream_overrides` 情景覆盖），并在 `分部_*` 深拆页展开 | **多模式复合业务（如可灵 AI：C 端订阅 + B 端企业 API + 定制方案）** |
| 10 | `growth` *(受限)* | `Rev[t] = Rev[t-1] × (1 + growth[t])` | **仅限占比 < 30% 的尾部/杂项分部**或 v1 历史回归 |

---

## 三、四大估值方法核心公式、角色定位与建模硬规则

### 3.1 自由现金流折现（`valuation_method: "dcf"`，`coverage_status: "full"`）
1. **自下而上利润表（Bottom-Up P&L）**：分部毛利支持 `gross_margin[]` / `unit_cost[]` / `gm_price_link`；`opex` 至少拆解 **≥ 2 个不同费用类别且非全零**（`sm_pct` 与 `sm_amount` 同属销售费用仅计 1 类）；`below_ebit` 必须包含真实财务键（`net_interest` / `other_non_op` / `minority_profit` / `minority_profit_pct` 之一）。
2. **机构级现金流与年中过渡期 `stub_fraction`**：重资产（均 `CapEx/Rev ≥ 5%`）必用 `opening_ppe_intangibles` 资产滚动 D&A；全行业优先用 `base_nwc` 余额法 NWC（轻资产豁免仅允许白名单 `nwc_mode_exempt_reason` ∈ `{"negative_nwc_prepaid","pure_software_minimal_wc","financial_regulated"}`）。向下兼容 `base_is_transition`（默认 `stub_fraction=0.0` 时首年 `t=0` 不折现）；显式传入 `0 < stub_fraction ≤ 1.0` 时，首年折现 `stub_fraction × ufcf_0 / (1 + wacc)^stub_fraction`，后续第 `t` 年折现期 `stub_fraction + t`，终值折现期 `stub_fraction + H − 1`。
3. **稳态终值、方法角色与分歧警示**：
   - `valuation_roles: {"m1": "primary_pgm", "m2": "cross_check_em"}`（PGM 为主估值、EM 为市场退出倍数交叉校验）。
   - `terminal_steady_state_check`：校验 `terminal_growth ≤ 4%`、可选 `terminal_roic` 校验 `terminal_growth ≤ terminal_roic × reinvestment_rate` 及终年 `CapEx / D&A` 偏离。
   - **方法分歧警示**：计算 `method_divergence_pct = |m1 − m2| / min(|m1|, |m2|) × 100%`；**超过 `25%`** 自动写入 `warnings` 并在 HTML 醒目提示拆解分歧原因。

### 3.2 金融剩余收益与 PB-ROE（`valuation_method: "residual_income"`）
- **覆盖边界（`coverage_status`）**：`sub_sector == "bank"` → **`full`**；`sub_sector in ("insurer", "broker")` → **`limited`**（明确声明当前为银行 IEA/NIM 骨架，保险 NBV/EV/CSM 与券商 ADT/两融/自营尚未建专属子模型，评级置信度硬封顶 `medium`）。
- **股权折现与 Clean-Surplus 拆分**：仅用 CAPM 股权成本 `re` 折现（严禁混用 WACC 与 EV，`net_debt = 0`）。`other_equity_changes` 细分为 `oci_changes` 与 `capital_injection_buyback`（资本注入/回购调整股东投入而不污染 RI）；逐年输出 `implied_leverage = IEA / closing_bv`。
- **可持续增长硬约束 & 杜绝伪双方法**：
  - 计算 `max_sustainable_g = terminal_roe × (1 − terminal_payout)`；若 `terminal_g > max_sustainable_g + 1e-6`，写入错误警示且 **L0 R2 直接 FAIL**。
  - **独立 `exit_pb` 强制**：若未显式提供独立 `exit_pb`（退化为用 `warranted_pb` 自套），标 `m2_is_identity_check: true` 且 **L0 R2 直接 FAIL**；计算 `exit_pb_premium_vs_warranted_pct`（> 20% 告警）。
  - 禁用在 `bottom_up` 情景中用 `roe_add` 硬加利润（`roe_add` 仅限 `explicit_roe`）。
- **方法角色**：`valuation_roles: {"m1": "primary_ri_pgm", "m2": "cross_check_exit_pb_ddm"}`（含 `method_divergence_pct > 25%` 警示）。

### 3.3 创新药管线风险调整净现值（`valuation_method: "rnpv"`，`coverage_status: "full"`）
- **全周期模拟不截断**：按 `max(horizon_years, max(loe_year + tail_years) − base_year)` 自动扩展模拟年数（上限 25 年），确保晚上市管线完整覆盖上市、峰值与 LOE 专利悬崖。
- **研发概率方向修正与里程碑**：`rd_pos_weighted` 默认 `False`（**严禁用最终上市 `pos` 折减研发费**，仅按到达阶段概率 `rd_stage_probs[]` 折算）；支持对外授权 `milestones[]` 与商业化 `commercial_capex_pct` / `commercial_nwc_pct`；情景 `launch_delay_years` 同步顺延 `peak_year` 并校验 `launch ≤ peak < loe`。
- **会计利润隔离与逐年现金跑道**：
  - `projections[]` 输出 `risk_adjusted_cf`；除非显式提供 `accounting_ni[]`，否则 **`attributable_net_income = None`、`eps = None`、`implied_pe = None`**（HTML 自动隐藏假 PE，改展管线 rNPV 与现金跑道）。
  - **逐年现金余额法**：从 `unrestricted_cash` 起逐年扣除净烧钱（计入三期研发峰值与到期债务），计算余额跌破安全线的精确 `cash_runway_years` 并输出 `pre_launch_funding_gap`（上市前累计资金缺口）。
- **方法角色**：`valuation_roles: {"m1": "primary_rnpv", "m2": "relative_peak_sales_check"}`（峰值销售倍数仅作交叉校验，`method_divergence_pct > 25%` 告警）。

### 3.4 综合集团 / 地产开发（`valuation_method: "sotp"`）
- **`value_basis` 三路严格分流（彻底杜绝重复扣债与二次乘股权）**：
  - 默认映射：`ev_ebitda` / `dcf_explicit` → `"enterprise"`（`dcf_explicit` 可显式设 `"equity"`）；`pe` / `pb` / `ps` / `property_rnav` → `"equity"`；`market_value` 用 `shares_held` → `"attributable_equity"`、用 `market_cap` → `"equity"`。
  - 归母分部公式：
    - `"enterprise"`：`attr_val = (gross_val − part_net_debt) × equity_stake`
    - `"equity"`：`attr_val = gross_val × equity_stake`（**绝不扣 `part_net_debt`**；误传非零值告警并忽略）
    - `"attributable_equity"`：`attr_val = gross_val`（**绝不扣债、绝不二次乘 `equity_stake`**）
- **上市持仓折价与地产 `property_rnav`**：
  - `apply_holding_discount_to_listed` 默认 `False`（上市 `market_value` 持仓不再二次套控股折价，仅对非上市净资产与总部层套 `holding_discount`）。
  - 地产 `property_rnav` 支持逐年预售净现金流 `dev_cashflows[]` 折现；若采用货值×净利率，默认 `land_cost_included_in_margin=True`（**禁止再加 `book_land_value`**，未开发土储仅通过独立字段 `undeveloped_land_value` 核算）。含 `property_rnav` 且无 `dev_cashflows` 时 `coverage_status = "limited"`，否则 `full`。
- **负值资产与方法角色**：L0 R1 依据覆盖率按**绝对风险敞口 `abs(attr_val)`** 统计；`valuation_roles: {"m1": "primary_sotp", "m2": "stress_or_peer_check"}`（含 `method_divergence_pct > 25%` 告警）。

### 3.5 通用偏离度映射与表格颜色规范
- 现价偏离度：$\text{偏离度} = (\text{现价} - \text{理论价}) / \text{理论价} \times 100\%$（`≤ −30%` 显著低估 ｜ `(−30%, −15%]` 轻度低估 ｜ `(−15%, +15%)` 合理区间 ｜ `[+15%, +30%)` 轻度高估 ｜ `≥ +30%` 显著高估）。
- 活公式颜色：蓝色硬编码输入 / 黑色同表公式 / 绿色跨表引用 / 关键结论底色加粗。

---

## 四、L0 硬门禁 + 坐标级 L1 + L2~L6/L6b/L6c 七层验证金字塔

先用 `dcf_engine.py --strict-rigor --strict-depth --strict-variant` 过 **L0 硬门禁**（`v4.0+` 统一要求 **`R1/R2/R6/R7/R8` 全部必过且总分 ≥ 7/8**；旧模型按 `max_score` 分档兼容 `≥5/6` 或 `≥6/7`；**门禁判定在写文件之前执行，失败直接 `exit 2` 且绝不落盘 `-o` 文件**），再用 `build_dcf_xlsx.py --manifest` 生成工作簿与坐标清单，最后用 `audit_xlsx.py --recalc --sanitize --strict-rigor --strict-depth --strict-variant --strict-layout --mirror <dcf_result> --manifest <manifest>` 过 **L1~L6/L6b/L6c 审计**：

### 4.1 四大估值方法专属 L0 R1–R6 门禁细则（v3.1 反作弊加固）

| 项 | DCF (`dcf`) | 金融 (`residual_income`) | 创新药 (`rnpv`) | 集团 / 地产 (`sotp`) |
|---|---|---|---|---|
| **R1** *(必过)* | 8 种结构化驱动（`factor_growth` ≥ 2 因子）覆盖 ≥ 70% + `rationale ≥ 10` 字 + `source_ids` 外键存在于 `sources[].id` + 数组非全零且长度 ≥ H | `mode == "bottom_up"` + `rationale ≥ 10` 字 + 有效外键 `source_ids` | 管线流行病学完整 + ≥ 70% 权重含 `rationale ≥ 10` 字与有效外键 `source_ids` | 分部 ≥ 2 + 按 **`abs(attr_val)`** 统计 ≥ 70% 含 `rationale ≥ 10` 字与有效外键 `source_ids` |
| **R2** *(必过)* | `bottom_up` 利润表 + `opex` ≥ 2 个不同非零费用类 + `below_ebit` 含实际财务键 | 权益分红滚动 + 满足 `terminal_g ≤ terminal_roe × (1 − payout)` + 显式独立 `exit_pb` | 上市/峰值/LOE 时间轴合法 + 商业化利润率 + RD + 总部费用 | 显式控股折价 + 总部费用 + 净负债/少数股东桥接（无重扣） |
| **R3** | 真实行业数据（`demand_segments`/产能或门店/漏斗）**且**带数值 `external_anchor_val` 的 `cross_checks`（或结构化 `definitions`） | 行业/同业锚点或 `industry_model` | 流行病学或竞品锚定 | 行业或可比估值锚定 |
| **R4** | 重资产须 `asset_roll` + `balance_pct`；轻资产须 `balance_pct`（或枚举白名单 `nwc_mode_exempt_reason`） | 信用成本/拨备或资本充足逻辑 | 现金/负债与逐年现金余额跑道核验 | 底层资产/盈利拆解 + `value_basis`/`equity_stake` 明确 |
| **R5** | `consensus` 产出 ≥ 1 条有效数值对比行，或 `ytd_bridge` 含数值 `actual_revenue`/`actual_ni` | 有效数值 `consensus` 或 `ytd_bridge` | 有效 `consensus` / `ytd_bridge` / `peer_benchmarks` | 有效数值 `consensus` 或 `ytd_bridge` |
| **R6** *(必过)* | ≥ 3 情景（权重非负且和=1.0）、≥ 2 情景真驱动覆盖、**递归检测含 `growth_scale` 直接 FAIL**、`sources ≥ 4` 且外键有效 | ≥ 3 业务驱动情景（权重和=1.0）+ `sources ≥ 4` + 有效外键 | ≥ 3 管线级情景（权重和=1.0）+ `sources ≥ 4` + 有效外键 | ≥ 3 分部级情景（权重和=1.0）+ `sources ≥ 4` + 有效外键 |
| **R7** *(v3.3 必过)* | 去重信源 ≥15（≥3分部≥25）+ 覆盖≥4/5类(必含公告/行业/竞品) + 按基期营收≥70%有效`deep_dive`(≥20字`business_essence`+竞品对比) + 前瞻判断≥2 | 同左信源标准 + `financials_model.deep_dive`或`sectors[].deep_dive`含≥20字商业本质与竞品/≥2同业 + 前瞻判断≥2 | 去重信源≥25 + 覆盖≥4/5类(含必选3类) + 完整`pipeline_catalog`(≥入模数) + **0 打包管线(>10%直接FAIL)** + 按`|rNPV|`≥70%有效`deep_dive`(含头对头/竞品) + 前瞻判断≥2 | 去重信源≥15（≥3分部≥25）+ 覆盖≥4/5类(含必选3类) + 按`|attributable_val|`≥70%有效`deep_dive`(含商业本质+竞品) + 前瞻判断≥2 |

| **R8** *(v4.0 必过)* | 当「悲观情景高于现价 / 内部中枢超出全部≥3家卖方目标价极值 / 隐含 WACC 偏离模型 >10pct」任一触发时，必填 `variant_perception`（`market_implied_summary ≥15字` + 1~3 条含 `assumption`/`why_market_wrong`/`falsifier`/`catalyst_date`/有效 `source_ids` 的 `key_disagreements`） | 同左（触发时校验） | 同左（触发时校验） | 同左（触发时校验） |

*注*：当 `schema_version >= "3.3"` 或 `--strict-depth` 时激活 R7 硬门禁（7 项 `>= 6/7` 且 `R1/R2/R6/R7` 必过）；当 `schema_version >= "3.6"` 或 `--strict-variant` 时激活 R8 预期差门禁与 R5 同口径强校验（8 项 `>= 7/8` 且 `R1/R2/R6/R7/R8` 必过）；旧版模型保持 100% 向下兼容。

### 4.2 L1~L6/L6b/L6c 技术审计标准（`audit_xlsx.py` v4.0）

| 层级 | 验证名称 | 验收标准与 v4.0 升级明细 |
|---|---|---|
| **L1** | **坐标级 Python 镜像对拍（`--manifest`，误差 < 0.1%）** | 读取 `audit_manifest.json` 逐项按精确 `(sheet, cell)` 核验：① 若 `must_be_formula: true` 但该格被篡改为硬编码常数 → **直接 `FAIL (exit 1)`**；② 缓存值与 `dcf_result.json` 按 `mirror_path` 取值相对误差 ≥ 0.1%（或两方法互换）→ **直接 `FAIL (exit 1)`**；覆盖全部核心估值输出与关键中间行（Python 求解快照标 `must_be_formula: false`）。无 `--manifest` 时回退旧启发式并标注 `[LEGACY_FUZZY]`。 |
| **L2** | **公式全量回读** | 0 个 `#REF!`、`#DIV/0!`、`#VALUE!`、`#NAME?`、`#N/A`、`#NUM!`、`Err:` |
| **L6** | **CJK 版面防裁切与溢出审计（`--strict-layout`）** | 按真实字号解析 XML `<cols>`、`<mergeCells>`、`<row ht customHeight>` 与非公式文本；仅严检固定高/合并单元格（非合并自动行高由 Excel/WPS/LibreOffice 像素级自适应），实际行高低于估算高度 `> 5pt` 即报 `Sheet!Cell` 明细，`--strict-layout` 下返回非 0。 |
| **L6b** | **列宽紧凑度检查（`check_column_bloat`）** | 拦截非 `Sources` 数值/年份列宽 `> 22.0` 或任意单列宽 `> 52.0` 的虚胖列（豁免封面 `导读` 与显式说明/备注/依据/逻辑/摘要/来源文本列）。 |
| **L6c** | **行高紧凑度检查（`check_row_bloat`）** | 拦截 `actual_h - req_h > 20pt` 的空白虚胖行。全工作簿默认对标阿里/MiniMax 极致收敛规范：**正文 9.5pt、单行 17.5pt、非合并行 `height=None`（`customHeight=False` 自动收敛）、`Assumptions` 顶部上下堆叠单表说明跨 `D:max_col`、`Sources` 永久置底且 `C` 列宽 `54–62`**。 |
| **L3** | **XML 净化检查** | 清除底层 `.xlsx` 空 `<v/>` 残留与损坏计算链，确保 Excel / WPS / Numbers 无修复弹窗 |
| **L4** | **依赖图环检测** | 区间展开上限提升至 2,000 格并支持共享公式（`t="shared"` / `si` 传播），全表 DFS **循环引用 = 0** |
| **L5** | **LibreOffice 重算缓存** | `soffice --headless --convert-to xlsx`（`--timeout` 默认 180 秒，超时强杀退出），**缓存覆盖率 = 100%**；指定 `--recalc` 但 `soffice` 缺失或失败时**必返非 0 退出码**（禁止静默 `SKIP`）。 |

---

## 五、`model.json` v4.0 与 `dcf_result.json` v4.0 核心字段速查

| 模块 | 新增 / 核心字段（100% 兼容 v1/v2） | 说明 |
|---|---|---|
| **顶层与过渡期** | `schema_version("4.0")`, `valuation_method`, `archetype`, `method_override_rationale`, `base_is_transition`, `stub_fraction`, `variant_perception` | `0 < stub_fraction ≤ 1.0` 启用年中精确折现；`variant_perception` 供 R8 校验 |
| **DCF 驱动与校验** | `store_rollforward`: `opening_stores`/`new_openings[]`/`closures[]`/`closure_maturity`/`new_store_maturity`/`new_store_sales_ratio`/`base_store_sales`/`sssg[]`; `user_funnel`: `base_deferred_months_remaining`/`delta_deferred_revenue[]`; `nwc_mode_exempt_reason`; `terminal_roic` | 严格防负门店、防负递延、防 NWC 重扣 |
| **金融 `financials_model`** | `sub_sector("bank\|insurer\|broker")`, `mode("bottom_up")`, `oci_changes[]`, `capital_injection_buyback[]`, `terminal_roe`, `terminal_g`, `exit_pb` | 输出 `implied_leverage[]`, `max_sustainable_g`, `exit_pb_premium_vs_warranted_pct`, `m2_is_identity_check` |
| **创新药 `rnpv_model`** | `tail_years`, `unrestricted_cash`, `rd_pos_weighted(false)`, `rd_stage_probs[]`, `milestones[]`, `commercial_capex_pct`, `commercial_nwc_pct`, `accounting_ni[]` | 输出全周期 `risk_adjusted_cf`, `cash_runway_years`, `pre_launch_funding_gap`（无 `accounting_ni` 时 `NI/EPS=None`） |
| **集团/地产 `sotp_model`** | `apply_holding_discount_to_listed(false)`, `parts[].value_basis("enterprise\|equity\|attributable_equity")`, `dev_cashflows[]`, `land_cost_included_in_margin(true)`, `undeveloped_land_value` | 严格按 `value_basis` 隔离债务与权益比例 |
| **`dcf_result.json` 统一顶层** | `coverage_status("full\|limited")`, `valuation_roles`, `method_divergence_pct`, `terminal_steady_state_check`, `warnings[]`, `method_labels`, `rigor_check` | `render_core_html.py`、`rating_engine.py`、`consistency_check.py` 共享单源真值 |

---

## 六、v4.0 新增字段与统一门禁速查

| 维度 | 说明 |
|---|---|
| **L0 统一分档门槛** | `max_score==6` → ≥5/6（R1/2/6 必过）；`max_score==7` → ≥6/7（R1/2/6/7 必过）；`max_score>=8` → ≥7/8（R1/2/6/7/8 必过） |
| **`fair_value_anchor`（D1=A）** | 双方法分歧 >25% 或 M2 为恒等校验时自动切回主估值 M1（PGM/RI/rNPV/SOTP） |
| **`governance_scorecard`（D2=A）** | 8 项 0–2 分联动净现金折价：`≤6→30%`、`7–11→10%`、`≥12→0%`（支持 ≥6 字理由覆写） |
| **`fade_years` / `terminal_fade_check`** | TV/EV >75% 自动并行 5Y/指定年数衰减对照；TV/EV >85% 置信度封顶 `medium` 且 K 档须过稳健性校验 |
| **`trading_comps` / `comps_band`** | 同业 P10/P25/Median/P75/P90 区间带（仅作边界校验，越 P10–P90 触发 R8，绝不与 DCF 加权） |
