# 全行业业务驱动拆解实战指南 (`business-modeling-guide` v4.0)

> **总原则**：**先问商业本质，先锁定行业原型与估值方法，完成口径裁定与行业/底盘锚定，再做底层业务/金融/管线/资产驱动拆解，最后生成财务预测与估值。**
> 严禁在未拆清商业模式本质、物理量、单价、门店/用户、息差/信用成本、临床管线或底层资产的情况下直接拍单一增速或机械套公式；所有行业推演与分部深拆页全部原生内置于主 `<公司名>_DCF模型.xlsx`，统一干净五件套。

---

## 零、先问商业本质，严禁机械套公式（反偷懒铁律）

在写入 `model.json` 之前，必须逐业务回答：**“这笔收入到底由什么商业逻辑驱动？它的定价权、成本结构和天花板来自哪里？主要竞争对手是谁？”**

| 典型业务 | ❌ 机械套公式（严禁） | ✅ 符合商业本质的拆解范式（v3.2 推荐） |
|---|---|---|
| **生成式 AI / 多模态平台（如可灵 AI）** | 粗暴套单一 `user_funnel`（`MAU × 付费率 × ARPPU × 12`） | 使用 **`composite_streams`** 拆为多条商业流：① **C 端创作者订阅**（`user_funnel` + 递延确认）；② **B 端企业 API / 工作流调用**（`volume_price` 或 `driver_product`：企业客户数 × 单客月均调用量 × 单价）；③ **海外本地化/定制方案**，并单独核算推理算力毛利率与竞争格局（Seedance / Sora / Runway / Veo） |
| **AI 云 / 智算中心** | 拍单一收入增速 | 按 **GW 装机/上架容量 × 利用率 × 单机柜/单位算力租价** + 折旧与服务器替换周期拆解 |
| **互联网广告 / 电商** | 全站合并 `DAU × 时长 × CPM` | 区分 **内循环电商广告**（锚定 GMV × 货币化率）与 **外循环品牌/效果广告**（短剧/信息流分成、AI 自动化投放提升效率与毛利率） |
| **创新药 / Biotech** | 把多个二梯队药塞进一行 `"A400及SKB315/410/571二梯队"` | 强制维护 **`pipeline_catalog`** 全管线资产清单（覆盖已上市至临床前全部资产）；任何占比 >10% 的管线严禁打包合并，必须按**单药/核心适应症**拆分入模，并配**头对头临床疗效/安全性对比表**与流行病学漏斗 |

### 信息源头深度标准（5 类标准信源 · v3.3 R7 硬门禁）
- **三通道取数**：协同调用 **Alpha派**（`alphapai-research/.venv/bin/python3`）+ **智堡 MCP** + **公开 Tier 1 白名单**，完整操作详见 [research-sourcing-guide.md](./research-sourcing-guide.md)。
- **硬门槛数量**：去重有效信源单业务公司 **≥ 15 条**，多业务集团（`≥3` 分部）/ 创新药（`rnpv`）**≥ 25 条**（重复名称自动剔除计数；单条合并 ≥4 家券商触发卫生告警）。
- **5 类必覆盖维度**：① `公告/财报`（必选）② `行业数据`（必选）③ `竞品/同业`（必选）④ `电话会/指引` ⑤ `卖方/券商`——硬要求覆盖 **≥ 4/5 类**。
- **Phase 1.5 前置审视卡口**：写 `model.json` 前须在 `数字底稿.md` 先完成「逐分部商业本质 + 竞品清单 + 驱动选型裁定 + 5 类信源盘点表」。
- **规范结构**：每条 `sources[]` 使用统一 5 字段 `{id, category, name, date, url}`，可追溯 URL 或 Alpha派/智堡检索标识。

---

## 一、建模四步闭环（先业务，后财务）

1. **原型锁定与口径裁定先行**：按所属行业从 **8 大行业原型**锁定 `archetype` 与 `valuation_method`（`dcf` / `residual_income` / `rnpv` / `sotp`），核查覆盖边界 `coverage_status`（银行/消费/互联网/周期/硬科技/矿产/创新药/控股 SOTP 为 `full`；保险/券商及无逐年现金流的静态地产 `property_rnav` 为 `limited`），并将口径裁定写入 `industry_model.definitions`（或模块注释），严禁跨口径相减或重复扣除。
2. **行业 / 底盘锚定**：周期/资源拆清供需与产能爬坡；消费/互联网/硬科技锚定行业盘子与渗透率；金融锚定利率/信用周期与同业 ROE/NIM/NBV；创新药锚定流行病学与竞品；集团/地产锚定板块景气与可比估值，并至少配置 1 组带数值 `external_anchor_val` 的外部权威校验锚点（非周期原型同样必须配置真实行业数据与外部校验或结构化定义，不能仅填 `archetype`）。
3. **底层核心驱动拆解**：
   - **DCF 路线（5 大经营原型）**：占基期营收 **≥ 70%** 的核心分部必须采用 **8 种结构化驱动**之一（含消费 `store_rollforward` 与互联网 `user_funnel`），每分部附 ≥ 10 字 `rationale` 与真实存在于 `sources[].id` 的 `source_ids` 外键。
   - **特殊行业路线（金融 / 创新药 / 集团地产）**：按对应专属估值引擎（`financials_model` / `rnpv_model` / `sotp_model`）自下而上拆解驱动因子并留存外键证据链。
4. **盈利、再投资与外部勾稽**：DCF 执行自下而上利润表 + 资产滚动 D&A / 余额法 NWC + 稳态终值检查；金融执行 Clean-Surplus 权益滚动与可持续增长校验（`terminal_g ≤ terminal_roe × (1 − payout)`）；创新药核验全周期研发费用（`rd_stage_probs`）、总部费用与逐年现金余额跑道；集团/地产核验分部 `value_basis` 防重扣、归母权益比例与控股折价；统一与有效卖方一致预期及 YTD 实际值勾稽。

---

## 二、八大行业原型标准拆解契约（全行业覆盖）

| # | 行业原型 (`archetype`) | 估值方法 (`valuation_method`) | `coverage_status` | 主工作簿前置/核心 Sheet | 首选驱动 / 模型模块 | 标准拆解公式 | 必查一手 / 行业锚点 |
|---|---|---|---|---|---|---|---|
| 1 | **周期供需型** (`supply_demand`) | `dcf` | `full` | `行业供需与价格` | `index_index` / `volume_price` + `gm_price_link` | `基期营收 × 出货量指数 × 价格指数`（直连缺口→价格指数） | CRU/百川供需报告、集采中标价、逐厂商产能与扩产排期、上轮周期回撤 |
| 2 | **资源矿产产能型** (`resource_mining`) | `dcf` | `full` | `行业供需与价格` | `capacity_util_price` / `driver_product` + `unit_cost[]` | `矿石处理量 × 品位 × 回收率 × 实现金属价`（扣克金/吨铜 AISC） | 矿山储量与服务年限、投产爬坡排期、全球成本曲线 75%/90% 分位、期现货价 |
| 3 | **消费连锁 / 品牌型** (`consumer_retail`) | `dcf` | `full` | `行业盘子与门店渠道` | **`store_rollforward`** / `driver_product` + `gross_margin[]` | `closing_stores = opening_stores + new_openings − closures` → `effective_stores × 单店年销(含 SSSG)`（含 `closure_maturity` 与新店首年店效系数 `new_store_sales_ratio`） | 期初门店、净开店指引、闭店数、新店爬坡折扣、同店 SSSG、店效/坪效、社零/品类大盘、库存天数 |
| 4 | **互联网平台 / 游戏 / SaaS** (`internet_platform`) | `dcf` | `full` | `行业盘子与用户变现` | **`user_funnel`** / `tam_share` + 绝对值费用杠杆 | `流水 = MAU × 付费率 × ARPPU × 12` → `期初递延×确认率 + 当期流水×当期确认率`（支持 `base_deferred_months_remaining`） | 活跃用户天花板、付费率/ARPPU、流水递延月数、GMV/Take Rate、广告大盘份额 |
| 5 | **硬科技制造 / 订单型** (`hardtech_orders`) | `dcf` | `full` | `下游渗透与订单份额` | `driver_product` / `tam_share` + `unit_cost[]` | `下游整车/设备大盘 × 渗透率 × 市占率 × ASP(含年降)` | 下游产量/装机量、定点车型/在手订单、ASP 年降幅度、良率爬坡、CapEx 周期 |
| 6 | **金融行业** (`financials`) | **`residual_income`** | 银行 `full`；保险/券商 **`limited`** | `金融核心驱动与ROE` + `权益与剩余收益` + `估值汇总` | `financials_model`（强约束 `bottom_up`） | `NII=IEA×NIM` → `PPOP=营收−费用` → `归母净利` → `RI = AttrNI − re × 期初BV`；强制校验 `g ≤ ROE×(1−分红率)` 与独立 `exit_pb` | 生息资产增速、NIM、非息占比、CIR、信用成本/不良率/拨备覆盖率、分红率、核心一级资本充足率 / 保险 NBV & EV（有限支持须明示） |
| 7 | **创新药管线型** (`biotech_pipeline`) | **`rnpv`** | `full` | `研发管线与rNPV` + `估值汇总` | `rnpv_model`（全周期延展至 LOE 后，不截断 12 年） | `峰值未调销售 = 患者 × 诊疗率 × 峰值份额 × 年费` → `风险调整销售 × 商业化利润率 × (1−税率) − RD(按阶段概率 rd_stage_probs)`；双方法 `rNPV`（主）vs `峰值销售倍数`（校验） | 流行病学患者数、临床分期与 PoS、上市/峰值/LOE 年份、医保谈判年费、商业化利润率、研发阶段概率、非受限现金与逐年现金余额跑道 |
| 8 | **综合集团 / 地产开发型** (`sotp_rnav`) | **`sotp`** | 控股/含 `dev_cashflows` 地产 `full`；静态 `property_rnav` **`limited`** | `分部SOTP与RNAV` + `估值汇总` | `sotp_model`（`value_basis` 严格分流 + 控股折价） | `enterprise`: `(gross−part_net_debt)×stake`；`equity`: `gross×stake`（不扣债）；`attributable_equity`: `gross`（不扣债不二次乘股权）；上市持仓默认不重复套控股折价 | 各板块独立财务/估值倍数、地产可售土储建面/均价/净利率/逐年预售净现金流 `dev_cashflows` 或未开发土储 `undeveloped_land_value`、上市持股、总部费用与控股折价区间 |

### 八大原型 `model.json` v3.1 最小可执行范式

1. **周期供需型（`supply_demand`）**：`industry_model` 配 `archetype: "supply_demand"` + `definitions` + `demand_segments` + `existing_capacity` + `expansion_projects` + `price_bridge` + 带数值 `external_anchor_val` 的 `cross_checks`；主分部用 `driver_type: "index_index"` + `link_industry_price_index: true` + `gm_price_link`。
2. **资源矿产型（`resource_mining`）**：`industry_model` 配 `archetype: "resource_mining"` + 全球供需与 `price_bridge`；核心分部用 `capacity_util_price` 或 `driver_product`（`处理量 × 品位 × 回收率 × 实现价`）+ `unit_cost[]`（AISC），核查 `minority_valuation_basis: "economic"`。
3. **消费连锁型（`consumer_retail`）**：`industry_model` 配 `archetype: "consumer_retail"` + `demand_segments`（社零/品类大盘，不填产能/供给）+ 带数值锚点的 `cross_checks`；主分部用 **`driver_type: "store_rollforward"`**，填 `opening_stores`、`new_openings[]`、`closures[]`、`base_store_sales`、`sssg[]`（或 `store_sales[]`）、`new_store_maturity`（默认 `0.5`）、`closure_maturity`（默认 `0.5`）、`new_store_sales_ratio`（默认 `1.0`，建议按新店首年爬坡实测填如 `0.7`）、`scale_factor` + `gross_margin[]` + `rationale`/`source_ids`。
4. **互联网平台 / 游戏 / SaaS 型（`internet_platform`）**：`industry_model` 配 `archetype: "internet_platform"` + `demand_segments` + `cross_checks`；核心分部用 **`driver_type: "user_funnel"`**，填 `mau[]`、`pay_rate[]`、`arppu[]`、`periods_per_year`(12)、`scale_factor`，有递延收入时加 `base_deferred_revenue`、`base_deferred_months_remaining`（或显式 `opening_recog_rate`、`recog_rate_current`/`deferred_months`）；核查 `delta_deferred_revenue` 避免与 NWC 重复计算。
5. **硬科技制造型（`hardtech_orders`）**：`industry_model` 配 `archetype: "hardtech_orders"` + `demand_segments` + `cross_checks`；核心分部用 `driver_product`（`下游销量 × 渗透率 × 份额 × ASP` 含年降）或 `tam_share` + `unit_cost[]`，配合 `opening_ppe_intangibles` 资产滚动 D&A。
6. **金融行业（`financials` + `valuation_method: "residual_income"`）**：顶层配 CAPM 算 `re`；配 `financials_model`: `{sub_sector: "bank|insurer|broker", mode: "bottom_up", opening_bv, interest_earning_assets[], nim[], non_interest_income[], cost_to_income[], credit_cost_rate[], payout_ratio[], oci_changes[], capital_injection_buyback[], terminal_roe, terminal_g, exit_pb, rationale, source_ids[]}`（强制满足 `terminal_g ≤ terminal_roe × (1 − terminal_payout)` 且必给独立 `exit_pb`）+ 行业/同业锚定 + ≥3 情景 + `consensus`/`ytd_bridge` + ≥4 条 `sources`。
7. **创新药管线型（`biotech_pipeline` + `valuation_method: "rnpv"`）**：顶层配 CAPM 与 `capital_structure`（含 `unrestricted_cash` 与到期债务算逐年现金余额跑道）；配 `rnpv_model`: `{horizon_years, tail_years, tax_rate, peak_sales_multiple, existing_commercial_pv, corporate_overhead[], pipelines: [{name, indication, stage, pos, target_patients, diagnosis_treat_rate, peak_share, annual_price, scale_factor, launch_year, peak_year, loe_year, loe_decay_rate, commercial_op_margin, commercial_capex_pct, commercial_nwc_pct, rd_costs[], rd_stage_probs[], milestones[], rationale, source_ids[]}]}`（不截断晚上市管线，默认不伪造 `NI/EPS`）+ 管线级情景 + ≥4 条 `sources`。
8. **综合集团 / 地产开发型（`sotp_rnav` + `valuation_method: "sotp"`）**：配 `sotp_model`: `{holding_discount, stress_holding_discount, apply_holding_discount_to_listed: false, method2_mode, hq_annual_cost, hq_multiple, group_net_debt, top_level_minority, parts: [{name, method, value_basis, ..., equity_stake, part_net_debt, rationale, source_ids[]}]}`（地产 `property_rnav` 优先用 `dev_cashflows[]`，若用货值×净利率则默认已含地价不再叠加 `book_land_value`，未开发土储单独填 `undeveloped_land_value`）+ 分部级情景 + ≥4 条 `sources`。

---

## 三、标杆范式拆解：长飞光纤光缆（周期供需型参考模板）

长飞光纤光缆（`06869.HK / 601869.SH`）代表本框架对重资产周期标的的最高建模深度，六项标杆设计已全部原生内置于主估值工作簿（`行业供需与价格` + DCF 核心表）：

1. **口径裁定与物理换算验证**：明确区分 5.77 亿芯公里（光缆）vs 6.70 亿芯公里（光纤）vs 6.62 亿芯公里（CRU 出货），禁止跨口径直接相减；通过 6 组独立样本交叉验证光棒→光纤物理换算系数 `3.325 万芯公里/吨`（写入 `industry_model.conversion_factor`）。
2. **需求侧分环节端口桥接**：电信集采需求与数通 AI 需求分开建表；数通侧用 `driver_product`（含 `divisor`）以光模块出货量桥接纤芯消耗（`光模块只数 × α ÷ 2 × 芯数 f × 跳线长度 L`），并用第三方总量做带数值 `external_anchor_val` 的 `cross_checks` 残差核验。
3. **供给侧产能清点与 A/B/C 分级爬坡**：逐厂商列出存量光棒产能（`existing_capacity`），对扩产项目按确定性分为 `A-披露` / `B-存疑` / `C-海外`，套用 `[0.3, 0.7, 1.0]` 三年爬坡曲线并设 `supply_scenario = 1|2|3` 情景开关。
4. **缺口 → 价格指数 → 分部营收与弹性毛利**：由供需缺口率传导至 `price_index`，光棒光纤分部通过 `index_index` + `link_industry_price_index: true` 联动价格，毛利率随价格指数弹性变化（`gm_price_link`）。
5. **机构级现金流与双重上市桥接**：使用 `opening_ppe_intangibles` 资产滚动法计算 D&A、`base_nwc` 余额法计算 ΔNWC、`base_is_transition: true`（或 `stub_fraction` 年中过渡精确折现）、`dual_listing` 按 A+H 合并市值计算 WACC 权重。
6. **真实驱动情景 + 一致预期 / YTD / 逆向隐含三重校验**：Bull / Bear 情景直接覆盖行业供给情景、分部量价、毛利率与 `beta`（自动重算 WACC）；同步输出 `consensus` 偏差表、`ytd_bridge` 与 `reverse_implied`。

---

## 四、全行业分部深拆标杆：多产品与多业务通用 14-Sheet 范式

**全行业通用强制规范**（不仅限于互联网多元化集团与创新药）：任何拆分为 **≥2 个核心产品/业务板块** 的公司——包括单一主业多产品制造/周期/消费/硬科技标的（如宁德时代的动力电池 / 储能电池 / 电池材料回收、长飞光纤光缆的光传输产品 / 光互联组件等）——只要核心板块合计占基期营收 **≥70%**，**一律强制配置 `deep_dive` 结构体**，在主估值工作簿自动生成独立 `分部_*` 深拆页，并在 HTML 第四节自动呈现为可点击切换的独立分部深拆按钮，同时补齐 `consensus.broker_forecasts` 激活「口径与卖方预期」tab（严禁仅展示一张「业务概览」空表）：
1. **分部独立深拆页（`分部_<tab_name>` / `管线_<tab_name>`）**：在 `model.json` 的分部/管线配置可选 `deep_dive` 对象，Excel 自动建页：
   - **上半部（量化模型）**：可选 `historical_quarters` 近期季度表 + 与 `Income Forecast` 绿字跨表联动的年度收入/YoY%/毛利/毛利率预测（含 `composite_streams` 各子业务流明细）；
   - **下半部（商业思考）**：`business_essence`（商业本质）、`core_judgments[]`（核心前瞻判断）、`industry_tables[]`（行业数据支撑表）、`competitor_benchmarks[]`（同业/竞品对比表，药企用 `competitor_efficacy_table[]` 头对头疗效表）、`management_guidance[]`（管理层指引）、`regulatory_and_risks[]`（监管与关键风险）。
2. **Alibaba 范式终值与归因**：
   - 可选 **`terminal_ronic`**：启用价值驱动终值公式 $\text{TV} = \frac{\text{NOPAT}_{N}\times(1+g)\times(1-g/\text{RONIC})}{\text{WACC}-g}$，显式刻画终期资本回报率与隐含再投资率。
   - **分部价值归因**：`DCF` 表自动新增各分部显式期 PV / 终值 PV / 总 EV 贡献占比拆解。
   - **`SOTP交叉验证` Tab**：配置 `sotp_cross_check` 时自动生成可比估值低/基准/高区间 + **当前股价隐含核心业务倍数反推**。

---

## 五、口径陷阱防呆表（建模前必核对）

| 常见陷阱 | 典型错误做法 | 正确处理规范 |
|---|---|---|
| **跨口径直接相减** | 用“光纤产量”减去“光缆需求量”算缺口 | 先在 `industry_model.definitions` 统一至同一物理计量单位与统计边界，不可比口径标 `usable_for_gap: false` |
| **GMV 与净营收混用** | 将平台 GMV 直接当收入，或把自营+3P 合并套单一 Take Rate | 自营按 `量×价` 或 `GMV×1`，3P 平台按 `GMV × Take Rate`，分部隔离 |
| **期末门店当全年门店 & 忽略新店爬坡** | 用年末门店 × 成熟单店年销，或令 `closures > opening + new_openings` | 使用原生 `store_rollforward`，区分 `closing_stores` 与 `closures`，显式配置 `closure_maturity` 与新店首年店效系数 `new_store_sales_ratio`（如 `0.7`）；非法超额闭店引擎直接报错 |
| **流水与确认收入错配 / NWC 重复计算** | 游戏/SaaS 把当期总流水直接计营收，或递延收入变动与正 NWC 重复扣减 | 使用 `user_funnel` 递延模块（支持 `base_deferred_months_remaining`），递延余额严禁为负，同时核查 `delta_deferred_revenue` 与 `nwc_pct_revenue` 口径隔离 |
| **银行/保险/券商混用框架或违背可持续增长** | 把存款当有息负债算 WACC；用银行 NIM 框架强行宣称完整覆盖保险/券商；设定 `terminal_g > ROE × (1 − payout)` | 金融统一用 `residual_income` 与股权成本 `re`；保险 `insurer` / 券商 `broker` 如实标为 `limited`；强制满足 `terminal_g ≤ terminal_roe × (1 − terminal_payout)` 并给独立 `exit_pb` |
| **创新药 12 年截断、用终期 PoS 折减研发或伪造 EPS** | 晚上市管线被 12 年截断；把必然发生的早期研发费乘以最终上市 PoS 压低成本；将风险调整现金流伪装为会计 NI/EPS | 按最大 `loe_year + tail_years` 自动延展模拟期（上限 25 年）；研发费按到达阶段概率 `rd_stage_probs` 折算（禁用最终 `pos` 折减）；无会计预测时 `NI/EPS = None`；逐年现金余额法算 `cash_runway_years` |
| **SOTP 股权口径重复扣债、二次乘股权或地产重算土储** | 对 `pe`/`pb`/`ps`/`market_value` 再扣 `part_net_debt`；对 `shares_held` 二次乘 `equity_stake`；地产 `property_rnav` 用净利率估值后又加 `book_land_value` | 严格按 `value_basis`（`enterprise` / `equity` / `attributable_equity`）分流；上市资产默认不二次套控股折价；地产默认 `land_cost_included_in_margin=True`，未开发土储单独填 `undeveloped_land_value` |
| **多地上市市值失真 & 年中过渡折现粗略** | A+H 仅用 H 股股价算 WACC 权重；年中报告期忽略剩余半年的现金流折现 | 配置 `dual_listing` 算合并市值；年中过渡期支持 `stub_fraction`（`0 < stub_fraction ≤ 1`）精确折现首年余期与后续年份 |
| **负增速情景标量放大 & 双方法大幅分歧直接平均** | 用 `growth_scale: 1.5` 构造乐观情景；两方法分歧 >25% 却不解释直接取均值 | 严禁任何情景使用 `growth_scale`（L0 R6 直接 FAIL）；双方法分歧 `method_divergence_pct > 25%` 触发警示，报告须明确主估值 vs 交叉校验定位并解释分歧来源 |

---

## 六、「拍数 vs 扎实建模」正反对照清单（反拍数红线）

| 维度 | ❌ 粗略拍数（L0 门禁拦阻，不落盘输出） | ✅ 机构级扎实建模（L0 ≥ 5/6 且 R1/R2/R6 全过） |
|---|---|---|
| **DCF 分部营收** | 仅写 `growth[]`，或用 1 因子 `factor_growth` 充数，或 `source_ids` 乱填假 ID | ≥ 70% 基期营收用 **8 种结构化驱动**（`factor_growth` ≥ 2 因子），每分部附 ≥ 10 字 `rationale` 与通过外键校验的 `source_ids` |
| **DCF 利润表与现金流** | 黑箱 `ebit_margin`、全零伪费用、空壳 `below_ebit`、靠纯文字豁免 NWC | 自下而上利润表（毛利 → ≥ 2 个不同非零费用类别 → 含真实财务键的 `below_ebit`）+ 资产滚动 D&A + 余额法 NWC（或白名单豁免） |
| **行业锚定与外部校验** | 非周期仅填 `archetype` 无真实行业数据/外部锚点；塞空壳 `consensus: {"years":[]}` | 真实 `demand_segments` 或原生门店/漏斗 + 带数值 `external_anchor_val` 的 `cross_checks`（或结构化 `definitions`）+ 有效数值 `consensus`/`ytd_bridge` |
| **金融（RI）** | 拍单年 `ROE`、漏填独立 `exit_pb`（伪双方法）、设 `g > ROE×(1−payout)` | `bottom_up` 拆解生息资产/NIM/CIR/信用成本→PPOP→ROE，满足可持续增长约束、Clean-Surplus 拆分与独立 `exit_pb`，如实声明 `sub_sector` 覆盖边界 |
| **创新药（rNPV）** | 按“100 亿峰值 × 3x”拍估值、12 年截断管线、用终期 PoS 折减研发、伪造 PE | 全周期覆盖至 LOE 后 + 流行病学 + `rd_stage_probs` 研发概率 + 总部费用 + 逐年现金余额跑道与 `pre_launch_funding_gap` |
| **集团 / 地产（SOTP）** | 全集团套单一 PE、股权分部重复扣债、地产重算地价、漏计负值亏损资产 | ≥ 2 个独立分部 + `value_basis` 严格防重扣 + 地产 `dev_cashflows`/`undeveloped_land_value` + 按 `abs(attr_val)` 统计 R1 覆盖率 + 显式 `holding_discount` |
| **情景与证据链** | 用 `growth_scale` 缩放情景、权重不为 1、无外键来源 | ≥ 3 情景（权重和 = 1.0）、≥ 2 情景真驱动覆盖、0 `growth_scale`、≥ 4 条 `sources` 且外键有效 |
