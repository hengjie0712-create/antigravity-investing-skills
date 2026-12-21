# EV 严谨桥接、数据复用与智堡 MCP 取数规范 (`data-and-bridge`)

---

## 一、严谨 EV 桥接规则（逆向 DCF 最容易失真的环节）

逆向 DCF 从**当前市值**倒推**隐含企业价值（Market EV）**，再倒推经营现金流假设。如果 EV 桥接算错（例如漏扣巨额净现金、误把受限资金算作现金、或按账面扣非全资核心子公司的少数股东权益），反解出的隐含增速会严重失真。

$$\text{Market EV} = \text{Market Cap}_{\text{rep}} + \text{Short Debt} + \text{Long Debt} + \text{Minority Interest} - \text{Cash \& ST Inv.} - \text{Associates}$$

1. **市值换算（`Market Cap_rep`）**：
   - `Market Cap_rep = current_price × fx_rate × shares`
   - `fx_rate` 统一定义为 `1 定价币种 = fx_rate 财报币种`（例如港股以 HKD 定价、CNY 报账，则 `fx_rate = HKD/CNY ≈ 0.855`；美股 ADS 注意 `shares` 与 `current_price` 必须同口径，要么全部按 ADS 份数，要么全部按普通股股数）。
   - 存在明显期权/RSU/价内可转债稀释时，优先采用**完全稀释股本**并在 `shares_note` 中说明。
2. **现金与短期投资（`cash`）**：
   - 包含：非受限货币资金 + 定期存款 + 流动性高/可随时变现的交易性金融资产/理财；
   - **必须剔除**：受限资金（保证金、冻结资金）及已明确承诺且即将支付的巨额并购/分红款。
3. **有息负债（`short_debt` + `long_debt`）**：
   - 包含：短期借款 + 一年内到期非流动负债 + 应付票据（仅融资性）+ 长期借款 + 应付债券 + 可转债负债部分 + IFRS 16 租赁负债（若 EBITDA 口径含折旧摊销）。
4. **联营/合营权益投资（`associates_book`）**：
   - 若联营企业利润不进入 EBIT/UFCF，应在 EV 中扣除其账面值或公允市值（如腾讯、阿里等大额投资组合，**必须按公允价值或折价后市值单独剥离**，否则会严重高估主业隐含增速）。
5. **少数股东权益（`minority`）**：
   - 若核心现金流由非全资子公司产生（例如少数股东损益占比 > 15%），应优先估算**经济价值口径的少数股东权益**（而非仅扣账面值），或在主口径外注明替代影响。

---

## 二、复用 `stock-rating` 既有资产

如果目标公司目录（如 `01_公司研究/<公司名>/`）已经跑过 `stock-rating`，优先复用其 `_data/model.json`：

```bash
python3 .agents/skills/reverse-dcf/scripts/reverse_dcf_engine.py \
  --from-model-json <公司名>/_data/model.json \
  --dump-input <公司名>/_data/reverse_dcf_input.json \
  -o <公司名>/_data/reverse_dcf_result.json
```

**复用时必做两项核查**：
1. 核对 `price_date` 与 `current_price` 是否为最近完整收盘价，若已有变动须更新 `current_price`、`fx_rate` 与 `price_date`；
2. 补充 `benchmarks` 字段（历史 3~5 年实际均值、卖方一致预期增速与利润率、行业 TAM 规模），使二维等现价前沿图具备完整的现实锚点。

---

## 三、智堡 MCP 取数规范（独立快速取数时）

当会话已挂载 `wisburg` MCP 时，按「**少而精、防 429 限流、一手财报优先**」原则调用：

| 所需锚点 | 智堡 MCP 工具 | 调用策略 |
| :--- | :--- | :--- |
| **卖方一致预期（增速/利润率/目标价）** | `list-company-reports` → `get-report-detail(category="company")` | 先 `first: 15` + `query: "<公司简称>"` + `startTime`（近 6~12 个月，带 `+08:00`），按机构多样性精选 **3~5 篇**最新研报读详情，提取未来 2~3 年收入 CAGR、EBIT/净利率预测与多空分歧 |
| **管理层最新业绩指引与 CapEx 口径** | `list-earning-calls` → `get-report-detail(category="ec")` | 拉取最近 1~2 季财报电话会纪要，核对收入/利润率指引与资本开支计划 |
| **行业 TAM 与供需景气基准** | `list-institutional-reports` → `get-report-detail(category="ib")` | 精选 1~2 篇行业专题核对 TAM 规模、渗透率与竞争格局 |
| **无风险利率（WACC 锚点）** | `list-macro-series` → `get-macro-series-detail` | 查询对应主定价/经营货币的 10 年期国债收益率（中国 10Y / 美国 10Y） |

**边界提醒**：
- 智堡 AI 会员**不调用** `list-report-images`（仅机构账号可用）；
- 列表返回 `kind` 时须原样透传给 `get-report-detail`；
- 若 `wisburg` 未挂载或遇 `429`/`403`，记录降级说明并回退至其他公开信息源。

---

## 四、`reverse_dcf_input.json` 标准输入结构（含分部、资产底价与现金流排雷字段）

```json
{
  "name": "示例公司",
  "code": "2525.HK",
  "price_date": "2026-12-16",
  "currency": "CNY",
  "unit": "百万元",
  "price_currency": "HKD",
  "fx_rate": 0.8525,
  "current_price": 13.85,
  "shares": 1261.14,
  "base_year": 2025,
  "model_type": "ufcf",
  "horizon_mode": "auto",
  "primary_tv_method": "blend",
  "base_revenue": 3027.57,
  "base_ebit": 168.75,
  "base_gross_margin": 0.418,
  "segments": [
    {
      "name": "ADAS车载激光雷达",
      "base_revenue": 1975.0,
      "growth": [-0.04, 0.20, 0.18, 0.14, 0.10],
      "gross_margin": 0.35,
      "ebit_margin": 0.10,
      "note": "近3年逐年增速 + 第4-5年增速；注明均价/价格战毛利率走势"
    },
    {
      "name": "机器人激光雷达",
      "base_revenue": 998.0,
      "growth": [0.58, 0.32, 0.28, 0.22, 0.18],
      "gross_margin": 0.52,
      "ebit_margin": 0.24,
      "note": "割草机/Robotaxi/人形机器人高毛利放量"
    }
  ],
  "rf": 0.0484,
  "erp": 0.048,
  "beta": 1.30,
  "size_premium": 0.0,
  "specific_premium": 0.006,
  "rd": 0.035,
  "tax_rate": 0.15,
  "terminal_growth": 0.03,
  "exit_multiple": 12.0,
  "consensus_growth": [0.23, 0.33, 0.28, 0.21, 0.17],
  "ebit_margin_path": [0.042, 0.095, 0.125, 0.145, 0.160],
  "target_ebit_margin": 0.16,
  "da_pct_revenue": [0.042, 0.044, 0.045, 0.045, 0.045],
  "capex_pct_revenue": [0.095, 0.080, 0.065, 0.055, 0.050],
  "nwc_pct_revenue": [0.20, 0.15, 0.12, 0.10, 0.08],
  "capital_structure": {
    "cash": 6993.18,
    "short_debt": 667.91,
    "long_debt": 306.82,
    "associates_book": 60.0,
    "minority": 0.0
  },
  "balance_sheet": {
    "total_assets": 10800.0,
    "total_liabilities": 2400.0,
    "book_equity": 8400.0,
    "receivables": 1200.0,
    "inventory": 700.0,
    "ppe_and_investment_prop": 1500.0,
    "payables_and_contract_liab": 1100.0,
    "restricted_cash": 13.3
  },
  "cashflow_history": {
    "years": [2023, 2024, 2025],
    "ocf": [57.26, 63.50, 116.99],
    "capex": [406.75, 259.54, 309.37],
    "net_income": [-475.97, -102.38, 435.88]
  },
  "benchmarks": {
    "historical_5y": { "label": "近5年历史均值", "cagr": 0.43, "ebit_margin": 0.056 },
    "consensus": { "label": "卖方一致预期", "cagr": 0.247, "ebit_margin": 0.16 }
  }
}
```

> **资产底价挤水分折扣标准**（防“账面高净资产、实则房企式断流”）：
> - 非受限现金及短投：`100%`；应收票据及账款：`70%`；存货：`50%`；固定资产/投资性物业：`40%`；联营投资：`50%`；
> - 全部总负债（含应付账款、应付票据、合同负债及全部有息债）：**`100%` 刚性全额扣除**；少数股东权益：`100%` 扣除。
