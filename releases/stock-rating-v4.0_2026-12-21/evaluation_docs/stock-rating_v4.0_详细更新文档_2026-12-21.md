# `stock-rating` v4.0 详细更新文档（待确认执行蓝图）

> **编制日期**：2026-12-21
> **基线冻结版本**：`stock-rating-v3.6`（本地 Git 备份仓 `01_公司研究/_antigravity-skills`，Commit `7f2e8be`，Tag `stock-rating-v3.6`）
> **目标版本**：`stock-rating v4.0`（完整三批次蓝图：**Batch 1 P0 止血闭环 + Batch 2 P1 评级客观化 + Batch 3 P2 终值衰减/可比区间/反方挑战/测试与回测 + GitHub 大版本备份 SOP**）
> **执行铁律**：本阶段**仅输出设计规格供审阅确认**，未获用户确认前不改动 `.agents/skills/stock-rating/`、`reverse-dcf/` 或任何兄弟技能源码。

---

## 第 0 章 · v4.0 升级定位、架构全景与向下兼容契约

### 0.1 为什么从 v3.6 跨入 v4.0？
- **v3.5 → v3.6** 解决了「预期差思维引入」（R8 + 逆向 DCF 简卡 + 赔率锁定），但属于**局部升级**：仅改了 `dcf_engine.py`（DCF 分支）、`rating_engine.py` 和部分 `render_core_html.py`，留下了 **4 项 P0 工程硬伤**（Excel 一致预期撕裂 39.5pct、三大非 DCF 引擎停在 v3.3、逆向 DCF 对 rNPV/SOTP 崩溃、6 处 L0 门禁口径打架）以及 **8 项评级方法论漏洞**。
- **v4.0 核心目标**：从「**算出好模型但最后一步靠手填、交付物间各算各的**」彻底进化为「**全行业四大引擎统一门禁 + 评级判据代码客观化 + 独立反方挑战 + 可回测可回归 + 大版本自动 GitHub 冻结**」。

### 0.2 Schema 版本兼容契约
| 模型 `schema_version` | 启用门禁与行为 | 回归保护策略 |
|---|---|---|
| `1.0 ~ 3.2` | 沿用 L0 `R1–R6`（≥5/6，R1/R2/R6 必过） | 100% 向下兼容，旧模型重算不报错 |
| `3.3 ~ 3.5` | 启用 `R1–R7`（≥6/7，R1/R2/R6/R7 必过） | 100% 向下兼容，仅在显式传 `--strict-variant` 时升级 R8 |
| `3.6` | 启用 `R1–R8`（≥7/8，R1/R2/R6/R7/R8 必过）+ R5 同口径校验 | 升级后自动享有 E1/E2/E3/E4/E5/E6/E7 修复 |
| **`4.0`（新标准）** | **完整启用 `R1–R8` + 四大引擎统一 v4.0 + `fair_value_anchor` 主锚规则 + `rating_evidence` 结构化评级推导 + `governance_scorecard` 净现金折价 + `--kline` 自动动量与波动率红线 + `--datasheet` 底稿门禁 + 可选 `fade_years` / `trading_comps` / `red_team.md`** | 新建/重评标的默认使用 `"schema_version": "4.0"` |

### 0.3 全链路改动范围总览
- **核心脚本改动（9 个现有 + 3 个新增）**：
  - 现有修改：`dcf_engine.py`、`alt_valuations.py`、`build_dcf_xlsx.py`、`xlsx_alt_builders.py`、`xlsx_layout_and_deepdive.py`、`audit_xlsx.py`、`rating_engine.py`、`render_core_html.py`、`consistency_check.py`
  - 跨技能联动修改：`reverse-dcf/scripts/reverse_dcf_engine.py`、`earnings-and-thesis/SKILL.md`、`sector-and-comps/SKILL.md`、`cas-3-statement-model/SKILL.md`
  - 新增脚本与测试：`scripts/doctor.py`、`scripts/backtest_ratings.py`、`tests/`（4 大引擎黄金回归夹具）、`requirements.txt`
- **文档改动**：`SKILL.md` + 6 份 `references/`（统一版本号为 `v4.0`，消除所有 `v3.1/v3.2/v3.3/v3.5` 残留与旧「六件套」表述）

---

## 第一章 · Batch 1（P0 止血与全链路单源闭环，预估 0.5–1 天）

### 1.1 修复 E1：Excel `一致预期与校验` 表同口径对齐 + L1 监控
- **涉及文件**：`scripts/build_dcf_xlsx.py`（`build_consensus_sheet()`、`L4592-L4780`）、`scripts/xlsx_alt_builders.py`（`build_alt_consensus_sheet()`）及 `_write_dcf_manifest()`。
- **核心改动**：
  1. 在 `dcf_engine.py` 抽离单一共享函数 `resolve_consensus_row_metrics(row, model_rev, model_ni)`，统一计算：`model_adjusted_ni`（优先显式 `model_adjusted_ni`，其次 `model_ni + sbc_addback`）、`comparison_basis`、`basis_aligned`、`basis_mismatch_warning`、`ni_diff_pct`。
  2. `build_consensus_sheet()` 新增两列：**`SBC/调整项(单位)`（蓝色输入）** 与 **`同口径调整净利(单位)`（黑色活公式 `=E{r}+J{r}`，严格标注「仅用于利润偏差对照，不加回 UFCF」）**；`净利偏差(%)` 公式改为：有调整净利时用 `同口径调整净利 / 一致预期净利 - 1`，否则用 IFRS 归母净利。
  3. 同步在 `_write_dcf_manifest()` 与 `xlsx_alt_builders.py` 的 manifest 生成逻辑中追加每年 `一致预期与校验` 净利偏差格（`must_be_formula: true`，`mirror_path: "consensus_comparison[i].ni_diff_pct"`）。
- **硬验收**：重生成 `快手_DCF模型.xlsx` 后，2026E–2028E 净利偏差单元格显示 **`+9.12% / +0.16% / +10.86%`**（与 `dcf_result.json`、`HTML`、`评级快照` 误差 `<0.01%`），并经 `audit_xlsx.py --manifest` 逐格 PASS。

### 1.2 修复 E2：四大估值引擎全面统一至 `v4.0`（R5 + R8 + `schema_version`）
- **涉及文件**：`scripts/dcf_engine.py`（`run_model()` `#L3423-L3447`）、`scripts/alt_valuations.py`（`#L1178, #L2189, #L3116`）。
- **核心改动**：
  1. 移除 `alt_valuations.py` 中写死的 `"schema_version": "3.3" if depth_active else "3.2"`，统一改为由调用层 `dcf_engine.py` 注入 `res["schema_version"] = ver_out`（不再用 `setdefault` 失效写法）。
  2. 在 `dcf_engine.py` 的 `run_model()` 中将 `R5 跨口径拦截` 与 `evaluate_variant_perception()`（R8）从 `dcf` 分支提升至**四引擎公共收口层**：
     - 对 `residual_income`：`wacc` 参数取 `cost_of_equity_re`，`reverse_implied` 取 `implied_re`；
     - 对 `rnpv`：`wacc` 取 `res["wacc"]`，`reverse_implied` 取 `implied_wacc`（如为 `None` 则仅检悲观>现价与卖方目标价极值）；
     - 对 `sotp`：触发条件支持「悲观>现价 / 卖方极值 / `|implied_holding_discount - holding_discount| > 0.15`」。
  3. 统一在 `alt_valuations` 返回中补齐 `rigor_check` 的 R8 合并、`earnings_quality`（针对非金融或适用科目）与 `fair_value_anchor` 字段。
- **硬验收**：构造带 `schema_version: "4.0"` 且触发悲观>现价的 `rnpv` / `sotp` / `residual_income` 夹具，无 `variant_perception` 时均以 `exit 2` 阻断不落盘。

### 1.3 修复 E3：`reverse_dcf_engine.py --from-model-json` 全原型安全兼容
- **涉及文件**：`reverse-dcf/scripts/reverse_dcf_engine.py`（`convert_from_stock_rating_model()`、`main()`）、`stock-rating/SKILL.md`、`stock-rating/scripts/render_core_html.py`。
- **核心改动**：
  1. `convert_from_stock_rating_model()` 顶部识别 `vm = resolve_valuation_method(m)`：
     - `dcf` → 保持现有 UFCF 逆向简卡计算；
     - `residual_income` → 自动映射为 `model_type: "financial_ri"`，提取 `bvps`、`consensus_roe`、`re_override`、`terminal_growth` 输出逆向隐含 ROE 与隐含股权成本简卡；
     - `rnpv` / `sotp` → 不抛 `KeyError`，直接返回 `{"skipped": true, "valuation_method": vm, "reason": "该估值方法已在主模型 reverse_implied 中内置专属反推（PoS倍数/控股折价），不适用通用 UFCF 逆向简化模型", "meta": {"name": ..., "code": ...}}` 并正常 `exit 0`。
  2. `render_core_html.py` 读取 `reverse_dcf_brief.json` 时，若 `skipped == true` 则优雅跳过通用 UFCF 简卡、直接渲染该原型专属反推卡片（`rnpv` 隐含 PoS 倍数、`sotp` 隐含控股折价）。
- **硬验收**：对 `科伦博泰生物`（`rnpv`）直接运行 `reverse_dcf_engine.py --from-model-json` 退出码 `0` 且输出合法 JSON；对 `dcf`（`快手`）与金融 `residual_income` 夹具均正常产出。

### 1.4 修复 E4：统一全链路 L0 门禁标准与 `audit_xlsx.py` 升级
- **涉及文件**：`scripts/dcf_engine.py`、`scripts/audit_xlsx.py`、`scripts/render_core_html.py`、`scripts/build_dcf_xlsx.py`、`SKILL.md`、`references/dcf-audit-standard.md`、`references/rating-framework.md`。
- **核心改动**：
  1. 抽离统一规则表（同步写入文档与代码）：
     - `max_score == 6` → `min_score = 5` & 必过 `R1/R2/R6`；
     - `max_score == 7` → `min_score = 6` & 必过 `R1/R2/R6/R7`；
     - `max_score >= 8` → `min_score = 7` & 必过 `R1/R2/R6/R7/R8`。
  2. `audit_xlsx.py`：新增 `--strict-variant`；修正 `L1065` 的 `min_sc` 判断覆盖 `max_score >= 8` 并强制检 `R8`；修正 `check_column_bloat`（L6b）豁免 `cc == 1` 标签列（解决长飞 `分部_光传输产品!A` 误报），并新增 `--strict-bloat`（可选并在 v4.0 命令启用）拦截严重列宽/行高虚胖。
  3. `render_core_html.py`（`build_rigor_badge_html()` `#L1064-L1083`）：按 `max_score` 动态判定「机构级（绿）/ 进阶（黄）/ 粗略版（红）」，根治 `5/8` 亮绿标。
  4. `build_dcf_xlsx.py`（`build_guide_sheet()` `#L4895,#L5003,#L5036`）：横幅版本号动态取 `R["schema_version"]`；`gate_reqs` 补齐 `R8` 门禁要求文案；`研究深度仪` 改用去重数 `unique_source_count`。
  5. 统一修正 `dcf-audit-standard.md`、`rating-framework.md#L126` 中所有残留的 `≥5/6`、`≥6/7` 描述为按版本分档并明确 `v4.0` 标准 `≥7/8（R1/2/6/7/8 全过）`。

### 1.5 修复 E5–E8：`render_core_html.py` 键错配、重复横幅与深拆 Tab 补齐
- **涉及文件**：`scripts/render_core_html.py`。
- **精确改动点**：
  1. **E5 金融 RI 表**（`#L1171, #L1184`）：`has_bu` 与字段读取兼容 `net_interest_income` / `nii`、`provision_expense` / `provision`。
  2. **E6 逆向 DCF 简卡回退表**（`#L1646, #L1678-L1680`）：对齐 `reverse_dcf_engine.py` 实际输出键 `growth` / `ebit_margin`；分部缺失 `implied_5y_cagr` 时按 `implied_growth_y1_y3` + `implied_outer_cagr` 做 **5 年几何复合 CAGR** 回退，禁止 3 年算术均值对 5 年几何 CAGR。
  3. **E7 消除重复渲染**（`#L2825, #L1960`）：删除 `{{DCF_V2_META_HTML}}` 头部重复拼接的 `div_banner_html`；若第四节已存在 `sotp` 交互标签页，第五节不再重复渲染 `sotp_cross_check` 摘要卡。
  4. **E8 补齐金融/SOTP 深拆标签页**（`#L1166-L1216, #L1355-L1426`）：将 DCF/rNPV 已成熟的单容器 `.biz-panel-wrap` 标签栏复用至 `residual_income`（业务总览 + 行业/同业深拆 + 卖方预期）与 `sotp`（资产总览 + 逐分部 `deep_dive` + 卖方预期）。

### 1.6 修复 `rating_engine.py` P0 两大风控漏洞
- **涉及文件**：`scripts/rating_engine.py`（`evaluate_rating()` `#L371-L485`）。
- **核心改动**：
  1. **全局 `M → D` 强制降档护栏**（移出 `if requested_strategy == "K"` 分支）：
     - 若 `company == "C"` → 无论申请 K/M，均强制 `effective_strategy = "D"`；
     - 若 `upside_pct is not None and upside_pct <= -20.0` → 强制降档 `D`（除非附 `--override-rationale`）；
     - 若 `support_downside_pct >= 35.0 and upside_pct <= 0.0` → 强制降档 `D`；
     - 若命中 `--veto-severity major`（重大治理/造假/退市/审计非标类否决）→ 强制降档 `D`。
  2. **`bear_above_price` 反激励封顶**：
     - 当 `dcf_derived.get("bear_above_price") is True` 时，自动将置信度上限封顶为 **`medium`** 并写入 `confidence_notes`；
     - 在 `k_criteria_check` 中记录 `bear_anchor_checked: bool`，建议并要求同时校验「经治理折价净现金/清算底价」或「`WACC + 1.5pct` 压力情景价」的辅助下行幅度 `stress_downside_pct`。

---

## 第二章 · Batch 2（P1 评级客观化与方法论升级，预估 1.5–2 天）

### 2.1 主估值锚自洽规则（`fair_value_anchor`）
- **解决问题**：消除「文档说分歧 >25% 禁用简单均值，但代码无条件取 `(PGM+EM)/2`」的矛盾（典型案例：长飞 PGM `92.26` vs EM `141.42`，分歧 `53.3%`）。
- **规则设计**（`dcf_engine.py` 与 `alt_valuations.py` 统一输出）：
  ```json
  "fair_value_anchor": {
    "policy": "primary_m1_on_high_divergence",
    "anchor_source": "weighted_pgm",          // "weighted_mid" | "weighted_pgm"
    "value": 92.26,
    "upside_vs_current_pct": 3.20,
    "method_divergence_pct": 53.29,
    "switched_reason": "双方法分歧 53.29% > 25%，自动切回主估值 M1（PGM）防止辅方法拉偏评级"
  }
  ```
- **阈值切换**：
  - `method_divergence_pct <= 25.0%` 且 `not m2_is_identity_check` → `anchor_source = "weighted_mid"`（双方法均值）；
  - `method_divergence_pct > 25.0%` 或 `m2_is_identity_check` → 自动切换 `anchor_source = "weighted_pgm"`（主估值 M1）；若用户确需维持均值，须传 `--override-rationale`。
- **`rating_engine.py` / `consistency_check.py` / HTML**：统一优先读取 `fair_value_anchor`，并在 HTML 首屏 Hero 卡片显著标注当前估值锚来源。

### 2.2 `model.json` v4.0 新增 `rating_evidence` 与 `governance_scorecard`
彻底结束 `S/A/B/C` 与 `1–5` 全靠命令行手填的历史，改为**证据写入 JSON → 引擎客观推导 → 与人工传参交叉核验**：

```json
{
  "schema_version": "4.0",
  "governance_scorecard": {
    "items": [
      {"id": "G1", "name": "增量资本回报", "score": 2, "evidence": "5Y ΔNOPAT/再投资高于 WACC 1.6x", "source_ids": ["S1"]},
      {"id": "G2", "name": "股东回报兑现", "score": 1, "evidence": "3Y 回购注销+分红/FCF = 38%", "source_ids": ["S2"]},
      {"id": "G3", "name": "SBC 稀释纪律", "score": 1, "evidence": "SBC/Rev = 2.4%", "source_ids": ["S1"]},
      {"id": "G4", "name": "并购与商誉减值", "score": 2, "evidence": "无大额商誉减值", "source_ids": ["S1"]},
      {"id": "G5", "name": "关联交易与控制权", "score": 1, "evidence": "VIE 透明，存在子公司明股实債已扣", "source_ids": ["S3"]},
      {"id": "G6", "name": "会计与审计质量", "score": 2, "evidence": "四大标准无保留意见", "source_ids": ["S1"]},
      {"id": "G7", "name": "内部人增减持/质押", "score": 1, "evidence": "无高质押，小幅减持", "source_ids": ["S4"]},
      {"id": "G8", "name": "管理层指引兑现度", "score": 1, "evidence": "近8季指引兑现率 72%", "source_ids": ["S5"]}
    ],
    "total_score": 11,
    "derived_cash_haircut_pct": 0.10,
    "cash_haircut_override": null,
    "override_rationale": ""
  },
  "rating_evidence": {
    "rating_ticker": "01024.HK",
    "max_single_segment_share": 0.571,
    "dual_axis_split": true,
    "track_driver_segment": "可灵AI(Kling AI)",
    "track_driver_current_share": 0.026,
    "track_driver_gross_profit_YoY_verified": true,
    "track": {
      "G1_industry_cagr": 0.62,
      "G2_cyclical_uptrend": false,
      "G3_growth_delta_pct": 2.0,
      "G4_low_penetration_accelerating": true,
      "source_ids": ["S8"]
    },
    "company": {
      "C1_leader": false,
      "C2_approaching_leader": true,
      "C3_rev_growth": 0.06,
      "C3_roe": 0.18,
      "C3_mid_cycle_roe": null,
      "C3_cost_curve_quartile": null,
      "C4_ni_yoy": -0.25,
      "C4_basis": "same_non_ifrs_or_ifrs",
      "source_ids": ["S1"]
    },
    "size": {
      "tam_tier_score": 5,
      "float_mcap_cny_b": 74.5,
      "adv20_cny_b": 1.0,
      "liquidity_score": 4,
      "size_aggregation": "mean_floor"
    }
  }
}
```

- **核心判据升级**：
  1. **治理分与净现金折价（`cash_haircut_pct`）联动**：
     - 总分 `≤ 6`（治理偏弱）：公司轴最高封顶 `A`、置信度封顶 `medium`、净现金与非经营资产默认折价 **`30%`**；
     - 总分 `7 ~ 11`（治理中性）：默认折价 **`10%`**（支持 0–20% 覆写并写理由）；
     - 总分 `≥ 12`（治理优秀）：默认折价 **`0%`**。
  2. **双轴分离防悬崖与防自证循环**：最大单分部占比 `< 50%` 直接分轴；`50% ~ 70%` 为平滑过渡带（需加权判断）；新业务要单独主导赛道轴，必须满足**当前收入/毛利占比 `≥ 10%` 或已连续 2 季财报验证增速兑现**。
  3. **强周期 `G2 + C3` 反顺周期追高适配**：对于 `supply_demand` / `resource_mining` 原型，若仅靠 `G2`（量价齐升景气上行）进入好赛道，公司轴 `C3` 不再看当期峰值营收增速，改为校验 **`mid_cycle_roe > wacc` 且处于全球成本曲线前 25% 分位（`Q1`）**，否则公司轴封顶 `A`。
  4. **数字评级 `1–5` 双子分拆分**：拆分为 `tam_tier_score`（赛道空间 1–5，剔除硬编码案例公司至独立附录 `references/examples.md`）与 `liquidity_score`（流通市值与 20 日均成交额统一换算 CNY，1–5），默认取两者折中/短板（可配置），消除微盘高 TAM 与成熟大盘混淆。
  5. **一致性反查**：`rating_engine.py` 根据 `rating_evidence` 自动产出 `derived_company` / `derived_size`；若命令行传参不一致且缺 `--override-rationale` 则直接 `exit 2`。

### 2.3 `rating_engine.py` 接入 `--kline <kline.json>` 自动计算
- **自动计算项**：
  1. **资金动量（`momentum`）**：从 `kline.json` 收盘价序列计算 `MA20`、`MA60` 与最新收盘价：
     - `Close > MA20` 且 `MA20 > MA60` → **`1.0`（多头共振）**；
     - `Close < MA60` 且 `MA20 < MA60` → **`0.0`（空头压制）**；
     - 其余震荡交织态 → **`0.5`**。
  2. **估值偏离分（`valuation`）**：基于 `fair_value_anchor` 偏离度自动给分：`≤ -30%` → `1.0`；`(-30%, -15%]` → `0.5`；`> -15%` → `0.0`。
  3. **四维共振去共线化升级**：保留 4 维展示（向下兼容），但新增**独立合力闸门**——`catalyst + momentum` 之和必须 `≥ 1.0`（两者不得同时为 0），才允许触发「强烈看多 / 核心关注」。
  4. **波动率自适应作废红线**：计算近 60 日对数收益日波动率 `σ_60d`，自动输出结构化 `invalidation_levels`：
     - 单日阈值：`daily_move_pct = max(5.0%, 2.5 × σ_60d)`；
     - 累计偏离阈值：`cum_move_pct = max(15.0%, 1.5 × σ_60d × √20)`；
     - 将「跌破悲观情景价」从「报告作废」正名为「**触发左侧重评复核**」。
  5. **A/H 双重上市定价线绑定**：`rating_result.json` 明确输出 `rating_ticker` 与 `secondary_listing_check`（含次上市地折算溢折价与对应隐含策略档）。

### 2.4 门禁硬化（`--datasheet` / `--workbook` / 目录卫生）与兄弟技能清洗
- **`consistency_check.py` 扩展参数**：
  - `--datasheet <数字底稿.md>`：机械核验是否包含 Phase 1.5 四张简表表头（商业本质 / 竞品清单 / 驱动选型裁定 / 5 类信源盘点表）、有效 `S` 编号数量 `≥ 15/25`、URL 或检索标识覆盖率 `≥ 80%`（精准拦截类似宁德 22 行缩水底稿）。
  - `--workbook <DCF模型.xlsx>`（可选叠加 `--manifest`）：跨检查 Excel 重算后核心单元格与 `dcf_result.json`、`rating_result.json`、`html` 一致（把 Phase 5 变成真正的全件套闭环）。
  - `--check-dir-hygiene`：自动拦截公司目录顶层残留 `.DS_Store`、`__pycache__`、多余 `.docx/.pdf/.png` 或未归档临时脚本。
- **兄弟技能文档清洗**：清理 `earnings-and-thesis/SKILL.md`、`sector-and-comps/SKILL.md`、`cas-3-statement-model/SKILL.md` 中残留的旧品牌词（中英文）与「六件套」表述，统一为「三维股票评级」与「轻量化五件套」。

---

## 第三章 · Batch 3（P2 终值衰减、可比区间带、反方挑战与回测工程化，预估 2 天）

### 3.1 `fade_years` 10Y 两阶段衰减终值与 K 档鲁棒性校验
- **涉及文件**：`scripts/dcf_engine.py`、`scripts/rating_engine.py`。
- **设计细节**：
  - `model.json` 支持可选 `"fade_years": 5`（默认 `0` 保持兼容；当 `TV/EV > 75%` 时强烈建议/v4.0 自动并行试算 `fade_years=5` 衰减对照版，增速与 ROIC 线性收敛至稳态 `g` 与 `WACC` 或 `terminal_ronic`）。
  - 输出 `terminal_fade_check`: `{tv_share_standard, tv_share_fade, vps_standard, vps_fade, fade_diff_pct}`。
  - **对评级置信度与 K 档的硬约束**：
    - `TV/EV <= 75%`：无约束；
    - `75% < TV/EV <= 85%`：须输出衰减对照，差异 `>15%` 须在报告解释；
    - `TV/EV > 85%`：置信度硬封顶 **`medium`**，且 K 档必须额外满足「在 `WACC + 0.5pct` 敏感性格内仍满足 `upside >= 50%` 或衰减版仍满足 K 要素」。

### 3.2 `trading_comps` 同业估值分位带（第三支柱，仅作边界不稀释主锚）
- **Schema**：在 `model.json` 新增可选 `trading_comps: {basis, peers: [{name, code, tier, ev_ebit_ntm, pe_ntm, eps_cagr_2y, source_ids}], regression, role: "sanity_band"}`。
- **定位铁律**：**绝不与 DCF 机械加权平均出目标价**，只作合理区间边界：
  - `dcf_engine.py` 输出 `comps_band: {p10, p25, median, p75, p90, implied_vps_p25, implied_vps_p75, dcf_position}`；
  - 若内部主估值锚落在同业 **P10–P90 区间外**，自动触发 **R8 预期差门禁**；
  - `build_dcf_xlsx.py` 自动追加 `可比估值` 活公式工作表（复用 `sector-and-comps` 口径）；
  - `render_core_html.py` 第一节「三情景估值锚图」叠加同业 `P25–P75` 浅色区间带。

### 3.3 Phase 2.5 独立反方审查（Red Team & Pre-mortem）
- **流程升级**：在 Phase 2（估值审计完成）与 Phase 3（最终定级）之间，新增轻量必做卡口 **Phase 2.5**：
  - 调用本机 `agenthub_review`（`review_type="analysis"`, `count=1~2`, 只读模式，默认 `zcode`/`workbuddy`）传入 `model.json` + `dcf_result.json`，要求**扮演空方寻找高估 30% 以上路径及 18 个月后判断失败的 Top-3 原因（Pre-mortem）**。
  - 落盘 `<公司名>/_data/red_team.md`，要求每条空方挑战逐条标注状态：`[已反驳 + 证据]` / `[已纳入 + 修改参数]` / `[接受为红线 + 同步至 key-driver.md]`。
  - `consistency_check.py` 在 `v4.0` 模式下核验 `red_team.md` 存在且无未回应条目（允许 `--skip-red-team` 显式降级并标注 `置信度封顶 medium`）。

### 3.4 全局评级台账与季度命中率回测
- **自动台账**：`rating_engine.py` 新增 `--ledger <路径>`（默认指向 `01_公司研究/_ratings_ledger.csv`），每次写入 `rating_result.json` 时按 `(price_date, code, rating_version)` 幂等追加/更新一行（日期、代码、名称、评级、置信度、现价、主锚价、悲观/乐观价、共振分、K 要素通过情况、TV 占比、R8 触发状态）。
- **回测脚本**：新增 `scripts/backtest_ratings.py`，读取台账与各公司 `kline.json`（及可选基准指数），输出分评级档位（`S/A/B/C × K/M/D`）的 3M/6M/12M 绝对/超额收益、预测区间命中率（目标 ~80%）及中枢系统性偏差统计，并支持导出离线 HTML 回测看板。

### 3.5 工程化护城河（`tests/`、`doctor.py`、`requirements.txt`、去硬编码路径）
1. **黄金回归测试集 `tests/`**：固化 4 套最小脱敏基准夹具：
   - `tests/fixtures/dcf_composite_streams.json`（参考快手结构，含 `sbc_addback` + R8 触发 + 高终值占比）；
   - `tests/fixtures/ri_bank.json`（银行 Clean-Surplus 剩余收益，检验 `nii`/`provision_expense` 键对齐与 HTML 渲染）；
   - `tests/fixtures/rnpv_biotech.json`（创新药全周期管线，检验无 `NI/EPS` 与 `reverse_dcf` 优雅跳过）；
   - `tests/fixtures/sotp_holding.json`（综合集团三路 `value_basis` 防重扣债与 HTML 深拆渲染）。
   - `tests/test_v40_regression.py`：一键验证 `dcf_engine`、`rating_engine`、`reverse_dcf_engine`、`render_core_html`、`consistency_check` 端到端断言（含 `C` 档/`-25%` 传 `M` 强制降 `D`、`bear_above_price` 封顶 `medium`、`E1` 同口径一致、边界防负门店/负递延）。
2. **`scripts/doctor.py` 环境体检**：开工前一键检测 Python 版本、依赖包（`openpyxl` 等）、`LibreOffice (soffice)`、Alpha派专用 Python 3.12 环境、`wisburg` MCP 与 GitHub 备份仓状态，逐项打印 `OK / DEGRADED / MISSING`。
3. **`requirements.txt` 与路径环境变量化**：锁定核心依赖版本；移除 `research-sourcing-guide.md` 与兄弟技能中写死的 `/Users/hengjie/...`，改为相对路径或环境变量（`STOCK_RATING_PY`、`ALPHAPAI_PY`、`ALPHAPAI_CLI`、`SOFFICE_BIN`）。

---

## 第四章 · 大版本 GitHub 备份 SOP（永久制度化）

- **唯一官方备份仓**：`git@github.com:hengjie0712-create/antigravity-skills.git`（本地工作副本：`01_公司研究/_antigravity-skills`）。
- **收录范围**：全部 7 项手搓资产（5 个公司研究技能 + 1 个产业周期模式识别技能 + 1 个自研 `agent-hub` 插件）+ 全局/工作区 `GEMINI.md` 规则 + `releases/` 历史大版本冻结快照。
- **触发纪律**：每当任意核心技能完成**相对大版本更新**（如 `stock-rating v4.0`、`reverse-dcf v2.0` 等）并通过全部回归测试后，必须执行：
  ```bash
  cd /Users/hengjie/Documents/投研工作台/01_公司研究/_antigravity-skills
  ./scripts/sync_and_backup.sh stock-rating-v4.0
  ```
- **安全红线**：严禁提交 `.venv/`、`.env*`、`.DS_Store`、`__pycache__/`、`*.sqlite/*.db` 或任何 API Key / Token；脚本内置扫描命中即中止。

---

## 第五章 · 待您确认的 4 项关键设计决策（拍板后立刻开工）

| # | 决策点 | 推荐默认方案（A） | 备选方案（B） | 影响范围 |
|---:|---|---|---|---|
| **D1** | **双方法分歧 `>25%` 时的评级估值锚** | **(推荐) 自动切回主估值 M1（`weighted_pgm`）**，消除长飞 53.3% 分歧被简单均值拉偏 | 维持 50/50 均值，仅在 HTML 弹警示并封顶置信度 `medium` | `dcf_engine.py`、`rating_engine.py`、全部报告中枢 |
| **D2** | **治理评分卡对净现金的默认折价 `cash_haircut_pct`** | **(推荐) 分档默认折价：`≤6分` 30% / `7–11分` 10% / `≥12分` 0%**（允许写理由覆写） | 默认 0% 不折价，仅作提示标签不改动净现金桥接 | `dcf_engine.py` 估值中枢（对高净现金港股影响显著） |
| **D3** | **Phase 2.5 独立反方审查（Red Team）机制** | **(推荐) 接入本机 `agenthub_review`（只读 1–2 个异构 Agent）生成 `red_team.md`**，允许 `--skip-red-team` 降级 | 不调外部 Agent，改由内部独立 `research` 子代理完成空方质询 | 单股研究耗时增加约 1–2 分钟 |
| **D4** | **v4.0 实施节奏与旧样本重跑策略** | **(推荐) 按 Batch 1 → 2 → 3 连续一次开发验收完发布 `v4.0`，并重跑快手 + 宁德 + 长飞 + 科伦博泰做回归**，完成后自动备份 GitHub tag `stock-rating-v4.0` | 先上线 Batch 1（v3.7 止血），验证稳定后再启 Batch 2+3（v4.0） | 交付周期（一次完整约 3–4 轮执行，分批可立即止血） |

> **确认方式**：请直接回复「按推荐执行」或告知您想调整的 D1–D4 选项，我收到确认后立刻按本蓝图逐项落地 v4.0 并跑通全部回归验证与 GitHub 大版本备份。
