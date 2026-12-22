# Changelog — `stock-rating`

本文件记录 `stock-rating` 的真实已发布变更。历史版本发布前的架构评估与设计蓝图见公开备份仓 `releases/*/evaluation_docs/`（其中 AI 工程打分仅作内部重构自检参考，不代表外部实证检验）。

## v4.1 (2026-12-22) — K/M/D 护栏正交化、足球场估值锚图升级与全链路加固

> 汇总并正式发布当日未打版的 `v4.0.2` 改动及后续 P1/P2/P3 代码与文档收口；数据契约 `schema_version` 维持 `"4.0"`，保持完全向下兼容。

- **K/M/D 护栏正交化、分档下行阈值与覆写隔离**：
  - `scripts/rating_engine.py` 解绑 `company == "C"` 无条件降档 `D` 逻辑；`C` 档仍禁止授予 `K`（申请 `K` 自动降为 `M`），估值合理时允许 `C*M` 并输出独立投研信号 `不入池/观察`（与 `D` 档 `谨慎/回避` 区分），`build_alternative_ratings` 补齐 `C` 档对应 `B*M` 替代口径。
  - `severe_asymmetry` 强制降 `D` 护栏放宽为 `下行 ≥35% 且上行 ≤-10%`；**新增 `--d-override-rationale`** 将 D 护栏豁免与数值/轴覆写 `--override-rationale` 彻底隔离，且豁免时强制写入审计 `warnings`。
  - `K` 档下行保护阈值按公司档位区分：`S/A` 档 `≤ 20.0%`，`B` 档 `≤ 15.0%`（`C` 档禁止 `K`）。清理旧版未使用 `DEFAULT_INVALIDATION_TRIGGERS` 死代码并统一复用。
  - `derive_rating_from_evidence` 支持 `C1_niche_leader_share_gaining`（高度分散行业细分第一 + 下行期逆势抢份额）；统一 `G1 ≥ 10%`、`G3 > -2.0pct`、`(G1 且 G3) 或 G2 或 G4`、非强周期 `C3` 与 `C4_margin_improving`。
- **HTML 足球场估值锚图升级、防裁切与通用 `kline.json` 适配**：
  - `scripts/render_core_html.py` 将估值锚图（`#chart-scenarios`）升级为紧凑型矩形足球场区间图（`42px` 行高、`r: 2` 锐角矩形、双色加粗竖向端线区分双方法、中枢菱形），底部行与图例改为直白中文「**可比同行估值 / 可比同行核心区间**」（Tooltip 保留同业 P25–P75 说明）。
  - 适配 `yAxis: { inverse: true }`，将 `现价`、`期初 BVPS`、`折前 NAV`、`每股净现金` 及自定义 `scenario_anchors` 全部参考线标签统一移至顶边 `position: "start"` 并错层 `distance` 与动态增高 `scTop`，彻底避免压住 X 轴刻度。
  - 新增 `_normalize_kline_input()`，同时兼容 `{dates, closes, ...}` 字典与 `[{date, close, volume}, ...]` 列表格式（与 `rating_engine.py` 对齐）。
  - 强制 `self_check` 校验 `four_vars[].impact` 等必填字段完整性；修复左轴截断（`containLabel: true`）与右端单位重叠（`showMaxLabel: false`）；CLI 描述更新为 `v4.1`。
- **目录卫生与跨技能小加固**：
  - `scripts/consistency_check.py` 的 `check_directory_hygiene` 新增拦截 `_data/qa/` 临时目检目录及 `_data/.DS_Store`、`__pycache__`。
  - 配套 `reverse-dcf/scripts/reverse_dcf_engine.py` 支持可选 `capital_structure.hedged_operating_short_debt`（如黄金租赁等经营性对冲短债），不改变 `total_debt` / `net_debt` / `market_ev`，仅用于修正现金短债比排雷假红灯并保留全口径对比披露。
- **文档全面对齐 `v4.1`**：修正 `SKILL.md` 中 `--ledger _ratings_ledger.csv` 路径并补齐 `--kline` 示例，更新 `references/report-structure.md`、`references/rating-framework.md` 与 `references/dcf-audit-standard.md` 全部旧版本号与图表/门禁描述，新增 `test_12_v41_hardening_and_html_football_field` 回归测试。

## v4.0.1 (2026-12-22) — 公开仓可移植性、文档与跨技能口径修正

- **单元测试可移植性**：`tests/test_v40_regression.py` 将原 `test_07` 拆分为 `test_07a_excel_build_and_manifest_dcf_with_comps`（无 LibreOffice 也可运行，校验工作簿生成、清单、`可比估值` 表与零循环引用）和 `test_07b_excel_libreoffice_recalc`（加 `@unittest.skipUnless(audit_xlsx.find_soffice(), ...)`，缺少 LibreOffice 时优雅跳过）。
- **文档顺序与防臃肿**：修复 `references/rating-framework.md` 章节顺序（`六 → 七 → 八`）；在 `SKILL.md` 中补充「判断优先于门禁」提示，明确 `governance_scorecard`、`trading_comps`、`fade_years` 在深度首次覆盖中推荐启用、轻量跟踪可按需留空。
- **台账与回测兼容性**：`scripts/rating_engine.py` 的 `upsert_ratings_ledger` 增加对 `v3.x` 旧版 `dcf_result.json`（无 `fair_value_anchor`）的平滑回退（`weighted_mid_vps` / `valuation_range.base_mid`）；`scripts/backtest_ratings.py` 新增 `_find_kline_path` 以自动匹配港股后缀简称（如 `快手-W` → `快手`）及同 `code` 目录。
- **配套仓同步改进**：移除 `plugins/agent-hub/bin/agenthub-mcp` 与 `scripts/sync_and_backup.sh` 中的硬编码 `/Users/hengjie`；补齐 `plugins/agent-hub/README.md` 私有桌面端桥接说明；将 `industry-cycle-pattern-recognition` 的仓位表述统一调整为「板块配置强度（超配 / 标配 / 低配 / 回避）」。

## v4.0 (2026-12-21) — 四引擎统一、客观化评级与反方审查

- **四大引擎统一 `v4.0`**：`dcf_engine.py` / `alt_valuations.py`（`dcf` / `residual_income` / `rnpv` / `sotp`）统一输出 `schema_version="4.0"` 并执行 L0 `R1–R8` 硬门禁；`build_dcf_xlsx.py` 对齐 SBC 同口径一致预期（12 列）并新增可选 `可比估值` 分位带表与 `fade_years` 衰减校验。
- **客观化评级与风控护栏**：落地 `fair_value_anchor`（双方法分歧 `>25%` 自动切回主估值 M1）、`governance_scorecard` 净现金折价联动（`≤6分→30% / 7–11分→10% / ≥12分→0%`）、`rating_evidence` 证据反查、全局 `M→D` 强制降档、`bear_above_price` / `TV/EV > 85%` 置信度封顶、`--kline` 动量与波动率自适应红线、共振去共线化。
- **Phase 2.5 Red Team 与闭环工具链**：接入独立只读反方审查流程（支持 `--skip-red-team`）、`consistency_check.py --datasheet --check-dir-hygiene`、全局台账 `_ratings_ledger.csv` 幂等写入、`scripts/backtest_ratings.py`、`scripts/doctor.py`、`requirements.txt`、`references/examples.md` 与端到端黄金回归测试集。
- **外部复核修复**：完成 `agenthub_review` 异构 Agent 只读复核并修复 4 项问题（备选 `K` 档绕过 `catalyst_momentum_ok`、`<60` 根 K 线 MA60 保护、单指标流动性评分误兜底、`_classify_source_category` 正则词边界）。

## v3.6 (2026-12-21) — 升级 v4.0 前基线冻结

- 冻结 `stock-rating-v3.6` 完整基线至 `releases/stock-rating-v3.6_2026-12-21/`，覆盖轻量化五件套交付、L0–L6/L6b/L6c 审计及全行业原型路由。
