# Changelog — `stock-rating`

本文件记录 `stock-rating` 的真实已发布变更。历史版本发布前的架构评估与设计蓝图见公开备份仓 `releases/*/evaluation_docs/`（其中 AI 工程打分仅作内部重构自检参考，不代表外部实证检验）。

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
