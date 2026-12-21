# `stock-rating` v3.6 股票评级技能二轮深度评估报告

> **评估日期**：2026-12-21（二轮复盘，基于 v3.5→v3.6 升级后代码与最新实盘产物）
> **评估范围**：`SKILL.md` + 6 份 `references/` + 9 个核心 Python 脚本（24,560 行）+ `core-conclusion-template.html` + 兄弟技能接口（`reverse-dcf` / `earnings-and-thesis` / `sector-and-comps` / `cas-3-statement-model`）
> **实盘抽检样本**：全工作区 45 个公司目录（14 份 `dcf_result.json`、5 份 `rating_result.json`），重点穿透今日 v3.6 实盘样本 **快手（01024.HK）**、**宁德时代（300750.SZ）**、**长飞光纤光缆（06869.HK）** 及非 DCF 样本 **科伦博泰生物（06990.HK，rNPV）**、**MiniMax / 智谱（v3.3）**
> **外部交叉复核**：Agent Hub `run_c9db02bc0b`（`zcode` 完成独立只读复核，`workbuddy` 180s 超时降级）

---

## 零、一页核心结论

1. **总体演进评价（v3.5 `72/100` → v3.6 `81/100` → 目标 v3.7 `95/100`）**：
   - v3.6 的升级方向**完全正确**：在 DCF 主链路上迅速补齐了 `--dcf` 赔率自动锁定、**R8 极端偏离预期差门禁（`variant_perception`）**、**R5 卖方 Non-IFRS / SBC 同口径对齐**、**`reverse-dcf` 业务视角简卡联动** 以及全面取消沉重的 `.docx` 报告。
2. **当前最大隐患——「半截升级」导致的跨文件单源真值撕裂与跨引擎割裂**：
   - v3.6 的新特性只改了 `dcf_engine.py`（DCF 分支）、`rating_engine.py` 和 `consistency_check.py`，**漏改了 `build_dcf_xlsx.py`、`alt_valuations.py`、`xlsx_alt_builders.py`、`audit_xlsx.py` 及部分 `render_core_html.py`**。
   - **实盘铁证**：`快手/_data/dcf_result.json` 与 HTML/快照中 2026E–2028E 同口径净利偏差为 **`+9.1% / +0.2% / +10.9%`**，但 `快手_DCF模型.xlsx` 的「一致预期与校验」表仍在用 IFRS 净利直除卖方 Non-IFRS 净利，显示 **`-28.0% / -39.3% / -13.7%`**（撕裂达 **39.5 个百分点**），而 `audit_xlsx.py` 与 `consistency_check.py` 双双漏检放行 `PASS`。
   - **非 DCF 原型断层**：金融 `residual_income`、创新药 `rnpv`、集团地产 `sotp` 在 `alt_valuations.py` 中完全停留在 `v3.3`（无 R8、无 R5 同口径拦截），且按 `SKILL.md` Phase 2 第 3 步调用 `reverse_dcf_engine.py --from-model-json` 实测对 `科伦博泰生物` 直接抛 `KeyError: 'terminal_growth'` 崩溃。
3. **三维评级体系（`S/A/B/C × 1-5 × K/M/D`）深层方法论盲区**：
   - 除了前轮指出的 `G1–G4 / C1–C4` 与 `1–5` 未代码化外，二轮深挖出 **5 个结构性规则漏洞**：① **悲观高于现价（`bear_above_price`）激励反噬**（最激进悲观假设反而自动获 `0%` 下行满分）；② **风控单向阀（仅拦 `K` 不拦 `M`）**（`C` 档或严重高估标的直接传 `--strategy M` 不会被降为 `D`）；③ **主估值锚自相矛盾**（明令分歧 `>25%` 禁取简单均值，代码却强制以 `(PGM+EM)/2` 作评级中枢，长飞分歧 `53.3%` 被直接平均）；④ **周期股 `G2+C3` 顺周期追高陷阱**；⑤ **四维共振与 `S/A+K` 高度共线（75% 重复计分）且未接 `kline.json` 自动算动量**。

---

## 一、前轮（v3.5）14 项改进建议在 v3.6 的逐项验收表

| # | 前轮改进项 | 原优先级 | v3.6 验收状态 | 代码与实盘核验实据 | 残余缺口 |
|---:|---|:---:|:---:|---|---|
| 1 | 评级赔率从模型自动推导，修悲观>现价漏洞 | P0 | **基本闭环 (85%)** | `rating_engine.py#L616-L626,#L778-L815` 已锁定 `--dcf` 赔率并要求 `--override-rationale`；`consistency_check.py#L438-L465` 校验 `>0.5pct` 偏差 | 四维共振、`--catalyst-ok`、`--consensus-downgrade` 仍全靠手填；悲观>现价记 `0%` 产生新激励反噬 |
| 2 | `S/A/B/C` 与 `1–5` 判断依据（G1–G4、C1–C4）结构化编码 | P0 | **未落地 (0%)** | `rating_engine.py` 仍无任何 `G1–G4`、`C1–C4`、`TAM/流动性` 推导函数，`--company` 与 `--size` 纯人工传入 | 需在 `model.json` 增加 `rating_evidence` 并由引擎自动推导校验 |
| 3 | 新增 R8「预期差门禁（Variant Perception）」 | P0 | **半闭环 (70%)** | `dcf_engine.py#L353-L492` 已实现 3 类触发条件与 `key_disagreements` 外键/证伪校验，快手/宁德/长飞实盘均触发并答辩 | **`alt_valuations.py` 三大非 DCF 引擎完全未接入 R8**；`audit_xlsx.py` 未校验 R8；Excel `导读` 页 R8 门禁要求列为空 |
| 4 | 环境可携性（去硬编码路径、`doctor.py`、`requirements.txt`、无 `soffice` 回退） | P0 | **未落地 (10%)** | 本机 `.venv`（Python 3.9.6）与 LibreOffice 可正常运行，但 `research-sourcing-guide.md` 与兄弟技能仍硬编码 `/Users/hengjie/...` | 缺 `doctor.py`、`requirements.txt`，跨机器同步 `.venv` 仍会断链 |
| 5 | 相对估值（Trading Comps 合理区间带）升格为第三支柱 | P1 | **未落地 (0%)** | 仅有可选 `sotp_cross_check`（快手已配，宁德/长飞未配），无同行倍数分位带（P25–P75）与增长回归校验 | 需与 `sector-and-comps` 打通 `trading_comps` 区间校验 |
| 6 | 治理与資本配置评分卡 + 净现金折价（`cash_haircut_pct`） | P1 | **未落地 (0%)** | `compute_wacc_and_net_debt`（`dcf_engine.py#L1511-L1528`）仍 100% 全额计入账面净现金（快手 72.3B、宁德 246.7B 均零折价） | 高净现金平台/周期股易因账面现金不打折而系统性高估 |
| 7 | 盈利质量排雷 + 一致预期 IFRS/Non-IFRS 同口径统一 | P1 | **半闭环 (60%)** | `dcf_engine.py#L238-L350,#L3296-L3352` 新增 Q1–Q3 轻量体检与 `sbc_addback`/`model_adjusted_ni` 同口径比对 | **Excel `一致预期与校验` 表未同步同口径公式**（快手实盘撕裂 39.5pct）；Q1–Q3 仅展示徽章不约束置信度；非 DCF 引擎未拦跨口径 |
| 8 | 强制反方审查（Red Team）与事前验尸（Pre-mortem） | P1 | **未落地 (15%)** | HTML 第七节保留作者自写「最可能错在哪」，无独立子代理/外部 Agent 反方挑战底稿 `_data/red_team.md` | 可直接复用本机 `agenthub_review` 作为 Phase 2.5 独立空方质询 |
| 9 | 终值依赖从「仅告警」改为「约束置信度 + 10Y 衰减期」 | P1 | **未落地 (0%)** | 全工作区 **11/14（78.6%）** 模型终值占 EV `>75%`（v3.6 快手 `83.1%`、宁德 `81.1%`），仍仅写 `warnings` 不影响置信度与 K 档 | `reverse-dcf` 已有 `10y_fade`，主 `dcf_engine.py` 尚未支持 `fade_years` |
| 10 | 作废红线按波动率调整 + 资金动量从 `kline.json` 自动算 | P2 | **未落地 (0%)** | `DEFAULT_INVALIDATION_TRIGGERS` 仍固定单日 `±5%`（快手基准日当天即涨 `+12.38%`）；`momentum` 仍手填 | 已有 `kline.json` 收盘价序列，20 行代码即可自动算 MA20/MA60 动量与 `2.5σ` 红线 |
| 11 | 数字评级 `1–5` 拆分为空间与流动性子分，剥离写死案例 | P2 | **未落地 (0%)** | `rating-framework.md#L68-L70` 仍写死阿里、古茗、招金黄金等静态参照，且无币种与统一阈值 | 建议拆为 `tam_score` 与 `liquidity_score` 自动取均值/短板 |
| 12 | 评级台账 `_ratings_ledger.csv` 与历史命中率回测 | P2 | **未落地 (0%)** | 45 个公司目录仅 5 份 `rating_result.json`（3 份 v3.6 + 2 份 v3.1），无全局台账汇总 | 建议 `rating_engine.py` 落盘时自动幂等追加至工作区台账 |
| 13 | 门禁从「凑字数/凑条数」转向「关键假设证据与敏感度排序」 | P2 | **半闭环 (35%)** | R8 已引入 `falsifier` + `catalyst_date` + `source_ids`；但 R1/R7 仍按 `≥10字`/`≥20字`/`≥15条` 计数，宁德 `数字底稿.md` 缩水至 22 行仍全过门禁 | 需增加参数敏感度 Top-5 排序与 `数字底稿.md` 结构核验 |
| 14 | 全局版本号清理与自动化回归测试夹具（`tests/`） | P2 | **半闭环 (30%)** | 消除了主文档 `.docx` 描述，但脚本与文档内部仍混杂 `v3.1 / v3.2 / v3.3 / v3.5 / v3.6` 六种口径；**`tests/` 仍为 0** | 急需 4 大估值引擎最小黄金回归测试集 |

---

## 二、代码与实盘新检出的 11 项工程缺陷（含精确行号与实盘证据）

| 级别 | 编号 | 模块与精确位置 | 缺陷描述与实盘复现证据 | 修复方案 |
|:---:|:---:|---|---|---|
| **P0** | **E1** | `build_dcf_xlsx.py` (`#L4661-L4675`) & `xlsx_alt_builders.py` | **Excel 与 JSON/HTML 一致预期净利偏差严重撕裂**：Excel `一致预期与校验` 表直接用 `Income Forecast` 的 IFRS 归母净利除以卖方 Non-IFRS 净利，忽略 `sbc_addback` / `model_adjusted_ni`。**实证**：`快手_DCF模型.xlsx` `G6:G8` 显示 `-28.0% / -39.3% / -13.7%`，而 `dcf_result.json`、快照与 HTML 显示 `+9.1% / +0.2% / +10.9%`，误差达 **39.5pct** 且 L1 `audit_manifest` 未纳入该表。 | 在 `Assumptions`/`一致预期与校验` 增加同口径调整列并将偏差格纳入 `audit_manifest.json` L1 对拍。 |
| **P0** | **E2** | `alt_valuations.py` (`#L1178,#L2189,#L3116`) & `dcf_engine.py` (`#L3429-L3447`) | **非 DCF 三大引擎（金融 RI / 创新药 rNPV / 集团 SOTP）停留在 v3.3**：未传入 `strict_variant`，未调用 `evaluate_variant_perception`（R8）与 R5 跨口径拦截；且硬编码返回 `"schema_version": "3.3"`，导致 `dcf_engine.py#L3439` 的 `res.setdefault("schema_version", ver_out)` 失效，连带绕过 `consistency_check.py#L435` 的 `is_v36` 检查。 | 统一在 `dcf_engine.py` 顶层汇总执行 R5 同口径拦截、R8 `evaluate_variant_perception` 并强制覆写 `res["schema_version"] = ver_out`。 |
| **P0** | **E3** | `SKILL.md` (`#L87-L93`) & `reverse_dcf_engine.py` (`#L134,#L440`) | **非 DCF 原型执行 Phase 2 Step 3 直接崩溃**：`SKILL.md` 无条件要求运行 `reverse_dcf_engine.py --from-model-json`，但转换函数无条件读取 `m["terminal_growth"]` 等 DCF 字段。**实证**：对 `科伦博泰生物`（`rnpv`）执行立即抛 `KeyError: 'terminal_growth'`。 | `SKILL.md` 明确按原型路由；`reverse_dcf_engine.py` 对 `rnpv`/`sotp` 优雅输出 `{"skipped": true}` 并 `exit 0`，对 `residual_income` 自动映射 `financial_ri` 模式。 |
| **P0** | **E4** | `SKILL.md` (`#L80`), `dcf-audit-standard.md` (`#L3,#L108`), `rating-framework.md` (`#L126`), `audit_xlsx.py` (`#L1065`), `render_core_html.py` (`#L1074`) | **六处 L0 门禁标准互相矛盾**：`SKILL.md` 要求 `≥7/8`（R1/2/6/7/8 必过）；`dcf-audit-standard.md` 顶部写 `≥6/7`、第四节写 `≥5/6`；`rating-framework.md` 高置信度写 `≥5/6`；`audit_xlsx.py` 对 `max_score=8` 仍按 `min_sc=6` 放行且无 `--strict-variant`；`render_core_html.py` 只要 `score>=5`（哪怕 `5/8` 挂掉 R7+R8）仍渲染绿色「机构级」徽章。 | 抽离单一门禁判定函数 `check_l0_gate_pass(rigor)`，全脚本与全文档统一按 `schema_version` 对齐（v3.6 强制 `≥7/8` 且 `R1/R2/R6/R7/R8` 全过）。 |
| **P1** | **E5** | `render_core_html.py` (`#L1171,#L1184`) vs `alt_valuations.py` (`#L651,#L658`) | **金融 RI HTML 核心驱动表字段名错配**：`alt_valuations.py` 输出 `net_interest_income` 与 `provision_expense`，但 `render_core_html.py` 读取 `p.get("nii")` 与 `p.get("provision")`，导致所有银行股 HTML 第四节的「净利息收入」与「信用减值」列永远显示 `—`。 | 改为 `p.get("net_interest_income", p.get("nii"))` 与 `p.get("provision_expense", p.get("provision"))`。 |
| **P1** | **E6** | `render_core_html.py` (`#L1678-L1680`) vs `reverse_dcf_engine.py` (`#L1402-L1421`) | **逆向 DCF 简卡近 3 年回退表字段错配**：`reverse_dcf_engine.py` 输出 `growth` / `ebit_margin`，而 `render_core_html.py` 读取 `y1_y3_growth` / `y1_y3_ebit_margin`；且 `#L1646` 在缺失 `implied_5y_cagr` 时用前 3 年算术均值与 5 年几何 CAGR 对比。 | 对齐键名 `bl.get("growth")` / `bl.get("ebit_margin")`，分部隐含增速统一用 5 年几何复合公式。 |
| **P1** | **E7** | `render_core_html.py` (`#L2775,#L2825,#L1516,#L1960`) | **HTML 重复渲染相同警示条与卡片**：当 `method_divergence_pct > 25%` 时，`div_banner_html` 在第一节与第五节完全重复渲染两次（**实证**：`长飞光纤光缆_核心结论.html` 命中 2 次）；`sotp_cross_check` 也在第四节标签页与第五节卡片重复出现（`快手` 命中 2 次）。 | `#L2825` 移除重复拼接的 `div_banner_html`；第四节已渲染 `SOTP交叉验证` 标签页时第五节不再重复堆叠摘要卡。 |
| **P1** | **E8** | `render_core_html.py` (`#L1166-L1216,#L1355-L1426`) | **R7 强制要求写 `deep_dive`，但金融 RI 与 SOTP 的 HTML 完全不渲染 `deep_dive`**：`dcf_engine.py#L692-L734` 强制要求 SOTP 与金融配置 `deep_dive` 才能过 R7，但 HTML 第四节仅给 `dcf` 与 `rnpv` 做了深拆标签页，金融与 SOTP 写了也被丢弃。 | 将 `biz-panel-wrap` 标签切换容器复用到 `sotp`（逐分部深拆）与 `residual_income`（业务/同业深拆）。 |
| **P1** | **E9** | `audit_xlsx.py` (`#L937,#L1173-L1192`) & `build_dcf_xlsx.py` (`#L4895,#L5003,#L5036`) | **Excel 审计与导读页细节失准**：① `L6b` 把 A 列含年份短词的标签列误判为年份数值列（**实证**：`长飞` `分部_光传输产品!A` 误报虚胖），且 `L6b/L6c` 从不随 `--strict-layout` 阻断；② `导读` 页横幅写死 `v3.1`，`gate_reqs` 漏写 `R8` 导致 `E27` 为空，`研究深度仪` 用未去重 `source_count` 而非 `unique_source_count`。 | `check_column_bloat` 豁免 `cc == 1` 标签列并将严重虚胖纳入 `--strict-layout`；补齐 `导读` 页 `R8` 说明与动态版本号。 |
| **P1** | **E10** | `consistency_check.py` & `宁德时代/数字底稿.md` | **`数字底稿.md` 脱离门禁导致 Phase 1.5 软约束失灵**：`SKILL.md` 要求 `数字底稿.md` 先落盘 Phase 1.5 四张简表与 `S0~Sn` URL，但 `consistency_check.py` 不接收 `--datasheet`。**实证**：`宁德时代/数字底稿.md` 仅 22 行（3.1KB），无四张简表、无 URL 清单，仍顺利全绿交付；且 `快手/.DS_Store`、`_data/build_*.py` 未清理干净。 | `consistency_check.py` 新增 `--datasheet 数字底稿.md` 与目录整洁度检查（拦截 `.DS_Store`、残余临时脚本、底稿缺表）。 |
| **P1** | **E11** | 兄弟技能 `SKILL.md`（`earnings-and-thesis` / `sector-and-comps` / `cas-3-statement-model`）及全局路由表 | **跨技能残留违禁旧品牌词与旧「六件套」表述**：3 个兄弟技能 `SKILL.md` 仍写有 `康曼德三维评级` / `Commando 3D rating` 与「六件套」。Agent 跨技能路由读取后极易把禁用品牌词带入快照或 HTML，直接触发 `consistency_check.py` 报错。 | 批量清洗兄弟技能 `SKILL.md` 中的旧品牌词与「六件套」表述，统一为「三维股票评级」与「轻量化五件套」。 |

---

## 三、三维股票评级体系（`S/A/B/C × 1-5 × K/M/D`）深层方法论审视

### 1. `bear_above_price → 下行 0%` 的激励反噬（P0 方法论漏洞）
- **机制缺陷**：当内部模型悲观情景估值仍高于现价时（如 `快手` 悲观 `28.70 > 23.96`，`宁德时代` 悲观 `232.33 > 208.80`），`rating_engine.py#L624` 自动令 `support_downside_pct = 0.0%`，直接拿到 K 档要素①（`≤15%`）的最高安全分。虽然触发 R8，但只要填完 `variant_perception` 即完全解锁 K 档且不压降置信度。
- **后果**：悲观情景设得越乐观、WACC 设得越低，反而越容易满足「下行有底」。
- **修正建议**：① 引入**硬资产底交叉锚**（取 `min(模型悲观情景价, 经治理折价后的清算/净现金底或历史极端估值底)` 计算下行幅度，或当 `bear_above_price=True` 时要求悲观情景必须测试 WACC `+1.5pct` / 终值倍数 `-20%` 压力）；② `bear_above_price=True` 时评级置信度硬封顶 `medium`。

### 2. 策略轴风控「单向阀」漏洞：只拦 `K`，不拦 `M`（P0 方法论漏洞）
- **机制缺陷**：`rating_engine.py#L420-L437` 仅在 `requested_strategy == "K"` 且未通过时才检查 `company == "C"`、`upside_pct <= -20%` 或严重负赔率并降档至 `D`。若调用方直接传 `--strategy M`：
  - `--company C --strategy M` 会合法产出 `C3M`（「不入池规避公司」却给「持有/左侧观察」）；
  - `upside_pct = -45%`、`support_downside_pct = 80%` 传 `--strategy M` 仍维持 `M` 而不会自动降为 `D`。
- **修正建议**：将 `D` 档触发规则独立为全局硬护栏——凡 `company == "C"`、`upside_pct <= -20%`（现价显著高于中枢/乐观情景）、或命中重大治理/财务退市类否决项，无论申请 `K` 还是 `M`，一律强制核定为 `D`（除非显式 `--override-rationale`）。

### 3. 主估值锚与双方法简单均值自相矛盾（P0 估值传导漏洞）
- **机制缺陷**：`dcf-audit-standard.md` 与 HTML 警示条反复强调「PGM 为主估值、EM 为交叉校验，分歧 `>25%` 时切勿机械依赖简单均值」。但 `dcf_engine.py#L3519,#L3552` 在所有情况下都硬编码 `mid_vps = (PGM + EM) / 2`，`rating_engine.py` 再用该均值算 `upside_pct`。
- **实盘失真**：`长飞光纤光缆` 基准 PGM `92.26 HKD`、EM `141.42 HKD`（分歧高达 **`53.29%`**），简单平均把中枢拉高到 `119.72 HKD`（`+33.9%`），掩盖了主估值 PGM 仅较现价 `89.40 HKD` 高 `+3.2%` 的事实。
- **修正建议**：当 `method_divergence_pct > 25%`（或 `m2_is_identity_check`）时，默认以**主估值方法（`weighted_pgm`）**作为评级赔率唯一锚点（或强制要求收敛退出倍数与永续增长参数使分歧回归 `≤25%`）。

### 4. 强周期股 `G2 + C3` 顺周期追高陷阱（P1 赛道×公司轴偏差）
- **机制缺陷**：赛道轴 `G2`（量价齐升景气上行）与公司轴 `C3`（当期营收增速 `≥20%` 且 ROE `>10%`）在周期顶点必然同时成立 → 周期股在盈利最高点自动获评 `S`；而在周期底部出清期（最佳买点）营收负增长、ROE 跌破 `10%` → 自动掉入 `B/C`。
- **修正建议**：对 `supply_demand` 与 `resource_mining` 原型，在 `rating-framework.md` 第七节增设**周期股适配条款**——`C3` 改看**「全球成本曲线前 25% 分位 + 跨周期中枢（Mid-Cycle）ROE > WACC + 资产负债率安全」**，并在周期顶峰盈利期对 `K` 档启用周期顶点否决。

### 5. 多元业务「双轴分离」的 60% 悬崖效应与自证循环（P1）
- **机制缺陷**：最大分部收入 `<60%` 即把赛道轴完全交给「未来 3–5 年价值增量最大分部」。一则 `59%` 与 `61%` 存在悬崖反转（如 `快手` 线上营销 `57.1%`，得以用仅占收入 `2.6%` 的可灵 AI 将全公司赛道定为好赛道升 `A`）；二则「未来价值增量」源自分析师自身预测，易形成「假设新业务高增长 → 拿好赛道高评级」的自证循环。
- **修正建议**：要求新业务当前收入占比 `≥10%`（或毛利增量已连续 2 季在财报兑现）方可单独主导赛道轴；`50%~70%` 区间按收入/EV 权重加权评估赛道得分。

### 6. 四维共振与 `S/A + K` 共线性过高（75% 重复计分）且手填主观性强（P1）
- **机制缺陷**：① 估值偏离（与 K 档 `upside≥50%` 重复）、② 景气赛道（与 `S/A` 赛道轴 100% 重复）、③ 边际变化（与 K 档 `catalyst_ok` 重复）。导致任何申请 `S/A + K` 的标的天然保底 `2.5~3.0` 分，共振失去独立否决能力；而真正独立的第④维「资金动量」却未从 `kline.json` 自动计算。
- **修正建议**：`rating_engine.py` 新增 `--kline <kline.json>` 自动计算 `momentum`（`Close > MA20 > MA60` 得 `1.0`，均线交织 `0.5`，空头排列 `0.0`）与 `valuation`（按偏离度分档自动给 `1 / 0.5 / 0`），并将共振门槛升级为「硬校验资金动量与预期修正不得同时为 `0`」。

### 7. A/H 双重上市缺乏主定价线绑定 + 固定 `±5%` 作废红线过敏（P2）
- **A/H 定价锚**：`dual_listing` 已用于合并市值算 WACC，但评级未绑定具体股票代码（如宁德 H 股较 A 股溢价 `+25.4%`，长飞 A/H 价差常年巨大）。应在 `rating_result.json` 显式声明 `primary_ticker` 并自动附带第二上市地隐含赔率与策略档对照。
- **波动率自适应红线**：固定单日 `±5%` 对港股 AI/互联网/创新药过敏（快手基准日当天即 `+12.38%`）。建议基于 `kline.json` 60 日波动率改为 `max(5%, 2.5 × σ_60d)`，并将「跌破悲观价」从「报告作废」正名为「触发左侧重评复核」。

---

## 四、应坚定保留的七大核心优势（改动时切勿破坏）

1. **8 大原型 × 4 大估值引擎的专业分流**：金融用 Clean-Surplus `residual_income`（禁套工业 DCF）、创新药全周期 `rnpv`（按 `rd_stage_probs` 而非终期 PoS 折算研发费、禁伪造 PE）、SOTP `value_basis` 三路防重扣债。这在买方投研工具中处于极高水准。
2. **坐标级 L1 活公式防篡改审计（`audit_manifest.json`）**：精确到 `(Sheet, Cell)` 同时校验 `must_be_formula: true` 与 `<0.1%` 数值镜像误差，彻底杜绝把活公式改写为常数蒙混过关。
3. **禁用 `growth_scale` 标量拍数做情景 + 9 种结构化业务驱动（尤其 `composite_streams`）**：快手可灵 AI（C 端递延订阅 + B 端 API 秒单价降本）与线上营销（内循环 GMV 联动 + 外循环短剧分成）证明了这套驱动抽象极贴合真实商业逻辑。
4. **诚实覆盖边界（`coverage_status: limited` 自动封顶 `medium` 置信度）**：对尚未建专属精算模型的保险/券商/静态地产诚实降级，不强行伪装高精度。
5. **纯粹投研信号定位（0 仓位建议 + 禁用词硬门禁）**：边界清晰，把个股阿尔法定价与组合风控解耦。
6. **轻量化双核心交付（活公式 `.xlsx` + 内嵌深拆单文件离线 `.html`）**：取消 `.docx` 后维护成本骤降，HTML 第四节单容器标签切换紧凑清晰。
7. **L5 LibreOffice 隔离重算 + 超时强杀且禁静默跳过**：工程纪律扎实。

---

## 五、v3.7 分级优化路线图（按 ROI 排序）

| 阶段 | 目标与预估工作量 | 具体改动清单 | 验收标准 |
|---|---|---|---|
| **Batch 1：P0 止血与单源闭环**（约 0.5–1 天） | 消灭跨文件数据撕裂、跨引擎割裂与命令崩溃 | 1) 修复 `build_dcf_xlsx.py` / `xlsx_alt_builders.py` 的 `一致预期与校验` 表支持 `sbc_addback` / `model_adjusted_ni`，并写入 `audit_manifest.json`；<br>2) 在 `dcf_engine.py` 顶层统一为四大引擎执行 R8、R5 同口径拦截并输出 `schema_version="3.6"`；<br>3) 修复 `reverse_dcf_engine.py --from-model-json` 对 `rnpv`/`sotp`/`residual_income` 的安全兼容；<br>4) 统一全文档/全脚本 L0 门槛为 `≥7/8（R1/2/6/7/8 必过）`；<br>5) 修复 `render_core_html.py` 金融 `nii`/`provision` 键错配与重复警示横幅；<br>6) `rating_engine.py` 补齐 `M→D` 全局自动降档护栏与 `bear_above_price` 置信度封顶 `medium`。 | 快手重生成 Excel 后净利偏差与 JSON/HTML 完全一致（`+9.1%/+0.2%/+10.9%`）；科伦博泰跑全链路 0 崩溃；长飞 HTML 无重复横幅。 |
| **Batch 2：P1 评级客观化与深度硬化**（约 1.5–2 天） | 把评级核心输入从「手填」升级为「数据派生」 | 1) `rating_engine.py` 接入 `--kline` 自动计算资金动量（MA20/60）与波动率自适应作废红线（`2.5σ`），自动计算共振 `valuation` 分；<br>2) `model.json` 增加 `rating_evidence`（结构化 `G1–G4`、`C1–C4`、周期中枢 ROE、治理评分与 `cash_haircut_pct`），由引擎推导 `S/A/B/C` 与 `1–5`；<br>3) 当 `method_divergence_pct > 25%` 时默认锚定主估值 M1 而非简单均值；<br>4) HTML 第四节补齐 `sotp` 与 `residual_income` 的 `deep_dive` 标签页；<br>5) `consistency_check.py` 增加 `--datasheet 数字底稿.md` 与目录整洁门禁，清洗兄弟技能旧品牌词。 | 评级命令行无需手填共振分与动量；宁德 22 行缩水底稿能被门禁精准拦截；高分歧标的不再被辅方法拉偏评级。 |
| **Batch 3：P2 估值护栏、回测与测试集**（约 2 天） | 建立长期可进化护城河 | 1) 新增 `tests/` 黄金回归测试集（覆盖 DCF `composite_streams`、银行 `RI`、创新药 `rNPV`、集团 `SOTP` 4 套最小夹具）；<br>2) `dcf_engine.py` 支持 `fade_years`（高终值占比 `>80%` 自动做 10Y 衰减交叉验证并约束 K 档）；<br>3) 接入 `trading_comps` 同业估值分位带与 Phase 2.5 `agenthub_review` 独立空方挑战；<br>4) `rating_engine.py` 自动追加 `_ratings_ledger.csv` + 新增 `doctor.py` 与 `requirements.txt`。 | `pytest` 一键跑通 4 大引擎端到端校验；台账自动沉淀每次评级快照供季度回测。 |

---

## 六、外部复核与修订说明（Agent Hub Mode A）

- **复核任务 ID**：`run_c9db02bc0b`（只读 `analysis` 模式）
- **参与 Agent 与状态**：
  - `zcode`：**succeeded**（91.7s）
  - `workbuddy`：**failed**（180.0s 执行超时，按规范优雅降级）
- **交叉甄别与采纳明细**：
  1. **采纳（代码实证确认）**：① **三处以上 L0 门槛矛盾**（核实扩展为 6 处文档与脚本阈值不一致）；② **`bear_above_price → 下行 0%` 激励反噬**（核实 `rating_engine.py#L479,#L624` 仅告警未封顶置信度）；③ **`M/D` 缺乏自动降档护栏**（核实 `rating_engine.py#L420` 仅在 `requested_strategy == "K"` 分支内才降档 `D`，传 `C` 档或深度高估配 `M` 均漏放）；④ **周期股 `G2+C3` 顺周期追高偏差**、**四维共振与 `S/A+K` 高度共线**、**A/H 双重上市价格锚未锁定**。
  2. **修正后采纳（结合本地代码纠偏）**：`zcode` 因未读到 `rating_engine.py` 后半段，误以为引擎未绑定唯一估值中枢键；经本地核实 `load_optional_defaults` 已固定读取 `weighted.weighted_mid`，但**真正的底层矛盾在于 `dcf_engine.py#L3519,#L3552` 在双方法分歧达 `53.3%`（长飞）时仍强制用 `(PGM+EM)/2` 简单均值生成 `weighted_mid`**，违背自身主估值锚原则——已按真实代码机理精确写入报告。
  3. **降级说明**：`zcode` 担忧旧快照含仓位词会导致 `update` 模式在 Phase 5 失败；经核实 Phase 5 `--snapshot` 指向当期新快照，仅沿用旧 `key-driver.md` 时需清洗历史仓位词，已如实界定影响范围。
