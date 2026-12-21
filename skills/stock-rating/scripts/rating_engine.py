#!/usr/bin/env python3
"""
三维股票评级与四维共振校验引擎 (rating_engine.py)

纯 Python 标准库实现，零外部依赖。
职责：
  1. 计算并校验纯粹的三维股票评级（S/A/B/C × 1~5 × K/M/D）；
  2. 以结构化数值管理四维共振（0..4 分，支持 0 / 0.5 / 1），彻底避免正则反解析错位；
  3. 强制执行 K 档赔率通道三要素与一票否决护栏（不满足自动降档至 M 或 D 并记录 veto_reasons）；
  4. 强制执行有限覆盖（coverage_status=limited）及现金跑道不足（<1.5 年）的置信度封顶约束；
  5. 输出纯投研信号（action_signal）与标准 rating_result.json 契约，不涉及任何资金分配或仓位建议。
"""

import argparse
import json
import math
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCHEMA_VERSION = "3.6"

COMPANY_LABELS: Dict[str, str] = {
    "S": "好赛道 × 好公司（核心优质池）",
    "A": "好赛道 × 普通公司（高弹性/观察成长池）",
    "B": "普通赛道 × 好公司（稳健龙头池）",
    "C": "普通赛道 × 普通公司（不入池）",
}

SIZE_LABELS: Dict[int, str] = {
    5: "万亿级赛道 + 大中市值/高流动性",
    4: "千亿级空间 + 中等市值",
    3: "百亿级细分赛道 / 中小盘高波动",
    2: "偏小盘 / 窄细分市场 / 流动性偏弱",
    1: "微盘 / 极窄细分市场 / 流动性受限",
}

STRATEGY_LABELS: Dict[str, str] = {
    "K": "进攻 / 积极跟踪（1~2 年顺畅催化窗口）",
    "M": "持有 / 左侧观察（2~5 年慢兑现或催化未齐）",
    "D": "防御 / 谨慎回避（估值高估或基本面承压）",
}

CONFIDENCE_MAP: Dict[str, str] = {
    "high": "high",
    "medium": "medium",
    "low": "low",
    "高": "high",
    "中": "medium",
    "低": "low",
}

CONFIDENCE_LABELS: Dict[str, str] = {
    "high": "高",
    "medium": "中",
    "low": "低",
}

CONFIDENCE_RANK: Dict[str, int] = {
    "low": 0,
    "medium": 1,
    "high": 2,
}

RESONANCE_DIM_ORDER: Tuple[str, ...] = ("valuation", "sector", "catalyst", "momentum")

RESONANCE_DIM_LABELS: Dict[str, str] = {
    "valuation": "估值偏离",
    "sector": "景气赛道",
    "catalyst": "边际变化",
    "momentum": "资金动量",
}

RESONANCE_KEY_ALIASES: Dict[str, str] = {
    "valuation": "valuation",
    "val": "valuation",
    "估值": "valuation",
    "估值偏离": "valuation",
    "sector": "sector",
    "track": "sector",
    "赛道": "sector",
    "景气赛道": "sector",
    "catalyst": "catalyst",
    "margin": "catalyst",
    "边际": "catalyst",
    "边际变化": "catalyst",
    "momentum": "momentum",
    "flow": "momentum",
    "动量": "momentum",
    "资金动量": "momentum",
}

SCORE_TO_SYMBOL: Dict[float, str] = {
    1.0: "✓",
    0.5: "△",
    0.0: "✗",
}

K_DOWNSIDE_MAX_PCT = 15.0
K_UPSIDE_MIN_PCT = 50.0
CASH_RUNWAY_VETO_YEARS = 1.5
RESONANCE_GATE_THRESHOLD = 3.0

DEFAULT_INVALIDATION_TRIGGERS: List[str] = [
    "基准日后任一交易日单日涨跌幅超过 ±5%（须以新收盘价重新复核赔率与评级）",
    "股价有效跌破内部模型悲观情景估值底线或核心技术支撑位",
    "发布重大公告：定增/配售/可转债融资、大额并购重组、业绩预告大幅修正、监管立案或审计机构变更",
]


def parse_bool(raw: Any) -> bool:
    if isinstance(raw, bool):
        return raw
    s = str(raw).strip().lower()
    if s in ("true", "t", "1", "yes", "y", "on", "✓", "✔", "是"):
        return True
    if s in ("false", "f", "0", "no", "n", "off", "✗", "×", "否"):
        return False
    raise argparse.ArgumentTypeError(f"无法解析布尔值: {raw!r}（请传 true/false）")


def parse_dim_score(raw: str) -> float:
    s = raw.strip().lower()
    if s in ("1", "1.0", "✓", "✔", "true", "yes", "pass"):
        return 1.0
    if s in ("0.5", ".5", "△", "half", "partial", "mixed"):
        return 0.5
    if s in ("0", "0.0", "✗", "✕", "×", "x", "false", "no", "fail"):
        return 0.0
    try:
        v = float(s)
    except ValueError as exc:
        raise ValueError(f"共振维度分值无效: {raw!r}（仅允许 0 / 0.5 / 1 或 ✗ / △ / ✓）") from exc
    if v not in (0.0, 0.5, 1.0):
        raise ValueError(f"共振维度分值必须为 0、0.5 或 1，收到: {v}")
    return v


def parse_resonance_dims(raw: str) -> Dict[str, float]:
    dims: Dict[str, float] = {}
    parts = [p.strip() for p in raw.split(",") if p.strip()]
    if not parts:
        raise ValueError("--resonance-dims 不能为空，示例: valuation=1,sector=1,catalyst=0.5,momentum=1")
    for part in parts:
        if "=" not in part and ":" not in part:
            raise ValueError(f"--resonance-dims 项缺少 '=': {part!r}")
        sep = "=" if "=" in part else ":"
        k_raw, v_raw = part.split(sep, 1)
        k_norm = RESONANCE_KEY_ALIASES.get(k_raw.strip().lower()) or RESONANCE_KEY_ALIASES.get(k_raw.strip())
        if not k_norm:
            raise ValueError(
                f"未知共振维度名: {k_raw!r}（有效键: {', '.join(RESONANCE_DIM_ORDER)}）"
            )
        if k_norm in dims:
            raise ValueError(f"共振维度重复指定: {k_norm}")
        dims[k_norm] = parse_dim_score(v_raw)

    missing = [k for k in RESONANCE_DIM_ORDER if k not in dims]
    if missing:
        raise ValueError(f"--resonance-dims 缺少维度: {', '.join(missing)}（需完整提供 4 维）")
    return {k: dims[k] for k in RESONANCE_DIM_ORDER}


def format_score(score: float) -> str:
    if math.isclose(score, round(score), abs_tol=1e-9):
        return str(int(round(score)))
    return f"{score:.2f}".rstrip("0").rstrip(".")


def calc_speed_grade(company: str, strategy: str) -> str:
    score = {"S": 3, "A": 2, "B": 1, "C": 0}[company] + {"K": 2, "M": 1, "D": 0}[strategy]
    if company == "C" or strategy == "D":
        return "—（不入池/防御）"
    if score >= 5:
        return "⚡⚡⚡ 极高速"
    if score == 4:
        return "⚡⚡⚡ 中高速"
    if score == 3:
        return "⚡⚡ 中速"
    return "⚡ 低速"


def resolve_action_signal(
    company: str,
    size: int,
    strategy: str,
    confidence: str,
    resonance_gate_passed: bool,
    upside_pct: Optional[float],
) -> str:
    if company == "C" or strategy == "D":
        return "谨慎/回避"
    if strategy == "K":
        if resonance_gate_passed and confidence != "low" and size >= 3:
            return "强烈看多/核心关注"
        return "看多/逢低关注"
    # strategy == "M" and company in S/A/B
    if resonance_gate_passed and confidence != "low" and upside_pct is not None and upside_pct >= 15.0:
        return "看多/逢低关注"
    return "中性观察/持有"


def build_alternative_ratings(
    company: str,
    size: int,
    strategy: str,
    confidence: str,
    resonance_gate_passed: bool,
    upside_pct: Optional[float],
) -> List[Dict[str, str]]:
    candidates = [
        (company, size, "K"),
        (company, size, "M"),
        (company, size, "D"),
        ("S" if company == "A" else "A", size, strategy),
        ("B" if company == "A" else "A", size, strategy),
        (company, min(5, size + 1), strategy),
        (company, max(1, size - 1), strategy),
    ]
    seen = {f"{company}{size}{strategy}"}
    out: List[Dict[str, str]] = []
    for c2, s2, st2 in candidates:
        code2 = f"{c2}{s2}{st2}"
        if code2 in seen or c2 == "C":
            continue
        seen.add(code2)
        out.append(
            {
                "rating": code2,
                "speed_grade": calc_speed_grade(c2, st2),
                "action_signal": resolve_action_signal(
                    c2, s2, st2, confidence, resonance_gate_passed, upside_pct
                ),
            }
        )
    return out


def evaluate_rating(
    company: str,
    size: int,
    strategy: str,
    confidence: str = "medium",
    resonance_dims: Optional[Dict[str, float]] = None,
    resonance_score: Optional[float] = None,
    support_downside_pct: Optional[float] = None,
    upside_pct: Optional[float] = None,
    catalyst_ok: Optional[bool] = None,
    consensus_downgrade: bool = False,
    cash_runway_years: Optional[float] = None,
    veto: Optional[List[str]] = None,
    coverage_status: str = "full",
    disputed_points: Optional[List[str]] = None,
    invalidation_triggers: Optional[List[str]] = None,
    code: Optional[str] = None,
    name: Optional[str] = None,
    price_date: Optional[str] = None,
    note: Optional[str] = None,
    variant_perception_check: Optional[Dict[str, Any]] = None,
    overrides: Optional[List[Dict[str, Any]]] = None,
    dcf_derived: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    company_norm = company.strip().upper()
    requested_strategy = strategy.strip().upper()
    conf_norm = CONFIDENCE_MAP.get(confidence.strip().lower()) or CONFIDENCE_MAP.get(confidence.strip())
    cov_norm = (coverage_status or "full").strip().lower()

    if company_norm not in COMPANY_LABELS:
        raise ValueError(f"公司评级必须为 S/A/B/C，收到: {company!r}")
    if not isinstance(size, int) or size not in (1, 2, 3, 4, 5):
        raise ValueError(f"数字评级必须为 1~5 整数，收到: {size!r}")
    if requested_strategy not in STRATEGY_LABELS:
        raise ValueError(f"策略评级必须为 K/M/D，收到: {strategy!r}")
    if not conf_norm:
        raise ValueError(f"评级置信度必须为 high/medium/low 或 高/中/低，收到: {confidence!r}")
    if cov_norm not in ("full", "limited"):
        raise ValueError(f"coverage_status 必须为 full 或 limited，收到: {coverage_status!r}")

    warnings: List[str] = []

    # 显式百分数单位严格校验（绝不自动乘以 100 猜测小数/百分数）
    if support_downside_pct is not None:
        support_downside_pct = float(support_downside_pct)
        if support_downside_pct < 0.0 or support_downside_pct > 100.0:
            raise ValueError(
                f"--support-downside-pct 必须为 0~100 之间的非负百分数（如 12.5 表示 12.5%），收到: {support_downside_pct}"
            )
        if 0.0 < support_downside_pct < 1.0:
            warnings.append(
                f"support_downside_pct={support_downside_pct:g}% 小于 1%；本引擎按显式百分数解读（不做小数×100转换），请确认输入非小数口径。"
            )
    if upside_pct is not None:
        upside_pct = float(upside_pct)
        if upside_pct < -100.0 or upside_pct > 5000.0:
            raise ValueError(f"--upside-pct 超出合理百分数范围: {upside_pct}")
    if cash_runway_years is not None:
        cash_runway_years = float(cash_runway_years)
        if cash_runway_years < 0.0:
            raise ValueError(f"--cash-runway-years 不能为负，收到: {cash_runway_years}")

    # 结构化四维共振校验
    clean_dims: Optional[Dict[str, float]] = None
    if resonance_dims is not None:
        clean_dims = {}
        for k in RESONANCE_DIM_ORDER:
            if k not in resonance_dims:
                raise ValueError(f"resonance_dims 缺少维度: {k}")
            v = float(resonance_dims[k])
            if v not in (0.0, 0.5, 1.0):
                raise ValueError(f"resonance_dims[{k}] 必须为 0 / 0.5 / 1，收到: {v}")
            clean_dims[k] = v
        dims_sum = round(sum(clean_dims.values()), 2)
        if resonance_score is not None:
            rs_val = float(resonance_score)
            if abs(rs_val - dims_sum) > 1e-6:
                raise ValueError(
                    f"--resonance-score ({rs_val:g}) 与 --resonance-dims 合计 ({dims_sum:g}) 不一致"
                )
        final_res_score: Optional[float] = dims_sum
    elif resonance_score is not None:
        rs_val = float(resonance_score)
        if rs_val < 0.0 or rs_val > 4.0:
            raise ValueError(f"--resonance-score 必须在 [0, 4] 之间，收到: {rs_val}")
        if abs(rs_val * 2.0 - round(rs_val * 2.0)) > 1e-6:
            raise ValueError(f"--resonance-score 必须为 0.5 的整数倍（如 2、2.5、3.5），收到: {rs_val}")
        final_res_score = round(rs_val, 2)
    else:
        final_res_score = None
        warnings.append("未提供四维共振输入（--resonance-dims 或 --resonance-score），共振门槛默认按未通过处理。")

    resonance_gate_passed = (
        final_res_score is not None and final_res_score >= RESONANCE_GATE_THRESHOLD - 1e-9
    )
    if final_res_score is not None:
        res_display = f"{format_score(final_res_score)}/4"
        if resonance_gate_passed:
            res_summary = f"{res_display} 维（≥3 维门槛 → 共振成立，满足积极跟踪条件）"
        else:
            res_summary = f"{res_display} 维（<3 维门槛 → 仅观察/持有，不触发积极进攻信号）"
    else:
        res_display = "待核验"
        res_summary = "未提供四维共振评分（默认按未通过 3/4 门槛处理）"

    resonance_dims_detail: Optional[Dict[str, Dict[str, Any]]] = None
    if clean_dims is not None:
        resonance_dims_detail = {
            k: {
                "label": RESONANCE_DIM_LABELS[k],
                "score": clean_dims[k],
                "symbol": SCORE_TO_SYMBOL[clean_dims[k]],
            }
            for k in RESONANCE_DIM_ORDER
        }

    # 一票否决与 K 档三要素强制核验
    veto_list = [v.strip() for v in (veto or []) if v and v.strip()]
    veto_reasons: List[str] = []

    downside_ok: Optional[bool] = (
        (support_downside_pct <= K_DOWNSIDE_MAX_PCT + 1e-9)
        if support_downside_pct is not None
        else None
    )
    upside_ok: Optional[bool] = (
        (upside_pct >= K_UPSIDE_MIN_PCT - 1e-9)
        if upside_pct is not None
        else None
    )
    catalyst_ok_val: Optional[bool] = catalyst_ok

    hard_veto_reasons: List[str] = []
    if consensus_downgrade:
        hard_veto_reasons.append("触发一票否决：未来 2~4 季一致预期处于下修通道")
    if cash_runway_years is not None and cash_runway_years < CASH_RUNWAY_VETO_YEARS:
        hard_veto_reasons.append(
            f"触发一票否决：现金跑道 {cash_runway_years:.2f} 年 < {CASH_RUNWAY_VETO_YEARS:g} 年安全线（存在折价融资稀释风险）"
        )
    vp_failed = (
        isinstance(variant_perception_check, dict)
        and bool(variant_perception_check.get("triggered"))
        and not bool(variant_perception_check.get("passed", variant_perception_check.get("pass", True)))
    )
    if vp_failed:
        hard_veto_reasons.append(
            "触发一票否决：极端预期差（R8）已触发但未补齐预期差三问与证伪催化，禁止判 K"
        )
    for v_item in veto_list:
        hard_veto_reasons.append(f"触发一票否决：{v_item}")

    k_fail_reasons: List[str] = []
    if requested_strategy == "K":
        if company_norm == "C":
            k_fail_reasons.append("公司评级为 C（不入池），禁止授予进攻型策略 K")
        if support_downside_pct is None:
            k_fail_reasons.append(f"未提供 --support-downside-pct（K 档必须验证潜在下行 ≤ {K_DOWNSIDE_MAX_PCT:g}%）")
        elif not downside_ok:
            k_fail_reasons.append(
                f"K 档要素①下行保护不满足：潜在下行 {support_downside_pct:.2f}% > {K_DOWNSIDE_MAX_PCT:g}% 上限"
            )
        if upside_pct is None:
            k_fail_reasons.append(f"未提供 --upside-pct（K 档必须验证相对内部模型中枢潜在上行 ≥ {K_UPSIDE_MIN_PCT:g}%）")
        elif not upside_ok:
            k_fail_reasons.append(
                f"K 档要素②上行空间不足：相对模型中枢潜在上行 {upside_pct:.2f}% < {K_UPSIDE_MIN_PCT:g}% 门槛"
            )
        if catalyst_ok_val is not True:
            k_fail_reasons.append(
                "K 档要素③向上催化未确认（需 --catalyst-ok true，对应一致预期上修或 3~6 个月内挂日期硬催化）"
            )

    k_all_passed = (
        company_norm != "C"
        and downside_ok is True
        and upside_ok is True
        and catalyst_ok_val is True
        and len(hard_veto_reasons) == 0
    )

    effective_strategy = requested_strategy
    if requested_strategy == "K" and not k_all_passed:
        veto_reasons.extend(k_fail_reasons)
        veto_reasons.extend(hard_veto_reasons)
        severe_overvalued = upside_pct is not None and upside_pct <= -20.0
        severe_asymmetry = (
            support_downside_pct is not None
            and support_downside_pct >= 35.0
            and upside_pct is not None
            and upside_pct <= 0.0
        )
        if company_norm == "C" or severe_overvalued or severe_asymmetry:
            effective_strategy = "D"
        else:
            effective_strategy = "M"
        veto_reasons.append(f"策略评级已由申请值 K 自动降档为 {effective_strategy}")
    else:
        # 非 K 档仍保留一票否决风险记录
        veto_reasons.extend(hard_veto_reasons)

    strategy_downgraded = effective_strategy != requested_strategy

    # 覆盖边界与置信度上限控制
    effective_conf = conf_norm
    confidence_notes: List[str] = []
    if cov_norm == "limited":
        coverage_note = (
            "有限覆盖（coverage_status=limited，如保险/券商或缺乏逐年现金流的项目型估值）："
            "估值与评级存在结构性边界约束，评级置信度上限强制锁定为 medium，请勿作为高置信度定价锚。"
        )
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["medium"]:
            effective_conf = "medium"
            confidence_notes.append("因 coverage_status=limited，评级置信度由 high 自动压低至 medium")
        else:
            confidence_notes.append("coverage_status=limited：评级置信度上限已锁定为 medium")
    else:
        coverage_note = "完整覆盖（coverage_status=full）：支持核心估值模型与三维评级全流程校验。"

    if cash_runway_years is not None and cash_runway_years < CASH_RUNWAY_VETO_YEARS:
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["low"]:
            prev_c = effective_conf
            effective_conf = "low"
            confidence_notes.append(
                f"因现金跑道 {cash_runway_years:.2f} 年 < {CASH_RUNWAY_VETO_YEARS:g} 年，评级置信度由 {prev_c} 强制压低至 low"
            )
        else:
            confidence_notes.append(
                f"现金跑道 {cash_runway_years:.2f} 年 < {CASH_RUNWAY_VETO_YEARS:g} 年，维持低置信度（low）警示"
            )

    if vp_failed:
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["low"]:
            prev_c = effective_conf
            effective_conf = "low"
            confidence_notes.append(
                f"因触发极端预期差（R8）但未补齐预期差解释，评级置信度由 {prev_c} 强制压低至 low"
            )
        else:
            confidence_notes.append("触发极端预期差（R8）且未补齐预期差解释，维持低置信度（low）警示")

    if isinstance(dcf_derived, dict) and dcf_derived.get("bear_above_price"):
        warnings.append(
            "悲观情景估值高于现价（support_downside_pct 自动记为 0.0%），请务必完成 R8 预期差答辩并审视假设是否过于乐观。"
        )

    confidence_downgraded = effective_conf != conf_norm

    rating_code = f"{company_norm}{size}{effective_strategy}"
    speed_grade = calc_speed_grade(company_norm, effective_strategy)
    action_signal = resolve_action_signal(
        company=company_norm,
        size=size,
        strategy=effective_strategy,
        confidence=effective_conf,
        resonance_gate_passed=resonance_gate_passed,
        upside_pct=upside_pct,
    )

    gate_tag = "通过门槛" if resonance_gate_passed else "未过门槛"
    action_summary = (
        f"{rating_code}（{speed_grade}）· 置信度「{CONFIDENCE_LABELS[effective_conf]}」"
        f"· 四维共振 {res_display}（{gate_tag}）· 投研信号：{action_signal}"
    )
    if strategy_downgraded:
        action_summary += f"（申请策略 {requested_strategy} 已触发风控降档至 {effective_strategy}）"

    clean_disputed = [d.strip() for d in (disputed_points or []) if d and d.strip()]
    clean_triggers = [t.strip() for t in (invalidation_triggers or []) if t and t.strip()]
    if not clean_triggers:
        clean_triggers = list(DEFAULT_INVALIDATION_TRIGGERS)

    alternatives = build_alternative_ratings(
        company=company_norm,
        size=size,
        strategy=effective_strategy,
        confidence=effective_conf,
        resonance_gate_passed=resonance_gate_passed,
        upside_pct=upside_pct,
    )

    result: Dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "meta": {
            "code": code,
            "name": name,
            "price_date": price_date,
            "coverage_status": cov_norm,
            "coverage_note": coverage_note,
            "note": note,
        },
        "rating": rating_code,
        "company": company_norm,
        "company_label": COMPANY_LABELS[company_norm],
        "size": size,
        "size_label": SIZE_LABELS[size],
        "strategy": effective_strategy,
        "strategy_label": STRATEGY_LABELS[effective_strategy],
        "requested_strategy": requested_strategy,
        "strategy_downgraded": strategy_downgraded,
        "in_pool": company_norm != "C",
        "speed_grade": speed_grade,
        "confidence": effective_conf,
        "confidence_label": CONFIDENCE_LABELS[effective_conf],
        "requested_confidence": conf_norm,
        "confidence_downgraded": confidence_downgraded,
        "confidence_notes": confidence_notes,
        "coverage_status": cov_norm,
        "coverage_note": coverage_note,
        "k_criteria_check": {
            "evaluated": requested_strategy == "K"
            or support_downside_pct is not None
            or upside_pct is not None
            or catalyst_ok_val is not None,
            "passed": k_all_passed,
            "support_downside_pct": support_downside_pct,
            "downside_ok": downside_ok,
            "downside_threshold_pct": K_DOWNSIDE_MAX_PCT,
            "upside_pct": upside_pct,
            "upside_ok": upside_ok,
            "upside_threshold_pct": K_UPSIDE_MIN_PCT,
            "catalyst_ok": catalyst_ok_val,
            "consensus_downgrade": bool(consensus_downgrade),
            "cash_runway_years": cash_runway_years,
            "veto_triggered": len(hard_veto_reasons) > 0,
        },
        "veto_reasons": veto_reasons,
        "resonance": {
            "score": final_res_score,
            "max_score": 4.0,
            "display": res_display,
            "gate_threshold": RESONANCE_GATE_THRESHOLD,
            "gate_passed": resonance_gate_passed,
            "dims": resonance_dims_detail,
            "summary": res_summary,
        },
        "resonance_score": final_res_score,
        "resonance_display": res_display,
        "resonance_dims": clean_dims,
        "resonance_gate_passed": resonance_gate_passed,
        "action_signal": action_signal,
        "action_summary": action_summary,
        "disputed_points": clean_disputed,
        "invalidation_triggers": clean_triggers,
        "alternative_ratings": alternatives,
        "overrides": list(overrides or []),
        "dcf_derived": dict(dcf_derived) if isinstance(dcf_derived, dict) else None,
        "variant_perception_check": (
            {
                "triggered": bool(variant_perception_check.get("triggered")),
                "passed": bool(variant_perception_check.get("passed", variant_perception_check.get("pass", True))),
                "trigger_reasons": list(variant_perception_check.get("trigger_reasons") or []),
            }
            if isinstance(variant_perception_check, dict)
            else None
        ),
        "warnings": warnings,
    }
    return result


def load_optional_defaults(
    model_path: Optional[str],
    dcf_path: Optional[str],
) -> Dict[str, Any]:
    defaults: Dict[str, Any] = {}
    if model_path:
        m = json.loads(Path(model_path).read_text(encoding="utf-8"))
        defaults["code"] = m.get("code")
        defaults["name"] = m.get("name")
        defaults["price_date"] = m.get("price_date") or m.get("as_of")
    if dcf_path:
        d = json.loads(Path(dcf_path).read_text(encoding="utf-8"))
        defaults.setdefault("code", d.get("code"))
        defaults.setdefault("name", d.get("name"))
        cov = d.get("coverage_status") or (d.get("meta") or {}).get("coverage_status")
        if cov in ("full", "limited"):
            defaults["coverage_status"] = cov
        weighted = d.get("weighted") or {}
        if weighted.get("upside_vs_current_pct") is not None:
            defaults["upside_pct"] = float(weighted["upside_vs_current_pct"])
        for sc in d.get("scenarios") or []:
            sc_name = str(sc.get("name") or "")
            if any(k in sc_name for k in ("悲观", "压力", "熊", "Bear", "bear")):
                up = sc.get("upside_vs_current_pct")
                if up is not None:
                    defaults["support_downside_pct"] = round(max(0.0, -float(up)), 2)
                    defaults["bear_above_price"] = float(up) > 0.0
                break
        if isinstance(d.get("variant_perception_check"), dict):
            defaults["variant_perception_check"] = d["variant_perception_check"]
        runway = (d.get("cash_runway") or {}).get("runway_years")
        if runway is not None:
            defaults["cash_runway_years"] = float(runway)
    return defaults


def format_markdown(res: Dict[str, Any]) -> str:
    lines: List[str] = [
        f"### 三维股票评级校验结果 · `{res['rating']}`（{res['speed_grade']}）",
        "",
        f"- **综合评级**：`{res['rating']}`（公司 `{res['company']}` · 数字 `{res['size']}` · 策略 `{res['strategy']}`）",
        f"- **投研信号**：**{res['action_signal']}**",
        f"- **评级置信度**：**{res['confidence_label']}**（`{res['confidence']}`）"
        + (f"（由 `{res['requested_confidence']}` 调整）" if res["confidence_downgraded"] else ""),
        f"- **覆盖边界**：`{res['coverage_status']}` — {res['coverage_note']}",
        f"- **四维共振**：**{res['resonance_display']}**（{res['resonance']['summary']}）",
    ]
    if res["resonance"]["dims"]:
        dim_parts = [
            f"{d['label']} {d['symbol']}({d['score']:g})"
            for d in res["resonance"]["dims"].values()
        ]
        lines.append(f"- **共振明细**：{' ｜ '.join(dim_parts)}")
    if res["strategy_downgraded"]:
        lines.append(
            f"- **策略风控降档**：申请 `{res['requested_strategy']}` → 生效 `{res['strategy']}`"
        )
    if res["veto_reasons"]:
        lines.append("- **降档 / 否决原因**：")
        for r in res["veto_reasons"]:
            lines.append(f"  - {r}")
    if res["confidence_notes"]:
        lines.append("- **置信度说明**：")
        for c in res["confidence_notes"]:
            lines.append(f"  - {c}")
    if res["disputed_points"]:
        lines.append("- **可争议点**：")
        for dp in res["disputed_points"]:
            lines.append(f"  - {dp}")
    lines.append("- **作废重评红线**：")
    for tr in res["invalidation_triggers"]:
        lines.append(f"  - {tr}")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="三维股票评级与四维共振校验引擎（纯投研信号，不含资金分配建议）"
    )
    parser.add_argument("--company", "-c", required=True, help="公司评级: S / A / B / C")
    parser.add_argument("--size", "-n", type=int, required=True, help="数字评级: 1~5")
    parser.add_argument("--strategy", "-s", required=True, help="申请策略评级: K / M / D")
    parser.add_argument(
        "--confidence", default="medium", help="申请评级置信度: high / medium / low 或 高 / 中 / 低（默认 medium）"
    )
    parser.add_argument(
        "--resonance-dims",
        default=None,
        help="四维共振明细，逗号分隔，例如 valuation=1,sector=1,catalyst=0.5,momentum=1（分值仅限 0 / 0.5 / 1）",
    )
    parser.add_argument(
        "--resonance-score",
        type=float,
        default=None,
        help="四维共振总分（0~4，步长 0.5，例如 3.5）；若与 --resonance-dims 同传则校验一致",
    )
    parser.add_argument(
        "--support-downside-pct",
        type=float,
        default=None,
        help="相对内部悲观/压力情景的潜在下行百分数（显式百分数，如 12.5 表示 12.5%%，严禁传小数）",
    )
    parser.add_argument(
        "--upside-pct",
        type=float,
        default=None,
        help="相对内部模型基准/加权中枢的潜在上行百分数（显式百分数，如 55.0 表示 +55.0%%，严禁传小数）",
    )
    parser.add_argument(
        "--catalyst-ok",
        type=parse_bool,
        default=None,
        help="K 档要素③是否满足（一致预期上修或 3~6 个月内挂日期硬催化）: true / false",
    )
    parser.add_argument(
        "--consensus-downgrade",
        type=parse_bool,
        nargs="?",
        const=True,
        default=False,
        help="是否处于一致预期下修通道（触发 K 档一票否决）",
    )
    parser.add_argument(
        "--cash-runway-years",
        type=float,
        default=None,
        help="现金跑道年数（创新药/未盈利标的；<1.5 年触发 K 档否决并将置信度压低至 low）",
    )
    parser.add_argument(
        "--veto",
        action="append",
        default=[],
        help="额外一票否决项（可重复传入，如 --veto '重大监管调查未出清'）",
    )
    parser.add_argument(
        "--coverage-status",
        choices=["full", "limited"],
        default=None,
        help="行业覆盖状态: full（完整覆盖）或 limited（有限覆盖，置信度封顶 medium）",
    )
    parser.add_argument(
        "--disputed-point",
        action="append",
        default=[],
        help="可争议点说明（可重复传入）",
    )
    parser.add_argument(
        "--invalidation-trigger",
        action="append",
        default=[],
        help="自定义作废重评红线（可重复传入；未传则使用标准 3 条红线）",
    )
    parser.add_argument("--model", default=None, help="可选：model.json 路径，用于补充标的代码/名称/基准日")
    parser.add_argument("--dcf", default=None, help="可选：dcf_result.json 路径，用于自动推导并锁定覆盖边界/赔率")
    parser.add_argument(
        "--override-rationale",
        default=None,
        help="当已提供 --dcf 且手动覆写 --upside-pct 或 --support-downside-pct（偏差>0.5pct）时必填（≥6 字理由）",
    )
    parser.add_argument("--code", default=None, help="可选：标的代码（如 02400.HK）")
    parser.add_argument("--name", default=None, help="可选：标的名称")
    parser.add_argument("--price-date", "--as-of", dest="price_date", default=None, help="可选：行情基准日（YYYY-MM-DD）")
    parser.add_argument("--note", default=None, help="可选：评级一句话备注")
    parser.add_argument("--json", action="store_true", help="将结果以 JSON 格式输出到标准输出")
    parser.add_argument("-o", "--output", default=None, help="将 rating_result.json 写入指定文件路径")
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        defaults = load_optional_defaults(args.model, args.dcf)
        dims = parse_resonance_dims(args.resonance_dims) if args.resonance_dims else None

        override_records: List[Dict[str, Any]] = []
        ov_rat = str(args.override_rationale or "").strip()

        eff_downside = defaults.get("support_downside_pct")
        if args.support_downside_pct is not None:
            if args.dcf and defaults.get("support_downside_pct") is not None:
                d_val = float(defaults["support_downside_pct"])
                u_val = float(args.support_downside_pct)
                if abs(u_val - d_val) > 0.5:
                    if len(ov_rat) < 6:
                        raise ValueError(
                            f"已提供 --dcf（推导下行 {d_val:.2f}%），手动覆写 --support-downside-pct={u_val:.2f}% "
                            "必须附 --override-rationale（不少于 6 字理由）"
                        )
                    override_records.append({
                        "field": "support_downside_pct",
                        "derived": d_val,
                        "used": u_val,
                        "rationale": ov_rat,
                    })
            eff_downside = args.support_downside_pct

        eff_upside = defaults.get("upside_pct")
        if args.upside_pct is not None:
            if args.dcf and defaults.get("upside_pct") is not None:
                d_val = float(defaults["upside_pct"])
                u_val = float(args.upside_pct)
                if abs(u_val - d_val) > 0.5:
                    if len(ov_rat) < 6:
                        raise ValueError(
                            f"已提供 --dcf（推导上行 {d_val:.2f}%），手动覆写 --upside-pct={u_val:.2f}% "
                            "必须附 --override-rationale（不少于 6 字理由）"
                        )
                    override_records.append({
                        "field": "upside_pct",
                        "derived": d_val,
                        "used": u_val,
                        "rationale": ov_rat,
                    })
            eff_upside = args.upside_pct

        dcf_derived_meta = (
            {
                "upside_pct": defaults.get("upside_pct"),
                "support_downside_pct": defaults.get("support_downside_pct"),
                "bear_above_price": bool(defaults.get("bear_above_price", False)),
            }
            if args.dcf
            else None
        )

        res = evaluate_rating(
            company=args.company,
            size=args.size,
            strategy=args.strategy,
            confidence=args.confidence,
            resonance_dims=dims,
            resonance_score=args.resonance_score,
            support_downside_pct=eff_downside,
            upside_pct=eff_upside,
            catalyst_ok=args.catalyst_ok,
            consensus_downgrade=bool(args.consensus_downgrade),
            cash_runway_years=(
                args.cash_runway_years
                if args.cash_runway_years is not None
                else defaults.get("cash_runway_years")
            ),
            veto=args.veto,
            coverage_status=args.coverage_status or defaults.get("coverage_status") or "full",
            disputed_points=args.disputed_point,
            invalidation_triggers=args.invalidation_trigger,
            code=args.code or defaults.get("code"),
            name=args.name or defaults.get("name"),
            price_date=args.price_date or defaults.get("price_date"),
            note=args.note,
            variant_perception_check=defaults.get("variant_perception_check"),
            overrides=override_records,
            dcf_derived=dcf_derived_meta,
        )
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(f"[ERROR] 执行失败: {exc}", file=sys.stderr)
        return 1

    json_text = json.dumps(res, ensure_ascii=False, indent=2)
    if args.output:
        out_path = Path(args.output)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(json_text + "\n", encoding="utf-8")

    if args.json:
        print(json_text)
    elif args.output:
        print(f"[OK] rating_result 已写入 {args.output} | {res['action_summary']}")
    else:
        print(format_markdown(res))
    return 0


if __name__ == "__main__":
    sys.exit(main())
