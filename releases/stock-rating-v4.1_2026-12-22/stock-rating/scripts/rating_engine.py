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
import csv
import json
import math
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

SCHEMA_VERSION = "4.0"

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
K_DOWNSIDE_MAX_BY_COMPANY: Dict[str, float] = {
    "S": 20.0,
    "A": 20.0,
    "B": 15.0,
    "C": 15.0,
}
K_UPSIDE_MIN_PCT = 50.0
D_SEVERE_OVERVALUED_UPSIDE_PCT = -20.0
D_ASYMMETRY_DOWNSIDE_PCT = 35.0
D_ASYMMETRY_UPSIDE_MAX_PCT = -10.0
CASH_RUNWAY_VETO_YEARS = 1.5
RESONANCE_GATE_THRESHOLD = 3.0

DEFAULT_INVALIDATION_TRIGGERS: List[str] = [
    "基准日后任一交易日单日涨跌幅超过 ±5%（须以新收盘价重新复核赔率与评级）",
    "股价有效跌破内部模型悲观情景估值底线（触发左侧重评复核，非直接作废）",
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
    catalyst_momentum_ok: bool = True,
) -> str:
    if strategy == "D":
        return "谨慎/回避"
    if company == "C":
        return "不入池/观察"
    if strategy == "K":
        if resonance_gate_passed and catalyst_momentum_ok and confidence != "low" and size >= 3:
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
    catalyst_momentum_ok: bool = True,
    support_downside_pct: Optional[float] = None,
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
    if company == "C":
        safe_st = strategy if strategy != "K" else "M"
        candidates.extend([("B", size, "M"), ("B", size, safe_st)])
    seen = {f"{company}{size}{strategy}"}
    out: List[Dict[str, str]] = []
    for c2, s2, st2 in candidates:
        if c2 == "C" and st2 == "K":
            continue
        if st2 == "K":
            k_cap = K_DOWNSIDE_MAX_BY_COMPANY.get(c2, K_DOWNSIDE_MAX_PCT)
            if (
                support_downside_pct is None
                or support_downside_pct > k_cap + 1e-9
                or upside_pct is None
                or upside_pct < K_UPSIDE_MIN_PCT - 1e-9
                or confidence == "low"
            ):
                st2 = "M"
        code2 = f"{c2}{s2}{st2}"
        if code2 in seen:
            continue
        seen.add(code2)
        out.append(
            {
                "rating": code2,
                "speed_grade": calc_speed_grade(c2, st2),
                "action_signal": resolve_action_signal(
                    c2, s2, st2, confidence, resonance_gate_passed, upside_pct,
                    catalyst_momentum_ok=catalyst_momentum_ok,
                ),
            }
        )
    return out


def compute_kline_metrics(kline_path: str) -> Dict[str, Any]:
    """从 kline.json 自动计算 MA20 / MA60 / 动量分 / σ_60d 与波动率自适应作废阈值。"""
    raw = json.loads(Path(kline_path).read_text(encoding="utf-8"))
    pairs: List[Tuple[str, float]] = []
    if isinstance(raw, dict) and isinstance(raw.get("closes"), list):
        raw_dates = raw.get("dates")
        if raw_dates is not None:
            if not isinstance(raw_dates, list):
                raise ValueError(f"kline.json 的 dates 必须为列表: {kline_path}")
            if len(raw_dates) != len(raw["closes"]):
                raise ValueError(
                    f"kline.json dates 长度 ({len(raw_dates)}) 与 closes 长度 ({len(raw['closes'])}) 不一致: {kline_path}"
                )
        else:
            raw_dates = []
        for idx, c in enumerate(raw["closes"]):
            if c is None:
                continue
            try:
                fc = float(c)
            except (TypeError, ValueError):
                continue
            if not math.isfinite(fc) or fc <= 0.0:
                continue
            pairs.append((str(raw_dates[idx]) if idx < len(raw_dates) else "", fc))
    elif isinstance(raw, list):
        for row in raw:
            if not isinstance(row, dict) or row.get("close") is None:
                continue
            try:
                fc = float(row["close"])
            except (TypeError, ValueError):
                continue
            if not math.isfinite(fc) or fc <= 0.0:
                continue
            pairs.append((str(row.get("date") or ""), fc))
    if not pairs:
        raise ValueError(f"kline.json 未包含有效正有限收盘价序列: {kline_path}")

    # 若全部带日期且存在乱序/倒序，按日期升序排列并去重（保留最后一条）
    if all(bool(d) for d, _ in pairs):
        dedup: Dict[str, float] = {}
        for d, fc in pairs:
            dedup[d] = fc
        pairs = sorted(dedup.items(), key=lambda item: item[0])

    dates = [d for d, _ in pairs]
    closes = [fc for _, fc in pairs]

    last_px = closes[-1]
    has_ma20 = len(closes) >= 20
    ma20: Optional[float] = (sum(closes[-20:]) / 20.0) if has_ma20 else None
    has_ma60 = len(closes) >= 60
    ma60: Optional[float] = (sum(closes[-60:]) / 60.0) if has_ma60 else None
    if has_ma20 and has_ma60 and ma20 is not None and ma60 is not None:
        if last_px > ma20 and ma20 > ma60:
            momentum_score = 1.0
            momentum_state = "多头共振 (Close > MA20 > MA60)"
        elif last_px < ma60 and ma20 < ma60:
            momentum_score = 0.0
            momentum_state = "空头压制 (Close < MA60 且 MA20 < MA60)"
        else:
            momentum_score = 0.5
            momentum_state = "震荡交织"
    else:
        momentum_score = 0.5
        momentum_state = f"样本不足({len(closes)}<60日)，中性处理"

    # 近 60 日对数收益日波动率 σ_60d
    tail = closes[-61:]
    log_rets: List[float] = []
    for i in range(1, len(tail)):
        if tail[i - 1] > 0 and tail[i] > 0:
            log_rets.append(math.log(tail[i] / tail[i - 1]))
    if len(log_rets) >= 5:
        mean_r = sum(log_rets) / len(log_rets)
        var_r = sum((r - mean_r) ** 2 for r in log_rets) / (len(log_rets) - 1)
        sigma_60d = math.sqrt(max(0.0, var_r))
        if not math.isfinite(sigma_60d):
            sigma_60d = 0.02
    else:
        sigma_60d = 0.02

    daily_move_pct = round(max(5.0, 2.5 * sigma_60d * 100.0), 2)
    cum_move_pct = round(max(15.0, 1.5 * sigma_60d * math.sqrt(20.0) * 100.0), 2)
    return {
        "last_date": dates[-1] if dates else "",
        "last_close": round(last_px, 4),
        "sample_days": len(closes),
        "ma20": round(ma20, 4) if ma20 is not None else None,
        "ma60": round(ma60, 4) if ma60 is not None else None,
        "momentum_score": momentum_score,
        "momentum_state": momentum_state,
        "sigma_60d": round(sigma_60d, 6),
        "daily_move_pct": daily_move_pct,
        "cum_move_pct": cum_move_pct,
    }


def _auto_valuation_dim_from_upside(upside_pct: Optional[float]) -> Optional[float]:
    """根据相对主估值锚偏离度自动评分 valuation 维度（偏离=(现价/锚)-1）。"""
    if upside_pct is None:
        return None
    # dev = 1/(1+upside/100) - 1
    denom = 1.0 + float(upside_pct) / 100.0
    if denom <= 0:
        return 0.0
    dev_pct = (1.0 / denom - 1.0) * 100.0
    if dev_pct <= -30.0:
        return 1.0
    if dev_pct <= -15.0:
        return 0.5
    return 0.0


def _liquidity_score_from_metrics(float_mcap_cny_b: Optional[float], adv20_cny_b: Optional[float]) -> Optional[int]:
    if float_mcap_cny_b is None and adv20_cny_b is None:
        return None
    if float_mcap_cny_b is not None and adv20_cny_b is None:
        fm = float(float_mcap_cny_b)
        if fm >= 100.0:
            return 5
        if fm >= 30.0:
            return 4
        if fm >= 10.0:
            return 3
        if fm >= 3.0:
            return 2
        return 1
    if adv20_cny_b is not None and float_mcap_cny_b is None:
        av = float(adv20_cny_b)
        if av >= 1.0:
            return 5
        if av >= 0.3:
            return 4
        if av >= 0.08:
            return 3
        if av >= 0.02:
            return 2
        return 1
    fm = float(float_mcap_cny_b)
    av = float(adv20_cny_b)
    if fm >= 100.0 and av >= 1.0:
        return 5
    if fm >= 30.0 and av >= 0.3:
        return 4
    if fm >= 10.0 and av >= 0.08:
        return 3
    if fm >= 3.0 and av >= 0.02:
        return 2
    return 1


def derive_rating_from_evidence(
    m: Dict[str, Any],
    dcf_res: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """v4.0 从 model.json.rating_evidence 客观推导 company (S/A/B/C) 与 size (1..5)。"""
    ev = m.get("rating_evidence")
    if not isinstance(ev, dict) or not ev:
        return None
    notes: List[str] = []
    gov_sum = (dcf_res or {}).get("governance_summary") if isinstance(dcf_res, dict) else None
    wacc_val = float((dcf_res or {}).get("wacc") or m.get("re_override") or 0.09) if isinstance(dcf_res, dict) else 0.09
    arch = str((dcf_res or {}).get("archetype") or m.get("archetype") or "").lower()

    # 1. 双轴分离与新业务防自证循环
    max_share = float(ev.get("max_single_segment_share") or 0.0)
    want_split = bool(ev.get("dual_axis_split", max_share < 0.50))
    if max_share >= 0.70 and want_split:
        notes.append(f"最大单分部占比 {max_share*100:.1f}% >= 70%，触发单主轴约束")
    elif 0.50 <= max_share < 0.70 and want_split:
        notes.append(f"最大单分部占比 {max_share*100:.1f}% 位于 50%–70% 过渡带，按加权判断启用双轴分离")
    driver_share = float(ev.get("track_driver_current_share") or 0.0)
    driver_verified = bool(ev.get("track_driver_gross_profit_YoY_verified", False))
    track_driver_eligible = (not want_split) or (driver_share >= 0.10 or driver_verified)
    if want_split and not track_driver_eligible:
        notes.append(f"新驱动分部当前占比 {driver_share*100:.1f}% < 10% 且未满足连续2季毛利验证，赛道轴不得单靠新业务判好")

    # 2. 赛道轴 G1–G4
    tr = ev.get("track") or {}
    g1 = tr.get("G1_industry_cagr") is not None and float(tr["G1_industry_cagr"]) >= 0.10
    g2 = bool(tr.get("G2_cyclical_uptrend", False))
    g3 = tr.get("G3_growth_delta_pct") is not None and float(tr["G3_growth_delta_pct"]) > -2.0
    g4 = bool(tr.get("G4_low_penetration_accelerating", False))
    good_track = ((g1 and g3) or g2 or g4) and track_driver_eligible

    # 3. 公司轴 C1–C4（含分散消费细分龙一适配 + 强周期 G2+C3 反顺周期追高适配）
    co = ev.get("company") or {}
    c1 = bool(co.get("C1_leader", False)) or bool(co.get("C1_niche_leader_share_gaining", False))
    c2 = bool(co.get("C2_approaching_leader", False))
    rev_g = float(co["C3_rev_growth"]) if co.get("C3_rev_growth") is not None else None
    roe_v = float(co["C3_roe"]) if co.get("C3_roe") is not None else None
    c3_growth_and_roe = (rev_g is not None and rev_g >= 0.10) and (roe_v is not None and roe_v >= 0.10)
    c3_mature_roe = roe_v is not None and roe_v >= 0.12
    is_cyclical = arch in ("supply_demand", "resource_mining") or (g2 and not g1 and not g4)
    cyclical_capped = False
    if is_cyclical:
        mc_roe = co.get("C3_mid_cycle_roe")
        q_cost = co.get("C3_cost_curve_quartile")
        if mc_roe is not None and q_cost is not None:
            c3 = (float(mc_roe) > wacc_val) and (int(q_cost) == 1)
            if not c3:
                cyclical_capped = True
                notes.append("强周期 G2+C3 校验未达 mid_cycle_roe > WACC 且成本前25%(Q1)，公司轴最高封顶 A")
        else:
            c3 = False
            cyclical_capped = True
            notes.append("强周期缺少 mid_cycle_roe 或 cost_curve_quartile，公司轴保守封顶 A")
    else:
        c3 = c3_growth_and_roe or c3_mature_roe
    c4 = (co.get("C4_ni_yoy") is not None and float(co["C4_ni_yoy"]) >= 0.15) or bool(
        co.get("C4_margin_improving", False)
    )
    good_company = (c1 or c2) and (c3 or c4)

    if good_track and good_company:
        derived_comp = "S"
    elif good_track and not good_company:
        derived_comp = "A"
    elif (not good_track) and good_company:
        derived_comp = "B"
    else:
        derived_comp = "C"

    if cyclical_capped and derived_comp == "S":
        derived_comp = "A"
    if isinstance(gov_sum, dict) and gov_sum.get("company_cap") == "A" and derived_comp == "S":
        derived_comp = "A"
        notes.append(f"治理总分 {gov_sum.get('total_score')} ≤ 6，公司轴最高封顶 A")

    # 4. 数字评级 1–5 双子分拆分
    sz = ev.get("size") or {}
    tam_sc = int(sz["tam_tier_score"]) if sz.get("tam_tier_score") is not None else None
    liq_sc = int(sz["liquidity_score"]) if sz.get("liquidity_score") is not None else _liquidity_score_from_metrics(
        sz.get("float_mcap_cny_b"), sz.get("adv20_cny_b")
    )
    agg = str(sz.get("size_aggregation") or "mean_floor").lower()
    derived_size: Optional[int] = None
    if tam_sc is not None and liq_sc is not None:
        if agg == "min":
            derived_size = min(tam_sc, liq_sc)
        elif agg == "mean_round":
            derived_size = int(round((tam_sc + liq_sc) / 2.0))
        else:
            derived_size = int(math.floor((tam_sc + liq_sc) / 2.0))
        derived_size = max(1, min(5, derived_size))
    elif tam_sc is not None:
        derived_size = max(1, min(5, tam_sc))
    elif liq_sc is not None:
        derived_size = max(1, min(5, liq_sc))

    return {
        "rating_ticker": ev.get("rating_ticker") or m.get("code"),
        "derived_company": derived_comp,
        "derived_size": derived_size,
        "tam_tier_score": tam_sc,
        "liquidity_score": liq_sc,
        "size_aggregation": agg,
        "good_track": good_track,
        "good_company": good_company,
        "track_flags": {"G1": g1, "G2": g2, "G3": g3, "G4": g4, "driver_eligible": track_driver_eligible},
        "company_flags": {"C1": c1, "C2": c2, "C3": c3, "C4": c4, "cyclical_capped": cyclical_capped},
        "notes": notes,
    }


def upsert_ratings_ledger(ledger_path: str, res: Dict[str, Any], dcf_res: Optional[Dict[str, Any]] = None) -> None:
    """v4.0 按 (price_date, code, schema_version) 幂等追加/更新全局评级台账 CSV。"""
    p = Path(ledger_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    cols = [
        "price_date", "code", "name", "schema_version", "rating", "company", "size", "strategy",
        "confidence", "current_price", "anchor_value", "anchor_source", "bear_vps", "bull_vps",
        "upside_pct", "support_downside_pct", "resonance_score", "k_passed", "tv_share_pgm",
        "r8_triggered", "r8_passed", "action_signal",
    ]
    meta = res.get("meta") or {}
    k_chk = res.get("k_criteria_check") or {}
    vpc = res.get("variant_perception_check") or {}
    fva = (dcf_res or {}).get("fair_value_anchor") or {}
    anchor_val = fva.get("value")
    anchor_src = str(fva.get("anchor_source") or "")
    if anchor_val is None and dcf_res:
        anchor_val = dcf_res.get("weighted_mid_vps")
        if anchor_val is None:
            anchor_val = (dcf_res.get("valuation_range") or {}).get("base_mid")
        if anchor_val is not None and not anchor_src:
            anchor_src = "legacy_weighted_mid"
    bear_vps = None
    bull_vps = None
    for sc in (dcf_res or {}).get("scenarios") or []:
        sn = str(sc.get("name") or "")
        if any(k in sn for k in ("悲观", "压力", "熊", "Bear", "bear")):
            bear_vps = sc.get("pgm_vps") if fva.get("switched") else sc.get("mid_vps")
        elif any(k in sn for k in ("乐观", "牛", "Bull", "bull")):
            bull_vps = sc.get("pgm_vps") if fva.get("switched") else sc.get("mid_vps")
    cur_px = ((dcf_res or {}).get("valuation_range") or {}).get("current_price")
    tv_share = (((dcf_res or {}).get("base") or {}).get("pgm") or {}).get("terminal_value_share_of_ev")
    new_row = {
        "price_date": str(meta.get("price_date") or ""),
        "code": str(meta.get("code") or ""),
        "name": str(meta.get("name") or ""),
        "schema_version": str(res.get("schema_version") or SCHEMA_VERSION),
        "rating": str(res.get("rating") or ""),
        "company": str(res.get("company") or ""),
        "size": str(res.get("size") or ""),
        "strategy": str(res.get("strategy") or ""),
        "confidence": str(res.get("confidence") or ""),
        "current_price": f"{float(cur_px):.4f}" if cur_px is not None else "",
        "anchor_value": f"{float(anchor_val):.4f}" if anchor_val is not None else "",
        "anchor_source": anchor_src,
        "bear_vps": f"{float(bear_vps):.4f}" if bear_vps is not None else "",
        "bull_vps": f"{float(bull_vps):.4f}" if bull_vps is not None else "",
        "upside_pct": f"{float(k_chk['upside_pct']):.2f}" if k_chk.get("upside_pct") is not None else "",
        "support_downside_pct": f"{float(k_chk['support_downside_pct']):.2f}" if k_chk.get("support_downside_pct") is not None else "",
        "resonance_score": str(res.get("resonance_score") if res.get("resonance_score") is not None else ""),
        "k_passed": str(bool(k_chk.get("passed"))),
        "tv_share_pgm": f"{float(tv_share):.4f}" if tv_share is not None else "",
        "r8_triggered": str(bool(vpc.get("triggered"))),
        "r8_passed": str(bool(vpc.get("passed", True))),
        "action_signal": str(res.get("action_signal") or ""),
    }
    key = (new_row["price_date"], new_row["code"], new_row["schema_version"])
    rows: List[Dict[str, str]] = []
    replaced = False
    if p.is_file():
        with p.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for r in reader:
                rk = (r.get("price_date", ""), r.get("code", ""), r.get("schema_version", ""))
                if rk == key:
                    rows.append(new_row)
                    replaced = True
                else:
                    rows.append({c: r.get(c, "") for c in cols})
    if not replaced:
        rows.append(new_row)
    with p.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=cols)
        writer.writeheader()
        writer.writerows(rows)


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
    veto_severity: str = "minor",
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
    kline_metrics: Optional[Dict[str, Any]] = None,
    evidence_derivation: Optional[Dict[str, Any]] = None,
    governance_summary: Optional[Dict[str, Any]] = None,
    terminal_fade_check: Optional[Dict[str, Any]] = None,
    stress_checks: Optional[Dict[str, Any]] = None,
    secondary_listing_check: Optional[Dict[str, Any]] = None,
    skip_red_team: bool = False,
    override_rationale: str = "",
    d_override_rationale: Optional[str] = None,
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
    # v4.0 共振去共线化独立闸门：catalyst + momentum 不得同时为 0（合计需 >= 1.0）
    if clean_dims is not None:
        cat_mom_sum = clean_dims["catalyst"] + clean_dims["momentum"]
        catalyst_momentum_ok = cat_mom_sum >= 1.0 - 1e-9
    else:
        cat_mom_sum = None
        catalyst_momentum_ok = True
    if final_res_score is not None:
        res_display = f"{format_score(final_res_score)}/4"
        if resonance_gate_passed and catalyst_momentum_ok:
            res_summary = f"{res_display} 维（≥3 维门槛且边际+动量合力达标 → 共振成立）"
        elif resonance_gate_passed and not catalyst_momentum_ok:
            res_summary = f"{res_display} 维（总分达标但边际+动量={cat_mom_sum:g}<1.0 → 禁止触发强烈看多）"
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

    k_downside_max = K_DOWNSIDE_MAX_BY_COMPANY.get(company_norm, K_DOWNSIDE_MAX_PCT)
    downside_ok: Optional[bool] = (
        (support_downside_pct <= k_downside_max + 1e-9)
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
            k_fail_reasons.append(
                f"未提供 --support-downside-pct（K 档必须验证潜在下行 ≤ {k_downside_max:g}%，{company_norm} 档上限）"
            )
        elif not downside_ok:
            k_fail_reasons.append(
                f"K 档要素①下行保护不满足：潜在下行 {support_downside_pct:.2f}% > {k_downside_max:g}% 上限（{company_norm} 档）"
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

    # Batch 3: TV/EV > 85% 时 K 档须额外通过 WACC+50bp 或 10Y 衰减版仍满足上行 >= 50%
    tv_extreme_k_fail = False
    if isinstance(terminal_fade_check, dict) and float(terminal_fade_check.get("tv_share_standard") or 0.0) > 0.85:
        w50_up = (stress_checks or {}).get("wacc_plus_50bp_upside_pct")
        fade_up = terminal_fade_check.get("fade_upside_vs_current_pct")
        w50_ok = (w50_up is not None and float(w50_up) >= K_UPSIDE_MIN_PCT - 1e-9)
        fade_ok = (fade_up is not None and float(fade_up) >= K_UPSIDE_MIN_PCT - 1e-9)
        if not (w50_ok or fade_ok):
            tv_extreme_k_fail = True
            if requested_strategy == "K":
                k_fail_reasons.append(
                    f"终值占比 {float(terminal_fade_check['tv_share_standard'])*100:.1f}% > 85%，且 WACC+50bp 上行 ({w50_up}) 与衰减版上行 ({fade_up}) 均 < 50%"
                )

    k_all_passed = (
        company_norm != "C"
        and downside_ok is True
        and upside_ok is True
        and catalyst_ok_val is True
        and (not tv_extreme_k_fail)
        and len(hard_veto_reasons) == 0
    )

    # v4.0.2 / v4.1 全局 M → D 强制降档护栏（解绑 C 档，并隔离数值/轴覆写理由与 D 护栏豁免理由）
    effective_strategy = requested_strategy
    ov_rat_clean = str(override_rationale or "").strip()
    d_ov_is_legacy = False
    if d_override_rationale is not None:
        d_ov_clean = str(d_override_rationale).strip()
    elif not overrides:
        d_ov_clean = ov_rat_clean
        d_ov_is_legacy = bool(ov_rat_clean)
    else:
        d_ov_clean = ""
    severe_overvalued = upside_pct is not None and upside_pct <= D_SEVERE_OVERVALUED_UPSIDE_PCT + 1e-9
    severe_asymmetry = (
        support_downside_pct is not None
        and support_downside_pct >= D_ASYMMETRY_DOWNSIDE_PCT - 1e-9
        and upside_pct is not None
        and upside_pct <= D_ASYMMETRY_UPSIDE_MAX_PCT + 1e-9
    )
    major_veto = (veto_severity == "major" and len(veto_list) > 0)

    if major_veto and requested_strategy != "D":
        effective_strategy = "D"
        veto_reasons.extend(hard_veto_reasons)
        veto_reasons.append(f"触发重大一票否决（veto_severity=major），策略评级已由 {requested_strategy} 强制降档为 D")
    elif severe_overvalued and requested_strategy != "D" and len(d_ov_clean) < 6:
        effective_strategy = "D"
        veto_reasons.extend(k_fail_reasons)
        veto_reasons.extend(hard_veto_reasons)
        veto_reasons.append(
            f"相对估值锚严重高估（上行 {upside_pct:.2f}% ≤ {D_SEVERE_OVERVALUED_UPSIDE_PCT:g}%），策略评级已由 {requested_strategy} 强制降档为 D"
        )
    elif severe_asymmetry and requested_strategy != "D" and len(d_ov_clean) < 6:
        effective_strategy = "D"
        veto_reasons.extend(k_fail_reasons)
        veto_reasons.extend(hard_veto_reasons)
        veto_reasons.append(
            f"盈亏比严重失衡（潜在下行 {support_downside_pct:.2f}% ≥ {D_ASYMMETRY_DOWNSIDE_PCT:g}% 且上行 {upside_pct:.2f}% ≤ {D_ASYMMETRY_UPSIDE_MAX_PCT:g}%），策略评级已由 {requested_strategy} 强制降档为 D"
        )
    elif requested_strategy == "K" and not k_all_passed:
        veto_reasons.extend(k_fail_reasons)
        veto_reasons.extend(hard_veto_reasons)
        effective_strategy = "M"
        veto_reasons.append("策略评级已由申请值 K 自动降档为 M")
    else:
        veto_reasons.extend(hard_veto_reasons)

    if (not major_veto) and requested_strategy != "D" and len(d_ov_clean) >= 6:
        legacy_tag = "[legacy-override-rationale] " if d_ov_is_legacy else ""
        if severe_overvalued:
            warnings.append(
                f"{legacy_tag}已豁免严重高估（上行 {upside_pct:.2f}% ≤ {D_SEVERE_OVERVALUED_UPSIDE_PCT:g}%）强制降 D 护栏，理由：{d_ov_clean}"
            )
        elif severe_asymmetry:
            warnings.append(
                f"{legacy_tag}已豁免盈亏比失衡（下行 {support_downside_pct:.2f}% ≥ {D_ASYMMETRY_DOWNSIDE_PCT:g}% 且上行 {upside_pct:.2f}% ≤ {D_ASYMMETRY_UPSIDE_MAX_PCT:g}%）强制降 D 护栏，理由：{d_ov_clean}"
            )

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

    bear_above = bool(isinstance(dcf_derived, dict) and dcf_derived.get("bear_above_price"))
    if bear_above:
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["medium"]:
            effective_conf = "medium"
            confidence_notes.append("因悲观情景估值高于现价（存在反激励风险），评级置信度由 high 强制封顶为 medium")
        else:
            confidence_notes.append("悲观情景估值高于现价：评级置信度上限已锁定为 medium")
        warnings.append(
            "悲观情景估值高于现价（support_downside_pct 自动记为 0.0%），请务必完成 R8 预期差答辩并审视 WACC+1.5pct 压力下行幅度。"
        )

    if isinstance(governance_summary, dict) and governance_summary.get("confidence_cap") == "medium":
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["medium"]:
            effective_conf = "medium"
            confidence_notes.append(f"因治理总分 {governance_summary.get('total_score')} ≤ 6，评级置信度上限强制封顶为 medium")

    if isinstance(dcf_derived, dict) and dcf_derived.get("anchor_switched") and (dcf_derived.get("method_divergence_pct") or 0) > 25.0:
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["medium"]:
            effective_conf = "medium"
            confidence_notes.append(
                f"因双方法分歧 {float(dcf_derived['method_divergence_pct']):.1f}% > 25%（已切回主估值 M1），置信度上限锁定为 medium"
            )

    if isinstance(terminal_fade_check, dict) and float(terminal_fade_check.get("tv_share_standard") or 0.0) > 0.85:
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["medium"]:
            effective_conf = "medium"
            confidence_notes.append(
                f"因终值占比 {float(terminal_fade_check['tv_share_standard'])*100:.1f}% > 85%，评级置信度上限锁定为 medium"
            )

    if skip_red_team:
        if CONFIDENCE_RANK[effective_conf] > CONFIDENCE_RANK["medium"]:
            effective_conf = "medium"
            confidence_notes.append("因启用 --skip-red-team 跳过 Phase 2.5 独立反方审查，评级置信度上限锁定为 medium")
        else:
            confidence_notes.append("已跳过 Phase 2.5 独立反方审查（--skip-red-team）：置信度上限锁定为 medium")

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
        catalyst_momentum_ok=catalyst_momentum_ok,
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
    invalidation_levels: Optional[Dict[str, Any]] = None
    if isinstance(kline_metrics, dict) and kline_metrics:
        dm = float(kline_metrics["daily_move_pct"])
        cm = float(kline_metrics["cum_move_pct"])
        invalidation_levels = {
            "sigma_60d": kline_metrics["sigma_60d"],
            "daily_move_pct": dm,
            "cum_move_pct": cm,
            "ma20": kline_metrics["ma20"],
            "ma60": kline_metrics["ma60"],
            "momentum_score": kline_metrics["momentum_score"],
            "momentum_state": kline_metrics["momentum_state"],
        }
    if not clean_triggers:
        if invalidation_levels:
            clean_triggers = [
                f"基准日后任一交易日单日涨跌幅超过 ±{invalidation_levels['daily_move_pct']:.1f}%（波动率自适应 2.5×σ_60d）或累计偏离 ±{invalidation_levels['cum_move_pct']:.1f}%（触发新收盘价赔率复核）",
                "股价有效跌破内部模型悲观情景估值底线（触发左侧重评复核，非直接作废）",
                "发布重大公告：定增/配售/可转债融资、大额并购重组、业绩预告大幅修正、监管立案或审计机构变更",
            ]
        else:
            clean_triggers = list(DEFAULT_INVALIDATION_TRIGGERS)

    alternatives = build_alternative_ratings(
        company=company_norm,
        size=size,
        strategy=effective_strategy,
        confidence=effective_conf,
        resonance_gate_passed=resonance_gate_passed,
        upside_pct=upside_pct,
        catalyst_momentum_ok=catalyst_momentum_ok,
        support_downside_pct=support_downside_pct,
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
            "downside_threshold_pct": k_downside_max,
            "upside_pct": upside_pct,
            "upside_ok": upside_ok,
            "upside_threshold_pct": K_UPSIDE_MIN_PCT,
            "catalyst_ok": catalyst_ok_val,
            "consensus_downgrade": bool(consensus_downgrade),
            "cash_runway_years": cash_runway_years,
            "veto_triggered": len(hard_veto_reasons) > 0,
            "veto_severity": veto_severity,
            "bear_anchor_checked": bear_above,
            "stress_downside_pct": (stress_checks or {}).get("wacc_plus_150bp_downside_pct"),
            "tv_extreme_k_fail": tv_extreme_k_fail,
        },
        "veto_reasons": veto_reasons,
        "resonance": {
            "score": final_res_score,
            "max_score": 4.0,
            "display": res_display,
            "gate_threshold": RESONANCE_GATE_THRESHOLD,
            "gate_passed": resonance_gate_passed,
            "catalyst_momentum_ok": catalyst_momentum_ok,
            "catalyst_momentum_sum": cat_mom_sum,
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
        "invalidation_levels": invalidation_levels,
        "invalidation_triggers": clean_triggers,
        "alternative_ratings": alternatives,
        "overrides": list(overrides or []),
        "dcf_derived": dict(dcf_derived) if isinstance(dcf_derived, dict) else None,
        "rating_ticker": (evidence_derivation or {}).get("rating_ticker") or code,
        "evidence_derivation": evidence_derivation,
        "governance_summary": governance_summary,
        "terminal_fade_check": terminal_fade_check,
        "secondary_listing_check": secondary_listing_check,
        "red_team_skipped": bool(skip_red_team),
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
    use_anchor: bool = False,
) -> Dict[str, Any]:
    defaults: Dict[str, Any] = {}
    m_obj: Optional[Dict[str, Any]] = None
    d_obj: Optional[Dict[str, Any]] = None
    if model_path:
        m_obj = json.loads(Path(model_path).read_text(encoding="utf-8"))
        defaults["code"] = m_obj.get("code")
        defaults["name"] = m_obj.get("name")
        defaults["price_date"] = m_obj.get("price_date") or m_obj.get("as_of")
        defaults["_model_obj"] = m_obj
    if dcf_path:
        d_obj = json.loads(Path(dcf_path).read_text(encoding="utf-8"))
        defaults["_dcf_obj"] = d_obj
        defaults.setdefault("code", d_obj.get("code"))
        defaults.setdefault("name", d_obj.get("name"))
        cov = d_obj.get("coverage_status") or (d_obj.get("meta") or {}).get("coverage_status")
        if cov in ("full", "limited"):
            defaults["coverage_status"] = cov
        raw_sv = str(d_obj.get("schema_version") or "1.0").strip().lstrip("vV")
        sv_major = int(raw_sv.split(".")[0]) if raw_sv.split(".")[0].isdigit() else 1
        fva = d_obj.get("fair_value_anchor") if isinstance(d_obj.get("fair_value_anchor"), dict) else None
        if (sv_major >= 4 or use_anchor) and fva and fva.get("upside_vs_current_pct") is not None:
            defaults["upside_pct"] = float(fva["upside_vs_current_pct"])
            defaults["anchor_source"] = fva.get("anchor_source")
            defaults["anchor_switched"] = bool(fva.get("switched"))
        else:
            weighted = d_obj.get("weighted") or {}
            if weighted.get("upside_vs_current_pct") is not None:
                defaults["upside_pct"] = float(weighted["upside_vs_current_pct"])
        defaults["method_divergence_pct"] = d_obj.get("method_divergence_pct")
        for sc in d_obj.get("scenarios") or []:
            sc_name = str(sc.get("name") or "")
            if any(k in sc_name for k in ("悲观", "压力", "熊", "Bear", "bear")):
                up = sc.get("upside_vs_current_pct")
                if up is not None:
                    defaults["support_downside_pct"] = round(max(0.0, -float(up)), 2)
                    defaults["bear_above_price"] = float(up) > 0.0
                break
        if isinstance(d_obj.get("variant_perception_check"), dict):
            defaults["variant_perception_check"] = d_obj["variant_perception_check"]
        if isinstance(d_obj.get("governance_summary"), dict):
            defaults["governance_summary"] = d_obj["governance_summary"]
        if isinstance(d_obj.get("terminal_fade_check"), dict):
            defaults["terminal_fade_check"] = d_obj["terminal_fade_check"]
        if isinstance(d_obj.get("stress_checks"), dict):
            defaults["stress_checks"] = d_obj["stress_checks"]
        if isinstance(d_obj.get("base"), dict) and isinstance(d_obj["base"].get("dual_listing_check"), dict):
            defaults["secondary_listing_check"] = d_obj["base"]["dual_listing_check"]
        runway = (d_obj.get("cash_runway") or (d_obj.get("rnpv") or {})).get("runway_years")
        if runway is None:
            runway = (d_obj.get("rnpv") or {}).get("cash_runway_years")
        if runway is not None:
            defaults["cash_runway_years"] = float(runway)
    if m_obj is not None:
        defaults["evidence_derivation"] = derive_rating_from_evidence(m_obj, d_obj)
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
        "--veto-severity",
        choices=["minor", "major"],
        default="minor",
        help="一票否决严重度（major 会把 K/M 强制降档为 D）",
    )
    parser.add_argument("--kline", default=None, help="可选：kline.json 路径（自动计算 MA20/MA60 动量分与波动率自适应作废阈值）")
    parser.add_argument("--use-anchor", action="store_true", help="强制启用 fair_value_anchor 作为赔率主锚（v4.0 默认开启）")
    parser.add_argument("--skip-red-team", action="store_true", help="显式跳过 Phase 2.5 独立反方审查（置信度自动封顶 medium）")
    parser.add_argument("--ledger", default=None, help="可选：全局评级台账 CSV 路径（按日期+代码+版本幂等更新）")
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
        help="当已提供 --dcf 且手动覆写 --upside-pct / --support-downside-pct / --company / --size 时必填（≥6 字理由）",
    )
    parser.add_argument(
        "--d-override-rationale",
        dest="d_override_rationale",
        default=None,
        help="显式豁免 severe_overvalued / severe_asymmetry 强降 D 护栏时的专用理由（≥6 字，与数值/轴覆写隔离）",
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
        defaults = load_optional_defaults(args.model, args.dcf, use_anchor=bool(args.use_anchor))
        dims = parse_resonance_dims(args.resonance_dims) if args.resonance_dims else None
        kline_metrics = compute_kline_metrics(args.kline) if args.kline else None

        override_records: List[Dict[str, Any]] = []
        ov_rat = str(args.override_rationale or "").strip()

        # v4.0: rating_evidence 客观推导交叉反查（不一致且缺覆写理由直接 exit 2）
        ev_der = defaults.get("evidence_derivation")
        if isinstance(ev_der, dict):
            dc = ev_der.get("derived_company")
            ds = ev_der.get("derived_size")
            if dc and args.company.strip().upper() != dc:
                if len(ov_rat) < 6:
                    raise ValueError(
                        f"rating_evidence 客观推导公司轴为 {dc}，与命令行 --company {args.company} 不一致（须附 ≥6 字 --override-rationale）"
                    )
                override_records.append({"field": "company", "derived": dc, "used": args.company.strip().upper(), "rationale": ov_rat})
            if ds is not None and int(args.size) != int(ds):
                if len(ov_rat) < 6:
                    raise ValueError(
                        f"rating_evidence 客观推导数字轴为 {ds}，与命令行 --size {args.size} 不一致（须附 ≥6 字 --override-rationale）"
                    )
                override_records.append({"field": "size", "derived": int(ds), "used": int(args.size), "rationale": ov_rat})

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
                "anchor_source": defaults.get("anchor_source"),
                "anchor_switched": bool(defaults.get("anchor_switched", False)),
                "method_divergence_pct": defaults.get("method_divergence_pct"),
            }
            if args.dcf
            else None
        )

        # v4.0: 若提供 --kline 且未显式指定 momentum，自动注入动量与估值偏离分
        if dims is None and kline_metrics is not None and args.resonance_score is None:
            auto_val = _auto_valuation_dim_from_upside(eff_upside)
            dims = {
                "valuation": auto_val if auto_val is not None else 0.5,
                "sector": 0.5,
                "catalyst": 1.0 if args.catalyst_ok else 0.0,
                "momentum": float(kline_metrics["momentum_score"]),
            }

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
            veto_severity=args.veto_severity,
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
            kline_metrics=kline_metrics,
            evidence_derivation=ev_der,
            governance_summary=defaults.get("governance_summary"),
            terminal_fade_check=defaults.get("terminal_fade_check"),
            stress_checks=defaults.get("stress_checks"),
            secondary_listing_check=defaults.get("secondary_listing_check"),
            skip_red_team=bool(args.skip_red_team),
            override_rationale=ov_rat,
            d_override_rationale=args.d_override_rationale,
        )
        if args.ledger:
            upsert_ratings_ledger(args.ledger, res, defaults.get("_dcf_obj"))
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
