#!/usr/bin/env python3
"""
三维股票评级体系 · 业务驱动估值引擎 v4.0 (dcf_engine.py)

纯 Python 3.9+ 标准库实现，零外部依赖。100% 向下兼容 v1 / v2 / v3.x / v4.0 model.json。

核心能力（覆盖 8 大行业原型 × 4 种估值引擎）：
  1. 统一估值方法路由 (valuation_method) 与原型合法性白名单校验：
     - dcf             : 5 类经营原型（周期供需 / 资源矿产 / 消费连锁 / 互联网平台 / 硬科技制造）
     - residual_income : 金融行业（银行 / 保险 / 券商）→ 委托 alt_valuations.run_residual_income
     - rnpv            : 创新药管线（Biotech / Pharma）→ 委托 alt_valuations.run_rnpv
     - sotp            : 综合集团 / 地产开发 RNAV → 委托 alt_valuations.run_sotp
  2. 行业与供需/TAM 驱动层 (industry_model)：
     - 支持需求侧分环节自下而上测算（values / base_cagr / driver_product / residual / linear_ramp）
     - 周期/资源原型支持存量产能 + 扩产爬坡 + 供需缺口 + 价格指数传导；非周期原型须配实际行业数据与外部锚点/结构化口径
     - 按年份精确映射输出至分部模型（不再依赖数组位置对齐）
  3. 分部业务驱动拆解 (segments，8 种结构化驱动 + 尾部 growth)：
     - volume_price        : 量 × 价 × 换算系数
     - index_index         : 基数 × 量指数 × 价指数（可直连 industry_model 价格指数）
     - capacity_util_price : 产能 × 利用率 × 单价 × 换算系数
     - tam_share           : 行业 TAM/需求 × 市占率 × 可选单价/TakeRate × 换算系数
     - driver_product      : 多因子绝对值乘积（Π factor_i × scale_factor ÷ divisor）
     - factor_growth       : 多因子复合增速（须 ≥2 个有效因子）
     - store_rollforward   : 消费原生开闭店滚动（含 closure_maturity、new_store_sales_ratio 有效门店与非法闭店拦截）
     - user_funnel         : 互联网原生用户漏斗与流水递延确认（含 base_deferred_months_remaining、负递延拦截与 delta_deferred_revenue）
     - growth              : 单一增速（仅限尾部小分部或向下兼容 v1）
  4. 完整自下而上利润表 (Bottom-Up P&L) + 资产滚动 D&A + 余额法 ΔNWC + 年中过渡期 stub_fraction + A+H 合并市值 WACC
  5. 终值稳态校验 + 方法分歧警示 + 真实业务驱动情景 + 现价隐含预期 + 一致预期偏差与 YTD 桥接 + L0 硬门禁（--strict-rigor）。
"""

import argparse
import json
import math
import os
import re
import sys
from typing import Any, Dict, List, Optional, Set, Tuple


STRUCTURED_DRIVER_TYPES = {
    "volume_price",
    "index_index",
    "capacity_util_price",
    "tam_share",
    "driver_product",
    "factor_growth",
    "store_rollforward",
    "user_funnel",
    "composite_streams",
}

SOURCE_STANDARD_CATEGORIES = (
    "公告/财报",
    "电话会/指引",
    "行业数据",
    "竞品/同业",
    "卖方/券商",
)


def _classify_source_category(raw_cat: str, name: str = "") -> str:
    """将来源标签/名称归入 5 大标准投研信源类别（优先显式 category，短英文词使用词边界匹配防误判）。"""
    txt = f"{raw_cat} {name}".lower()
    if any(k in txt for k in ("电话会", "业绩会", "调研纪要", "指引", "earnings call", "transcript", "management", "guidance")):
        return "电话会/指引"
    if any(k in txt for k in ("竞品", "同业", "可比", "对手", "peer", "head-to-head", "clinicaltrials")) or re.search(r"\b(comps?|competitors?)\b", txt):
        return "竞品/同业"
    if any(k in txt for k in ("行业", "大盘", "流行病学", "统计局", "协会", "癌症中心", "globocan", "idc", "gartner", "规模")) or re.search(r"\btam\b", txt):
        return "行业数据"
    if any(k in txt for k in ("卖方", "券商", "研报", "点评", "一致预期", "目标价", "高盛", "花旗", "摩根", "瑞银", "ubs", "野村", "杰富瑞", "汇丰", "巴克莱", "东吴", "中金", "中信")):
        return "卖方/券商"
    if any(k in txt for k in ("披露", "公告", "年报", "中报", "季报", "财报", "港交所", "hkex", "10-k", "10-q", "20-f", "ifrs", "股本", "月报", "资产负债表", "行情")) or re.search(r"\bsec\b", txt):
        return "公告/财报"
    return raw_cat.strip("[] ") if raw_cat.strip("[] ") else "其他"


def normalize_sources(m: Dict[str, Any]) -> List[Dict[str, Any]]:
    """统一归一化 sources[]（兼容 name/title、category/tag/type、url/link/ref）。"""
    out: List[Dict[str, Any]] = []
    for idx, src in enumerate(m.get("sources") or []):
        if isinstance(src, str):
            txt = src.strip()
            if not txt:
                continue
            out.append({
                "id": f"S{idx + 1}",
                "category": _classify_source_category("", txt),
                "raw_category": "",
                "name": txt,
                "date": "",
                "url": "",
            })
            continue
        if not isinstance(src, dict):
            continue
        sid = str(src.get("id") or f"S{idx + 1}").strip()
        raw_cat = str(src.get("category") or src.get("tag") or src.get("type") or "").strip()
        name = str(src.get("name") or src.get("title") or "").strip()
        date_s = str(src.get("date") or "").strip()
        url_s = str(src.get("url") or src.get("link") or src.get("ref") or "").strip()
        std_cat = _classify_source_category(raw_cat, name)
        out.append({
            "id": sid,
            "category": std_cat,
            "raw_category": raw_cat or std_cat,
            "name": name,
            "date": date_s,
            "url": url_s,
        })
    return out


def normalize_consensus_years(m: Dict[str, Any]) -> Tuple[str, List[Dict[str, Any]]]:
    """统一归一化 consensus（兼容 years/items、attributable_net_income/net_income、source_note/source 及口径对齐字段）。"""
    cons = m.get("consensus")
    if not cons or not isinstance(cons, dict):
        return "", []
    src_note = str(cons.get("source_note") or cons.get("source") or "").strip()
    top_model_basis = str(cons.get("model_basis") or "IFRS").strip()
    top_cons_basis = str(cons.get("consensus_basis") or "").strip()
    raw_rows = cons.get("years") if isinstance(cons.get("years"), list) else (cons.get("items") if isinstance(cons.get("items"), list) else [])
    norm_rows: List[Dict[str, Any]] = []
    for item in raw_rows:
        if not isinstance(item, dict) or item.get("year") is None:
            continue
        try:
            yr = int(item["year"])
        except (TypeError, ValueError):
            continue
        ni_val = item.get("attributable_net_income")
        if ni_val is None:
            ni_val = item.get("net_income")
        norm_rows.append({
            "year": yr,
            "revenue": item.get("revenue"),
            "attributable_net_income": ni_val,
            "ni_low": item.get("ni_low"),
            "ni_high": item.get("ni_high"),
            "eps": item.get("eps"),
            "note": str(item.get("note") or ""),
            "basis_alignment": str(item.get("basis_alignment") or "").strip().lower(),
            "sbc_addback": item.get("sbc_addback"),
            "model_adjusted_ni": item.get("model_adjusted_ni"),
            "comparison_basis": str(item.get("comparison_basis") or "").strip(),
            "model_basis": top_model_basis,
            "consensus_basis": str(item.get("consensus_basis") or top_cons_basis).strip(),
        })
    return src_note, norm_rows


def normalize_ytd_bridge(m: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """统一归一化 ytd_bridge（兼容 actual_revenue/ytd_revenue、actual_gp/ytd_gp、actual_ni/ytd_net_income）。"""
    yb = m.get("ytd_bridge")
    if not yb or not isinstance(yb, dict):
        return None
    period = str(yb.get("period") or "").strip()
    yr = yb.get("year")
    if yr is None and len(period) >= 4 and period[:4].isdigit():
        yr = int(period[:4])
    elif yr is not None:
        try:
            yr = int(yr)
        except (TypeError, ValueError):
            yr = None
    act_rev = yb.get("actual_revenue") if yb.get("actual_revenue") is not None else yb.get("ytd_revenue")
    act_gp = yb.get("actual_gp") if yb.get("actual_gp") is not None else yb.get("ytd_gp")
    act_ni = yb.get("actual_ni") if yb.get("actual_ni") is not None else yb.get("ytd_net_income")
    fy_tgt_rev = yb.get("full_year_target_revenue")
    fy_tgt_ni = yb.get("full_year_target_ni") if yb.get("full_year_target_ni") is not None else yb.get("full_year_target_net_income")
    return {
        "year": yr,
        "period": period,
        "actual_revenue": act_rev,
        "actual_gp": act_gp,
        "actual_ni": act_ni,
        "full_year_target_revenue": fy_tgt_rev,
        "full_year_target_ni": fy_tgt_ni,
        "implied_rem_revenue": yb.get("implied_rem_revenue"),
        "implied_rem_ni": yb.get("implied_rem_ni"),
        "note": str(yb.get("note") or ""),
    }


def _detect_pipeline_blobs(pipelines: List[Dict[str, Any]], rnpv_by_name: Optional[Dict[str, float]] = None, total_rnpv: float = 0.0) -> List[str]:
    """Biotech 反打包检查：识别把多个药物/适应症粗暴塞入一行且占比 >10% 的打包管线。"""
    blob_keywords = ("二梯队", "组合", "合计", "其它管线", "其他管线", "打包")
    warns: List[str] = []
    for p in pipelines or []:
        pname = str(p.get("name") or "")
        slash_cnt = pname.count("/")
        has_kw = any(kw in pname for kw in blob_keywords)
        if slash_cnt >= 2 or has_kw:
            p_val = (rnpv_by_name or {}).get(pname, 0.0)
            share_pct = (p_val / total_rnpv * 100.0) if total_rnpv > 0 else 0.0
            if share_pct > 10.0 or (rnpv_by_name is None and has_kw):
                warns.append(
                    f"管线「{pname}」疑似多药/二梯队打包行（占比 {share_pct:.1f}%），建议按单药/适应症拆分或补充 pipeline_catalog 逐药台账。"
                )
    return warns


_BROKERAGE_NAMES_FOR_HYGIENE = (
    "高盛", "花旗", "摩根", "瑞银", "ubs", "野村", "杰富瑞", "汇丰",
    "巴克莱", "德银", "中金", "中信", "东吴", "华泰", "美银", "瑞信",
)

MANDATORY_SOURCE_CATEGORIES = ("公告/财报", "行业数据", "竞品/同业")


def parse_schema_version_tuple(m: Dict[str, Any]) -> Tuple[int, int]:
    """安全解析 schema_version 为 (major, minor) 元组。"""
    raw = str(m.get("schema_version") or "1.0").strip().lstrip("vV")
    parts = raw.split(".")
    try:
        major = int(parts[0])
        minor = int(parts[1]) if len(parts) > 1 and parts[1].isdigit() else 0
        return major, minor
    except (ValueError, IndexError):
        return (1, 0)


def is_depth_gate_active(m: Dict[str, Any], strict_depth: bool = False) -> bool:
    """判定是否启用 v3.3 R7 研究深度硬门禁。"""
    if strict_depth:
        return True
    return parse_schema_version_tuple(m) >= (3, 3)


def is_variant_gate_active(m: Dict[str, Any], strict_variant: bool = False) -> bool:
    """判定是否启用 v3.6 R8 预期差门禁与 R5 同口径强校验。"""
    if strict_variant:
        return True
    return parse_schema_version_tuple(m) >= (3, 6)


_NON_IFRS_HINT_RE = ("non-ifrs", "non-gaap", "经调整", "adjusted", "sbc")


def compute_earnings_quality(m: Dict[str, Any]) -> Dict[str, Any]:
    """基于 historical 自动执行轻量盈利质量体检（Q1 现金含金量 / Q2 自由现金流 / Q3 Non-GAAP 调整幅度）。"""
    hist = m.get("historical")
    if not isinstance(hist, dict) or not hist:
        return {"available": False, "flag_count": 0, "checks": []}

    years = hist.get("years") or []
    ocfs = hist.get("ocf") or []
    capexs = hist.get("capex") or []
    nis = hist.get("net_income") or []
    ng_nis = hist.get("non_gaap_net_income") or []

    checks: List[Dict[str, Any]] = []
    warn_or_red = 0

    # Q1: 近 3 年累计 OCF / 归母净利
    pairs_on = [
        (float(o), float(n), str(y))
        for y, o, n in zip(years[-3:], ocfs[-3:], nis[-3:])
        if _is_numeric(o) and _is_numeric(n)
    ] if (ocfs and nis) else []
    if pairs_on:
        sum_ocf = sum(x[0] for x in pairs_on)
        sum_ni = sum(x[1] for x in pairs_on)
        span_lbl = f"{pairs_on[0][2]}–{pairs_on[-1][2]}" if len(pairs_on) >= 2 else pairs_on[0][2]
        if sum_ni > 0:
            ratio = sum_ocf / sum_ni
            if ratio >= 1.0:
                lvl, status = "ok", "现金含金量高"
            elif ratio >= 0.80:
                lvl, status = "warn", "现金转换一般"
                warn_or_red += 1
            else:
                lvl, status = "no", "现金含金量偏弱"
                warn_or_red += 1
            checks.append({
                "id": "Q1",
                "metric": f"近{len(pairs_on)}年累计 OCF / 归母净利 ({span_lbl})",
                "value": f"{ratio:.2f}x",
                "threshold": "≥ 0.80x",
                "level": lvl,
                "status": status,
                "note": f"累计 OCF {sum_ocf:,.1f} / 累计净利 {sum_ni:,.1f}",
            })
        else:
            warn_or_red += 1
            checks.append({
                "id": "Q1",
                "metric": f"近{len(pairs_on)}年累计 OCF / 归母净利 ({span_lbl})",
                "value": "净利非正",
                "threshold": "≥ 0.80x",
                "level": "warn",
                "status": "亏损期需盯现金流",
                "note": f"累计 OCF {sum_ocf:,.1f} / 累计净利 {sum_ni:,.1f}",
            })

    # Q2: 近 3 年累计 FCF 与最新一年 FCF
    pairs_oc = [
        (float(o), float(c), str(y))
        for y, o, c in zip(years[-3:], ocfs[-3:], capexs[-3:])
        if _is_numeric(o) and _is_numeric(c)
    ] if (ocfs and capexs) else []
    if pairs_oc:
        fcf_vals = [o - c for o, c, _ in pairs_oc]
        sum_fcf = sum(fcf_vals)
        last_fcf = fcf_vals[-1]
        if last_fcf >= 0 and sum_fcf >= 0:
            lvl, status = "ok", "正向自造血"
        elif sum_fcf >= 0:
            lvl, status = "warn", "当期转负/扩产期"
            warn_or_red += 1
        else:
            lvl, status = "no", "持续自由现金流为负"
            warn_or_red += 1
        checks.append({
            "id": "Q2",
            "metric": f"自由现金流 FCF（最新 {pairs_oc[-1][2]} / 近{len(pairs_oc)}年累计）",
            "value": f"{last_fcf:,.1f} / 累计 {sum_fcf:,.1f}",
            "threshold": "FCF ≥ 0",
            "level": lvl,
            "status": status,
            "note": "FCF = 经营现金流 OCF − 资本开支 CapEx",
        })

    # Q3: Non-IFRS / Non-GAAP 调整幅度（如披露）
    if ng_nis and nis:
        last_pair = None
        for y, n, ng in zip(years, nis, ng_nis):
            if _is_numeric(n) and _is_numeric(ng) and abs(float(n)) > 1e-6:
                last_pair = (str(y), float(n), float(ng))
        if last_pair is not None:
            yr_l, ni_l, ng_l = last_pair
            adj_pct = (ng_l - ni_l) / abs(ni_l) * 100.0
            if abs(adj_pct) > 30.0:
                lvl, status = "warn", "调整项占比高（需严防口径混淆）"
                warn_or_red += 1
            else:
                lvl, status = "ok", "调整幅度可控"
            checks.append({
                "id": "Q3",
                "metric": f"Non-IFRS/GAAP 调整幅度 ({yr_l})",
                "value": f"{adj_pct:+.1f}%",
                "threshold": "|调整| ≤ 30%",
                "level": lvl,
                "status": status,
                "note": f"Non-IFRS {ng_l:,.1f} vs 报表净利 {ni_l:,.1f}（估值严禁将 SBC 加回 UFCF）",
            })

    return {
        "available": bool(checks),
        "flag_count": warn_or_red,
        "checks": checks,
    }


def evaluate_governance_scorecard(m: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """D2=A: 治理评分卡评估与净现金折价联动（≤6分 30% / 7–11分 10% / ≥12分 0%，支持带理由覆写）。"""
    gs = m.get("governance_scorecard")
    if not isinstance(gs, dict) or not gs:
        return None
    items = gs.get("items")
    if isinstance(items, list) and items:
        total_score = sum(
            float(it.get("score", 0.0)) for it in items if isinstance(it, dict) and _is_numeric(it.get("score"))
        )
    elif _is_numeric(gs.get("total_score")):
        total_score = float(gs["total_score"])
    else:
        return None

    total_int = int(round(total_score)) if abs(total_score - round(total_score)) < 1e-6 else total_score
    if total_score <= 6.0:
        tier, derived_haircut, comp_cap, conf_cap = "weak", 0.30, "A", "medium"
    elif total_score < 12.0:
        tier, derived_haircut, comp_cap, conf_cap = "neutral", 0.10, None, None
    else:
        tier, derived_haircut, comp_cap, conf_cap = "strong", 0.0, None, None

    ov_raw = gs.get("cash_haircut_override")
    ov_rat = str(gs.get("override_rationale") or "").strip()
    effective_haircut = derived_haircut
    overridden = False
    if _is_numeric(ov_raw):
        ov_val = float(ov_raw)
        if not (0.0 <= ov_val <= 0.50):
            raise ValueError(f"governance_scorecard.cash_haircut_override 须在 [0.0, 0.50] 之间，收到: {ov_val}")
        if len(ov_rat) < 6:
            raise ValueError("governance_scorecard.cash_haircut_override 须附不少于 6 字的 override_rationale")
        effective_haircut = ov_val
        overridden = True

    return {
        "total_score": total_int,
        "tier": tier,
        "derived_cash_haircut_pct": round(derived_haircut, 4),
        "cash_haircut_override": round(float(ov_raw), 4) if _is_numeric(ov_raw) else None,
        "effective_cash_haircut_pct": round(effective_haircut, 4),
        "overridden": overridden,
        "override_rationale": ov_rat,
        "company_cap": comp_cap,
        "confidence_cap": conf_cap,
    }


def _percentile_inc(values: List[float], p: float) -> Optional[float]:
    """线性插值百分位（与 Excel PERCENTILE.INC 完全一致）。"""
    clean = sorted(float(x) for x in values if _is_numeric(x))
    if not clean:
        return None
    if len(clean) == 1:
        return clean[0]
    k = (len(clean) - 1) * float(p)
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return clean[int(k)]
    return clean[int(f)] + (clean[int(c)] - clean[int(f)]) * (k - f)


def compute_fair_value_anchor(res: Dict[str, Any], m: Dict[str, Any]) -> Dict[str, Any]:
    """D1=A: 双方法分歧 >25% 或 M2 为恒等校验时，自动切回主估值 M1（PGM/RI/rNPV/SOTP），否则取双方法均值。"""
    cur_price = float(m.get("current_price") or 0.0)
    div_pct = res.get("method_divergence_pct")
    m2_is_id = bool(res.get("m2_is_identity_check", False))
    weighted = res.get("weighted") if isinstance(res.get("weighted"), dict) else None
    base = res.get("base") or {}
    val_rng = res.get("valuation_range") or {}

    if weighted and weighted.get("weighted_mid") is not None and weighted.get("weighted_pgm") is not None:
        m1_val = float(weighted["weighted_pgm"])
        mid_val = float(weighted["weighted_mid"])
        m1_key = "weighted_pgm"
        mid_key = "weighted_mid"
    else:
        m1_val = float((base.get("pgm") or {}).get("value_per_share") or 0.0)
        mid_val = float(val_rng.get("base_mid") or m1_val)
        m1_key = "base_pgm"
        mid_key = "base_mid"

    if m2_is_id:
        anchor_source = m1_key
        anchor_val = m1_val
        switched = True
        reason = "方法2为数学恒等检验项，自动采用主估值 M1 作为唯一评级锚"
    elif div_pct is not None and float(div_pct) > 25.0:
        anchor_source = m1_key
        anchor_val = m1_val
        switched = True
        reason = f"双方法分歧 {float(div_pct):.2f}% > 25%，自动切回主估值 M1（PGM）防止辅方法拉偏评级"
    else:
        anchor_source = mid_key
        anchor_val = mid_val
        switched = False
        reason = ""

    upside_pct = round((anchor_val / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None
    return {
        "policy": "primary_m1_on_high_divergence",
        "anchor_source": anchor_source,
        "value": round(anchor_val, 4),
        "upside_vs_current_pct": upside_pct,
        "method_divergence_pct": div_pct,
        "switched": switched,
        "switched_reason": reason,
        "deviation_vs_anchor": deviation_assessment(cur_price, anchor_val) if cur_price > 0 and anchor_val > 0 else None,
    }


def compute_trading_comps_band(
    m: Dict[str, Any],
    res: Dict[str, Any],
    anchor_val: Optional[float] = None,
) -> Optional[Dict[str, Any]]:
    """v4.0 可比公司同业分位区间带（第三支柱：仅作合理边界，绝不与 DCF 机械加权平均）。"""
    tc = m.get("trading_comps")
    if not isinstance(tc, dict) or not tc:
        return None
    peers = tc.get("peers")
    if not isinstance(peers, list) or not peers:
        return None
    basis = str(tc.get("basis") or "ev_ebit_ntm").strip().lower()
    mult_vals = [float(p[basis]) for p in peers if isinstance(p, dict) and _is_numeric(p.get(basis)) and float(p[basis]) > 0]
    if len(mult_vals) < 3:
        return None

    p10 = _percentile_inc(mult_vals, 0.10)
    p25 = _percentile_inc(mult_vals, 0.25)
    med = _percentile_inc(mult_vals, 0.50)
    p75 = _percentile_inc(mult_vals, 0.75)
    p90 = _percentile_inc(mult_vals, 0.90)

    # 确定目标公司 NTM 指标值（优先显式传入 metric_value，否则取首年非过渡预测）
    metric_val: Optional[float] = float(tc["metric_value"]) if _is_numeric(tc.get("metric_value")) else None
    if metric_val is None:
        projs = (res.get("base") or {}).get("projections") or []
        p_idx = 1 if (bool(m.get("base_is_transition")) and len(projs) > 1) else 0
        p0 = projs[p_idx] if projs else {}
        if basis == "ev_ebit_ntm":
            metric_val = float(p0["ebit"]) if _is_numeric(p0.get("ebit")) else None
        elif basis == "ev_ebitda_ntm":
            metric_val = float(p0["ebitda"]) if _is_numeric(p0.get("ebitda")) else None
        elif basis == "pe_ntm":
            metric_val = float(p0["attributable_net_income"]) if _is_numeric(p0.get("attributable_net_income")) else None
        elif basis == "pb_mrq":
            fin = res.get("financials") or {}
            bv0 = fin.get("bvps_current")
            if _is_numeric(bv0):
                shares_t = float(m.get("shares") or 1.0)
                metric_val = float(bv0) * shares_t

    shares = float(m.get("shares") or 0.0)
    fx_rate = float(m.get("fx_rate") or 1.0)
    net_debt = float(res.get("net_debt") or 0.0)
    minority = float(res.get("minority") or 0.0)
    is_ev_basis = basis.startswith("ev_")

    def _to_vps(mult: Optional[float]) -> Optional[float]:
        if mult is None or metric_val is None or shares <= 0 or fx_rate <= 0:
            return None
        if is_ev_basis:
            eq_v = mult * metric_val - net_debt - minority
        else:
            eq_v = mult * metric_val
        return round((eq_v / shares) / fx_rate, 4)

    vps_p10 = _to_vps(p10)
    vps_p25 = _to_vps(p25)
    vps_med = _to_vps(med)
    vps_p75 = _to_vps(p75)
    vps_p90 = _to_vps(p90)

    dcf_pos: Optional[str] = None
    ref_v = anchor_val if anchor_val is not None else (res.get("valuation_range") or {}).get("base_mid")
    if ref_v is not None and vps_p10 is not None and vps_p90 is not None:
        rv = float(ref_v)
        if rv < vps_p10:
            dcf_pos = "below_p10"
        elif vps_p25 is not None and rv < vps_p25:
            dcf_pos = "p10_p25"
        elif vps_p75 is not None and rv <= vps_p75:
            dcf_pos = "p25_p75"
        elif rv <= vps_p90:
            dcf_pos = "p75_p90"
        else:
            dcf_pos = "above_p90"

    return {
        "role": "sanity_band",
        "basis": basis,
        "peer_count": len(mult_vals),
        "metric_value": round(metric_val, 2) if metric_val is not None else None,
        "p10": round(p10, 4) if p10 is not None else None,
        "p25": round(p25, 4) if p25 is not None else None,
        "median": round(med, 4) if med is not None else None,
        "p75": round(p75, 4) if p75 is not None else None,
        "p90": round(p90, 4) if p90 is not None else None,
        "implied_vps_p10": vps_p10,
        "implied_vps_p25": vps_p25,
        "implied_vps_median": vps_med,
        "implied_vps_p75": vps_p75,
        "implied_vps_p90": vps_p90,
        "dcf_position": dcf_pos,
    }


def compute_terminal_fade_check(
    m: Dict[str, Any],
    cap_info: Dict[str, Any],
    base_res: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    """v4.0 fade_years 两阶段衰减终值对照（TV/EV > 75% 或显式配置 fade_years>0 时触发）。"""
    tv_share_std = float((base_res.get("pgm") or {}).get("terminal_value_share_of_ev") or 0.0)
    explicit_fade = int(m.get("fade_years") or 0)
    if explicit_fade <= 0 and tv_share_std <= 0.75:
        return None
    fade_n = explicit_fade if explicit_fade > 0 else 5
    projs = base_res.get("projections") or []
    if len(projs) < 1:
        return None

    eff_wacc = float((base_res.get("assumptions_used") or {}).get("wacc") or cap_info["wacc"])
    term_g = float((base_res.get("assumptions_used") or {}).get("terminal_growth") or m.get("terminal_growth") or 0.025)
    if eff_wacc <= term_g + 1e-6:
        return None

    last_p = projs[-1]
    prev_p = projs[-2] if len(projs) >= 2 else None
    last_nopat = float(base_res.get("_last_proj_raw", {}).get("nopat") or last_p.get("nopat") or 0.0)
    last_ufcf = float(base_res.get("_ufcf_series_raw", [last_p.get("ufcf") or 0.0])[-1])
    if last_nopat <= 0:
        return None

    if prev_p and _is_numeric(prev_p.get("nopat")) and float(prev_p["nopat"]) > 0:
        g_last = max(term_g, min(0.30, last_nopat / float(prev_p["nopat"]) - 1.0))
    elif prev_p and _is_numeric(prev_p.get("revenue")) and float(prev_p["revenue"]) > 0 and _is_numeric(last_p.get("revenue")):
        g_last = max(term_g, min(0.30, float(last_p["revenue"]) / float(prev_p["revenue"]) - 1.0))
    else:
        g_last = term_g

    last_conv = max(0.0, min(1.5, last_ufcf / last_nopat))
    tr_raw = m.get("terminal_ronic")
    steady_ronic = float(tr_raw) if (_is_numeric(tr_raw) and float(tr_raw) > term_g) else eff_wacc
    steady_conv = max(0.0, min(1.0, 1.0 - term_g / steady_ronic))

    n_disc_base = float(base_res.get("discount_periods") or len(projs))
    pv_exp_std = float(base_res.get("_pv_explicit_raw") or base_res.get("pv_explicit_fcf") or 0.0)
    pv_fade = 0.0
    nopat_cur = last_nopat
    ufcf_cur = last_ufcf
    for k in range(1, fade_n + 1):
        frac = float(k) / float(fade_n)
        g_k = g_last + (term_g - g_last) * frac
        conv_k = last_conv + (steady_conv - last_conv) * frac
        nopat_cur = nopat_cur * (1.0 + g_k)
        ufcf_cur = nopat_cur * conv_k
        pv_fade += ufcf_cur / ((1.0 + eff_wacc) ** (n_disc_base + k))

    tv_fade = ufcf_cur * (1.0 + term_g) / (eff_wacc - term_g)
    pv_tv_fade = tv_fade / ((1.0 + eff_wacc) ** (n_disc_base + fade_n))
    ev_fade = pv_exp_std + pv_fade + pv_tv_fade
    eq_fade = ev_fade - float(cap_info["net_debt"]) - float(cap_info["minority"])
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    cur_px = float(m.get("current_price") or 0.0)
    vps_fade = (eq_fade / shares) / fx_rate
    vps_std = float((base_res.get("pgm") or {}).get("value_per_share") or 0.0)
    tv_share_fade = (pv_tv_fade / ev_fade) if abs(ev_fade) > 1e-9 else 0.0
    diff_pct = ((vps_fade / vps_std - 1.0) * 100.0) if abs(vps_std) > 1e-9 else None
    up_fade = ((vps_fade / cur_px - 1.0) * 100.0) if cur_px > 0 else None

    if tv_share_std > 0.85:
        tier = "extreme"
    elif tv_share_std > 0.75:
        tier = "elevated"
    else:
        tier = "normal"

    return {
        "fade_years_used": fade_n,
        "tv_share_standard": round(tv_share_std, 4),
        "tv_share_fade": round(tv_share_fade, 4),
        "vps_standard": round(vps_std, 4),
        "vps_fade": round(vps_fade, 4),
        "fade_diff_pct": round(diff_pct, 2) if diff_pct is not None else None,
        "fade_upside_vs_current_pct": round(up_fade, 2) if up_fade is not None else None,
        "high_tv_tier": tier,
    }


def evaluate_variant_perception(
    m: Dict[str, Any],
    wacc: float,
    reverse_implied: Optional[Dict[str, Any]],
    scenarios_out: List[Dict[str, Any]],
    weighted_summary: Optional[Dict[str, Any]],
    valid_source_ids: Set[str],
    base_mid: Optional[float] = None,
    method: str = "dcf",
    res_extra: Optional[Dict[str, Any]] = None,
    comps_band: Optional[Dict[str, Any]] = None,
    anchor_val: Optional[float] = None,
) -> Dict[str, Any]:
    """评估极端偏离触发条件并校验 variant_perception 预期差闭环（R8 门禁 · 全四大估值引擎统一）。"""
    trigger_reasons: List[str] = []

    # 触发条件 1：悲观/压力情景高于现价
    bear_above_price = False
    for sc in scenarios_out or []:
        sname = str(sc.get("name") or "")
        if any(k in sname for k in ("悲观", "压力", "熊", "Bear", "bear")):
            up = sc.get("upside_vs_current_pct")
            if up is not None and float(up) > 0.0:
                bear_above_price = True
                trigger_reasons.append(f"悲观情景估值高于现价（+{float(up):.1f}%）")
            break

    # 触发条件 2：内部主估值中枢高于全部或低于全部卖方目标价（需 ≥3 家有效目标价）
    primary_mid = anchor_val if anchor_val is not None else (weighted_summary or {}).get("weighted_mid")
    if primary_mid is None:
        primary_mid = base_mid
    brokers = (m.get("consensus") or {}).get("broker_forecasts") or []
    tp_vals: List[float] = []
    for bf in brokers:
        if isinstance(bf, dict) and _is_numeric(bf.get("target_price")):
            tp = float(bf["target_price"])
            if tp > 0:
                tp_vals.append(tp)
    outside_brokers = False
    if primary_mid is not None and len(tp_vals) >= 3:
        tp_min, tp_max = min(tp_vals), max(tp_vals)
        if float(primary_mid) > tp_max:
            outside_brokers = True
            trigger_reasons.append(
                f"内部估值中枢 {float(primary_mid):.2f} 高于全部 {len(tp_vals)} 家卖方最高目标价 {tp_max:.2f}"
            )
        elif float(primary_mid) < tp_min:
            outside_brokers = True
            trigger_reasons.append(
                f"内部估值中枢 {float(primary_mid):.2f} 低于全部 {len(tp_vals)} 家卖方最低目标价 {tp_min:.2f}"
            )

    # 触发条件 3：隐含折现率 / 控股折价极端偏离（全 4 引擎适配）
    wacc_gap_triggered = False
    rev_imp = reverse_implied or {}
    if method == "residual_income":
        imp_re = rev_imp.get("implied_re")
        if _is_numeric(imp_re) and abs(float(imp_re) - float(wacc)) > 0.10:
            wacc_gap_triggered = True
            trigger_reasons.append(
                f"现价隐含股权成本 re {float(imp_re)*100:.1f}% 与模型 re {float(wacc)*100:.1f}% 偏离超过 10pct"
            )
    elif method == "sotp":
        imp_hd = rev_imp.get("implied_holding_discount")
        mod_hd = (res_extra or {}).get("holding_discount")
        if _is_numeric(imp_hd) and _is_numeric(mod_hd) and abs(float(imp_hd) - float(mod_hd)) > 0.15:
            wacc_gap_triggered = True
            trigger_reasons.append(
                f"现价隐含控股折价 {float(imp_hd)*100:.1f}% 与模型折价 {float(mod_hd)*100:.1f}% 偏离超过 15pct"
            )
    else:
        imp_wacc = rev_imp.get("implied_wacc")
        if _is_numeric(imp_wacc) and abs(float(imp_wacc) - float(wacc)) > 0.10:
            wacc_gap_triggered = True
            trigger_reasons.append(
                f"现价隐含 WACC {float(imp_wacc)*100:.1f}% 与模型 WACC {float(wacc)*100:.1f}% 偏离超过 10pct"
            )

    # 触发条件 4（v4.0 可选）：落在同业 P10–P90 区间外
    outside_comps = False
    if isinstance(comps_band, dict) and comps_band.get("dcf_position") in ("below_p10", "above_p90"):
        outside_comps = True
        pos_lbl = "低于同业 P10" if comps_band["dcf_position"] == "below_p10" else "高于同业 P90"
        trigger_reasons.append(f"内部主估值锚{pos_lbl}（basis={comps_band.get('basis', '')}）")

    triggered = bear_above_price or outside_brokers or wacc_gap_triggered or outside_comps
    vp = m.get("variant_perception")
    missing_items: List[str] = []

    if not triggered:
        return {
            "id": "R8",
            "name": "极端偏离预期差闭环（Variant Perception）",
            "triggered": False,
            "pass": True,
            "passed": True,
            "bear_above_price": bear_above_price,
            "outside_brokers": outside_brokers,
            "wacc_gap_triggered": wacc_gap_triggered,
            "outside_comps": outside_comps,
            "trigger_reasons": [],
            "missing_items": [],
            "detail": "未触发极端偏离阈值（无需强制预期差答辩）",
            "data": vp if isinstance(vp, dict) else None,
        }

    # 触发时强制校验 variant_perception 内容完整度
    if not isinstance(vp, dict) or not vp:
        missing_items.append("缺少 variant_perception 区块")
    else:
        summary_s = str(vp.get("market_implied_summary") or "").strip()
        if len(summary_s) < 15:
            missing_items.append("market_implied_summary 需至少 15 字概括市场隐含预期")
        disagreements = vp.get("key_disagreements")
        if not isinstance(disagreements, list) or not (1 <= len(disagreements) <= 3):
            missing_items.append("key_disagreements 需包含 1~3 条核心预期差")
        else:
            for idx, d in enumerate(disagreements, 1):
                if not isinstance(d, dict):
                    missing_items.append(f"key_disagreements[{idx}] 须为对象")
                    continue
                for req_k in ("assumption", "why_market_wrong", "falsifier", "catalyst_date"):
                    if not str(d.get(req_k) or "").strip():
                        missing_items.append(f"key_disagreements[{idx}] 缺少 {req_k}")
                sids = d.get("source_ids") or []
                if not isinstance(sids, list) or not any(str(s) in valid_source_ids for s in sids):
                    missing_items.append(f"key_disagreements[{idx}] 需至少 1 个有效 source_ids 外键")

    passed = len(missing_items) == 0
    if passed:
        detail = f"已触发（{'; '.join(trigger_reasons)}）且完成预期差三问与证伪催化闭环"
    else:
        detail = f"已触发（{'; '.join(trigger_reasons)}），但缺少：{'; '.join(missing_items)}"
    return {
        "id": "R8",
        "name": "极端偏离预期差闭环（Variant Perception）",
        "triggered": True,
        "pass": passed,
        "passed": passed,
        "bear_above_price": bear_above_price,
        "outside_brokers": outside_brokers,
        "wacc_gap_triggered": wacc_gap_triggered,
        "outside_comps": outside_comps,
        "trigger_reasons": trigger_reasons,
        "missing_items": missing_items,
        "detail": detail,
        "data": vp if isinstance(vp, dict) else None,
    }


def apply_variant_gate_to_rigor(rigor: Dict[str, Any], r8: Dict[str, Any], variant_active: bool) -> None:
    """将 R8 按需合入 rigor_check（v3.6+/v4.0 / --strict-variant 时生效）。"""
    if not variant_active:
        return
    checks = list(rigor.get("checks") or [])
    checks = [c for c in checks if c.get("id") != "R8"]
    checks.append({k: r8[k] for k in ("id", "name", "pass", "detail")})
    score = sum(1 for c in checks if c.get("pass"))
    max_s = len(checks)
    rigor["checks"] = checks
    rigor["score"] = score
    rigor["max_score"] = max_s
    rigor["variant_gate_active"] = True
    checks_by_id = {c.get("id"): bool(c.get("pass", False)) for c in checks}
    core_ok = checks_by_id.get("R1", False) and checks_by_id.get("R2", False) and checks_by_id.get("R6", False)
    if max_s >= 8:
        is_inst = core_ok and checks_by_id.get("R7", False) and checks_by_id.get("R8", False) and score >= 7
    elif max_s == 7:
        is_inst = core_ok and checks_by_id.get("R7", False) and score >= 6
    else:
        is_inst = core_ok and score >= 5
    pass_ratio = score / max_s if max_s > 0 else 0.0
    rigor["grade"] = (
        "机构级 (Institutional)"
        if is_inst
        else ("进阶 (Intermediate)" if pass_ratio >= 0.55 else "粗略版 (Legacy/Coarse)")
    )


def _is_valid_deep_dive(dd: Any, is_biotech: bool = False) -> bool:
    """判断单个分部/管线/资产的 deep_dive 是否满足商业本质+竞品对标硬要求。"""
    if not isinstance(dd, dict) or not dd:
        return False
    essence = str(dd.get("business_essence") or "").strip()
    if len(essence) < 20:
        return False
    has_comp = (
        (isinstance(dd.get("competitor_efficacy_table"), list) and len(dd["competitor_efficacy_table"]) >= 1)
        or (isinstance(dd.get("competitor_benchmarks"), list) and len(dd["competitor_benchmarks"]) >= 1)
    )
    return has_comp


def compute_research_depth(
    m: Dict[str, Any],
    method: str = "dcf",
    blob_warnings: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """统计研究信息源深度、去重有效数、5 类标准信源覆盖度、打包卫生检查及分部/管线深拆覆盖率。"""
    norm_srcs = normalize_sources(m)
    cat_counts: Dict[str, int] = {c: 0 for c in SOURCE_STANDARD_CATEGORIES}
    url_count = 0
    seen_ids: Set[str] = set()
    seen_names: Dict[str, int] = {}
    unique_src_cnt = 0
    dup_names: List[str] = []
    hygiene_warns: List[str] = []

    for s in norm_srcs:
        sid = str(s.get("id") or "").strip()
        sname = str(s.get("name") or "").strip()
        norm_name = "".join(sname.lower().split())
        if s["category"] in cat_counts:
            cat_counts[s["category"]] += 1
        if s.get("url"):
            url_count += 1

        if sid and sid not in seen_ids:
            seen_ids.add(sid)
            if len(norm_name) >= 6:
                if norm_name in seen_names:
                    seen_names[norm_name] += 1
                    if sname not in dup_names:
                        dup_names.append(sname[:40])
                else:
                    seen_names[norm_name] = 1
                    unique_src_cnt += 1
            elif norm_name:
                # 极短名称仍计入一次但提醒补全
                if norm_name not in seen_names:
                    seen_names[norm_name] = 1
                    unique_src_cnt += 1

        # 检查单条 source 是否粗暴打包了 4 家及以上券商研报
        sname_l = sname.lower()
        b_hits = [b for b in _BROKERAGE_NAMES_FOR_HYGIENE if b in sname_l]
        if len(b_hits) >= 4:
            hygiene_warns.append(
                f"信源「{sid}」疑似打包 {len(b_hits)} 家券商研报（{','.join(b_hits[:5])}），建议拆为独立条目。"
            )

    if dup_names:
        hygiene_warns.append(
            f"检测到 {len(dup_names)} 组重复信源名称（示例：{dup_names[0]}），已从去重计数剔除。"
        )

    covered_cats = [c for c in SOURCE_STANDARD_CATEGORIES if cat_counts[c] > 0]

    if method == "rnpv":
        rm = m.get("rnpv_model") or {}
        items = rm.get("pipelines") or []
        dd_cnt = sum(1 for p in items if isinstance(p.get("deep_dive"), dict) and p.get("deep_dive"))
        cat_cnt = len(rm.get("pipeline_catalog") or [])
    elif method == "sotp":
        items = (m.get("sotp_model") or {}).get("parts") or []
        dd_cnt = sum(1 for p in items if isinstance(p.get("deep_dive"), dict) and p.get("deep_dive"))
        cat_cnt = 0
    elif method == "residual_income":
        fm = m.get("financials_model") or {}
        items = fm.get("sectors") or []
        dd_cnt = sum(1 for p in items if isinstance(p.get("deep_dive"), dict) and p.get("deep_dive"))
        if dd_cnt == 0 and isinstance(fm.get("deep_dive"), dict) and fm.get("deep_dive"):
            dd_cnt = 1
        cat_cnt = 0
    else:
        items = m.get("segments") or []
        dd_cnt = sum(1 for s in items if isinstance(s.get("deep_dive"), dict) and s.get("deep_dive"))
        cat_cnt = 0

    total_items = len(items)
    dd_cov = round(dd_cnt / total_items * 100.0, 1) if total_items > 0 else 0.0
    is_multi = (method == "rnpv") or (total_items >= 3)
    recommended_min = 25 if is_multi else 15

    return {
        "source_count": len(norm_srcs),
        "unique_source_count": unique_src_cnt,
        "duplicate_source_names": dup_names,
        "source_hygiene_warnings": hygiene_warns,
        "source_with_url_count": url_count,
        "recommended_min_sources": recommended_min,
        "source_category_counts": cat_counts,
        "source_categories_covered": covered_cats,
        "source_categories_covered_count": len(covered_cats),
        "source_categories_total": len(SOURCE_STANDARD_CATEGORIES),
        "deep_dive_segments_count": dd_cnt,
        "total_segments_count": total_items,
        "deep_dive_coverage_pct": dd_cov,
        "pipeline_catalog_count": cat_cnt,
        "blob_warnings": list(blob_warnings or []),
    }


def evaluate_research_depth_gate(
    m: Dict[str, Any],
    research_depth: Dict[str, Any],
    method: str = "dcf",
    base_res: Optional[Dict[str, Any]] = None,
    extra_detail: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """评估 v3.3 R7 研究深度硬门禁（独立信源数 + 5类覆盖 + 核心分部深拆 + 前瞻判断 + Biotech台账防打包）。"""
    issues: List[str] = []
    min_src = int(research_depth.get("recommended_min_sources", 15))
    uniq_src = int(research_depth.get("unique_source_count", 0))
    cat_counts = research_depth.get("source_category_counts") or {}
    cov_cnt = int(research_depth.get("source_categories_covered_count", 0))

    # 1. 去重有效信源数
    src_cnt_ok = uniq_src >= min_src
    if not src_cnt_ok:
        issues.append(f"去重有效信源={uniq_src}(需≥{min_src})")

    # 2. 5 类标准信源覆盖（≥4/5 且必含 公告/财报、行业数据、竞品/同业）
    missing_mand = [c for c in MANDATORY_SOURCE_CATEGORIES if int(cat_counts.get(c, 0)) < 1]
    cat_ok = (cov_cnt >= 4) and (len(missing_mand) == 0)
    if cov_cnt < 4:
        issues.append(f"信源类别覆盖={cov_cnt}/5(需≥4)")
    if missing_mand:
        issues.append(f"缺失必选信源类别={','.join(missing_mand)}")

    # 3. 核心分部/管线/资产有效 deep_dive（含 business_essence>=20字 + 竞品对标）权重覆盖 >= 70%
    judgments_cnt = len([x for x in (m.get("executive_theses") or []) if x])
    dd_weight_cov = 0.0
    dd_ok = False

    if method == "dcf":
        segs = m.get("segments") or []
        weights = [max(0.0, float(s.get("base_revenue", 0.0) or 0.0)) for s in segs]
        w_sum = sum(weights)
        if w_sum <= 0.0 and segs:
            weights = [1.0] * len(segs)
            w_sum = float(len(segs))
        valid_w = 0.0
        for s, w in zip(segs, weights):
            dd = s.get("deep_dive")
            if isinstance(dd, dict):
                judgments_cnt += len([x for x in (dd.get("core_judgments") or []) if x])
            if _is_valid_deep_dive(dd):
                valid_w += w
        dd_weight_cov = (valid_w / w_sum * 100.0) if w_sum > 0 else 0.0
        dd_ok = dd_weight_cov >= 70.0
        if not dd_ok:
            issues.append(f"有效深拆页覆盖率={dd_weight_cov:.1f}%(需≥70%,须含≥20字business_essence+竞品对比)")

    elif method == "rnpv":
        rm = m.get("rnpv_model") or {}
        pipes = rm.get("pipelines") or []
        catalog = rm.get("pipeline_catalog") or []
        cat_list_ok = isinstance(catalog, list) and len(catalog) >= len(pipes) and len(catalog) > 0
        if not cat_list_ok:
            issues.append(f"缺少完整pipeline_catalog台账({len(catalog)}<{len(pipes)})")

        blob_warns = research_depth.get("blob_warnings") or []
        no_blob_ok = len(blob_warns) == 0
        if not no_blob_ok:
            issues.append(f"检出{len(blob_warns)}处打包管线(>10%占比严禁打包)")

        ps_list = (extra_detail or {}).get("pipelines_summary") or []
        rnpv_map = {str(ps.get("name") or ""): abs(float(ps.get("rnpv", 0.0) or 0.0)) for ps in ps_list}
        weights = [rnpv_map.get(str(p.get("name") or ""), 0.0) for p in pipes]
        w_sum = sum(weights)
        if w_sum <= 0.0 and pipes:
            weights = [1.0] * len(pipes)
            w_sum = float(len(pipes))
        valid_w = 0.0
        for p, w in zip(pipes, weights):
            dd = p.get("deep_dive")
            if isinstance(dd, dict):
                judgments_cnt += len([x for x in (dd.get("core_judgments") or []) if x])
            if _is_valid_deep_dive(dd, is_biotech=True):
                valid_w += w
        dd_weight_cov = (valid_w / w_sum * 100.0) if w_sum > 0 else 0.0
        dd_cov_ok = dd_weight_cov >= 70.0
        if not dd_cov_ok:
            issues.append(f"管线有效深拆页覆盖率={dd_weight_cov:.1f}%(需≥70%,须含≥20字business_essence+头对头疗效/竞品)")
        dd_ok = cat_list_ok and no_blob_ok and dd_cov_ok

    elif method == "sotp":
        sm = m.get("sotp_model") or {}
        parts = sm.get("parts") or []
        ps_list = (extra_detail or {}).get("parts_summary") or []
        val_map = {str(ps.get("name") or ""): abs(float(ps.get("attributable_val", 0.0) or 0.0)) for ps in ps_list}
        weights = [val_map.get(str(p.get("name") or ""), 0.0) for p in parts]
        w_sum = sum(weights)
        if w_sum <= 0.0 and parts:
            weights = [1.0] * len(parts)
            w_sum = float(len(parts))
        valid_w = 0.0
        for p, w in zip(parts, weights):
            dd = p.get("deep_dive")
            if isinstance(dd, dict):
                judgments_cnt += len([x for x in (dd.get("core_judgments") or []) if x])
            if _is_valid_deep_dive(dd):
                valid_w += w
        dd_weight_cov = (valid_w / w_sum * 100.0) if w_sum > 0 else 0.0
        dd_ok = dd_weight_cov >= 70.0
        if not dd_ok:
            issues.append(f"SOTP分部有效深拆页覆盖率={dd_weight_cov:.1f}%(需≥70%,须含≥20字business_essence+竞品对比)")

    else:  # residual_income
        fm = m.get("financials_model") or {}
        has_valid_ri_dd = False
        fm_dd = fm.get("deep_dive")
        if isinstance(fm_dd, dict):
            judgments_cnt += len([x for x in (fm_dd.get("core_judgments") or []) if x])
            ess_ok = len(str(fm_dd.get("business_essence") or "").strip()) >= 20
            comp_ok = (len(fm_dd.get("competitor_benchmarks") or []) >= 1) or (len(fm.get("peer_benchmarks") or []) >= 2)
            if ess_ok and comp_ok:
                has_valid_ri_dd = True
        for sec in (fm.get("sectors") or []):
            sdd = sec.get("deep_dive") if isinstance(sec, dict) else None
            if isinstance(sdd, dict):
                judgments_cnt += len([x for x in (sdd.get("core_judgments") or []) if x])
                if _is_valid_deep_dive(sdd):
                    has_valid_ri_dd = True
        dd_weight_cov = 100.0 if has_valid_ri_dd else 0.0
        dd_ok = has_valid_ri_dd
        if not dd_ok:
            issues.append("金融模型缺少有效deep_dive（需≥20字business_essence+竞品/同业对标）")

    # 4. 前瞻核心判断 >= 2
    judg_ok = judgments_cnt >= 2
    if not judg_ok:
        issues.append(f"前瞻核心判断={judgments_cnt}(需≥2)")

    passed = src_cnt_ok and cat_ok and dd_ok and judg_ok
    detail = (
        f"去重信源={uniq_src}(≥{min_src}), 类别覆盖={cov_cnt}/5(≥4且含必选3类), "
        f"深拆覆盖={dd_weight_cov:.1f}%(≥70%), 核心判断={judgments_cnt}(≥2)"
        + (f" [{'; '.join(issues)}]" if issues else "")
    )
    return {
        "id": "R7",
        "name": "研究深度、5类信源与分部商业本质深拆（v3.3硬门禁）",
        "pass": passed,
        "detail": detail,
        "issues": issues,
        "unique_source_count": uniq_src,
        "min_sources_required": min_src,
        "deep_dive_weight_coverage_pct": round(dd_weight_cov, 1),
        "judgments_count": judgments_cnt,
    }


def apply_depth_gate_to_rigor(rigor: Dict[str, Any], r7: Dict[str, Any], depth_active: bool) -> None:
    """将 R7 按需合入 rigor_check（v3.3 / --strict-depth 时升级为 7 项硬门禁）。"""
    if not depth_active:
        return
    checks = list(rigor.get("checks") or [])
    checks = [c for c in checks if c.get("id") != "R7"]
    checks.append({k: r7[k] for k in ("id", "name", "pass", "detail")})
    score = sum(1 for c in checks if c.get("pass"))
    rigor["checks"] = checks
    rigor["score"] = score
    rigor["max_score"] = 7
    rigor["depth_gate_active"] = True
    rigor["grade"] = (
        "机构级 (Institutional)"
        if score >= 6
        else ("进阶 (Intermediate)" if score >= 4 else "粗略版 (Legacy/Coarse)")
    )


def compute_sotp_cross_check(
    m: Dict[str, Any],
    cap_info: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """计算 Alibaba 范式可选 SOTP 交叉验证及当前股价隐含核心业务倍数。"""
    scc = m.get("sotp_cross_check")
    if not scc or not isinstance(scc, dict):
        return None
    parts_in = scc.get("parts") or []
    if not parts_in:
        return None
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    cur_price = float(m["current_price"])
    cur_mkt_cap_rep = cur_price * shares * fx_rate

    if cap_info is not None:
        net_cash_default = float(cap_info.get("total_cash", 0.0)) + float(cap_info.get("non_operating_assets", 0.0)) + float(cap_info.get("associates", 0.0)) - float(cap_info.get("total_debt", 0.0))
        minority_default = float(cap_info.get("minority", 0.0))
    else:
        net_cash_default = 0.0
        minority_default = 0.0

    net_cash = float(scc.get("net_cash_adjustment", net_cash_default))
    minority_adj = float(scc.get("minority_adjustment", minority_default))
    holding_disc = float(scc.get("holding_discount", 0.0))

    parts_out: List[Dict[str, Any]] = []
    tot_low = 0.0
    tot_base = 0.0
    tot_high = 0.0
    for p in parts_in:
        if not isinstance(p, dict):
            continue
        pname = str(p.get("name") or "")
        metric_name = str(p.get("metric_name") or "")
        metric_val = p.get("metric_value")
        mult_low = p.get("mult_low")
        mult_base = p.get("mult_base")
        mult_high = p.get("mult_high")
        if metric_val is not None and mult_base is not None:
            mv = float(metric_val)
            v_low = mv * float(mult_low if mult_low is not None else mult_base)
            v_base = mv * float(mult_base)
            v_high = mv * float(mult_high if mult_high is not None else mult_base)
        else:
            v_base = float(p.get("value_base", 0.0))
            v_low = float(p.get("value_low", v_base))
            v_high = float(p.get("value_high", v_base))
        ownership = float(p.get("ownership", 1.0))
        v_low *= ownership
        v_base *= ownership
        v_high *= ownership
        tot_low += v_low
        tot_base += v_base
        tot_high += v_high
        parts_out.append({
            "name": pname,
            "method": str(p.get("method") or ""),
            "metric_name": metric_name,
            "metric_value": metric_val,
            "mult_low": mult_low,
            "mult_base": mult_base,
            "mult_high": mult_high,
            "ownership": ownership,
            "value_low": round(v_low, 2),
            "value_base": round(v_base, 2),
            "value_high": round(v_high, 2),
            "is_implied_target": bool(p.get("implied_multiple_target", False)),
            "note": str(p.get("note") or ""),
            "source_ids": _extract_source_ids(p),
        })

    eq_low = (tot_low + net_cash - minority_adj) * (1.0 - holding_disc)
    eq_base = (tot_base + net_cash - minority_adj) * (1.0 - holding_disc)
    eq_high = (tot_high + net_cash - minority_adj) * (1.0 - holding_disc)
    vps_low = (eq_low / shares) / fx_rate
    vps_base = (eq_base / shares) / fx_rate
    vps_high = (eq_high / shares) / fx_rate

    # 隐含核心业务倍数：从当前市值扣除净现金与非目标分部基准估值
    implied_core: Optional[Dict[str, Any]] = None
    target_part = next((p for p in parts_out if p.get("is_implied_target") and p.get("metric_value")), None)
    if target_part is not None:
        other_sum = sum(p["value_base"] for p in parts_out if p is not target_part)
        implied_ev = (cur_mkt_cap_rep / (1.0 - holding_disc) if (1.0 - holding_disc) > 1e-6 else cur_mkt_cap_rep) - net_cash + minority_adj - other_sum
        denom = float(target_part["metric_value"]) * float(target_part.get("ownership", 1.0))
        if abs(denom) > 1e-9:
            implied_core = {
                "target_name": target_part["name"],
                "metric_name": target_part["metric_name"],
                "metric_value": target_part["metric_value"],
                "implied_value": round(implied_ev, 2),
                "implied_multiple": round(implied_ev / denom, 2),
                "base_multiple": target_part.get("mult_base"),
            }

    return {
        "title": str(scc.get("title") or "SOTP 交叉验证"),
        "note": str(scc.get("note") or ""),
        "parts": parts_out,
        "total_parts_low": round(tot_low, 2),
        "total_parts_base": round(tot_base, 2),
        "total_parts_high": round(tot_high, 2),
        "net_cash_adjustment": round(net_cash, 2),
        "minority_adjustment": round(minority_adj, 2),
        "holding_discount": holding_disc,
        "equity_low": round(eq_low, 2),
        "equity_base": round(eq_base, 2),
        "equity_high": round(eq_high, 2),
        "vps_low": round(vps_low, 4),
        "vps_base": round(vps_base, 4),
        "vps_high": round(vps_high, 4),
        "upside_low_pct": round((vps_low / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
        "upside_base_pct": round((vps_base / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
        "upside_high_pct": round((vps_high / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
        "implied_core": implied_core,
    }

ARCHETYPE_TO_METHOD = {
    "supply_demand": "dcf",
    "resource_mining": "dcf",
    "consumer_retail": "dcf",
    "internet_platform": "dcf",
    "hardtech_orders": "dcf",
    "financials": "residual_income",
    "biotech_pipeline": "rnpv",
    "sotp_rnav": "sotp",
}

ARCHETYPE_ALLOWED_METHODS: Dict[str, Tuple[str, ...]] = {
    "supply_demand": ("dcf", "sotp"),
    "resource_mining": ("dcf", "sotp"),
    "consumer_retail": ("dcf", "sotp"),
    "internet_platform": ("dcf", "sotp"),
    "hardtech_orders": ("dcf", "sotp"),
    "financials": ("residual_income",),
    "biotech_pipeline": ("rnpv",),
    "sotp_rnav": ("sotp",),
    "general": ("dcf", "sotp"),
}

VALID_VALUATION_METHODS = ("dcf", "residual_income", "rnpv", "sotp")

NWC_EXEMPT_REASONS = {
    "negative_nwc_prepaid",
    "pure_software_minimal_wc",
    "financial_regulated",
}

OPEX_CATEGORIES: Dict[str, Tuple[str, ...]] = {
    "sm": ("sm_pct", "sm_amount"),
    "ga": ("ga_pct", "ga_amount"),
    "rd": ("rd_pct", "rd_amount"),
    "tax_surcharge": ("tax_surcharge_pct",),
    "other_opex": ("other_opex_pct", "other_opex_amount"),
}

BELOW_EBIT_REAL_KEYS = ("net_interest", "other_non_op", "minority_profit", "minority_profit_pct")

DCF_METHOD_LABELS: Dict[str, str] = {
    "method_title": "自由现金流折现估值 (DCF)",
    "m1_name": "永续增长法 (PGM)",
    "m2_name": "退出倍数法 (EM)",
    "m1_short": "PGM",
    "m2_short": "EM",
    "disc_rate_name": "WACC",
    "sens1_corner": "永续g \\ WACC",
    "sens2_corner": "退出倍数 \\ WACC",
    "sens1_row_fmt": "pct",
    "sens2_row_fmt": "mult",
    "sens_col_fmt": "pct",
    "chart4_title": "自由现金流与现值趋势",
    "chart4_s1": "UFCF",
    "chart4_s2": "PV(UFCF)",
}


def resolve_valuation_method(m: Dict[str, Any]) -> str:
    """按 v3.0 契约推断估值方法：显式 valuation_method > archetype > 专属模型块 > 默认 dcf。"""
    explicit = m.get("valuation_method")
    if explicit is not None and str(explicit).strip():
        meth = str(explicit).strip().lower()
        if meth not in VALID_VALUATION_METHODS:
            raise ValueError(
                f"不支持的 valuation_method: {explicit}（可选: {', '.join(VALID_VALUATION_METHODS)}）"
            )
        return meth

    arch = m.get("archetype") or (m.get("industry_model") or {}).get("archetype")
    if arch:
        mapped = ARCHETYPE_TO_METHOD.get(str(arch).strip().lower())
        if mapped:
            return mapped

    if m.get("financials_model"):
        return "residual_income"
    if m.get("rnpv_model"):
        return "rnpv"
    if m.get("sotp_model"):
        return "sotp"
    return "dcf"


def resolve_archetype(m: Dict[str, Any], method: Optional[str] = None) -> str:
    """解析行业原型标识（用于结果输出、动态工作表路由与非周期 L0 判定）。"""
    arch = m.get("archetype") or (m.get("industry_model") or {}).get("archetype")
    if arch:
        return str(arch).strip()
    meth = method or resolve_valuation_method(m)
    if meth == "residual_income":
        return "financials"
    if meth == "rnpv":
        return "biotech_pipeline"
    if meth == "sotp":
        return "sotp_rnav"
    segs = m.get("segments") or []
    if any(s.get("driver_type") == "store_rollforward" for s in segs):
        return "consumer_retail"
    if any(s.get("driver_type") == "user_funnel" for s in segs):
        return "internet_platform"
    if m.get("industry_model"):
        return "supply_demand"
    return "general"


def frange(start: float, stop: float, step: float) -> List[float]:
    if step <= 0:
        raise ValueError(f"frange step 必须为正数，收到: {step}")
    vals: List[float] = []
    n = int(round((stop - start) / step))
    for i in range(n + 1):
        vals.append(round(start + i * step, 10))
    return vals


def val_at(param: Any, idx: int, default: float = 0.0) -> float:
    if param is None:
        return default
    if isinstance(param, list):
        if not param:
            return default
        v = param[idx] if idx < len(param) else param[-1]
        return default if v is None else float(v)
    return float(param)


def infer_horizon(m: Dict[str, Any]) -> int:
    if m.get("forecast_years"):
        return len(m["forecast_years"])
    if m.get("horizon"):
        return int(m["horizon"])
    rm = m.get("rnpv_model")
    if isinstance(rm, dict) and rm.get("horizon_years"):
        return int(rm["horizon_years"])
    fm = m.get("financials_model")
    if isinstance(fm, dict):
        for k in ("interest_earning_assets", "roe", "nim", "payout_ratio"):
            arr = fm.get(k)
            if isinstance(arr, list) and arr:
                return len(arr)
    if isinstance(m.get("ebit_margin"), list) and m["ebit_margin"]:
        return len(m["ebit_margin"])
    for s in m.get("segments", []):
        for k in (
            "volume",
            "volume_index",
            "capacity",
            "tam",
            "growth",
            "gross_margin",
            "unit_cost",
            "new_openings",
            "closures",
            "sssg",
            "store_sales",
            "mau",
            "pay_rate",
            "arppu",
        ):
            arr = s.get(k)
            if isinstance(arr, list) and arr:
                return len(arr)
        for fac in s.get("factors", []):
            for fk in ("values", "growth"):
                farr = fac.get(fk)
                if isinstance(farr, list) and farr:
                    return len(farr)
    return 5


def get_forecast_years(m: Dict[str, Any]) -> List[int]:
    if m.get("forecast_years"):
        return [int(y) for y in m["forecast_years"]]
    base_year = int(m["base_year"])
    h = infer_horizon(m)
    return [base_year + t + 1 for t in range(h)]


def _segment_has_margin_spec(s: Dict[str, Any]) -> bool:
    if (
        s.get("gross_margin") is not None
        or s.get("unit_cost") is not None
        or s.get("gm_price_link") is not None
    ):
        return True
    if s.get("driver_type") == "composite_streams":
        subs = s.get("substreams") or []
        return bool(subs) and all(isinstance(sub, dict) and _segment_has_margin_spec(sub) for sub in subs)
    return False


def is_bottom_up_pnl(m: Dict[str, Any]) -> bool:
    segs = m.get("segments", [])
    if not segs:
        return False
    return all(_segment_has_margin_spec(s) for s in segs)


def validate_model(m: Dict[str, Any]) -> None:
    """轻量 schema 校验：拦截明显缺失或非法参数，给出可读报错。"""
    required = [
        "base_year",
        "shares",
        "current_price",
        "tax_rate",
        "terminal_growth",
        "exit_multiple",
        "rf",
        "erp",
        "beta",
        "rd",
        "capital_structure",
        "segments",
    ]
    missing = [k for k in required if k not in m or m[k] is None]
    if missing:
        raise ValueError(f"model.json 缺少必需字段: {', '.join(missing)}")
    if float(m["shares"]) <= 0:
        raise ValueError(f"shares 必须大于 0，收到: {m['shares']}")
    if float(m.get("fx_rate", 1.0)) <= 0:
        raise ValueError(f"fx_rate 必须大于 0，收到: {m.get('fx_rate')}")
    if not isinstance(m["segments"], list) or not m["segments"]:
        raise ValueError("segments 必须为非空数组")
    years = get_forecast_years(m)
    stub_raw = m.get("stub_fraction", 0.0)
    stub_f = float(stub_raw or 0.0)
    if stub_f < 0.0 or stub_f > 1.0:
        raise ValueError(f"stub_fraction 必须在 [0.0, 1.0] 范围内，收到: {stub_raw}")
    if bool(m.get("base_is_transition", False)) and stub_f == 0.0 and len(years) < 2:
        raise ValueError("base_is_transition=True 时至少需要 2 个预测年份（基期过渡年 + 至少 1 个折现年）")
    if not is_bottom_up_pnl(m) and m.get("ebit_margin") is None:
        raise ValueError("非自下而上利润表（分部未完整配置 gross_margin/unit_cost/gm_price_link）时必须提供 ebit_margin")


def deviation_assessment(current_price: float, fair_value: float) -> Dict[str, Any]:
    if fair_value <= 0:
        return {
            "value_per_share": round(fair_value, 4),
            "deviation_pct": None,
            "signal": "理论价非正",
            "operation": "估值不成立，保持谨慎",
            "speed_meaning": "空间为负",
        }
    dev = (current_price - fair_value) / fair_value * 100.0
    if dev <= -30.0:
        signal, op, speed = "显著低估", "显著低估，估值安全边际充足（结合四维共振研判）", "空间极大 → 速度极快"
    elif dev <= -15.0:
        signal, op, speed = "轻度低估", "轻度低估，具备估值折价与赔率优势", "空间较足 → 速度较快"
    elif dev < 15.0:
        signal, op, speed = "合理区间", "估值处于合理中枢区间，中性观察", "空间一般 → 速度中性"
    elif dev < 30.0:
        signal, op, speed = "轻度高估", "轻度高估，估值性价比偏弱", "空间受限 → 速度偏慢"
    else:
        signal, op, speed = "显著高估", "显著高估，赔率明显不利，保持谨慎", "负空间 → 赔率不利"
    return {
        "value_per_share": round(fair_value, 4),
        "deviation_pct": round(dev, 2),
        "signal": signal,
        "operation": op,
        "speed_meaning": speed,
    }


def _align_year_series(
    by_year: Dict[int, float],
    raw_list: List[float],
    forecast_years: List[int],
    default: float = 0.0,
) -> List[float]:
    """按年份精确对齐行业序列与 DCF 预测年份；仅在年份未命中时安全回退。"""
    out: List[float] = []
    for t, y in enumerate(forecast_years):
        if y in by_year:
            out.append(by_year[y])
        elif raw_list:
            out.append(val_at(raw_list, t, default))
        else:
            out.append(default)
    return out


def compute_industry_model(
    m: Dict[str, Any],
    ind_overrides: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """计算行业与供需驱动模型，供 Income Forecast 与 Excel 行业表同源引用。"""
    ind = m.get("industry_model")
    if not ind:
        return None
    ov = ind_overrides or {}
    years = [int(y) for y in (ind.get("years") or get_forecast_years(m))]
    H = len(years)
    year_to_idx = {y: i for i, y in enumerate(years)}

    # 1. 单位换算因子（如光棒吨 → 亿芯公里: 3.325 / 10000）
    conv_cfg = ind.get("conversion_factor") or {}
    conv_val = float(conv_cfg.get("value", 1.0))
    conv_div = float(conv_cfg.get("divisor", 1.0))
    if conv_div == 0:
        raise ValueError("industry_model.conversion_factor.divisor 不能为 0")

    # 2. 需求侧分环节自下而上计算
    demand_items = []
    total_demand = [0.0] * H
    cat_sums: Dict[str, List[float]] = {}
    demand_cagr_add = float(ov.get("demand_cagr_add", 0.0))

    for item in ind.get("demand_segments", []):
        method = item.get("method", "values")
        cat = item.get("category", "主需求")
        vals = [0.0] * H
        if method == "values":
            raw = item.get("values", [])
            vals = [val_at(raw, t, 0.0) for t in range(H)]
        elif method == "base_cagr":
            bv = float(item.get("base_value", 0.0))
            cagr = float(item.get("cagr", 0.0)) + demand_cagr_add
            offset = 1 if item.get("base_is_prev_year", False) else 0
            vals = [bv * ((1.0 + cagr) ** (t + offset)) for t in range(H)]
        elif method == "driver_product":
            has_base = item.get("base_series") is not None
            base_s = item.get("base_series", [])
            mult = float(item.get("multiplier", 1.0))
            divisor = float(item.get("divisor", 1.0))
            if divisor == 0:
                raise ValueError(f"demand_segment '{item.get('name', '')}' divisor 不能为 0")
            factors = item.get("factors", [])
            for t in range(H):
                v_t = (val_at(base_s, t, 0.0) if has_base else 1.0) * mult
                for f in factors:
                    f_src = f["values"] if f.get("values") is not None else f.get("value", 1.0)
                    f_v = val_at(f_src, t, 1.0)
                    if f.get("op") == "div":
                        if f_v == 0:
                            raise ValueError(f"demand_segment '{item.get('name', '')}' 除数因子为 0")
                        v_t /= f_v
                    else:
                        v_t *= f_v
                vals[t] = v_t / divisor
        elif method == "residual":
            anchor = float(item.get("anchor_value", 0.0))
            cagr = float(item.get("cagr", 0.0)) + demand_cagr_add
            offset = 1 if item.get("base_is_prev_year", False) else 0
            prev_cat = cat_sums.get(cat, [0.0] * H)
            r0 = anchor - prev_cat[0]
            vals = [r0 * ((1.0 + cagr) ** (t + offset)) for t in range(H)]
        elif method == "linear_ramp":
            start_v = float(item.get("start_value", 0.0))
            target_v = float(item.get("target_value", 0.0))
            start_idx = int(item.get("start_index", 0))
            end_idx = int(item.get("end_index", max(1, H - 1)))
            extrapolate = bool(item.get("extrapolate", False))
            span = max(1, end_idx - start_idx)
            for t in range(H):
                if t <= start_idx:
                    vals[t] = start_v
                elif (not extrapolate) and t >= end_idx:
                    vals[t] = target_v
                else:
                    vals[t] = start_v + (target_v - start_v) * (t - start_idx) / span
        else:
            raise ValueError(f"不支持的 industry_model demand_segment method: {method}")

        if cat not in cat_sums:
            cat_sums[cat] = [0.0] * H
        if item.get("include_in_total", True):
            for t in range(H):
                cat_sums[cat][t] += vals[t]
                total_demand[t] += vals[t]

        demand_items.append(
            {
                "name": item["name"],
                "category": cat,
                "method": method,
                "include_in_total": bool(item.get("include_in_total", True)),
                "values": [round(v, 4) for v in vals],
                "source_id": item.get("source_id"),
                "tag": item.get("tag"),
                "_raw": vals,
            }
        )

    # 若外部 demand_override 直接覆盖总需求
    if "total_demand" in ov:
        total_demand = [val_at(ov["total_demand"], t, total_demand[t]) for t in range(H)]

    # 3. 供给侧：存量产能清点 + 扩产项目爬坡
    existing_cap_rows = []
    existing_total_output = 0.0
    for row in ind.get("existing_capacity", []):
        if row.get("capacity_output") is not None:
            out_v = float(row["capacity_output"])
        elif row.get("raw_capacity") is not None:
            c_use = float(row.get("conv_override", conv_val))
            out_v = float(row["raw_capacity"]) * c_use / conv_div
        else:
            out_v = 0.0
        existing_total_output += out_v
        existing_cap_rows.append(
            {
                "company": row.get("company", ""),
                "region": row.get("region", ""),
                "raw_capacity": row.get("raw_capacity"),
                "capacity_output": round(out_v, 4),
                "status": row.get("status", ""),
                "note": row.get("note", ""),
                "source_id": row.get("source_id"),
            }
        )

    default_ramp = [float(x) for x in ind.get("ramp_curve", [0.3, 0.7, 1.0])]
    proj_rows = []
    add_by_cat: Dict[str, List[float]] = {}
    for proj in ind.get("expansion_projects", []):
        c_use = float(proj.get("conv_override", conv_val))
        if proj.get("output_add") is not None:
            full_add = float(proj["output_add"])
        elif proj.get("raw_add") is not None:
            full_add = float(proj["raw_add"]) * c_use / conv_div
        else:
            full_add = 0.0
        start_y = int(proj.get("start_year", years[0]))
        cat = proj.get("category", "A-披露")
        ramp_curve = [float(x) for x in proj.get("ramp_curve", default_ramp)]
        yearly = []
        for y in years:
            age = y - start_y
            if age < 0:
                r = 0.0
            elif age < len(ramp_curve):
                r = ramp_curve[age]
            else:
                r = ramp_curve[-1]
            yearly.append(full_add * r)
        if cat not in add_by_cat:
            add_by_cat[cat] = [0.0] * H
        for t in range(H):
            add_by_cat[cat][t] += yearly[t]
        proj_rows.append(
            {
                "project": proj.get("project", ""),
                "company": proj.get("company", ""),
                "region": proj.get("region", ""),
                "category": cat,
                "start_year": start_y,
                "full_add": round(full_add, 4),
                "yearly_add": [round(x, 4) for x in yearly],
                "note": proj.get("note", ""),
                "source_id": proj.get("source_id"),
                "_raw": yearly,
            }
        )

    # 三种供给爬坡情景：1=A+C(仅披露+海外), 2=A+B+C(含存疑), 3=第三方/激进外部给定
    add_s1 = [0.0] * H
    add_s2 = [0.0] * H
    for cat, arr in add_by_cat.items():
        is_dubious = ("B-" in cat) or ("存疑" in cat)
        for t in range(H):
            add_s2[t] += arr[t]
            if not is_dubious:
                add_s1[t] += arr[t]

    sb = ind.get("supply_base") or {}
    s_lo_base = float(sb.get("low", 0.0))
    s_mid_base = float(sb.get("mid", 0.0))
    s_nom_base = float(sb.get("nominal", existing_total_output))
    if sb.get("scenario3_add") is not None:
        add_s3 = [val_at(sb["scenario3_add"], t, 0.0) for t in range(H)]
    else:
        add_s3 = list(add_s2)

    scn_idx = int(ov.get("supply_scenario", ind.get("supply_scenario", 1)))
    chosen_add = add_s1 if scn_idx == 1 else (add_s2 if scn_idx == 2 else add_s3)

    # 基期(years[0])默认不重复叠加基期之前的爬坡，从 years[1] 起叠加累计新增（可通过 supply_add_from_y0 控制）
    add_from_y0 = bool(ind.get("supply_add_from_y0", False))
    supply_low = [s_lo_base + (chosen_add[t] if (add_from_y0 or t > 0) else 0.0) for t in range(H)]
    supply_mid = [s_mid_base + (chosen_add[t] if (add_from_y0 or t > 0) else 0.0) for t in range(H)]
    supply_nom = [s_nom_base + (chosen_add[t] if (add_from_y0 or t > 0) else 0.0) for t in range(H)]

    # 4. 供需缺口（相对有效供给中值 & 下沿）
    gap_mid = [total_demand[t] - supply_mid[t] for t in range(H)]
    gap_rate_mid = [(gap_mid[t] / total_demand[t]) if total_demand[t] > 0 else 0.0 for t in range(H)]
    gap_low = [total_demand[t] - supply_low[t] for t in range(H)]
    gap_rate_low = [(gap_low[t] / total_demand[t]) if total_demand[t] > 0 else 0.0 for t in range(H)]

    # 5. 价格指数传导桥接
    pb = ind.get("price_bridge") or {}
    pb_mode = ov.get("price_mode", pb.get("mode", "explicit"))
    base_px = float(pb.get("base_price", 1.0))
    if "price_index" in ov:
        px_idx = [val_at(ov["price_index"], t, 1.0) for t in range(H)]
    elif pb_mode == "gap_elasticity":
        elast = float(ov.get("elasticity", pb.get("elasticity", 4.0)))
        ref_series = gap_rate_low if pb.get("gap_ref_series") == "low" else gap_rate_mid
        g_ref = float(pb.get("gap_base_ref", ref_series[0] if ref_series else 0.0))
        p_floor = float(pb.get("floor_index", 0.4))
        p_cap = float(pb.get("cap_index", 2.5))
        base_idx = float(pb.get("base_index", 1.0))
        px_idx = [
            max(p_floor, min(p_cap, base_idx + (ref_series[t] - g_ref) * elast))
            for t in range(H)
        ]
    else:
        raw_pi = pb.get("price_index")
        px_idx = [val_at(raw_pi, t, 1.0) for t in range(H)] if raw_pi else [1.0] * H

    implied_prices = [base_px * px_idx[t] for t in range(H)]

    # 6. 外部锚点残差校验（支持 year 精确指定或 year_index）
    checks_out = []
    for ck in ind.get("cross_checks", []):
        if ck.get("year") is not None and int(ck["year"]) in year_to_idx:
            yi = year_to_idx[int(ck["year"])]
        else:
            yi = max(0, min(H - 1, int(ck.get("year_index", 0))))
        metric = ck.get("metric", "total_demand")
        if metric == "total_demand":
            mv = total_demand[yi]
        elif metric.startswith("category:"):
            cname = metric.split(":", 1)[1]
            mv = cat_sums.get(cname, [0.0] * H)[yi]
        elif metric == "existing_capacity":
            mv = existing_total_output
        elif metric == "supply_mid":
            mv = supply_mid[yi]
        elif metric == "supply_low":
            mv = supply_low[yi]
        elif metric == "gap_rate_mid":
            mv = gap_rate_mid[yi]
        elif metric == "gap_rate_low":
            mv = gap_rate_low[yi]
        elif metric == "price_index":
            mv = px_idx[yi]
        else:
            mv = total_demand[yi]
        ext = float(ck.get("external_anchor_val", 0.0))
        res_pct = ((mv - ext) / ext * 100.0) if ext != 0 else None
        checks_out.append(
            {
                "item": ck.get("item", ""),
                "year": years[yi],
                "metric": metric,
                "model_value": round(mv, 4),
                "external_anchor": ext,
                "residual_pct": round(res_pct, 2) if res_pct is not None else None,
                "rule_note": ck.get("rule_note", ""),
                "source_id": ck.get("source_id"),
            }
        )

    # 按年份映射的内部原始查找表（供分部按年份精确联动）
    px_by_year = {years[i]: px_idx[i] for i in range(H)}
    demand_by_year = {years[i]: total_demand[i] for i in range(H)}
    cat_by_year = {cat: {years[i]: arr[i] for i in range(H)} for cat, arr in cat_sums.items()}

    return {
        "archetype": ind.get("archetype", "supply_demand"),
        "title": ind.get("title", ""),
        "unit": ind.get("unit", ""),
        "years": years,
        "supply_scenario": scn_idx,
        "demand_segments": [{k: v for k, v in d.items() if k != "_raw"} for d in demand_items],
        "category_demands": {cat: [round(x, 4) for x in arr] for cat, arr in cat_sums.items()},
        "total_demand": [round(x, 4) for x in total_demand],
        "_total_demand_raw": total_demand,
        "_total_demand_by_year": demand_by_year,
        "_cat_demand_by_year": cat_by_year,
        "existing_capacity": existing_cap_rows,
        "existing_capacity_total": round(existing_total_output, 4),
        "expansion_projects": [{k: v for k, v in p.items() if k != "_raw"} for p in proj_rows],
        "expansion_add_s1": [round(x, 4) for x in add_s1],
        "expansion_add_s2": [round(x, 4) for x in add_s2],
        "expansion_add_s3": [round(x, 4) for x in add_s3],
        "supply_low": [round(x, 4) for x in supply_low],
        "supply_mid": [round(x, 4) for x in supply_mid],
        "supply_nominal": [round(x, 4) for x in supply_nom],
        "gap_mid": [round(x, 4) for x in gap_mid],
        "gap_rate_mid": [round(x, 4) for x in gap_rate_mid],
        "gap_low": [round(x, 4) for x in gap_low],
        "gap_rate_low": [round(x, 4) for x in gap_rate_low],
        "price_index": [round(x, 4) for x in px_idx],
        "_price_index_raw": px_idx,
        "_price_index_by_year": px_by_year,
        "implied_prices": [round(x, 4) for x in implied_prices],
        "cross_checks": checks_out,
    }


def _wacc_tax_rate(m: Dict[str, Any], ov: Optional[Dict[str, Any]] = None) -> float:
    src = (ov or {}).get("tax_rate", m.get("wacc_tax_rate", m.get("tax_rate", 0.0)))
    if src is None:
        return 0.0
    if isinstance(src, list):
        return float(src[-1]) if src else 0.0
    return float(src)


def compute_wacc_and_net_debt(m: Dict[str, Any]) -> Dict[str, Any]:
    rf = float(m.get("rf", 0.0) or 0.0)
    erp = float(m.get("erp", 0.0) or 0.0)
    beta = float(m.get("beta", 0.0) or 0.0)
    size_premium = float(m.get("size_premium", 0.0) or 0.0)
    specific_premium = float(m.get("specific_premium", 0.0) or 0.0)
    rd = float(m.get("rd", 0.0) or 0.0)
    tax_rate = _wacc_tax_rate(m)

    re = rf + beta * erp + size_premium + specific_premium
    rd_after_tax = rd * (1.0 - tax_rate)

    cs = m.get("capital_structure") or {}
    cash = float(cs.get("cash", 0.0))
    st_inv = float(cs.get("short_term_investments", 0.0))
    total_cash = cash + st_inv

    short_debt = float(cs.get("short_debt", 0.0))
    curr_noncurr = float(cs.get("current_noncurrent_debt", 0.0))
    long_debt = float(cs.get("long_debt", 0.0))
    bonds = float(cs.get("bonds_payable", 0.0))
    leases = float(cs.get("lease_liabilities", 0.0))
    associates = float(cs.get("associates_book", 0.0))
    non_op_assets = float(cs.get("non_operating_assets", 0.0))
    minority = float(cs.get("minority", 0.0))
    minority_basis = str(cs.get("minority_valuation_basis", "book"))

    total_debt = short_debt + curr_noncurr + long_debt + bonds + leases
    raw_net_debt = total_debt - total_cash - associates - non_op_assets
    gov_summary = evaluate_governance_scorecard(m)
    cash_haircut_pct = float(gov_summary["effective_cash_haircut_pct"]) if gov_summary else 0.0
    if cash_haircut_pct > 0.0:
        if raw_net_debt < 0.0:
            cash_haircut_amount = (-raw_net_debt) * cash_haircut_pct
        else:
            cash_haircut_amount = non_op_assets * cash_haircut_pct
        net_debt = raw_net_debt + cash_haircut_amount
    else:
        cash_haircut_amount = 0.0
        net_debt = raw_net_debt

    fx_rate = float(m.get("fx_rate", 1.0))  # 1 price_currency = fx_rate reporting_currency
    shares = float(m["shares"])
    cur_px = float(m["current_price"])
    primary_basis_mkt_cap_rep = cur_px * fx_rate * shares

    dl = m.get("dual_listing") or {}
    if (
        dl
        and dl.get("use_combined_mktcap_for_wacc", True)
        and dl.get("primary_shares") is not None
        and dl.get("secondary_price") is not None
    ):
        p_sh = float(dl["primary_shares"])
        s_sh = float(dl["secondary_shares"]) if dl.get("secondary_shares") is not None else max(0.0, shares - p_sh)
        s_px = float(dl["secondary_price"])
        s_fx = float(dl.get("secondary_fx_rate", 1.0))
        primary_mkt_cap_rep = cur_px * fx_rate * p_sh
        secondary_mkt_cap_rep = s_px * s_fx * s_sh
        equity_mkt_cap_rep = primary_mkt_cap_rep + secondary_mkt_cap_rep
    else:
        primary_mkt_cap_rep = primary_basis_mkt_cap_rep
        secondary_mkt_cap_rep = 0.0
        equity_mkt_cap_rep = primary_mkt_cap_rep

    total_cap = equity_mkt_cap_rep + total_debt
    w_e = equity_mkt_cap_rep / total_cap if total_cap > 0 else 1.0
    w_d = total_debt / total_cap if total_cap > 0 else 0.0
    wacc = w_e * re + w_d * rd_after_tax

    return {
        "wacc": wacc,
        "re": re,
        "rd_after_tax": rd_after_tax,
        "total_cash": total_cash,
        "total_debt": total_debt,
        "associates": associates,
        "non_operating_assets": non_op_assets,
        "raw_net_debt": raw_net_debt,
        "cash_haircut_pct": cash_haircut_pct,
        "cash_haircut_amount": cash_haircut_amount,
        "governance_summary": gov_summary,
        "net_debt": net_debt,
        "minority": minority,
        "minority_valuation_basis": minority_basis,
        "equity_mkt_cap_rep": equity_mkt_cap_rep,
        "primary_basis_mkt_cap_rep": primary_basis_mkt_cap_rep,
        "primary_mkt_cap_rep": primary_mkt_cap_rep,
        "secondary_mkt_cap_rep": secondary_mkt_cap_rep,
        "w_e": w_e,
        "w_d": w_d,
    }


def _resolve_effective_wacc(
    m: Dict[str, Any],
    cap_info: Dict[str, Any],
    ov: Dict[str, Any],
) -> float:
    """支持情景直接覆盖 wacc / wacc_add，或覆盖 CAPM/Rd/Tax 参数自动按既定 w_e/w_d 重算 WACC。"""
    if ov.get("wacc") is not None:
        return float(ov["wacc"])
    if ov.get("wacc_add") is not None:
        return float(cap_info["wacc"]) + float(ov["wacc_add"])

    capm_keys = ("beta", "rf", "erp", "size_premium", "specific_premium", "rd", "tax_rate")
    if any(k in ov and ov[k] is not None for k in capm_keys) or ov.get("recompute_wacc"):
        rf = float(ov.get("rf", m["rf"]))
        erp = float(ov.get("erp", m["erp"]))
        beta = float(ov.get("beta", m["beta"]))
        size_p = float(ov.get("size_premium", m.get("size_premium", 0.0)))
        spec_p = float(ov.get("specific_premium", m.get("specific_premium", 0.0)))
        rd = float(ov.get("rd", m["rd"]))
        tr = _wacc_tax_rate(m, ov)
        re = rf + beta * erp + size_p + spec_p
        rd_at = rd * (1.0 - tr)
        return cap_info["w_e"] * re + cap_info["w_d"] * rd_at

    return float(cap_info["wacc"])


def _resolve_segment_revenues_and_gm(
    m: Dict[str, Any],
    years: List[int],
    ind_res: Optional[Dict[str, Any]],
    ov: Dict[str, Any],
    warnings_out: Optional[List[str]] = None,
) -> Tuple[List[Dict[str, Any]], List[float], List[float]]:
    """计算各分部逐年营收与毛利（支持 9 种驱动模式 + 3 种毛利模式 + 场景分部覆盖）。"""
    H = len(years)
    growth_scale = float(ov.get("growth_scale", 1.0))
    growth_add_global = float(ov.get("growth_add", 0.0))
    seg_ovs = ov.get("segment_overrides") or {}
    gm_global_add = float(ov.get("gross_margin_add", 0.0))

    seg_results = []
    tot_rev = [0.0] * H
    tot_gp = [0.0] * H

    ind_px_aligned = (
        _align_year_series(ind_res["_price_index_by_year"], ind_res["_price_index_raw"], years, 1.0)
        if ind_res is not None
        else None
    )

    for si, s in enumerate(m["segments"]):
        name = s["name"]
        sov = seg_ovs.get(name) or seg_ovs.get(str(si)) or {}
        dtype = sov.get("driver_type", s.get("driver_type", "growth"))
        base_rev = float(s.get("base_revenue", 0.0))
        scale_f = float(sov.get("scale_factor", s.get("scale_factor", 1.0)))

        revs = [0.0] * H
        eff_vol: Optional[List[float]] = None
        eff_px: Optional[List[float]] = None
        eff_px_idx: Optional[List[float]] = None
        store_rf_detail: Optional[Dict[str, Any]] = None
        user_fn_detail: Optional[Dict[str, Any]] = None
        substreams_detail: Optional[List[Dict[str, Any]]] = None
        substreams_gp_agg: Optional[List[float]] = None
        substreams_all_have_gp = False

        if dtype == "composite_streams":
            subs_cfg = s.get("substreams") or []
            sub_ovs = sov.get("substream_overrides") or {}
            sub_fake_m = {
                "segments": subs_cfg,
            }
            sub_ov = {
                "growth_scale": growth_scale,
                "growth_add": growth_add_global,
                "gross_margin_add": float(sov.get("gross_margin_add", gm_global_add)),
                "segment_overrides": sub_ovs,
            }
            sub_res, sub_tot_rev, sub_tot_gp = _resolve_segment_revenues_and_gm(
                sub_fake_m, years, ind_res, sub_ov, warnings_out
            )
            revs = sub_tot_rev
            substreams_detail = sub_res
            substreams_all_have_gp = bool(sub_res) and all(sr.get("gross_profits") is not None for sr in sub_res)
            if substreams_all_have_gp:
                substreams_gp_agg = sub_tot_gp

        elif dtype == "volume_price":
            v_arr = sov.get("volume", s["volume"])
            p_arr = sov.get("price", s["price"])
            v_sc = float(sov.get("volume_scale", 1.0))
            p_sc = float(sov.get("price_scale", 1.0))
            eff_vol = [val_at(v_arr, t) * v_sc for t in range(H)]
            eff_px = [val_at(p_arr, t) * p_sc for t in range(H)]
            revs = [eff_vol[t] * eff_px[t] * scale_f for t in range(H)]

        elif dtype == "index_index":
            vi_arr = sov.get("volume_index", s["volume_index"])
            if sov.get("price_index") is not None:
                pi_arr = sov["price_index"]
            elif s.get("link_industry_price_index") and ind_px_aligned is not None:
                pi_arr = ind_px_aligned
            else:
                pi_arr = s["price_index"]
            v_sc = float(sov.get("volume_scale", 1.0))
            p_sc = float(sov.get("price_scale", 1.0))
            eff_px_idx = [val_at(pi_arr, t, 1.0) * p_sc for t in range(H)]
            revs = [base_rev * (val_at(vi_arr, t, 1.0) * v_sc) * eff_px_idx[t] for t in range(H)]

        elif dtype == "capacity_util_price":
            c_arr = sov.get("capacity", s["capacity"])
            u_arr = sov.get("utilization", s["utilization"])
            p_arr = sov.get("price", s["price"])
            p_sc = float(sov.get("price_scale", 1.0))
            u_add = float(sov.get("utilization_add", 0.0))
            max_u = float(sov.get("max_utilization", s.get("max_utilization", 1.2)))
            eff_vol = []
            eff_px = []
            for t in range(H):
                u_t = max(0.0, min(max_u, val_at(u_arr, t) + u_add))
                vol_t = val_at(c_arr, t) * u_t
                px_t = val_at(p_arr, t) * p_sc
                eff_vol.append(vol_t)
                eff_px.append(px_t)
                revs[t] = vol_t * px_t * scale_f

        elif dtype == "tam_share":
            link_dem = s.get("link_industry_demand")
            if sov.get("tam") is not None:
                t_arr = sov["tam"]
            elif link_dem and ind_res is not None:
                if isinstance(link_dem, str) and link_dem.startswith("category:"):
                    cname = link_dem.split(":", 1)[1]
                    c_map = ind_res["_cat_demand_by_year"].get(cname, {})
                    t_arr = _align_year_series(c_map, [], years, 0.0)
                else:
                    t_arr = _align_year_series(
                        ind_res["_total_demand_by_year"],
                        ind_res["_total_demand_raw"],
                        years,
                        0.0,
                    )
            else:
                t_arr = s["tam"]
            sh_arr = sov.get("share", s["share"])
            sh_add = float(sov.get("share_add", 0.0))
            ptr_arr = sov.get("price_or_take_rate", s.get("price_or_take_rate", 1.0))
            p_sc = float(sov.get("price_scale", 1.0))
            for t in range(H):
                sh_t = max(0.0, min(1.0, val_at(sh_arr, t) + sh_add))
                ptr_t = val_at(ptr_arr, t, 1.0) * p_sc
                revs[t] = val_at(t_arr, t) * sh_t * ptr_t * scale_f

        elif dtype == "driver_product":
            factors = sov.get("factors", s.get("factors", []))
            fac_ovs = sov.get("factor_overrides") or {}
            divisor = float(sov.get("divisor", s.get("divisor", 1.0)))
            if divisor == 0:
                raise ValueError(f"分部 '{name}' driver_product divisor 不能为 0")
            price_fac_vals: Optional[List[float]] = None
            for t in range(H):
                prod = 1.0
                for fac in factors:
                    fname = fac.get("name", "")
                    fov = fac_ovs.get(fname)
                    if isinstance(fov, dict):
                        f_src = fov["values"] if fov.get("values") is not None else fov.get("value", fac.get("values", fac.get("value", 1.0)))
                        f_v = val_at(f_src, t, 1.0) * float(fov.get("scale", 1.0)) + float(fov.get("add", 0.0))
                    elif fov is not None:
                        f_v = val_at(fov, t, 1.0)
                    else:
                        f_src = fac["values"] if fac.get("values") is not None else fac.get("value", 1.0)
                        f_v = val_at(f_src, t, 1.0)
                    if fac.get("role") == "price":
                        if price_fac_vals is None:
                            price_fac_vals = [0.0] * H
                        price_fac_vals[t] = f_v
                    if fac.get("op") == "div":
                        if f_v == 0:
                            raise ValueError(f"分部 '{name}' 因子 '{fname}' 除数为 0")
                        prod /= f_v
                    else:
                        prod *= f_v
                revs[t] = prod * scale_f / divisor
            if price_fac_vals is not None:
                eff_px = price_fac_vals
                eff_vol = [(revs[t] / (eff_px[t] * scale_f)) if (eff_px[t] * scale_f) != 0 else 0.0 for t in range(H)]

        elif dtype == "factor_growth":
            factors = sov.get("factors", s.get("factors", []))
            f_sc = float(sov.get("growth_scale", growth_scale))
            f_add = float(sov.get("growth_add", growth_add_global))
            prev = base_rev
            for t in range(H):
                mult = 1.0
                for fac in factors:
                    mult *= 1.0 + val_at(fac.get("growth", []), t) * f_sc + f_add
                cur = prev * mult
                revs[t] = cur
                prev = cur

        elif dtype == "store_rollforward":
            cur_open = float(sov.get("opening_stores", s.get("opening_stores", 0.0)))
            no_arr = sov.get("new_openings", s.get("new_openings", 0.0))
            no_add = float(sov.get("new_openings_add", 0.0))
            no_scale = float(sov.get("new_openings_scale", 1.0))
            cl_arr = sov.get("closures", s.get("closures", 0.0))
            cl_add = float(sov.get("closures_add", 0.0))
            mat_cfg = sov.get("new_store_maturity", s.get("new_store_maturity", 0.5))
            cl_mat_cfg = sov.get("closure_maturity", s.get("closure_maturity", 0.5))
            new_ss_ratio_cfg = sov.get("new_store_sales_ratio", s.get("new_store_sales_ratio", 1.0))
            ss_scale = float(sov.get("store_sales_scale", 1.0))
            sssg_add = float(sov.get("sssg_add", 0.0))

            explicit_ss_ov = sov.get("store_sales")
            base_explicit_ss = s.get("store_sales")
            use_explicit_ss = (explicit_ss_ov is not None) or (
                base_explicit_ss is not None and sov.get("sssg") is None
            )
            ss_src = explicit_ss_ov if explicit_ss_ov is not None else base_explicit_ss
            sssg_arr = sov.get("sssg", s.get("sssg", 0.0))
            prev_ss = float(sov.get("base_store_sales", s.get("base_store_sales", 0.0)))

            open_list: List[float] = []
            no_list: List[float] = []
            cl_list: List[float] = []
            close_list: List[float] = []
            avg_list: List[float] = []
            eff_st_list: List[float] = []
            ss_list: List[float] = []
            cl_mat_list: List[float] = []
            new_ratio_list: List[float] = []

            for t in range(H):
                no_t = max(0.0, val_at(no_arr, t, 0.0) * no_scale + no_add)
                cl_t = max(0.0, val_at(cl_arr, t, 0.0) + cl_add)
                if cl_t > cur_open + no_t + 1e-9:
                    raise ValueError(
                        f"分部 '{name}' 第 {years[t]} 年闭店数 ({cl_t:.4f}) 超过期初+新开门店总数 "
                        f"({cur_open:.4f} + {no_t:.4f} = {cur_open + no_t:.4f})，禁止非法负门店"
                    )
                close_t = cur_open + no_t - cl_t
                mat_t = val_at(mat_cfg, t, 0.5)
                cl_mat_t = val_at(cl_mat_cfg, t, 0.5)
                new_ratio_t = val_at(new_ss_ratio_cfg, t, 1.0)
                existing_eff_t = cur_open - (1.0 - cl_mat_t) * cl_t
                avg_t = existing_eff_t + mat_t * no_t
                eff_st_t = existing_eff_t + mat_t * new_ratio_t * no_t

                if use_explicit_ss:
                    ss_t = val_at(ss_src, t, 0.0) * ss_scale
                    if sssg_add != 0.0:
                        ss_t *= (1.0 + sssg_add) ** (t + 1)
                else:
                    cur_ss = prev_ss * (1.0 + val_at(sssg_arr, t, 0.0) + sssg_add)
                    ss_t = cur_ss * ss_scale
                    prev_ss = cur_ss

                revs[t] = eff_st_t * ss_t * scale_f
                open_list.append(cur_open)
                no_list.append(no_t)
                cl_list.append(cl_t)
                close_list.append(close_t)
                avg_list.append(avg_t)
                eff_st_list.append(eff_st_t)
                ss_list.append(ss_t)
                cl_mat_list.append(cl_mat_t)
                new_ratio_list.append(new_ratio_t)
                cur_open = close_t

            eff_vol = eff_st_list
            eff_px = ss_list
            store_rf_detail = {
                "opening_stores": [round(x, 4) for x in open_list],
                "new_openings": [round(x, 4) for x in no_list],
                "closures": [round(x, 4) for x in cl_list],
                "closing_stores": [round(x, 4) for x in close_list],
                "avg_stores": [round(x, 4) for x in avg_list],
                "effective_stores": [round(x, 4) for x in eff_st_list],
                "store_sales": [round(x, 4) for x in ss_list],
                "closure_maturity": [round(x, 4) for x in cl_mat_list],
                "new_store_sales_ratio": [round(x, 4) for x in new_ratio_list],
            }

        elif dtype == "user_funnel":
            mau_arr = sov.get("mau", s.get("mau", 0.0))
            mau_sc = float(sov.get("mau_scale", 1.0))
            pr_arr = sov.get("pay_rate", s.get("pay_rate", 0.0))
            pr_add = float(sov.get("pay_rate_add", 0.0))
            arppu_arr = sov.get("arppu", s.get("arppu", 0.0))
            arppu_sc = float(sov.get("arppu_scale", 1.0))
            periods = float(sov.get("periods_per_year", s.get("periods_per_year", 12.0)))
            divisor = float(sov.get("divisor", s.get("divisor", 1.0)))
            if divisor == 0:
                raise ValueError(f"分部 '{name}' user_funnel divisor 不能为 0")

            deferred_keys = (
                "base_deferred_revenue",
                "base_deferred_months_remaining",
                "opening_recog_rate",
                "recog_rate_current",
                "deferred_months",
            )
            has_deferred = any(
                (sov.get(k) is not None) or (s.get(k) is not None) for k in deferred_keys
            ) or (sov.get("recog_rate_add") is not None)

            base_def = float(sov.get("base_deferred_revenue", s.get("base_deferred_revenue", 0.0)) or 0.0)
            explicit_open_rr = sov.get("opening_recog_rate") if sov.get("opening_recog_rate") is not None else s.get("opening_recog_rate")
            base_def_rem_raw = (
                sov.get("base_deferred_months_remaining")
                if sov.get("base_deferred_months_remaining") is not None
                else s.get("base_deferred_months_remaining")
            )
            derived_orr_y0: Optional[float] = None
            if explicit_open_rr is None and base_def_rem_raw is not None:
                rem_m = float(base_def_rem_raw)
                derived_orr_y0 = min(1.0, 12.0 / rem_m) if rem_m > 0.0 else 1.0

            curr_rr_cfg = sov.get("recog_rate_current", s.get("recog_rate_current"))
            def_months_cfg = sov.get("deferred_months", s.get("deferred_months"))
            rr_add = float(sov.get("recog_rate_add", 0.0))

            mau_list: List[float] = []
            pr_list: List[float] = []
            paying_list: List[float] = []
            arppu_list: List[float] = []
            bookings_list: List[float] = []
            def_open_list: List[float] = []
            def_close_list: List[float] = []
            delta_def_list: List[float] = []
            clipped_pay_rate = False
            pr_clipped_detail: List[Dict[str, Any]] = []

            cur_def_open = base_def
            for t in range(H):
                mau_t = max(0.0, val_at(mau_arr, t, 0.0) * mau_sc)
                raw_pr_t = val_at(pr_arr, t, 0.0) + pr_add
                if raw_pr_t > 1.0:
                    clipped_pay_rate = True
                    pr_clipped_detail.append({"year": years[t], "raw": round(raw_pr_t, 6), "clipped": 1.0})
                    if warnings_out is not None:
                        warnings_out.append(
                            f"分部 '{name}' 第 {years[t]} 年 pay_rate ({raw_pr_t:.4f}) > 1.0，已截断至 1.0（clipped=True）。"
                        )
                pr_t = max(0.0, min(1.0, raw_pr_t))
                pay_u_t = mau_t * pr_t
                arppu_t = max(0.0, val_at(arppu_arr, t, 0.0) * arppu_sc)
                book_t = pay_u_t * arppu_t * periods * scale_f / divisor

                mau_list.append(mau_t)
                pr_list.append(pr_t)
                paying_list.append(pay_u_t)
                arppu_list.append(arppu_t)
                bookings_list.append(book_t)

                if has_deferred:
                    if explicit_open_rr is not None:
                        orr_t = max(0.0, val_at(explicit_open_rr, t, 1.0))
                    elif t == 0 and derived_orr_y0 is not None:
                        orr_t = derived_orr_y0
                    else:
                        orr_t = 1.0

                    if curr_rr_cfg is not None:
                        crr_t = max(0.0, val_at(curr_rr_cfg, t, 1.0) + rr_add)
                    elif def_months_cfg is not None:
                        dm_t = val_at(def_months_cfg, t, 0.0)
                        crr_t = max(0.0, 1.0 - dm_t / 24.0 + rr_add)
                    else:
                        crr_t = max(0.0, 1.0 + rr_add)

                    rev_t = cur_def_open * orr_t + book_t * crr_t
                    def_close_t = cur_def_open + book_t - rev_t
                    if def_close_t < -1e-6:
                        raise ValueError(
                            f"分部 '{name}' 第 {years[t]} 年期末递延收入为负 ({def_close_t:.4f})，"
                            f"请核查 base_deferred_revenue / opening_recog_rate / recog_rate_current 参数"
                        )
                    delta_def_t = def_close_t - cur_def_open
                    def_open_list.append(cur_def_open)
                    def_close_list.append(def_close_t)
                    delta_def_list.append(delta_def_t)
                    cur_def_open = def_close_t
                    revs[t] = rev_t
                else:
                    revs[t] = book_t

            user_fn_detail = {
                "mau": [round(x, 4) for x in mau_list],
                "pay_rate": [round(x, 6) for x in pr_list],
                "paying_users": [round(x, 4) for x in paying_list],
                "arppu": [round(x, 4) for x in arppu_list],
                "bookings": [round(x, 4) for x in bookings_list],
                "clipped": clipped_pay_rate,
                "pay_rate_clipped_detail": pr_clipped_detail,
                "has_deferred": has_deferred,
                "derived_opening_recog_rate_y0": round(derived_orr_y0, 6) if derived_orr_y0 is not None else None,
                "deferred_open": [round(x, 4) for x in def_open_list] if has_deferred else None,
                "deferred_close": [round(x, 4) for x in def_close_list] if has_deferred else None,
                "delta_deferred_revenue": [round(x, 4) for x in delta_def_list] if has_deferred else None,
            }

        else:  # "growth" (尾部小分部或 v1 兼容)
            g_arr = sov.get("growth", s.get("growth", []))
            g_sc = float(sov.get("growth_scale", growth_scale))
            g_add = float(sov.get("growth_add", growth_add_global))
            prev = base_rev
            for t in range(H):
                cur = prev * (1.0 + val_at(g_arr, t) * g_sc + g_add)
                revs[t] = cur
                prev = cur

        # 分部毛利率 / 毛利（3 种模式：显式 gross_margin > unit_cost > gm_price_link）
        gm_add = float(sov.get("gross_margin_add", gm_global_add))
        gms: Optional[List[float]] = None
        gps: Optional[List[float]] = None
        gm_mode = "none"

        explicit_gm_ov = sov.get("gross_margin")
        uc_arr = sov.get("unit_cost", s.get("unit_cost"))
        gpl_cfg = sov.get("gm_price_link", s.get("gm_price_link"))
        base_gm_arr = s.get("gross_margin")

        if dtype == "composite_streams" and substreams_all_have_gp and substreams_gp_agg is not None and explicit_gm_ov is None:
            gm_mode = "substreams_agg"
            gps = substreams_gp_agg
            gms = [(gps[t] / revs[t]) if revs[t] != 0 else 0.0 for t in range(H)]
        elif explicit_gm_ov is not None:
            gm_mode = "explicit"
            gms = [val_at(explicit_gm_ov, t) + gm_add for t in range(H)]
            gps = [revs[t] * gms[t] for t in range(H)]
        elif uc_arr is not None and eff_vol is not None and eff_px is not None:
            gm_mode = "unit_cost"
            uc_sc = float(sov.get("unit_cost_scale", 1.0))
            uc_add = float(sov.get("unit_cost_add", 0.0))
            gms = []
            gps = []
            for t in range(H):
                uc_t = val_at(uc_arr, t) * uc_sc + uc_add
                gp_raw = (eff_px[t] - uc_t) * eff_vol[t] * scale_f
                gm_t = ((gp_raw / revs[t]) if revs[t] != 0 else 0.0) + gm_add
                gms.append(gm_t)
                gps.append(revs[t] * gm_t if gm_add != 0.0 else gp_raw)
        elif gpl_cfg is not None:
            gm_mode = "gm_price_link"
            base_gm = float(gpl_cfg["base_gm"])
            elast = float(gpl_cfg.get("elasticity", 1.0))
            gm_floor = float(gpl_cfg.get("floor", 0.0))
            gm_cap = float(gpl_cfg.get("cap", 0.95))
            px_for_gm = eff_px_idx if eff_px_idx is not None else (ind_px_aligned if ind_px_aligned is not None else [1.0] * H)
            gms = [
                max(gm_floor, min(gm_cap, base_gm * (max(px_for_gm[t], 1e-9) ** elast))) + gm_add
                for t in range(H)
            ]
            gps = [revs[t] * gms[t] for t in range(H)]
        elif base_gm_arr is not None:
            gm_mode = "explicit"
            gms = [val_at(base_gm_arr, t) + gm_add for t in range(H)]
            gps = [revs[t] * gms[t] for t in range(H)]

        if gps is not None:
            for t in range(H):
                tot_gp[t] += gps[t]
        for t in range(H):
            tot_rev[t] += revs[t]

        seg_rec: Dict[str, Any] = {
            "name": name,
            "driver_type": dtype,
            "gm_mode": gm_mode,
            "base_revenue": round(base_rev, 4),
            "revenues": [round(x, 4) for x in revs],
            "gross_margins": [round(x, 4) for x in gms] if gms is not None else None,
            "gross_profits": [round(x, 4) for x in gps] if gps is not None else None,
        }
        if store_rf_detail is not None:
            seg_rec["store_rollforward_detail"] = store_rf_detail
        if user_fn_detail is not None:
            seg_rec["user_funnel_detail"] = user_fn_detail
        if substreams_detail is not None:
            seg_rec["substreams_detail"] = substreams_detail
        seg_results.append(seg_rec)

    return seg_results, tot_rev, tot_gp


def run_single_dcf(
    m: Dict[str, Any],
    cap_info: Dict[str, Any],
    overrides: Optional[Dict[str, Any]] = None,
    base_ind_res: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    ov = overrides or {}
    years = get_forecast_years(m)
    H = len(years)
    fx_rate = float(m.get("fx_rate", 1.0))
    shares = float(m["shares"])
    cur_px = float(m["current_price"])
    base_is_transition = bool(m.get("base_is_transition", False))
    stub_fraction = float(ov.get("stub_fraction", m.get("stub_fraction", 0.0)) or 0.0)
    if stub_fraction < 0.0 or stub_fraction > 1.0:
        raise ValueError(f"stub_fraction 必须在 [0.0, 1.0] 范围内，收到: {stub_fraction}")

    # 行业模型（若情景带 industry_overrides 则重算）
    if ov.get("industry_overrides") and m.get("industry_model"):
        ind_res = compute_industry_model(m, ov["industry_overrides"])
    else:
        ind_res = base_ind_res

    # 1. 分部营收 & 毛利
    seg_warnings: List[str] = []
    seg_results, tot_rev, tot_gp = _resolve_segment_revenues_and_gm(m, years, ind_res, ov, seg_warnings)
    base_total_rev = sum(float(s.get("base_revenue", 0.0)) for s in m["segments"])

    # 2. P&L 模式判定（bottom_up vs legacy_ebit）
    bottom_up = is_bottom_up_pnl(m)
    ebit_margin_add = float(ov.get("ebit_margin_add", 0.0))
    tax_rate_cfg = ov.get("tax_rate", m["tax_rate"])

    opex_cfg = m.get("opex") or {}
    opex_ov = ov.get("opex_overrides") or {}
    opex_pct_add = float(ov.get("opex_pct_add", 0.0))
    sm_pct = opex_ov.get("sm_pct", opex_cfg.get("sm_pct", 0.0))
    ga_pct = opex_ov.get("ga_pct", opex_cfg.get("ga_pct", 0.0))
    rd_pct = opex_ov.get("rd_pct", opex_cfg.get("rd_pct", 0.0))
    ts_pct = opex_ov.get("tax_surcharge_pct", opex_cfg.get("tax_surcharge_pct", 0.0))
    oth_opex_pct = opex_ov.get("other_opex_pct", opex_cfg.get("other_opex_pct", 0.0))

    sm_amt = opex_ov.get("sm_amount", opex_cfg.get("sm_amount"))
    ga_amt = opex_ov.get("ga_amount", opex_cfg.get("ga_amount"))
    rd_amt = opex_ov.get("rd_amount", opex_cfg.get("rd_amount"))
    oth_opex_amt = opex_ov.get("other_opex_amount", opex_cfg.get("other_opex_amount"))

    below = m.get("below_ebit") or {}
    net_int = ov.get("net_interest", below.get("net_interest", 0.0))
    other_non_op = ov.get("other_non_op", below.get("other_non_op", 0.0))
    min_prof_cfg = ov.get("minority_profit", below.get("minority_profit"))
    min_prof_pct = ov.get("minority_profit_pct", below.get("minority_profit_pct"))

    # 3. UFCF 参数（支持资产滚动法 D&A + 余额法 NWC）
    use_asset_roll = m.get("opening_ppe_intangibles") is not None
    da_rate_on_ppe = ov.get("da_rate_on_ppe", m.get("da_rate_on_ppe", 0.10))
    da_pct_rev = ov.get("da_pct_revenue", m.get("da_pct_revenue", 0.0))
    capex_amt = ov.get("capex_amount", m.get("capex_amount"))
    capex_pct = ov.get("capex_pct_revenue", m.get("capex_pct_revenue", 0.0))

    use_nwc_balance = m.get("base_nwc") is not None
    nwc_pct = ov.get("nwc_pct_revenue", m.get("nwc_pct_revenue", 0.0))

    eff_wacc = _resolve_effective_wacc(m, cap_info, ov)
    term_g = float(ov.get("terminal_growth", m["terminal_growth"]))
    exit_mult = float(ov.get("exit_multiple", m["exit_multiple"]))
    net_debt = float(cap_info["net_debt"])
    minority = float(cap_info["minority"])

    ppe_open = float(m["opening_ppe_intangibles"]) if use_asset_roll else 0.0
    prev_nwc = float(m["base_nwc"]) if use_nwc_balance else 0.0
    prev_rev = base_total_rev

    projections = []
    pv_explicit = 0.0

    for t in range(H):
        year = years[t]
        rev_t = tot_rev[t]
        yoy_t = ((rev_t / prev_rev) - 1.0) if prev_rev > 0 else 0.0
        tr_t = val_at(tax_rate_cfg, t)

        if bottom_up:
            gp_t = tot_gp[t]
            gm_t = (gp_t / rev_t) if rev_t != 0 else 0.0
            sm_exp = val_at(sm_amt, t) if sm_amt is not None else rev_t * val_at(sm_pct, t)
            ga_exp = val_at(ga_amt, t) if ga_amt is not None else rev_t * val_at(ga_pct, t)
            rd_exp = val_at(rd_amt, t) if rd_amt is not None else rev_t * val_at(rd_pct, t)
            ts_exp = rev_t * val_at(ts_pct, t)
            oth_exp = val_at(oth_opex_amt, t) if oth_opex_amt is not None else rev_t * val_at(oth_opex_pct, t)
            opex_t = sm_exp + ga_exp + rd_exp + ts_exp + oth_exp + rev_t * opex_pct_add
            ebit_t = gp_t - opex_t + rev_t * ebit_margin_add
            ebit_m_t = (ebit_t / rev_t) if rev_t != 0 else 0.0
        else:
            ebit_m_t = val_at(m["ebit_margin"], t) + ebit_margin_add
            ebit_t = rev_t * ebit_m_t
            gp_t = None
            gm_t = None
            opex_t = None

        nopat_t = ebit_t * (1.0 - tr_t)

        # 利润表下延至归母净利 / EPS / PE
        ni_t: Optional[float] = None
        attr_ni_t: Optional[float] = None
        eps_t: Optional[float] = None
        pe_t: Optional[float] = None
        ebt_t: Optional[float] = None
        min_p_t: Optional[float] = None
        if bottom_up or m.get("below_ebit"):
            fin_cost_t = val_at(net_int, t)
            non_op_t = val_at(other_non_op, t)
            ebt_t = ebit_t - fin_cost_t + non_op_t
            inc_tax_t = max(0.0, ebt_t) * tr_t
            ni_t = ebt_t - inc_tax_t
            if min_prof_cfg is not None:
                min_p_t = val_at(min_prof_cfg, t)
            elif min_prof_pct is not None:
                min_p_t = ni_t * val_at(min_prof_pct, t)
            else:
                min_p_t = 0.0
            attr_ni_t = ni_t - min_p_t
            eps_t = (attr_ni_t / shares) if shares > 0 else 0.0
            pe_t = ((cur_px * fx_rate) / eps_t) if (eps_t and eps_t > 0) else None

        # CapEx & D&A
        capex_t = val_at(capex_amt, t) if capex_amt is not None else rev_t * val_at(capex_pct, t)
        if use_asset_roll:
            da_t = ppe_open * val_at(da_rate_on_ppe, t)
            ppe_close = ppe_open + capex_t - da_t
            ppe_open_rec = ppe_open
            ppe_open = ppe_close
        else:
            da_t = rev_t * val_at(da_pct_rev, t)
            ppe_open_rec = None
            ppe_close = None

        # NWC
        if use_nwc_balance:
            nwc_bal = rev_t * val_at(nwc_pct, t)
            delta_nwc_t = nwc_bal - prev_nwc
            prev_nwc = nwc_bal
        else:
            nwc_bal = None
            delta_nwc_t = (rev_t - prev_rev) * val_at(nwc_pct, t)

        ufcf_t = nopat_t + da_t - capex_t - delta_nwc_t
        ebitda_t = ebit_t + da_t

        # 折现期（stub_fraction > 0 优先启用年中过渡期折现；否则沿用 base_is_transition 行为）
        if stub_fraction > 0.0:
            if t == 0:
                disc_t_val: float = stub_fraction
                df = 1.0 / ((1.0 + eff_wacc) ** disc_t_val)
                pv_t = (stub_fraction * ufcf_t) * df
            else:
                disc_t_val = stub_fraction + t
                df = 1.0 / ((1.0 + eff_wacc) ** disc_t_val)
                pv_t = ufcf_t * df
            pv_explicit += pv_t
            disc_t_out: Any = round(disc_t_val, 6)
        else:
            if base_is_transition:
                disc_t_int = 0 if t == 0 else t
            else:
                disc_t_int = t + 1
            if disc_t_int > 0:
                df = 1.0 / ((1.0 + eff_wacc) ** disc_t_int)
                pv_t = ufcf_t * df
                pv_explicit += pv_t
            else:
                df = 0.0
                pv_t = 0.0
            disc_t_out = disc_t_int

        rec: Dict[str, Any] = {
            "year": year,
            "disc_t": disc_t_out,
            "revenue": round(rev_t, 2),
            "yoy_pct": round(yoy_t * 100.0, 2),
            "ebit": round(ebit_t, 2),
            "ebit_margin": round(ebit_m_t, 4),
            "nopat": round(nopat_t, 2),
            "da": round(da_t, 2),
            "capex": round(capex_t, 2),
            "delta_nwc": round(delta_nwc_t, 2),
            "ufcf": round(ufcf_t, 2),
            "ebitda": round(ebitda_t, 2),
            "discount_factor": round(df, 6),
            "pv_ufcf": round(pv_t, 2),
            "_ufcf_raw": ufcf_t,
            "_ebitda_raw": ebitda_t,
            "_nopat_raw": nopat_t,
            "_da_raw": da_t,
            "_capex_raw": capex_t,
            "_delta_nwc_raw": delta_nwc_t,
        }
        if gp_t is not None:
            rec["gross_profit"] = round(gp_t, 2)
            rec["gross_margin"] = round(gm_t, 4)
            rec["opex"] = round(opex_t, 2)
        if attr_ni_t is not None:
            rec["ebt"] = round(ebt_t, 2)
            rec["net_income"] = round(ni_t, 2)
            rec["minority_profit"] = round(min_p_t, 2)
            rec["attributable_net_income"] = round(attr_ni_t, 2)
            rec["eps"] = round(eps_t, 4)
            rec["implied_pe"] = round(pe_t, 2) if pe_t is not None else None
        if use_asset_roll:
            rec["ppe_open"] = round(ppe_open_rec, 2)
            rec["ppe_close"] = round(ppe_close, 2)
        if use_nwc_balance:
            rec["nwc_balance"] = round(nwc_bal, 2)

        projections.append(rec)
        prev_rev = rev_t

    last_ufcf = projections[-1]["_ufcf_raw"]
    last_ebitda = projections[-1]["_ebitda_raw"]
    if stub_fraction > 0.0:
        n_disc: Any = round(stub_fraction + (H - 1), 6)
        disc_n = (1.0 + eff_wacc) ** (stub_fraction + (H - 1))
    else:
        n_disc = (H - 1) if base_is_transition else H
        disc_n = (1.0 + eff_wacc) ** n_disc

    # PGM (支持可选 Alibaba 范式 RONIC 价值驱动终值公式)
    if eff_wacc <= term_g:
        raise ValueError(f"WACC ({eff_wacc:.4f}) 必须严格大于永续增长率 g ({term_g:.4f})")
    term_ronic_raw = ov.get("terminal_ronic", m.get("terminal_ronic"))
    last_nopat = projections[-1]["_nopat_raw"]
    tv_formula_mode = "gordon_fcf"
    used_terminal_ronic: Optional[float] = None
    implied_reinv_rate: Optional[float] = None
    tv_fcff_used: Optional[float] = None
    if term_ronic_raw is not None:
        tr_val = float(term_ronic_raw)
        if tr_val > 0 and tr_val > term_g:
            tv_formula_mode = "ronic_value_driver"
            used_terminal_ronic = round(tr_val, 6)
            implied_reinv_rate = term_g / tr_val
            tv_fcff_used = last_nopat * (1.0 + term_g) * (1.0 - implied_reinv_rate)
            tv_pgm = tv_fcff_used / (eff_wacc - term_g)
        else:
            tv_pgm = last_ufcf * (1.0 + term_g) / (eff_wacc - term_g)
    else:
        tv_pgm = last_ufcf * (1.0 + term_g) / (eff_wacc - term_g)
    pv_tv_pgm = tv_pgm / disc_n
    ev_pgm = pv_explicit + pv_tv_pgm
    eq_pgm = ev_pgm - net_debt - minority
    vps_pgm = (eq_pgm / shares) / fx_rate
    tv_share_pgm = pv_tv_pgm / ev_pgm if ev_pgm != 0 else 0.0

    # 分部价值归因（按总毛利/显式占比分摊经营 EV，与 Alibaba 范式对齐）
    seg_attr: List[Dict[str, Any]] = []
    weights_raw: List[float] = []
    for si, sr in enumerate(seg_results):
        s_cfg = m["segments"][si] if si < len(m["segments"]) else {}
        if s_cfg.get("segment_ev_share") is not None:
            weights_raw.append(max(0.0, float(s_cfg["segment_ev_share"])))
        elif sr.get("gross_profits"):
            weights_raw.append(max(0.0, sum(float(x) for x in sr["gross_profits"])))
        else:
            weights_raw.append(max(0.0, sum(float(x) for x in sr["revenues"])))
    w_sum_attr = sum(weights_raw)
    if w_sum_attr > 1e-9:
        for si, sr in enumerate(seg_results):
            wt_a = weights_raw[si] / w_sum_attr
            s_pv_exp = pv_explicit * wt_a
            s_pv_tv = pv_tv_pgm * wt_a
            s_ev = s_pv_exp + s_pv_tv
            seg_attr.append({
                "name": sr["name"],
                "driver_type": sr["driver_type"],
                "weight_pct": round(wt_a * 100.0, 2),
                "pv_explicit": round(s_pv_exp, 2),
                "pv_terminal": round(s_pv_tv, 2),
                "ev_contribution": round(s_ev, 2),
                "ev_share_pct": round((s_ev / ev_pgm * 100.0) if abs(ev_pgm) > 1e-9 else 0.0, 2),
            })

    # EM
    tv_em = last_ebitda * exit_mult
    pv_tv_em = tv_em / disc_n
    ev_em = pv_explicit + pv_tv_em
    eq_em = ev_em - net_debt - minority
    vps_em = (eq_em / shares) / fx_rate
    tv_share_em = pv_tv_em / ev_em if ev_em != 0 else 0.0

    raw_ufcf_series = [p["_ufcf_raw"] for p in projections]
    raw_ebitda_last = last_ebitda
    clean_proj = [{k: v for k, v in p.items() if not k.startswith("_")} for p in projections]

    return {
        "pnl_mode": "bottom_up" if bottom_up else "legacy_ebit",
        "da_mode": "asset_roll" if use_asset_roll else "revenue_pct",
        "nwc_mode": "balance_pct" if use_nwc_balance else "delta_rev_pct",
        "base_is_transition": base_is_transition,
        "stub_fraction": round(stub_fraction, 6),
        "discount_periods": n_disc,
        "segment_projections": seg_results,
        "projections": clean_proj,
        "pv_explicit_fcf": round(pv_explicit, 2),
        "pgm": {
            "terminal_value": round(tv_pgm, 2),
            "pv_terminal_value": round(pv_tv_pgm, 2),
            "ev": round(ev_pgm, 2),
            "equity_value": round(eq_pgm, 2),
            "value_per_share_reporting": round(eq_pgm / shares, 4),
            "value_per_share": round(vps_pgm, 4),
            "terminal_value_share_of_ev": round(tv_share_pgm, 4),
            "tv_formula_mode": tv_formula_mode,
            "terminal_ronic": used_terminal_ronic,
            "implied_reinvestment_rate": round(implied_reinv_rate, 4) if implied_reinv_rate is not None else None,
            "tv_fcff": round(tv_fcff_used, 2) if tv_fcff_used is not None else None,
        },
        "segment_value_attribution": seg_attr,
        "em": {
            "terminal_ebitda": round(last_ebitda, 2),
            "terminal_value": round(tv_em, 2),
            "pv_terminal_value": round(pv_tv_em, 2),
            "ev": round(ev_em, 2),
            "equity_value": round(eq_em, 2),
            "value_per_share_reporting": round(eq_em / shares, 4),
            "value_per_share": round(vps_em, 4),
            "terminal_value_share_of_ev": round(tv_share_em, 4),
        },
        "assumptions_used": {
            "wacc": eff_wacc,
            "terminal_growth": term_g,
            "exit_multiple": exit_mult,
        },
        "_pv_explicit_raw": pv_explicit,
        "_ufcf_series_raw": raw_ufcf_series,
        "_ebitda_last_raw": raw_ebitda_last,
        "_last_proj_raw": {
            "nopat": projections[-1]["_nopat_raw"],
            "da": projections[-1]["_da_raw"],
            "capex": projections[-1]["_capex_raw"],
            "delta_nwc": projections[-1]["_delta_nwc_raw"],
        },
        "_seg_warnings": seg_warnings,
    }


def compute_reverse_implied(
    m: Dict[str, Any],
    cap_info: Dict[str, Any],
    base_res: Dict[str, Any],
) -> Dict[str, Any]:
    """计算现价隐含预期（Reverse Implied）：隐含 EV / 终值现值 / 永续 UFCF / 退出倍数 / 隐含 WACC。"""
    cur_px = float(m["current_price"])
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    wacc = float(cap_info["wacc"])
    term_g = float(m["terminal_growth"])
    net_debt = float(cap_info["net_debt"])
    minority = float(cap_info["minority"])
    n_disc = float(base_res["discount_periods"])
    stub_fraction = float(base_res.get("stub_fraction", 0.0) or 0.0)
    pv_explicit = float(base_res["_pv_explicit_raw"])
    ufcf_series = base_res["_ufcf_series_raw"]
    last_ebitda = float(base_res["_ebitda_last_raw"])
    base_is_transition = bool(base_res["base_is_transition"])

    mkt_cap_primary_basis = cur_px * fx_rate * shares
    implied_ev = mkt_cap_primary_basis + net_debt + minority
    implied_tv_pv = implied_ev - pv_explicit
    implied_tv = implied_tv_pv * ((1.0 + wacc) ** n_disc)
    implied_terminal_ufcf = implied_tv * (wacc - term_g) / (1.0 + term_g)
    implied_exit_mult = (implied_tv / last_ebitda) if last_ebitda > 0 else None

    # 二分法求解现价隐含 WACC（兼容 RONIC 价值驱动终值公式）
    tv_fcff_ronic = (
        base_res["pgm"].get("tv_fcff")
        if base_res["pgm"].get("tv_formula_mode") == "ronic_value_driver"
        else None
    )

    def vps_at_wacc(w: float) -> float:
        pve = 0.0
        for idx, uf in enumerate(ufcf_series):
            if stub_fraction > 0.0:
                if idx == 0:
                    pve += (stub_fraction * uf) / ((1.0 + w) ** stub_fraction)
                else:
                    pve += uf / ((1.0 + w) ** (stub_fraction + idx))
            else:
                dt = (0 if idx == 0 else idx) if base_is_transition else (idx + 1)
                if dt > 0:
                    pve += uf / ((1.0 + w) ** dt)
        tv = (
            tv_fcff_ronic / (w - term_g)
            if tv_fcff_ronic is not None
            else ufcf_series[-1] * (1.0 + term_g) / (w - term_g)
        )
        ev = pve + tv / ((1.0 + w) ** n_disc)
        eq = ev - net_debt - minority
        return (eq / shares) / fx_rate

    implied_wacc: Optional[float] = None
    tv_num_check = tv_fcff_ronic if tv_fcff_ronic is not None else (ufcf_series[-1] if ufcf_series else 0.0)
    if ufcf_series and tv_num_check > 0 and cur_px > 0:
        lo = max(term_g + 0.0025, 0.005)
        hi = 0.80
        v_lo = vps_at_wacc(lo)
        v_hi = vps_at_wacc(hi)
        if v_lo >= cur_px >= v_hi:
            for _ in range(70):
                mid = (lo + hi) / 2.0
                if vps_at_wacc(mid) > cur_px:
                    lo = mid
                else:
                    hi = mid
            implied_wacc = round((lo + hi) / 2.0, 6)

    out: Dict[str, Any] = {
        "primary_basis_mkt_cap": round(mkt_cap_primary_basis, 2),
        "implied_ev": round(implied_ev, 2),
        "implied_tv_pv": round(implied_tv_pv, 2),
        "implied_tv": round(implied_tv, 2),
        "implied_terminal_ufcf": round(implied_terminal_ufcf, 2),
        "model_terminal_ufcf": round(ufcf_series[-1], 2) if ufcf_series else None,
        "implied_exit_multiple": round(implied_exit_mult, 2) if implied_exit_mult is not None else None,
        "model_exit_multiple": float(m["exit_multiple"]),
        "implied_wacc": implied_wacc,
        "model_wacc": round(wacc, 6),
    }

    dl = m.get("dual_listing") or {}
    if dl and dl.get("secondary_price") is not None:
        s_px = float(dl["secondary_price"])
        s_fx = float(dl.get("secondary_fx_rate", 1.0))
        pgm_rep = float(base_res["pgm"]["value_per_share_reporting"])
        em_rep = float(base_res["em"]["value_per_share_reporting"])
        pgm_sec = pgm_rep / s_fx if s_fx > 0 else 0.0
        em_sec = em_rep / s_fx if s_fx > 0 else 0.0
        out["dual_listing_check"] = {
            "secondary_code": dl.get("secondary_code", ""),
            "secondary_currency": dl.get("secondary_currency", m.get("currency", "CNY")),
            "secondary_price": s_px,
            "primary_to_secondary_ratio": round((cur_px * fx_rate) / (s_px * s_fx), 4) if (s_px * s_fx) > 0 else None,
            "secondary_vs_pgm_pct": round((s_px / pgm_sec - 1.0) * 100.0, 2) if pgm_sec > 0 else None,
            "secondary_vs_em_pct": round((s_px / em_sec - 1.0) * 100.0, 2) if em_sec > 0 else None,
        }
    return out


def compute_sensitivity(
    m: Dict[str, Any],
    cap_info: Dict[str, Any],
    base_ind_res: Optional[Dict[str, Any]],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    base_wacc = cap_info["wacc"]
    w_lo, w_hi, w_st = m.get("wacc_range", [-0.02, 0.02, 0.005])
    g_lo, g_hi, g_st = m.get("terminal_growth_range", [-0.005, 0.005, 0.0025])
    e_lo, e_hi, e_st = m.get("exit_multiple_range", [-2.0, 2.0, 0.5])

    wacc_axis = [round(base_wacc + d, 6) for d in frange(w_lo, w_hi, w_st)]
    g_axis = [round(float(m["terminal_growth"]) + d, 6) for d in frange(g_lo, g_hi, g_st)]
    em_axis = [round(float(m["exit_multiple"]) + d, 4) for d in frange(e_lo, e_hi, e_st)]

    pgm_rows = []
    for g in g_axis:
        vals = []
        for w in wacc_axis:
            if w <= g + 1e-6:
                vals.append(None)
            else:
                r = run_single_dcf(m, cap_info, {"wacc": w, "terminal_growth": g}, base_ind_res)
                vals.append(r["pgm"]["value_per_share"])
        pgm_rows.append({"axis_value": g, "values": vals})

    em_rows = []
    for mult in em_axis:
        vals = []
        for w in wacc_axis:
            r = run_single_dcf(m, cap_info, {"wacc": w, "exit_multiple": mult}, base_ind_res)
            vals.append(r["em"]["value_per_share"])
        em_rows.append({"axis_value": mult, "values": vals})

    return (
        {"kind": "pgm", "axis_name": "terminal_growth", "wacc_axis": wacc_axis, "rows": pgm_rows},
        {"kind": "em", "axis_name": "exit_multiple", "wacc_axis": wacc_axis, "rows": em_rows},
    )


def _is_numeric(x: Any) -> bool:
    if isinstance(x, bool) or not isinstance(x, (int, float)):
        return False
    return math.isfinite(float(x))


def _param_has_nonzero(val: Any) -> bool:
    if val is None:
        return False
    if isinstance(val, list):
        return any(_is_numeric(x) and abs(float(x)) > 0.0 for x in val)
    if _is_numeric(val):
        return abs(float(val)) > 0.0
    return False


def _param_has_positive(val: Any) -> bool:
    if val is None:
        return False
    if isinstance(val, list):
        return any(_is_numeric(x) and float(x) > 0.0 for x in val)
    if _is_numeric(val):
        return float(val) > 0.0
    return False


def _is_power_of_10(val: float) -> bool:
    if not math.isfinite(val) or val <= 0.0:
        return False
    exp = math.log10(val)
    return abs(exp - round(exp)) < 1e-9


def _extract_source_ids(obj: Dict[str, Any]) -> List[str]:
    out: List[str] = []
    if not isinstance(obj, dict):
        return out
    sids = obj.get("source_ids")
    if isinstance(sids, list):
        for x in sids:
            if x is not None and str(x).strip():
                s = str(x).strip()
                if s not in out:
                    out.append(s)
    elif sids is not None and str(sids).strip():
        out.append(str(sids).strip())
    sid = obj.get("source_id")
    if sid is not None and str(sid).strip():
        s = str(sid).strip()
        if s not in out:
            out.append(s)
    return out


def _valid_source_id_set(m: Dict[str, Any]) -> Set[str]:
    return {
        str(src.get("id")).strip()
        for src in (m.get("sources") or [])
        if isinstance(src, dict) and src.get("id") is not None and str(src.get("id")).strip()
    }


def _collect_all_source_refs(m: Dict[str, Any]) -> List[str]:
    refs: List[str] = []
    for s in m.get("segments", []):
        refs.extend(_extract_source_ids(s))
        for sub in s.get("substreams") or []:
            if isinstance(sub, dict):
                refs.extend(_extract_source_ids(sub))
        dd = s.get("deep_dive")
        if isinstance(dd, dict):
            refs.extend(_extract_source_ids(dd))
    ind = m.get("industry_model") or {}
    if isinstance(ind, dict):
        refs.extend(_extract_source_ids(ind))
        for k in ("conversion_factor", "price_bridge"):
            sub = ind.get(k)
            if isinstance(sub, dict):
                refs.extend(_extract_source_ids(sub))
        for list_k in (
            "definitions",
            "demand_segments",
            "existing_capacity",
            "expansion_projects",
            "cross_checks",
            "demand_anchors",
            "cycle_comparison",
            "methodology_notes",
        ):
            for item in ind.get(list_k, []) or []:
                if isinstance(item, dict):
                    refs.extend(_extract_source_ids(item))
    return refs


def _has_source_refs(m: Dict[str, Any]) -> bool:
    valid_ids = _valid_source_id_set(m)
    refs = _collect_all_source_refs(m)
    return any(r in valid_ids for r in refs)


def _contains_key_recursive(obj: Any, target_key: str) -> bool:
    if isinstance(obj, dict):
        if target_key in obj and obj[target_key] is not None:
            return True
        return any(_contains_key_recursive(v, target_key) for v in obj.values())
    if isinstance(obj, list):
        return any(_contains_key_recursive(item, target_key) for item in obj)
    return False


def _has_real_scenario_override(ov: Any) -> bool:
    if not isinstance(ov, dict):
        return False
    seg_ov = ov.get("segment_overrides")
    if isinstance(seg_ov, dict) and any(isinstance(v, dict) and len(v) > 0 for v in seg_ov.values()):
        return True
    ind_ov = ov.get("industry_overrides")
    if isinstance(ind_ov, dict) and any(v is not None for v in ind_ov.values()):
        return True
    return False


def _check_archetype_method_alignment(m: Dict[str, Any], method: str) -> Optional[str]:
    raw_arch = m.get("archetype") or (m.get("industry_model") or {}).get("archetype")
    if not raw_arch:
        return None
    arch_norm = str(raw_arch).strip().lower()
    if arch_norm not in ARCHETYPE_ALLOWED_METHODS:
        return None
    allowed = ARCHETYPE_ALLOWED_METHODS[arch_norm]
    if method in allowed:
        return None
    override_rat = str(m.get("method_override_rationale") or "").strip()
    if len(override_rat) >= 10:
        return None
    return (
        f"行业原型 '{arch_norm}' 与估值方法 '{method}' 非白名单组合（允许: {'/'.join(allowed)}），"
        f"且未提供 ≥10 字 method_override_rationale 说明。"
    )


def _check_segment_driver_arrays(
    s: Dict[str, Any],
    dtype: str,
    H: int,
    has_industry: bool,
    strict: bool,
    has_fill_policy: bool,
    warnings_out: Optional[List[str]] = None,
) -> Tuple[bool, List[str]]:
    """校验分部结构化驱动数组：非全零、strict 下长度 ≥ H（除非显式 fill_policy）、store_rollforward 基期核对。"""
    name = s.get("name", "?")
    issues: List[str] = []
    ok = True

    def check_len(key_label: str, val: Any, required: bool = True) -> bool:
        nonlocal ok
        if val is None or (isinstance(val, list) and len(val) == 0):
            if required:
                ok = False
                issues.append(f"{name}:{key_label}缺失或为空")
                return False
            return True
        if isinstance(val, list):
            if not all(_is_numeric(x) for x in val):
                ok = False
                issues.append(f"{name}:{key_label}含非数值项")
                return False
            if len(val) < H and not has_fill_policy:
                msg = f"{name}:{key_label}长度({len(val)})<预测期({H})且无fill_policy"
                if strict:
                    ok = False
                    issues.append(msg)
                    return False
                if warnings_out is not None:
                    warnings_out.append(f"分部驱动长度不足（将沿用末值补齐）：{msg}")
        elif not _is_numeric(val):
            ok = False
            issues.append(f"{name}:{key_label}非数值")
            return False
        return True

    if dtype == "volume_price":
        for k in ("volume", "price"):
            v = s.get(k)
            if check_len(k, v, required=True) and not _param_has_nonzero(v):
                ok = False
                issues.append(f"{name}:{k}全零")

    elif dtype == "index_index":
        v = s.get("volume_index")
        if check_len("volume_index", v, required=True) and not _param_has_nonzero(v):
            ok = False
            issues.append(f"{name}:volume_index全零")
        if not (s.get("link_industry_price_index") and has_industry):
            p = s.get("price_index")
            if check_len("price_index", p, required=True) and not _param_has_nonzero(p):
                ok = False
                issues.append(f"{name}:price_index全零")

    elif dtype == "capacity_util_price":
        for k in ("capacity", "utilization", "price"):
            v = s.get(k)
            if check_len(k, v, required=True) and not _param_has_nonzero(v):
                ok = False
                issues.append(f"{name}:{k}全零")

    elif dtype == "tam_share":
        if not (s.get("link_industry_demand") and has_industry):
            t_v = s.get("tam")
            if check_len("tam", t_v, required=True) and not _param_has_nonzero(t_v):
                ok = False
                issues.append(f"{name}:tam全零")
        sh = s.get("share")
        if check_len("share", sh, required=True) and not _param_has_nonzero(sh):
            ok = False
            issues.append(f"{name}:share全零")
        if s.get("price_or_take_rate") is not None:
            check_len("price_or_take_rate", s.get("price_or_take_rate"), required=False)

    elif dtype == "driver_product":
        facs = s.get("factors") or []
        if not facs:
            ok = False
            issues.append(f"{name}:factors为空")
        for fi, fac in enumerate(facs):
            if not isinstance(fac, dict):
                ok = False
                issues.append(f"{name}:factor[{fi}]格式非法")
                continue
            fval = fac["values"] if fac.get("values") is not None else fac.get("value")
            flabel = f"factors[{fac.get('name', fi)}]"
            if check_len(flabel, fval, required=True) and not _param_has_nonzero(fval):
                ok = False
                issues.append(f"{name}:{flabel}全零")

    elif dtype == "factor_growth":
        facs = s.get("factors") or []
        any_nz = False
        for fi, fac in enumerate(facs):
            if not isinstance(fac, dict):
                continue
            gv = fac.get("growth")
            flabel = f"factors[{fac.get('name', fi)}].growth"
            if check_len(flabel, gv, required=True):
                if _param_has_nonzero(gv):
                    any_nz = True
        if not any_nz:
            ok = False
            issues.append(f"{name}:factor_growth全部因子增速全零")

    elif dtype == "store_rollforward":
        if s.get("new_openings") is not None:
            check_len("new_openings", s.get("new_openings"), required=False)
        if s.get("closures") is not None:
            check_len("closures", s.get("closures"), required=False)
        if s.get("store_sales") is not None:
            check_len("store_sales", s.get("store_sales"), required=False)
        elif s.get("sssg") is not None:
            check_len("sssg", s.get("sssg"), required=False)

        open_st = float(s.get("opening_stores", 0.0) or 0.0)
        sf = float(s.get("scale_factor", 1.0) or 1.0)
        br = float(s.get("base_revenue", 0.0) or 0.0)
        base_ss_raw = s.get("base_store_sales")
        has_any_store = (open_st > 0.0) or _param_has_nonzero(s.get("new_openings"))

        if base_ss_raw is not None:
            base_ss = float(base_ss_raw)
            implied_base = open_st * base_ss * sf
            if implied_base == 0.0:
                if br > 0.0 or not (has_any_store and _param_has_nonzero(s.get("store_sales"))):
                    ok = False
                    issues.append(f"{name}:store_rollforward(opening_stores*base_store_sales*scale_factor)全零")
            elif br > 0.0:
                dev = abs(implied_base - br) / br
                if dev > 0.15:
                    warn_msg = (
                        f"分部 '{name}' store_rollforward 基期核对偏差 {dev*100:.1f}% (>15%)："
                        f"opening_stores×base_store_sales×scale_factor={implied_base:.2f} vs base_revenue={br:.2f}。"
                    )
                    if warnings_out is not None:
                        warnings_out.append(warn_msg)
        else:
            if (not has_any_store) or (not _param_has_nonzero(s.get("store_sales"))):
                ok = False
                issues.append(f"{name}:store_rollforward门店或单店销售全零")

    elif dtype == "composite_streams":
        subs = s.get("substreams") or []
        if not subs:
            ok = False
            issues.append(f"{name}:composite_streams缺少substreams")
        else:
            for si_sub, sub in enumerate(subs):
                if not isinstance(sub, dict):
                    ok = False
                    issues.append(f"{name}:substreams[{si_sub}]格式非法")
                    continue
                sub_dt = sub.get("driver_type", "growth")
                if sub_dt not in STRUCTURED_DRIVER_TYPES or sub_dt == "composite_streams":
                    ok = False
                    issues.append(f"{name}:substreams[{sub.get('name', si_sub)}]应使用非嵌套结构化驱动")
                    continue
                s_ok, s_issues = _check_segment_driver_arrays(
                    sub, sub_dt, H, has_industry, strict, has_fill_policy, warnings_out
                )
                if not s_ok:
                    ok = False
                    issues.extend([f"{name}/{x}" for x in s_issues])

    elif dtype == "user_funnel":
        for k in ("mau", "pay_rate", "arppu"):
            v = s.get(k)
            if check_len(k, v, required=True) and not _param_has_nonzero(v):
                ok = False
                issues.append(f"{name}:{k}全零")
        for opt_k in ("opening_recog_rate", "recog_rate_current", "deferred_months"):
            if isinstance(s.get(opt_k), list):
                check_len(opt_k, s.get(opt_k), required=False)

    return ok, issues


def compute_terminal_steady_state_check(
    m: Dict[str, Any],
    base_res: Dict[str, Any],
    warnings_out: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """终值稳态经济一致性校验（g <= 4%、可选 terminal_roic 约束、终年 CapEx/D&A 偏离）。"""
    term_g = float(m["terminal_growth"])
    g_le_4pct = term_g <= 0.04 + 1e-9
    notes: List[str] = []

    if not g_le_4pct:
        msg = f"终值永续增长率 g={term_g*100:.2f}% > 4.0%，长期难以持续高于名义 GDP 增速。"
        notes.append(msg)
        if warnings_out is not None:
            warnings_out.append(msg)

    last_raw = base_res.get("_last_proj_raw")
    if last_raw:
        last_nopat = float(last_raw["nopat"])
        last_da = float(last_raw["da"])
        last_capex = float(last_raw["capex"])
        last_dnwc = float(last_raw["delta_nwc"])
    elif base_res.get("projections"):
        lp = base_res["projections"][-1]
        last_nopat = float(lp["nopat"])
        last_da = float(lp["da"])
        last_capex = float(lp["capex"])
        last_dnwc = float(lp["delta_nwc"])
    else:
        last_nopat = last_da = last_capex = last_dnwc = 0.0

    capex_to_da: Optional[float] = (last_capex / last_da) if last_da > 0.0 else None
    capex_da_flag = False
    if capex_to_da is not None and (capex_to_da < 0.7 or capex_to_da > 1.5):
        capex_da_flag = True
        msg = f"终年 CapEx/D&A={capex_to_da:.2f}x 偏离稳态区间 [0.7x, 1.5x]，终值自由现金流可能尚未稳态。"
        notes.append(msg)
        if warnings_out is not None:
            warnings_out.append(msg)

    reinvestment = (last_capex - last_da) + last_dnwc
    reinvestment_rate: Optional[float] = (reinvestment / last_nopat) if last_nopat > 0.0 else None

    t_roic_raw = m.get("terminal_roic")
    t_roic: Optional[float] = float(t_roic_raw) if t_roic_raw is not None else None
    max_sustainable_g: Optional[float] = None
    roic_check_pass: Optional[bool] = None
    if t_roic is not None:
        if reinvestment_rate is not None:
            max_sustainable_g = t_roic * reinvestment_rate
            roic_check_pass = term_g <= max_sustainable_g + 1e-6
        else:
            roic_check_pass = False
        if not roic_check_pass:
            rr_str = f"{reinvestment_rate*100:.1f}%" if reinvestment_rate is not None else "N/A"
            mg_str = f"{max_sustainable_g*100:.2f}%" if max_sustainable_g is not None else "N/A"
            msg = (
                f"终值稳态 ROIC 违背：terminal_g ({term_g*100:.2f}%) > "
                f"terminal_roic ({t_roic*100:.1f}%) × 终年再投资率 ({rr_str}) = {mg_str}。"
            )
            notes.append(msg)
            if warnings_out is not None:
                warnings_out.append(msg)

    return {
        "terminal_growth": round(term_g, 6),
        "g_within_cap_4pct": g_le_4pct,
        "terminal_capex_to_da": round(capex_to_da, 4) if capex_to_da is not None else None,
        "capex_da_in_steady_range": (not capex_da_flag) if capex_to_da is not None else None,
        "terminal_reinvestment_rate": round(reinvestment_rate, 4) if reinvestment_rate is not None else None,
        "terminal_roic": round(t_roic, 4) if t_roic is not None else None,
        "max_sustainable_g": round(max_sustainable_g, 6) if max_sustainable_g is not None else None,
        "roic_g_consistent": roic_check_pass,
        "pass": g_le_4pct and (not capex_da_flag) and (roic_check_pass is not False),
        "notes": notes,
    }


def evaluate_model_rigor(
    m: Dict[str, Any],
    base_res: Dict[str, Any],
    strict: bool = False,
    warnings_out: Optional[List[str]] = None,
    cons_comp: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """L0 建模扎实度质检门 v3.1（反拍数检验，6 项量化指标 + 外键/防空壳/防标量缩放）。"""
    segs = m.get("segments", [])
    H = len(get_forecast_years(m))
    valid_source_ids = _valid_source_id_set(m)
    has_industry = bool(m.get("industry_model"))
    model_fill_policy = str(m.get("fill_policy") or "").strip()

    tot_base = sum(max(0.0, float(s.get("base_revenue", 0.0))) for s in segs)
    structured_base = 0.0
    structured_with_rationale_base = 0.0
    structured_valid_base = 0.0
    missing_rationale_segs: List[str] = []
    r1_issues: List[str] = []
    any_dangling_seg_fk = False
    has_valid_native_driver = False

    for s in segs:
        name = s.get("name", "?")
        br = max(0.0, float(s.get("base_revenue", 0.0)))
        dtype = s.get("driver_type", "growth")
        is_struct = dtype in STRUCTURED_DRIVER_TYPES

        if dtype == "factor_growth":
            raw_factors = s.get("factors") or []
            valid_factors = [
                f for f in raw_factors
                if isinstance(f, dict)
                and f.get("growth") is not None
                and (
                    (isinstance(f["growth"], list) and len(f["growth"]) > 0 and all(_is_numeric(x) for x in f["growth"]))
                    or _is_numeric(f["growth"])
                )
            ]
            if len(valid_factors) < 2:
                is_struct = False
                r1_issues.append(f"{name}:factor_growth须≥2个有效因子(当前{len(valid_factors)})")
        elif dtype == "driver_product":
            raw_factors = s.get("factors") or []
            valid_factors = [
                f for f in raw_factors
                if isinstance(f, dict)
                and (
                    (isinstance(f.get("values"), list) and len(f["values"]) > 0 and all(_is_numeric(x) for x in f["values"]))
                    or _is_numeric(f.get("value"))
                )
            ]
            if len(valid_factors) < 1:
                is_struct = False
                r1_issues.append(f"{name}:driver_product无有效因子")

        if is_struct:
            structured_base += br
            rat = str(s.get("rationale") or s.get("note") or s.get("basis") or "").strip()
            rat_ok = len(rat) >= 10
            if rat_ok:
                structured_with_rationale_base += br
            else:
                missing_rationale_segs.append(name)

            s_sids = _extract_source_ids(s)
            fk_missing = [sid for sid in s_sids if sid not in valid_source_ids]
            src_ok = bool(s_sids) and not fk_missing
            if not s_sids:
                r1_issues.append(f"{name}:缺source_ids")
            elif fk_missing:
                any_dangling_seg_fk = True
                r1_issues.append(f"{name}:source_ids外键不存在({','.join(fk_missing)})")

            has_fill_policy = bool(str(s.get("fill_policy") or "").strip() or model_fill_policy)
            arr_ok, arr_issues = _check_segment_driver_arrays(
                s, dtype, H, has_industry, strict, has_fill_policy, warnings_out
            )
            r1_issues.extend(arr_issues)

            sf = float(s.get("scale_factor", 1.0) or 1.0)
            div_v = float(s.get("divisor", 1.0) or 1.0)
            scale_ok = True
            if (not _is_power_of_10(sf)) or (not _is_power_of_10(div_v)):
                has_sf_explain = bool(str(s.get("scale_factor_source") or "").strip()) or (
                    len(str(s.get("rationale") or "").strip()) >= 10
                )
                if not has_sf_explain:
                    scale_ok = False
                    r1_issues.append(f"{name}:非十进制换算(scale={sf},divisor={div_v})缺rationale/scale_factor_source")

            if arr_ok and dtype in ("store_rollforward", "user_funnel"):
                has_valid_native_driver = True

            if rat_ok and src_ok and arr_ok and scale_ok:
                structured_valid_base += br

    driver_cov_pct = (structured_base / tot_base * 100.0) if tot_base > 0 else 0.0
    rationale_cov_pct = (structured_with_rationale_base / tot_base * 100.0) if tot_base > 0 else 0.0
    valid_cov_pct = (structured_valid_base / tot_base * 100.0) if tot_base > 0 else 0.0

    # R1: 核心业务驱动拆解 (>= 70% 基期收入使用有效结构化驱动 + ≥10字依据 + 有效外键 source_ids + 非全零/长度合规)
    c1_pass = (
        (driver_cov_pct >= 70.0)
        and (rationale_cov_pct >= 70.0)
        and (valid_cov_pct >= 70.0)
        and (not any_dangling_seg_fk)
    )

    # R2: 自下而上完整利润表 (分部毛利 + opex ≥2 个不同非全零费用类别 + below_ebit 含实际数值财务键)
    opex_cfg = m.get("opex") or {}
    active_opex_cats = [
        cat for cat, keys in OPEX_CATEGORIES.items()
        if any(_param_has_nonzero(opex_cfg.get(k)) for k in keys)
    ]
    opex_cat_count = len(active_opex_cats)

    below_cfg = m.get("below_ebit")
    has_below_ebit = isinstance(below_cfg, dict) and any(
        k in below_cfg
        and below_cfg[k] is not None
        and (
            _is_numeric(below_cfg[k])
            or (isinstance(below_cfg[k], list) and len(below_cfg[k]) > 0 and all(_is_numeric(x) for x in below_cfg[k]))
        )
        for k in BELOW_EBIT_REAL_KEYS
    )
    c2_pass = (base_res["pnl_mode"] == "bottom_up") and (opex_cat_count >= 2) and has_below_ebit

    # R3: 行业与供需/TAM 锚定（非周期不得仅凭 archetype 通过；须有实际行业数据项 + 含数值 external_anchor_val 的 cross_checks 或 unit+scope definitions）
    ind = m.get("industry_model") or {}
    arch = resolve_archetype(m, "dcf")
    is_non_cyclical = arch in ("consumer_retail", "internet_platform", "hardtech_orders")
    has_ind_quant = (
        bool(ind.get("demand_segments"))
        or bool(ind.get("existing_capacity"))
        or bool(ind.get("expansion_projects"))
        or (is_non_cyclical and has_valid_native_driver)
    )
    valid_cross_checks = sum(
        1
        for ck in (ind.get("cross_checks") or [])
        if isinstance(ck, dict) and _is_numeric(ck.get("external_anchor_val"))
    )
    valid_definitions = sum(
        1
        for df in (ind.get("definitions") or [])
        if isinstance(df, dict)
        and bool(str(df.get("unit") or "").strip())
        and bool(str(df.get("scope") or "").strip())
    )
    has_ind_anchor = (valid_cross_checks >= 1) or (valid_definitions >= 1)
    if is_non_cyclical:
        c3_pass = has_ind_quant and has_ind_anchor
    else:
        c3_pass = bool(ind) and has_ind_quant and has_ind_anchor

    # R4: 折旧资产滚动与营运资金再投资逻辑（取消纯文字一键豁免；轻资产仅允许枚举白名单 + 说明文字）
    avg_capex_pct = 0.0
    projs = base_res["projections"]
    if projs:
        ratios = [p["capex"] / p["revenue"] for p in projs if p["revenue"] > 0]
        avg_capex_pct = sum(ratios) / len(ratios) if ratios else 0.0
    nwc_exempt_reason = str(m.get("nwc_mode_exempt_reason") or "").strip()
    nwc_exempt_note = str(m.get("nwc_mode_rationale") or m.get("nwc_mode_exempt_note") or "").strip()
    nwc_exempt_valid = (nwc_exempt_reason in NWC_EXEMPT_REASONS) and (len(nwc_exempt_note) >= 10)
    if avg_capex_pct >= 0.05:
        da_ok = base_res["da_mode"] == "asset_roll"
        nwc_ok = base_res["nwc_mode"] == "balance_pct"
        c4_pass = da_ok and nwc_ok
    else:
        nwc_ok = (base_res["nwc_mode"] == "balance_pct") or nwc_exempt_valid
        c4_pass = nwc_ok

    # R5: 一致预期偏差校验（需 ≥1 条有效数值对比行）或 YTD 实际桥接（需含数值 actual_revenue 或 actual_ni）
    if cons_comp is None:
        cons_comp = compute_consensus_comparison(m, base_res)
    valid_cons_rows = 0
    if cons_comp:
        for row in cons_comp:
            has_rev_cmp = _is_numeric(row.get("consensus_revenue")) and float(row["consensus_revenue"]) != 0.0 and (row.get("model_revenue") is not None)
            has_ni_cmp = _is_numeric(row.get("consensus_net_income")) and (row.get("model_net_income") is not None)
            if has_rev_cmp or has_ni_cmp:
                valid_cons_rows += 1
    yb = m.get("ytd_bridge")
    ytd_valid = isinstance(yb, dict) and (_is_numeric(yb.get("actual_revenue")) or _is_numeric(yb.get("actual_ni")))
    c5_pass = (valid_cons_rows >= 1) or ytd_valid

    # R6: ≥3 情景 + 权重非负且和为 1.0±1e-4 + ≥2 情景含真实 segment/industry 覆盖 + 严禁递归出现 growth_scale + sources≥4 且有效外键
    scens = m.get("scenarios") or []
    has_min_scens = len(scens) >= 3
    weights_ok = False
    w_sum = 0.0
    if scens:
        try:
            wts = [float(sc["weight"]) for sc in scens]
            w_sum = sum(wts)
            weights_ok = all(w >= 0.0 for w in wts) and (abs(w_sum - 1.0) <= 1e-4)
        except (KeyError, TypeError, ValueError):
            weights_ok = False
    driver_scen_count = sum(1 for sc in scens if _has_real_scenario_override((sc or {}).get("overrides")))
    has_forbidden_growth_scale = any(_contains_key_recursive(sc, "growth_scale") for sc in scens)

    n_sources = len(valid_source_ids)
    all_refs = _collect_all_source_refs(m)
    valid_refs = [r for r in all_refs if r in valid_source_ids]
    invalid_refs = sorted({r for r in all_refs if r not in valid_source_ids})
    fk_ok = (len(valid_refs) >= 1) and (len(invalid_refs) == 0)

    c6_pass = (
        has_min_scens
        and weights_ok
        and (driver_scen_count >= 2)
        and (not has_forbidden_growth_scale)
        and (n_sources >= 4)
        and fk_ok
    )

    r1_extra_parts: List[str] = []
    if missing_rationale_segs:
        r1_extra_parts.append(f"缺依据={','.join(missing_rationale_segs)}")
    if r1_issues:
        r1_extra_parts.append("; ".join(r1_issues[:4]) + ("…" if len(r1_issues) > 4 else ""))
    r1_extra = f"（{'; '.join(r1_extra_parts)}）" if r1_extra_parts else ""

    r4_extra = f", 白名单豁免={nwc_exempt_reason}" if (avg_capex_pct < 0.05 and base_res["nwc_mode"] != "balance_pct" and nwc_exempt_valid) else ""
    r6_issues: List[str] = []
    if not has_min_scens:
        r6_issues.append(f"情景数={len(scens)}(<3)")
    if not weights_ok:
        r6_issues.append(f"权重不合法(和={w_sum:.4f})")
    if driver_scen_count < 2:
        r6_issues.append(f"驱动覆盖情景={driver_scen_count}(<2)")
    if has_forbidden_growth_scale:
        r6_issues.append("检出禁用growth_scale")
    if n_sources < 4:
        r6_issues.append(f"有效sources={n_sources}(<4)")
    if not valid_refs:
        r6_issues.append("无有效source_id引用")
    if invalid_refs:
        r6_issues.append(f"无效外键={','.join(invalid_refs[:4])}")
    r6_detail = (
        f"情景数={len(scens)}, 驱动覆盖情景={driver_scen_count}(≥2), "
        f"无growth_scale={'是' if not has_forbidden_growth_scale else '否'}, "
        f"有效来源={n_sources}(≥4), 外键校验={'通过' if fk_ok else '失败'}"
        + (f" [{'; '.join(r6_issues)}]" if r6_issues else "")
    )

    checks = [
        {
            "id": "R1",
            "name": "分部物理/经营驱动拆解、依据与外键溯源",
            "pass": c1_pass,
            "detail": (
                f"结构化驱动覆盖 {driver_cov_pct:.1f}%、有效合规覆盖 {valid_cov_pct:.1f}%（门槛 ≥70%）{r1_extra}"
            ),
        },
        {
            "id": "R2",
            "name": "自下而上完整利润表（分部毛利+多类非零费用→归母净利）",
            "pass": c2_pass,
            "detail": (
                f"pnl_mode={base_res['pnl_mode']}, 有效费用类别={opex_cat_count}({','.join(active_opex_cats) or '无'}, ≥2), "
                f"below_ebit={'已配有效财务键' if has_below_ebit else '缺失/空壳'}"
            ),
        },
        {
            "id": "R3",
            "name": "行业数据与外部锚点/口径校验",
            "pass": c3_pass,
            "detail": (
                f"archetype={arch}, 需求项={len(ind.get('demand_segments', []))}, "
                + (
                    f"原生渠道/漏斗驱动={'有效' if has_valid_native_driver else '无'}, "
                    if is_non_cyclical
                    else f"扩产/产能项={len(ind.get('expansion_projects', [])) + len(ind.get('existing_capacity', []))}, "
                )
                + f"数值cross_checks={valid_cross_checks}, 结构化definitions={valid_definitions}"
            ),
        },
        {
            "id": "R4",
            "name": "折旧资产滚动与营运资金再投资逻辑",
            "pass": c4_pass,
            "detail": (
                f"da_mode={base_res['da_mode']}, nwc_mode={base_res['nwc_mode']}, "
                f"均CapEx/Rev={avg_capex_pct*100:.1f}%{r4_extra}"
            ),
        },
        {
            "id": "R5",
            "name": "一致预期数值对比 / YTD 实际桥接",
            "pass": c5_pass,
            "detail": (
                f"有效consensus对比行={valid_cons_rows}, ytd_bridge={'有效' if ytd_valid else '缺失/无数值'}"
            ),
        },
        {
            "id": "R6",
            "name": "真实业务驱动情景 + 来源外键可追溯",
            "pass": c6_pass,
            "detail": r6_detail,
        },
    ]
    score = sum(1 for c in checks if c["pass"])
    grade = "机构级 (Institutional)" if score >= 5 else ("进阶 (Intermediate)" if score >= 3 else "粗略版 (Legacy/Coarse)")
    return {
        "score": score,
        "max_score": 6,
        "grade": grade,
        "driver_coverage_pct": round(driver_cov_pct, 1),
        "rationale_coverage_pct": round(rationale_cov_pct, 1),
        "valid_driver_coverage_pct": round(valid_cov_pct, 1),
        "checks": checks,
    }


def resolve_consensus_row_metrics(
    item: Dict[str, Any],
    m_rev: Optional[float],
    m_ni: Optional[float],
) -> Dict[str, Any]:
    """E1 单一共享口径函数：同时供 dcf_engine、build_dcf_xlsx 与 xlsx_alt_builders 调用。"""
    c_rev = item.get("revenue")
    c_ni = item.get("attributable_net_income")
    rev_diff = (
        round((m_rev / c_rev - 1.0) * 100.0, 2)
        if (m_rev is not None and _is_numeric(c_rev) and float(c_rev) > 0)
        else None
    )

    basis_align = item.get("basis_alignment") or ""
    sbc_add = float(item["sbc_addback"]) if _is_numeric(item.get("sbc_addback")) else None
    raw_adj_ni = float(item["model_adjusted_ni"]) if _is_numeric(item.get("model_adjusted_ni")) else None
    if raw_adj_ni is not None:
        model_adj_ni: Optional[float] = round(raw_adj_ni, 2)
        comp_basis = item.get("comparison_basis") or "adjusted (显式调整后同口径)"
        basis_aligned = True
        basis_mismatch = False
    elif sbc_add is not None and m_ni is not None:
        model_adj_ni = round(float(m_ni) + sbc_add, 2)
        comp_basis = item.get("comparison_basis") or "adjusted (IFRS+SBC)"
        basis_aligned = True
        basis_mismatch = False
    else:
        model_adj_ni = None
        hint_txt = f"{item.get('note', '')} {item.get('consensus_basis', '')}".lower()
        looks_non_ifrs = any(tok in hint_txt for tok in _NON_IFRS_HINT_RE)
        if basis_align == "same":
            comp_basis = item.get("comparison_basis") or "same"
            basis_aligned = True
            basis_mismatch = False
        elif looks_non_ifrs and _is_numeric(c_ni) and m_ni is not None:
            comp_basis = item.get("comparison_basis") or "mismatch (IFRS vs Non-IFRS)"
            basis_aligned = False
            basis_mismatch = True
        else:
            comp_basis = item.get("comparison_basis") or "same"
            basis_aligned = True
            basis_mismatch = False

    ni_for_diff = model_adj_ni if model_adj_ni is not None else m_ni
    ni_diff = (
        round((ni_for_diff / c_ni - 1.0) * 100.0, 2)
        if (ni_for_diff is not None and _is_numeric(c_ni) and float(c_ni) > 0)
        else None
    )
    return {
        "consensus_revenue": c_rev,
        "consensus_net_income": c_ni,
        "revenue_diff_pct": rev_diff,
        "model_adjusted_ni": model_adj_ni,
        "sbc_addback": sbc_add,
        "ni_diff_pct": ni_diff,
        "basis_aligned": basis_aligned,
        "basis_mismatch_warning": basis_mismatch,
        "comparison_basis": comp_basis,
    }


def compute_consensus_comparison(m: Dict[str, Any], base_res: Dict[str, Any]) -> Optional[List[Dict[str, Any]]]:
    _, norm_rows = normalize_consensus_years(m)
    if not norm_rows:
        return None
    proj_by_year = {p["year"]: p for p in base_res["projections"]}
    rows = []
    for item in norm_rows:
        yr = int(item["year"])
        p = proj_by_year.get(yr)
        if not p:
            continue
        m_rev = p.get("revenue")
        m_ni = p.get("attributable_net_income")
        rm = resolve_consensus_row_metrics(item, m_rev, m_ni)
        rows.append(
            {
                "year": yr,
                "model_revenue": m_rev,
                "consensus_revenue": rm["consensus_revenue"],
                "revenue_diff_pct": rm["revenue_diff_pct"],
                "model_net_income": m_ni,
                "model_adjusted_ni": rm["model_adjusted_ni"],
                "sbc_addback": rm["sbc_addback"],
                "consensus_net_income": rm["consensus_net_income"],
                "consensus_eps": item.get("eps"),
                "consensus_ni_low": item.get("ni_low"),
                "consensus_ni_high": item.get("ni_high"),
                "ni_diff_pct": rm["ni_diff_pct"],
                "basis_aligned": rm["basis_aligned"],
                "basis_mismatch_warning": rm["basis_mismatch_warning"],
                "comparison_basis": rm["comparison_basis"],
                "note": item.get("note", ""),
            }
        )
    return rows


def compute_ytd_bridge(m: Dict[str, Any], base_res: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    yb = normalize_ytd_bridge(m)
    if not yb:
        return None
    proj0 = base_res["projections"][0] if base_res["projections"] else None
    target_year = yb.get("year") if yb.get("year") is not None else (proj0["year"] if proj0 else None)
    matched_proj = next((p for p in base_res["projections"] if p["year"] == target_year), None)

    if matched_proj is not None:
        m_rev = matched_proj.get("revenue")
        m_ni = matched_proj.get("attributable_net_income")
        target_source = "model_projection"
    else:
        # 兼容 YTD 为基期年（如 2026H1，而预测期从 2027E 起）的场景
        m_rev = yb.get("full_year_target_revenue")
        if m_rev is None:
            m_rev = (m.get("rnpv_model") or {}).get("base_revenue")
        m_ni = yb.get("full_year_target_ni")
        target_source = "full_year_target"

    act_rev = yb.get("actual_revenue")
    act_gp = yb.get("actual_gp")
    act_ni = yb.get("actual_ni")

    imp_rem_rev = yb.get("implied_rem_revenue")
    if imp_rem_rev is None and m_rev is not None and act_rev is not None:
        imp_rem_rev = round(float(m_rev) - float(act_rev), 2)

    imp_rem_ni = yb.get("implied_rem_ni")
    if imp_rem_ni is None and m_ni is not None and act_ni is not None:
        imp_rem_ni = round(float(m_ni) - float(act_ni), 2)

    rev_comp = round(float(act_rev) / float(m_rev) * 100.0, 1) if (act_rev is not None and m_rev and float(m_rev) > 0) else None
    ni_comp = round(float(act_ni) / float(m_ni) * 100.0, 1) if (act_ni is not None and m_ni and float(m_ni) > 0) else None

    return {
        "period": yb.get("period", ""),
        "year": target_year,
        "target_source": target_source,
        "actual_revenue": act_rev,
        "actual_gp": act_gp,
        "actual_ni": act_ni,
        "model_revenue": m_rev,
        "model_ni": m_ni,
        "implied_rem_revenue": imp_rem_rev,
        "implied_rem_ni": imp_rem_ni,
        "ytd_revenue_completion_pct": rev_comp,
        "ytd_ni_completion_pct": ni_comp,
        "note": yb.get("note", ""),
    }


def _import_alt_valuations() -> Any:
    """延迟导入同目录 alt_valuations.py，避免循环依赖。"""
    try:
        import alt_valuations  # type: ignore

        return alt_valuations
    except ImportError:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        if script_dir not in sys.path:
            sys.path.insert(0, script_dir)
        import alt_valuations  # type: ignore

        return alt_valuations


def run_model(m: Dict[str, Any], strict: bool = False, strict_depth: bool = False, strict_variant: bool = False) -> Dict[str, Any]:
    method = resolve_valuation_method(m)
    method_mismatch_msg = _check_archetype_method_alignment(m, method)
    v_tup = parse_schema_version_tuple(m)
    depth_active = is_depth_gate_active(m, strict_depth=strict_depth)
    variant_active = is_variant_gate_active(m, strict_variant=strict_variant)
    ver_out = "4.0" if v_tup >= (4, 0) else ("3.6" if variant_active else ("3.3" if depth_active else "3.2"))
    valid_source_ids = {
        str(s["id"]) for s in (m.get("sources") or []) if isinstance(s, dict) and s.get("id") is not None
    }
    if method != "dcf":
        alt = _import_alt_valuations()
        if method == "residual_income":
            res = alt.run_residual_income(m, strict_depth=strict_depth)
        elif method == "rnpv":
            res = alt.run_rnpv(m, strict_depth=strict_depth)
        elif method == "sotp":
            res = alt.run_sotp(m, strict_depth=strict_depth)
        else:
            raise ValueError(f"不支持的 valuation_method: {method}")
        # E2: 强制统一注入 schema_version（不再用 setdefault 被 alt_valuations 的 3.3 绕过）
        res["schema_version"] = ver_out
        res.setdefault("valuation_method", method)
        res.setdefault("archetype", resolve_archetype(m, method))
        res.setdefault("earnings_quality", compute_earnings_quality(m))
        warnings_alt = res.setdefault("warnings", [])
        gov_alt = evaluate_governance_scorecard(m)
        res["governance_summary"] = gov_alt
        res.setdefault("raw_net_debt", res.get("net_debt", 0.0))
        res.setdefault("cash_haircut_pct", float(gov_alt["effective_cash_haircut_pct"]) if gov_alt else 0.0)
        res.setdefault("cash_haircut_amount", 0.0)
        fair_anchor_alt = compute_fair_value_anchor(res, m)
        res["fair_value_anchor"] = fair_anchor_alt
        comps_alt = compute_trading_comps_band(m, res, anchor_val=fair_anchor_alt["value"] if v_tup >= (4, 0) else None)
        res["comps_band"] = comps_alt
        res["terminal_fade_check"] = None
        res["stress_checks"] = None

        # E2: 四大引擎公共 R5 同口径拦截
        cons_alt = res.get("consensus_comparison") or []
        mismatch_alt = [str(r["year"]) for r in cons_alt if isinstance(r, dict) and r.get("basis_mismatch_warning")]
        if mismatch_alt:
            msg_mm = (
                f"一致预期口径告警：{', '.join(mismatch_alt)} 年存在 IFRS vs Non-IFRS 跨口径直接相减，"
                "请补充 sbc_addback 或 model_adjusted_ni（仅用于利润偏差对比，严禁加回 UFCF）。"
            )
            if msg_mm not in warnings_alt:
                warnings_alt.append(msg_mm)
        rigor_alt = res.setdefault("rigor_check", {})
        if variant_active and mismatch_alt:
            for ck in rigor_alt.get("checks", []):
                if ck.get("id") == "R5":
                    ck["pass"] = False
                    ck["detail"] = f"{ck.get('detail', '')} [跨口径未对齐: {', '.join(mismatch_alt)}]"
            rigor_alt["score"] = sum(1 for c in rigor_alt.get("checks", []) if c.get("pass"))

        # E2: 四大引擎公共 R8 预期差门禁
        disc_alt = float(res.get("cost_of_equity_re") or res.get("wacc") or 0.0) if method == "residual_income" else float(res.get("wacc") or 0.0)
        res_extra = res.get("sotp") if method == "sotp" else (res.get("rnpv") if method == "rnpv" else res.get("financials"))
        vp_alt = evaluate_variant_perception(
            m=m,
            wacc=disc_alt,
            reverse_implied=res.get("reverse_implied"),
            scenarios_out=res.get("scenarios") or [],
            weighted_summary=res.get("weighted"),
            valid_source_ids=valid_source_ids,
            base_mid=(res.get("valuation_range") or {}).get("base_mid"),
            method=method,
            res_extra=res_extra,
            comps_band=comps_alt,
            anchor_val=fair_anchor_alt["value"] if v_tup >= (4, 0) else None,
        )
        res["variant_perception_check"] = vp_alt
        if vp_alt.get("triggered") and not vp_alt.get("passed"):
            vp_warn = f"预期差告警（R8）：{vp_alt['detail']}"
            if vp_warn not in warnings_alt:
                warnings_alt.append(vp_warn)
        apply_variant_gate_to_rigor(rigor_alt, vp_alt, variant_active)

        if method_mismatch_msg:
            warnings_alt.append(method_mismatch_msg)
            if strict:
                rigor_alt.setdefault("blockers", []).append(method_mismatch_msg)
        return res

    validate_model(m)
    arch = resolve_archetype(m, "dcf")
    cap_info = compute_wacc_and_net_debt(m)
    wacc = cap_info["wacc"]
    re = cap_info["re"]
    net_debt = cap_info["net_debt"]
    minority = cap_info["minority"]

    ind_res = compute_industry_model(m)
    base_res = run_single_dcf(m, cap_info, None, ind_res)
    reverse_implied = compute_reverse_implied(m, cap_info, base_res)

    cur_price = float(m["current_price"])
    pgm_vps = base_res["pgm"]["value_per_share"]
    em_vps = base_res["em"]["value_per_share"]
    mid_vps = round((pgm_vps + em_vps) / 2.0, 4)

    warnings: List[str] = []
    if method_mismatch_msg:
        warnings.append(method_mismatch_msg)
    for sw in base_res.get("_seg_warnings", []):
        if sw not in warnings:
            warnings.append(sw)

    # 互联网 user_funnel 递延收入与正 nwc_pct_revenue 重复计算提示
    has_deferred_funnel = any(
        isinstance(sr.get("user_funnel_detail"), dict) and sr["user_funnel_detail"].get("has_deferred")
        for sr in base_res.get("segment_projections", [])
    )
    if has_deferred_funnel and _param_has_positive(m.get("nwc_pct_revenue")):
        warnings.append(
            "检测到 user_funnel 启用递延收入滚动（delta_deferred_revenue）且同时配置了正 nwc_pct_revenue："
            "请确认 NWC 口径已剔除合同负债/递延收入，避免与递延现金流重复计算。"
        )

    if base_res["pgm"]["terminal_value_share_of_ev"] > 0.75:
        warnings.append(
            f"PGM 终值现值占 EV {base_res['pgm']['terminal_value_share_of_ev']*100:.1f}%（>75%），估值对终值假设高度敏感。"
        )
    if base_res["em"]["terminal_value_share_of_ev"] > 0.75:
        warnings.append(
            f"EM 终值现值占 EV {base_res['em']['terminal_value_share_of_ev']*100:.1f}%（>75%），估值对终值假设高度敏感。"
        )

    # 终值稳态与方法分歧检查
    terminal_steady_state_check = compute_terminal_steady_state_check(m, base_res, warnings)
    denom_div = min(abs(pgm_vps), abs(em_vps))
    if denom_div > 1e-9:
        method_divergence_pct: Optional[float] = round(abs(pgm_vps - em_vps) / denom_div * 100.0, 2)
    else:
        method_divergence_pct = None
    if method_divergence_pct is not None and method_divergence_pct > 25.0:
        warnings.append(
            f"双方法估值分歧过大：PGM({pgm_vps:.2f}) 与 EM({em_vps:.2f}) 相对分歧 {method_divergence_pct:.1f}%（>25%），"
            f"请以主方法 PGM 为核心锚并核查退出倍数或终值假设。"
        )

    sens_pgm, sens_em = compute_sensitivity(m, cap_info, ind_res)

    # 三情景概率加权
    scenarios_out = []
    w_pgm_sum = 0.0
    w_em_sum = 0.0
    w_total = 0.0
    stub_fraction = float(base_res.get("stub_fraction", 0.0) or 0.0)
    for sc in m.get("scenarios", []):
        wt = float(sc["weight"])
        sc_res = run_single_dcf(m, cap_info, sc.get("overrides", {}), ind_res)
        p_v = sc_res["pgm"]["value_per_share"]
        e_v = sc_res["em"]["value_per_share"]
        m_v = round((p_v + e_v) / 2.0, 4)
        w_pgm_sum += wt * p_v
        w_em_sum += wt * e_v
        w_total += wt
        first_p = sc_res["projections"][0]
        last_p = sc_res["projections"][-1]
        key_p = (
            sc_res["projections"][1]
            if (base_res["base_is_transition"] and stub_fraction == 0.0 and len(sc_res["projections"]) > 1)
            else first_p
        )
        scenarios_out.append(
            {
                "name": sc["name"],
                "weight": wt,
                "note": sc.get("note", ""),
                "wacc": round(sc_res["assumptions_used"]["wacc"], 6),
                "first_disc_year": key_p["year"],
                "first_disc_revenue": key_p["revenue"],
                "first_disc_attr_ni": key_p.get("attributable_net_income"),
                "terminal_year": last_p["year"],
                "terminal_revenue": last_p["revenue"],
                "terminal_ebit_margin": last_p["ebit_margin"],
                "terminal_attr_ni": last_p.get("attributable_net_income"),
                "pgm_vps": p_v,
                "em_vps": e_v,
                "mid_vps": m_v,
                "upside_vs_current_pct": round((m_v / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
            }
        )

    weighted_summary = None
    if scenarios_out and abs(w_total - 1.0) <= 1e-4:
        w_mid = (w_pgm_sum + w_em_sum) / 2.0
        weighted_summary = {
            "weighted_pgm": round(w_pgm_sum, 4),
            "weighted_em": round(w_em_sum, 4),
            "weighted_mid": round(w_mid, 4),
            "upside_vs_current_pct": round((w_mid / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
            "deviation_vs_weighted": deviation_assessment(cur_price, w_mid),
        }

    cons_comp = compute_consensus_comparison(m, base_res)
    mismatch_years = [str(r["year"]) for r in (cons_comp or []) if r.get("basis_mismatch_warning")]
    if mismatch_years:
        msg_mm = (
            f"一致预期口径告警：{', '.join(mismatch_years)} 年存在 IFRS vs Non-IFRS 跨口径直接相减，"
            "请补充 sbc_addback 或 model_adjusted_ni（仅用于利润偏差对比，严禁加回 UFCF）。"
        )
        if msg_mm not in warnings:
            warnings.append(msg_mm)

    earnings_quality = compute_earnings_quality(m)
    terminal_fade_check = compute_terminal_fade_check(m, cap_info, base_res)
    if terminal_fade_check and terminal_fade_check.get("high_tv_tier") in ("elevated", "extreme"):
        fd_diff = terminal_fade_check.get("fade_diff_pct")
        fd_s = f"{fd_diff:+.1f}%" if fd_diff is not None else "N/A"
        warnings.append(
            f"终值衰减对照（fade_years={terminal_fade_check['fade_years_used']}）："
            f"标准 PGM={terminal_fade_check['vps_standard']:.2f} vs 衰减版={terminal_fade_check['vps_fade']:.2f}（差异 {fd_s}）。"
        )

    stress_checks: Optional[Dict[str, Any]] = None
    try:
        sc_50 = run_single_dcf(m, cap_info, {"wacc_override": wacc + 0.005}, ind_res)
        sc_150 = run_single_dcf(m, cap_info, {"wacc_override": wacc + 0.015}, ind_res)
        v50 = float(sc_50["pgm"]["value_per_share"])
        v150 = float(sc_150["pgm"]["value_per_share"])
        stress_checks = {
            "wacc_plus_50bp_vps": round(v50, 4),
            "wacc_plus_50bp_upside_pct": round((v50 / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
            "wacc_plus_150bp_vps": round(v150, 4),
            "wacc_plus_150bp_downside_pct": round(max(0.0, -(v150 / cur_price - 1.0) * 100.0), 2) if cur_price > 0 else None,
        }
    except Exception:
        stress_checks = None

    # 预装配核心估值结果以计算 fair_value_anchor 与 comps_band
    pre_res_dcf = {
        "method_divergence_pct": method_divergence_pct,
        "m2_is_identity_check": False,
        "weighted": weighted_summary,
        "base": base_res,
        "valuation_range": {"base_mid": mid_vps, "current_price": cur_price},
        "net_debt": net_debt,
        "minority": minority,
    }
    fair_value_anchor = compute_fair_value_anchor(pre_res_dcf, m)
    anchor_for_gate = fair_value_anchor["value"] if v_tup >= (4, 0) else None
    comps_band = compute_trading_comps_band(m, pre_res_dcf, anchor_val=anchor_for_gate)

    vp_check = evaluate_variant_perception(
        m=m,
        wacc=wacc,
        reverse_implied=reverse_implied,
        scenarios_out=scenarios_out,
        weighted_summary=weighted_summary,
        valid_source_ids=valid_source_ids,
        base_mid=mid_vps,
        method="dcf",
        comps_band=comps_band,
        anchor_val=anchor_for_gate,
    )
    if vp_check.get("triggered") and not vp_check.get("passed"):
        vp_warn = f"预期差告警（R8）：{vp_check['detail']}"
        if vp_warn not in warnings:
            warnings.append(vp_warn)

    ytd_out = compute_ytd_bridge(m, base_res)
    sotp_cc = compute_sotp_cross_check(m, cap_info)
    research_depth = compute_research_depth(m, method="dcf")
    for hw in research_depth.get("source_hygiene_warnings", []):
        if hw not in warnings:
            warnings.append(hw)
    r7 = evaluate_research_depth_gate(m, research_depth, method="dcf", base_res=base_res)
    research_depth["depth_gate"] = r7
    rigor = evaluate_model_rigor(m, base_res, strict=strict, warnings_out=warnings, cons_comp=cons_comp)
    # v3.6 下 R5 拦截 IFRS vs Non-IFRS 跨口径未对齐
    if variant_active and mismatch_years:
        for ck in rigor.get("checks", []):
            if ck.get("id") == "R5":
                ck["pass"] = False
                ck["detail"] = f"{ck['detail']} [跨口径未对齐: {', '.join(mismatch_years)}]"
        rigor["score"] = sum(1 for c in rigor.get("checks", []) if c.get("pass"))
    apply_depth_gate_to_rigor(rigor, r7, depth_active)
    apply_variant_gate_to_rigor(rigor, vp_check, variant_active)
    if method_mismatch_msg and strict:
        rigor.setdefault("blockers", []).append(method_mismatch_msg)

    # 清理内部 raw 字段
    clean_base = {k: v for k, v in base_res.items() if not k.startswith("_")}
    clean_ind = None
    if ind_res is not None:
        clean_ind = {k: v for k, v in ind_res.items() if not k.startswith("_")}

    return {
        "schema_version": ver_out,
        "valuation_method": "dcf",
        "archetype": arch,
        "coverage_status": "full",
        "valuation_roles": {"m1": "primary_pgm", "m2": "cross_check_em"},
        "method_divergence_pct": method_divergence_pct,
        "terminal_steady_state_check": terminal_steady_state_check,
        "method_labels": dict(DCF_METHOD_LABELS),
        "code": m.get("code"),
        "name": m.get("name"),
        "currency": m.get("currency", "CNY"),
        "price_currency": m.get("price_currency", m.get("currency", "CNY")),
        "unit": m.get("unit", f"百万{m.get('currency', 'CNY')}"),
        "fx_rate": float(m.get("fx_rate", 1.0)),
        "base_year": int(m["base_year"]),
        "forecast_years": get_forecast_years(m),
        "wacc": round(wacc, 6),
        "cost_of_equity_re": round(re, 6),
        "rd_after_tax": round(cap_info["rd_after_tax"], 6),
        "equity_weight": round(cap_info["w_e"], 6),
        "debt_weight": round(cap_info["w_d"], 6),
        "equity_mkt_cap_rep": round(cap_info["equity_mkt_cap_rep"], 2),
        "total_cash": round(cap_info["total_cash"], 2),
        "total_debt": round(cap_info["total_debt"], 2),
        "associates": round(cap_info["associates"], 2),
        "non_operating_assets": round(cap_info["non_operating_assets"], 2),
        "raw_net_debt": round(cap_info["raw_net_debt"], 2),
        "cash_haircut_pct": round(cap_info["cash_haircut_pct"], 4),
        "cash_haircut_amount": round(cap_info["cash_haircut_amount"], 2),
        "governance_summary": cap_info["governance_summary"],
        "net_debt": round(net_debt, 2),
        "minority": round(minority, 2),
        "minority_valuation_basis": cap_info["minority_valuation_basis"],
        "industry": clean_ind,
        "base": clean_base,
        "financials": None,
        "rnpv": None,
        "sotp": None,
        "reverse_implied": reverse_implied,
        "valuation_range": {
            "per_share_low": round(min(pgm_vps, em_vps), 4),
            "per_share_high": round(max(pgm_vps, em_vps), 4),
            "base_mid": mid_vps,
            "current_price": cur_price,
        },
        "deviation_pgm": deviation_assessment(cur_price, pgm_vps),
        "deviation_em": deviation_assessment(cur_price, em_vps),
        "warnings": warnings,
        "sensitivity_pgm": sens_pgm,
        "sensitivity_em": sens_em,
        "scenarios": scenarios_out,
        "weighted": weighted_summary,
        "fair_value_anchor": fair_value_anchor,
        "terminal_fade_check": terminal_fade_check,
        "stress_checks": stress_checks,
        "comps_band": comps_band,
        "consensus_comparison": cons_comp,
        "ytd_bridge": ytd_out,
        "sotp_cross_check": sotp_cc,
        "earnings_quality": earnings_quality,
        "variant_perception_check": vp_check,
        "research_depth": research_depth,
        "rigor_check": rigor,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="三维股票评级体系 · 业务驱动估值引擎 v4.0（DCF / RI / rNPV / SOTP）")
    parser.add_argument("model_json", help="输入 model.json 路径")
    parser.add_argument("-o", "--output", default=None, help="输出 dcf_result.json 路径（省略则打印到 stdout）")
    parser.add_argument(
        "--strict-rigor",
        action="store_true",
        help="严格模式：要求 L0 得分达标（v1–3.2 须≥5/6；v3.3–3.5 须≥6/7；v3.6+/v4.0 须≥7/8且R1/R2/R6/R7/R8必过），未通过 exit 2 且不落盘",
    )
    parser.add_argument(
        "--strict-depth",
        action="store_true",
        help="启用研究深度硬门禁 R7（去重信源≥15/25、覆盖≥4/5类含竞品与行业、核心分部≥70%深拆、前瞻判断≥2、Biotech必配台账禁打包>10%）",
    )
    parser.add_argument(
        "--strict-variant",
        action="store_true",
        help="启用 v3.6+/v4.0 R8 预期差硬门禁与 R5 同口径强校验",
    )
    args = parser.parse_args()

    with open(args.model_json, "r", encoding="utf-8") as f:
        model = json.load(f)

    result = run_model(model, strict=args.strict_rigor, strict_depth=args.strict_depth, strict_variant=args.strict_variant)
    rigor = result["rigor_check"]

    # 硬门禁先于落盘判定：--strict-rigor / --strict-depth / --strict-variant 失败时直接 exit 2，绝不写入 -o 输出文件
    if args.strict_rigor or args.strict_depth or args.strict_variant:
        checks_by_id = {c["id"]: c for c in rigor.get("checks", [])}
        depth_active = bool(rigor.get("depth_gate_active")) or args.strict_depth
        variant_active = bool(rigor.get("variant_gate_active")) or args.strict_variant
        r1_pass = bool(checks_by_id.get("R1", {}).get("pass", False))
        r2_pass = bool(checks_by_id.get("R2", {}).get("pass", False))
        r6_pass = bool(checks_by_id.get("R6", {}).get("pass", False))
        r7_ck = checks_by_id.get("R7") or (result.get("research_depth") or {}).get("depth_gate") or {}
        r7_pass = bool(r7_ck.get("pass", False))
        r8_ck = checks_by_id.get("R8") or result.get("variant_perception_check") or {}
        r8_pass = bool(r8_ck.get("pass", True))
        blockers = rigor.get("blockers") or []

        gate_fail = False
        req_msg = ""
        if args.strict_depth and not r7_pass:
            gate_fail = True
            req_msg = "R7 研究深度硬门禁未通过"
        if args.strict_variant and not r8_pass:
            gate_fail = True
            req_msg = "R8 预期差闭环门禁未通过"
        if args.strict_rigor:
            max_s = rigor.get("max_score", 6)
            if variant_active and max_s >= 8:
                min_score = 7
                req_msg = "要求 ≥7/8 且 R1 & R2 & R6 & R7 & R8 全部必过"
            elif depth_active and max_s >= 7:
                min_score = 6
                req_msg = "要求 ≥6/7 且 R1 & R2 & R6 & R7 全部必过"
            else:
                min_score = 5
                req_msg = "要求 ≥5/6 且 R1 & R2 & R6 全部必过"
            if (
                rigor["score"] < min_score
                or not r1_pass
                or not r2_pass
                or not r6_pass
                or (depth_active and not r7_pass)
                or (variant_active and not r8_pass)
                or blockers
            ):
                gate_fail = True
        if gate_fail:
            failed = [f"{c['id']}({c['detail']})" for c in rigor.get("checks", []) if not c["pass"]]
            if args.strict_depth and not r7_pass and not any(c.get("id") == "R7" for c in rigor.get("checks", [])):
                failed.append(f"R7({r7_ck.get('detail', '未通过')})")
            if args.strict_variant and not r8_pass and not any(c.get("id") == "R8" for c in rigor.get("checks", [])):
                failed.append(f"R8({r8_ck.get('detail', '未通过')})")
            if blockers:
                failed.extend(f"BLOCKER({b})" for b in blockers)
            print(
                f"[FAIL] 门禁未通过（得分 {rigor['score']}/{rigor['max_score']}，{req_msg}，未写入输出文件）：{'; '.join(failed)}",
                file=sys.stderr,
            )
            return 2

    out_text = json.dumps(result, ensure_ascii=False, indent=2)

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(out_text)
        v_method = result.get("valuation_method", "dcf")
        labels = result.get("method_labels") or DCF_METHOD_LABELS
        disc_name = labels.get("disc_rate_name", "WACC")
        m1_short = labels.get("m1_short", "PGM")
        m2_short = labels.get("m2_short", "EM")
        w_str = f" | 加权中枢={result['weighted']['weighted_mid']:.2f}" if result.get("weighted") else ""
        if v_method == "sotp" and isinstance(result.get("sotp"), dict):
            hd = float(result["sotp"].get("holding_discount", 0.0) or 0.0)
            disc_str = f"{disc_name}={hd*100:.1f}%"
        elif result.get("wacc") is not None:
            disc_str = f"{disc_name}={float(result['wacc'])*100:.2f}%"
        else:
            disc_str = f"{disc_name}=N/A"
        m1_v = float(result["base"]["pgm"]["value_per_share"])
        m2_v = float(result["base"]["em"]["value_per_share"])
        print(
            f"[OK] {result.get('name', '')} {v_method.upper()} v{result.get('schema_version', '3.6')} 完成 | {disc_str} | "
            f"{m1_short}={m1_v:.2f} | {m2_short}={m2_v:.2f}{w_str}"
        )
        base_blk = result.get("base") or {}
        if v_method == "dcf":
            extra = (
                f" | 结构化驱动覆盖率={rigor.get('driver_coverage_pct', 0.0):.1f}% | "
                f"P&L={base_blk.get('pnl_mode')} | D&A={base_blk.get('da_mode')} | NWC={base_blk.get('nwc_mode')}"
            )
        else:
            extra = f" | 方法={labels.get('method_title', v_method)} | 原型={result.get('archetype', '')}"
        print(f"[L0 扎实度] {rigor['score']}/{rigor['max_score']} ({rigor['grade']}){extra}")
        for ck in rigor["checks"]:
            mark = "PASS" if ck["pass"] else "WARN"
            print(f"   [{mark}] {ck['id']} {ck['name']}: {ck['detail']}")
        for w in result.get("warnings", []):
            print(f"[WARN] {w}")
    else:
        print(out_text)

    return 0


if __name__ == "__main__":
    sys.exit(main())
