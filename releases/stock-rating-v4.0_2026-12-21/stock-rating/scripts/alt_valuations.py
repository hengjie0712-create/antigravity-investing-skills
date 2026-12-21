#!/usr/bin/env python3
"""
三维股票评级体系 · 非传统 DCF 机构级估值引擎 v3.1 (alt_valuations.py)

纯 Python 3.9+ 标准库实现，零外部依赖。
供 scripts/dcf_engine.py 按 valuation_method 延迟路由调用，导出三大引擎：
  1. run_residual_income(m) : 金融行业（银行完整支持 / 保险与券商有限覆盖）剩余收益法 (RI-PGM) + 退出 P/B & DDM
  2. run_rnpv(m)            : 创新药管线（Biotech/Pharma）逐管线风险调整净现值 (rNPV) + 峰值销售倍数
  3. run_sotp(m)            : 综合集团/地产开发 分部加总与重估净资产 (SOTP / RNAV)

所有引擎均输出与 dcf_engine.py v3.1 完全一致的统一 dcf_result.json 契约，
便于 build_dcf_xlsx.py / xlsx_alt_builders.py / audit_xlsx.py / render_core_html.py / rating_engine.py / consistency_check.py 无缝消费。
"""

from typing import Any, Dict, List, Optional, Tuple

from dcf_engine import (
    _detect_pipeline_blobs,
    apply_depth_gate_to_rigor,
    compute_consensus_comparison,
    compute_industry_model,
    compute_research_depth,
    compute_sotp_cross_check,
    evaluate_governance_scorecard,
    compute_wacc_and_net_debt,
    compute_ytd_bridge,
    deviation_assessment,
    evaluate_research_depth_gate,
    frange,
    is_depth_gate_active,
    val_at,
)


def _compute_dual_listing_mktcap(m: Dict[str, Any]) -> Dict[str, float]:
    """计算主上市口径市值与双重上市合并市值（汇报币种），供 RI/rNPV/SOTP 共用。"""
    fx_rate = float(m.get("fx_rate", 1.0))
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

    return {
        "primary_basis_mkt_cap_rep": primary_basis_mkt_cap_rep,
        "primary_mkt_cap_rep": primary_mkt_cap_rep,
        "secondary_mkt_cap_rep": secondary_mkt_cap_rep,
        "equity_mkt_cap_rep": equity_mkt_cap_rep,
    }


def _compute_safe_cap_info(
    m: Dict[str, Any],
    wacc_override: Optional[float] = None,
    allow_missing_capm: bool = False,
) -> Dict[str, Any]:
    """
    安全计算资本结构与 WACC：
    - 若具备 CAPM 参数（rf/erp/beta）且有 capital_structure，直接复用 compute_wacc_and_net_debt(m)；
    - 支持 wacc_override 覆写最终 WACC（常用于 Biotech / Pharma 管线 rNPV）；
    - 若 allow_missing_capm=True（如 SOTP 未配 CAPM），仍准确计算净负债/少数股东/市值，WACC 记 0.0。
    """
    has_capm = all(m.get(k) is not None for k in ("rf", "erp", "beta"))
    cs = m.get("capital_structure") or {}

    if has_capm and m.get("capital_structure") is not None:
        m_proxy = dict(m)
        if m_proxy.get("rd") is None:
            m_proxy["rd"] = 0.04
        if m_proxy.get("tax_rate") is None:
            m_proxy["tax_rate"] = 0.15
        cap_info = compute_wacc_and_net_debt(m_proxy)
    else:
        if (not allow_missing_capm) and wacc_override is None:
            raise ValueError("缺少 CAPM 折现率参数（rf/erp/beta）且未提供 wacc_override")
        cash = float(cs.get("cash", 0.0))
        st_inv = float(cs.get("short_term_investments", 0.0))
        total_cash = cash + st_inv
        total_debt = (
            float(cs.get("short_debt", 0.0))
            + float(cs.get("current_noncurrent_debt", 0.0))
            + float(cs.get("long_debt", 0.0))
            + float(cs.get("bonds_payable", 0.0))
            + float(cs.get("lease_liabilities", 0.0))
        )
        associates = float(cs.get("associates_book", 0.0))
        non_op_assets = float(cs.get("non_operating_assets", 0.0))
        minority = float(cs.get("minority", 0.0))
        minority_basis = str(cs.get("minority_valuation_basis", "book"))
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

        mc = _compute_dual_listing_mktcap(m)
        total_cap = mc["equity_mkt_cap_rep"] + total_debt
        w_e = mc["equity_mkt_cap_rep"] / total_cap if total_cap > 0 else 1.0
        w_d = total_debt / total_cap if total_cap > 0 else 0.0

        re_val = 0.0
        rd_at = 0.0
        wacc_val = 0.0
        if has_capm:
            rf = float(m["rf"])
            erp = float(m["erp"])
            beta = float(m["beta"])
            size_p = float(m.get("size_premium", 0.0))
            spec_p = float(m.get("specific_premium", 0.0))
            rd = float(m.get("rd", 0.04))
            tr_src = m.get("wacc_tax_rate", m.get("tax_rate", 0.15))
            tr = float(tr_src[-1]) if isinstance(tr_src, list) and tr_src else float(tr_src or 0.15)
            re_val = rf + beta * erp + size_p + spec_p
            rd_at = rd * (1.0 - tr)
            wacc_val = w_e * re_val + w_d * rd_at

        cap_info = {
            "wacc": wacc_val,
            "re": re_val,
            "rd_after_tax": rd_at,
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
            "equity_mkt_cap_rep": mc["equity_mkt_cap_rep"],
            "primary_basis_mkt_cap_rep": mc["primary_basis_mkt_cap_rep"],
            "primary_mkt_cap_rep": mc["primary_mkt_cap_rep"],
            "secondary_mkt_cap_rep": mc["secondary_mkt_cap_rep"],
            "w_e": w_e,
            "w_d": w_d,
        }

    if wacc_override is not None:
        cap_info["wacc"] = float(wacc_override)
    return cap_info


def _resolve_dual_listing_check(
    m: Dict[str, Any],
    pgm_rep: float,
    em_rep: float,
) -> Optional[Dict[str, Any]]:
    dl = m.get("dual_listing") or {}
    if not dl or dl.get("secondary_price") is None:
        return None
    cur_px = float(m["current_price"])
    fx_rate = float(m.get("fx_rate", 1.0))
    s_px = float(dl["secondary_price"])
    s_fx = float(dl.get("secondary_fx_rate", 1.0))
    pgm_sec = pgm_rep / s_fx if s_fx > 0 else 0.0
    em_sec = em_rep / s_fx if s_fx > 0 else 0.0
    return {
        "secondary_code": dl.get("secondary_code", ""),
        "secondary_currency": dl.get("secondary_currency", m.get("currency", "CNY")),
        "secondary_price": s_px,
        "primary_to_secondary_ratio": round((cur_px * fx_rate) / (s_px * s_fx), 4) if (s_px * s_fx) > 0 else None,
        "secondary_vs_pgm_pct": round((s_px / pgm_sec - 1.0) * 100.0, 2) if pgm_sec > 0 else None,
        "secondary_vs_em_pct": round((s_px / em_sec - 1.0) * 100.0, 2) if em_sec > 0 else None,
    }


def _alt_forecast_years(
    m: Dict[str, Any],
    sub: Dict[str, Any],
    array_keys: Tuple[str, ...],
    default_horizon: int,
) -> List[int]:
    if m.get("forecast_years"):
        return [int(y) for y in m["forecast_years"]]
    if sub.get("forecast_years"):
        return [int(y) for y in sub["forecast_years"]]
    base_year = int(m["base_year"])
    if sub.get("horizon_years") is not None:
        h = int(sub["horizon_years"])
    elif sub.get("horizon") is not None:
        h = int(sub["horizon"])
    elif m.get("horizon") is not None:
        h = int(m["horizon"])
    else:
        h = 0
        for k in array_keys:
            arr = sub.get(k)
            if isinstance(arr, list) and arr:
                h = len(arr)
                break
        if h <= 0:
            h = default_horizon
    return [base_year + t + 1 for t in range(h)]


def _has_source_refs_in_obj(obj: Any) -> bool:
    if isinstance(obj, dict):
        if obj.get("source_id") or obj.get("source_ids"):
            return True
        for v in obj.values():
            if _has_source_refs_in_obj(v):
                return True
    elif isinstance(obj, list):
        for item in obj:
            if _has_source_refs_in_obj(item):
                return True
    return False


def _valid_source_id_set(m: Dict[str, Any]) -> set:
    valid = set()
    for s in m.get("sources") or []:
        if isinstance(s, dict):
            sid = str(s.get("id", "")).strip()
            if sid:
                valid.add(sid)
        elif isinstance(s, str) and s.strip():
            valid.add(s.strip())
    return valid


def _extract_direct_source_ids(obj: Any) -> List[str]:
    if not isinstance(obj, dict):
        return []
    out: List[str] = []
    if obj.get("source_id") is not None:
        sid = str(obj["source_id"]).strip()
        if sid:
            out.append(sid)
    sids = obj.get("source_ids")
    if isinstance(sids, list):
        for item in sids:
            sid = str(item).strip()
            if sid:
                out.append(sid)
    elif isinstance(sids, str) and sids.strip():
        out.append(sids.strip())
    return out


def _collect_all_source_ids(obj: Any) -> List[str]:
    found: List[str] = []
    if isinstance(obj, dict):
        found.extend(_extract_direct_source_ids(obj))
        for k, v in obj.items():
            if k in ("source_id", "source_ids"):
                continue
            found.extend(_collect_all_source_ids(v))
    elif isinstance(obj, list):
        for item in obj:
            found.extend(_collect_all_source_ids(item))
    return found


def _validate_source_refs(obj: Any, valid_ids: set) -> Tuple[bool, List[str], List[str]]:
    refs = _collect_all_source_ids(obj)
    valid_found = [r for r in refs if r in valid_ids]
    invalid_found = [r for r in refs if r not in valid_ids]
    return (len(valid_found) > 0 and len(invalid_found) == 0), valid_found, invalid_found


def _contains_key_recursive(obj: Any, target_key: str) -> bool:
    if isinstance(obj, dict):
        if target_key in obj and obj[target_key] is not None:
            return True
        return any(_contains_key_recursive(v, target_key) for v in obj.values())
    if isinstance(obj, list):
        return any(_contains_key_recursive(x, target_key) for x in obj)
    return False


def _validate_scenarios_structure(scens: Any) -> Tuple[bool, str]:
    if not isinstance(scens, list) or len(scens) < 3:
        return False, f"情景数={len(scens) if isinstance(scens, list) else 0}(需≥3)"
    w_sum = 0.0
    for sc in scens:
        wt = float(sc.get("weight", -1.0))
        if wt < 0.0:
            return False, f"情景「{sc.get('name', '?')}」存在负权重 {wt}"
        w_sum += wt
        if _contains_key_recursive(sc.get("overrides"), "growth_scale"):
            return False, f"情景「{sc.get('name', '?')}」含禁用标量 growth_scale"
    if abs(w_sum - 1.0) > 1e-4:
        return False, f"情景权重和={w_sum:.4f}(需=1.0)"
    return True, f"情景数={len(scens)}且权重和=1.0"


def _compute_method_divergence_pct(v1: float, v2: float) -> Optional[float]:
    denom = min(abs(v1), abs(v2))
    if denom > 1e-6:
        return round(abs(v1 - v2) / denom * 100.0, 2)
    if max(abs(v1), abs(v2)) <= 1e-6:
        return 0.0
    return None


def _has_valid_consensus_or_ytd(
    cons_comp: Optional[List[Dict[str, Any]]],
    ytd_out: Optional[Dict[str, Any]],
) -> Tuple[bool, bool]:
    has_cons = False
    if isinstance(cons_comp, list):
        for row in cons_comp:
            if row.get("consensus_revenue") is not None or row.get("consensus_net_income") is not None:
                has_cons = True
                break
    has_ytd = False
    if isinstance(ytd_out, dict):
        if ytd_out.get("actual_revenue") is not None or ytd_out.get("actual_ni") is not None:
            has_ytd = True
    return has_cons, has_ytd


def _val_at_zero_pad(param: Any, idx: int, year: Optional[int] = None, default: float = 0.0) -> float:
    """有限期费用/现金流取值：list 超出长度补 0.0（防研发/债务到期被末尾非零值错误延展），支持 dict 按年映射。"""
    if param is None:
        return default
    if isinstance(param, dict):
        if year is not None:
            if year in param and param[year] is not None:
                return float(param[year])
            if str(year) in param and param[str(year)] is not None:
                return float(param[str(year)])
        return default
    if isinstance(param, list):
        if idx < len(param) and param[idx] is not None:
            return float(param[idx])
        return default
    return float(param)


def _build_weighted_summary(
    scenarios_out: List[Dict[str, Any]],
    w_pgm_sum: float,
    w_em_sum: float,
    w_total: float,
    cur_price: float,
) -> Optional[Dict[str, Any]]:
    if not scenarios_out or abs(w_total - 1.0) >= 1e-6:
        return None
    w_mid = (w_pgm_sum + w_em_sum) / 2.0
    return {
        "weighted_pgm": round(w_pgm_sum, 4),
        "weighted_em": round(w_em_sum, 4),
        "weighted_mid": round(w_mid, 4),
        "upside_vs_current_pct": round((w_mid / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
        "deviation_vs_weighted": deviation_assessment(cur_price, w_mid),
    }


def _pack_rigor(
    checks: List[Dict[str, Any]],
    driver_cov_pct: float,
    rationale_cov_pct: float,
) -> Dict[str, Any]:
    score = sum(1 for c in checks if c["pass"])
    grade = (
        "机构级 (Institutional)"
        if score >= 5
        else ("进阶 (Intermediate)" if score >= 3 else "粗略版 (Legacy/Coarse)")
    )
    return {
        "score": score,
        "max_score": 6,
        "grade": grade,
        "driver_coverage_pct": round(driver_cov_pct, 1),
        "rationale_coverage_pct": round(rationale_cov_pct, 1),
        "checks": checks,
    }


# ==============================================================================
# 1. 金融行业估值引擎：剩余收益法 (RI-PGM) + 退出 P/B & DDM
# ==============================================================================

def _validate_ri_model(m: Dict[str, Any]) -> None:
    required = ["base_year", "shares", "current_price", "rf", "erp", "beta", "financials_model"]
    missing = [k for k in required if m.get(k) is None]
    if missing:
        raise ValueError(f"residual_income model.json 缺少必需字段: {', '.join(missing)}")
    if float(m["shares"]) <= 0:
        raise ValueError(f"shares 必须大于 0，收到: {m['shares']}")
    if float(m.get("fx_rate", 1.0)) <= 0:
        raise ValueError(f"fx_rate 必须大于 0，收到: {m.get('fx_rate')}")
    fm = m["financials_model"]
    if not isinstance(fm, dict) or fm.get("opening_bv") is None:
        raise ValueError("financials_model 必须为字典且包含 opening_bv")
    if float(fm["opening_bv"]) <= 0:
        raise ValueError(f"financials_model.opening_bv 必须大于 0，收到: {fm['opening_bv']}")
    mode = str(fm.get("mode", "bottom_up" if fm.get("interest_earning_assets") is not None else "explicit_roe"))
    if mode == "bottom_up":
        if fm.get("interest_earning_assets") is None or fm.get("nim") is None:
            raise ValueError("financials_model mode='bottom_up' 必须提供 interest_earning_assets 与 nim")
    elif mode == "explicit_roe":
        if fm.get("roe") is None:
            raise ValueError("financials_model mode='explicit_roe' 必须提供 roe")
    else:
        raise ValueError(f"不支持的 financials_model.mode: {mode}")


def _resolve_ri_re(m: Dict[str, Any], ov: Dict[str, Any]) -> float:
    if ov.get("re") is not None:
        return float(ov["re"])
    rf = float(ov.get("rf", m["rf"]))
    erp = float(ov.get("erp", m["erp"]))
    beta = float(ov.get("beta", m["beta"]))
    size_p = float(ov.get("size_premium", m.get("size_premium", 0.0)))
    spec_p = float(ov.get("specific_premium", m.get("specific_premium", 0.0)))
    return rf + beta * erp + size_p + spec_p + float(ov.get("re_add", 0.0))


def _run_single_ri(
    m: Dict[str, Any],
    fm: Dict[str, Any],
    years: List[int],
    overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    ov = overrides or {}
    H = len(years)
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    cur_px = float(m["current_price"])
    base_is_transition = bool(fm.get("base_is_transition", m.get("base_is_transition", False)))
    if base_is_transition and H < 2:
        raise ValueError("base_is_transition=True 时至少需要 2 个预测年份")

    mode = str(fm.get("mode", "bottom_up" if fm.get("interest_earning_assets") is not None else "explicit_roe"))
    sub_sector = str(fm.get("sub_sector", "bank")).strip().lower()
    coverage_status = "full" if sub_sector == "bank" else "limited"
    opening_bv = float(fm["opening_bv"])
    eff_re = _resolve_ri_re(m, ov)

    term_g = float(
        ov.get(
            "terminal_g",
            ov.get("terminal_growth", fm.get("terminal_g", m.get("terminal_growth", 0.03))),
        )
    )
    if eff_re <= term_g:
        raise ValueError(f"股权成本 re ({eff_re:.4f}) 必须严格大于永续增长率 g ({term_g:.4f})")

    payout_cfg = ov.get("payout_ratio", fm.get("payout_ratio", 0.30))
    has_split_eq = any(
        k in ov or k in fm for k in ("oci_changes", "capital_injection_buyback")
    )
    oci_cfg = ov.get("oci_changes", fm.get("oci_changes", 0.0))
    cap_inj_cfg = ov.get("capital_injection_buyback", fm.get("capital_injection_buyback", 0.0))
    other_eq_cfg = ov.get("other_equity_changes", fm.get("other_equity_changes", 0.0))
    tax_rate_cfg = ov.get("tax_rate", fm.get("tax_rate", m.get("tax_rate", 0.20)))

    nim_add = float(ov.get("nim_add", 0.0))
    ccr_add = float(ov.get("credit_cost_add", 0.0))
    cir_add = float(ov.get("cost_to_income_add", 0.0))
    roe_add = float(ov.get("roe_add", 0.0))
    if mode == "bottom_up" and abs(roe_add) > 1e-12:
        raise ValueError(
            "financials_model mode='bottom_up' 严禁使用 roe_add 往净利润硬加，请改用 nim_add / credit_cost_add / cost_to_income_add / iea_scale 等经营驱动。"
        )
    iea_scale = float(ov.get("iea_scale", 1.0))
    non_int_scale = float(ov.get("non_interest_scale", 1.0))

    prev_close_bv = opening_bv
    prev_rev = float(fm.get("base_revenue", 0.0))

    projections: List[Dict[str, Any]] = []
    detail_rows: List[Dict[str, Any]] = []
    pv_explicit_ri = 0.0
    pv_explicit_div = 0.0

    raw_open_bvs: List[float] = []
    raw_close_bvs: List[float] = []
    raw_attr_nis: List[float] = []
    raw_divs: List[float] = []
    raw_payouts: List[float] = []
    raw_ris: List[float] = []
    raw_roes: List[float] = []

    for t in range(H):
        yr = years[t]
        open_bv_t = opening_bv if t == 0 else prev_close_bv

        if mode == "bottom_up":
            iea_t = val_at(ov.get("interest_earning_assets", fm["interest_earning_assets"]), t, 0.0) * iea_scale
            nim_t = val_at(ov.get("nim", fm["nim"]), t, 0.0) + nim_add
            nii_t = iea_t * nim_t
            non_int_t = val_at(ov.get("non_interest_income", fm.get("non_interest_income", 0.0)), t, 0.0) * non_int_scale
            rev_t = nii_t + non_int_t

            if fm.get("operating_expenses") is not None and fm.get("cost_to_income") is None and ov.get("cost_to_income") is None:
                opex_t = val_at(ov.get("operating_expenses", fm["operating_expenses"]), t, 0.0) + rev_t * cir_add
                cir_t = (opex_t / rev_t) if rev_t != 0 else 0.0
            else:
                cir_t = val_at(ov.get("cost_to_income", fm.get("cost_to_income", 0.30)), t, 0.30) + cir_add
                opex_t = rev_t * cir_t

            ppop_t = rev_t - opex_t

            if fm.get("provision_expense") is not None and fm.get("credit_cost_rate") is None and ov.get("credit_cost_rate") is None:
                prov_t = val_at(ov.get("provision_expense", fm["provision_expense"]), t, 0.0) + iea_t * ccr_add
                ccr_t = (prov_t / iea_t) if iea_t != 0 else 0.0
            else:
                ccr_t = val_at(ov.get("credit_cost_rate", fm.get("credit_cost_rate", 0.0)), t, 0.0) + ccr_add
                prov_t = iea_t * ccr_t

            ebt_t = ppop_t - prov_t
            tr_t = val_at(tax_rate_cfg, t, 0.20)
            tax_t = max(0.0, ebt_t) * tr_t
            ni_t = ebt_t - tax_t

            min_prof_cfg = ov.get("minority_profit", fm.get("minority_profit"))
            if min_prof_cfg is not None:
                min_p_t = val_at(min_prof_cfg, t, 0.0)
            else:
                min_pct = val_at(ov.get("minority_profit_pct", fm.get("minority_profit_pct", 0.0)), t, 0.0)
                min_p_t = ni_t * min_pct

            pref_div_t = val_at(ov.get("preferred_dividends", fm.get("preferred_dividends", 0.0)), t, 0.0)
            attr_ni_t = ni_t - min_p_t - pref_div_t
            roe_t = (attr_ni_t / open_bv_t) if open_bv_t > 0 else 0.0
        else:
            roe_t = val_at(ov.get("roe", fm["roe"]), t, 0.10) + roe_add
            attr_ni_t = open_bv_t * roe_t
            ni_t = attr_ni_t
            rev_t = val_at(fm.get("revenue"), t, attr_ni_t) if fm.get("revenue") is not None else attr_ni_t
            iea_t = None
            nim_t = None
            nii_t = None
            non_int_t = None
            cir_t = None
            opex_t = None
            ppop_t = None
            ccr_t = None
            prov_t = None
            ebt_t = None
            min_p_t = 0.0
            pref_div_t = 0.0

        payout_t = val_at(payout_cfg, t, 0.30)
        div_t = max(0.0, attr_ni_t) * payout_t
        if has_split_eq:
            oci_t = val_at(oci_cfg, t, 0.0)
            cap_inj_t = val_at(cap_inj_cfg, t, 0.0)
            other_eq_t = oci_t + cap_inj_t
        else:
            oci_t = val_at(other_eq_cfg, t, 0.0)
            cap_inj_t = 0.0
            other_eq_t = oci_t
        # Clean-Surplus 净盈余拆分：资本注入/回购调整期末净资产与股东净现金流，绝不污染剩余收益 RI
        close_bv_t = open_bv_t + attr_ni_t - div_t + oci_t + cap_inj_t
        net_sh_cf_t = div_t - cap_inj_t
        bvps_t = close_bv_t / shares
        eps_t = attr_ni_t / shares
        pe_t = ((cur_px * fx_rate) / eps_t) if eps_t > 0 else None
        pb_t = ((cur_px * fx_rate) / bvps_t) if bvps_t > 0 else None
        imp_lev_t = (iea_t / close_bv_t) if (iea_t is not None and close_bv_t > 0) else None

        ri_t = attr_ni_t - eff_re * open_bv_t
        disc_t = (0 if t == 0 else t) if base_is_transition else (t + 1)
        if disc_t > 0:
            df_t = 1.0 / ((1.0 + eff_re) ** disc_t)
            pv_ri_t = ri_t * df_t
            pv_div_t = net_sh_cf_t * df_t
            pv_explicit_ri += pv_ri_t
            pv_explicit_div += pv_div_t
        else:
            df_t = 0.0
            pv_ri_t = 0.0
            pv_div_t = 0.0

        yoy_t = ((rev_t / prev_rev) - 1.0) if prev_rev > 0 else 0.0
        prev_rev = rev_t
        prev_close_bv = close_bv_t

        raw_open_bvs.append(open_bv_t)
        raw_close_bvs.append(close_bv_t)
        raw_attr_nis.append(attr_ni_t)
        raw_divs.append(div_t)
        raw_payouts.append(payout_t)
        raw_ris.append(ri_t)
        raw_roes.append(roe_t)

        proj_rec: Dict[str, Any] = {
            "year": yr,
            "disc_t": disc_t,
            "revenue": round(rev_t, 2),
            "yoy_pct": round(yoy_t * 100.0, 2),
            "ebit": round(ppop_t if ppop_t is not None else attr_ni_t, 2),
            "ebit_margin": round((ppop_t / rev_t) if (ppop_t is not None and rev_t != 0) else roe_t, 4),
            "nopat": round(attr_ni_t, 2),
            "da": 0.0,
            "capex": 0.0,
            "delta_nwc": 0.0,
            "ufcf": round(ri_t, 2),
            "ebitda": round(ppop_t if ppop_t is not None else attr_ni_t, 2),
            "discount_factor": round(df_t, 6),
            "pv_ufcf": round(pv_ri_t, 2),
            "attributable_net_income": round(attr_ni_t, 2),
            "net_income": round(ni_t, 2),
            "eps": round(eps_t, 4),
            "implied_pe": round(pe_t, 2) if pe_t is not None else None,
            "roe": round(roe_t, 4),
            "bvps": round(bvps_t, 4),
            "implied_pb": round(pb_t, 2) if pb_t is not None else None,
            "dividends": round(div_t, 2),
            "net_shareholder_cf": round(net_sh_cf_t, 2),
            "implied_leverage": round(imp_lev_t, 2) if imp_lev_t is not None else None,
            "ri": round(ri_t, 2),
            "pv_ri": round(pv_ri_t, 2),
            "pv_div": round(pv_div_t, 2),
        }
        projections.append(proj_rec)

        detail_row: Dict[str, Any] = {
            "year": yr,
            "disc_t": disc_t,
            "opening_bv": round(open_bv_t, 2),
            "net_income": round(ni_t, 2),
            "attributable_net_income": round(attr_ni_t, 2),
            "payout_ratio": round(payout_t, 4),
            "dividends": round(div_t, 2),
            "oci_changes": round(oci_t, 2),
            "capital_injection_buyback": round(cap_inj_t, 2),
            "other_equity_changes": round(other_eq_t, 2),
            "net_shareholder_cf": round(net_sh_cf_t, 2),
            "closing_bv": round(close_bv_t, 2),
            "implied_leverage": round(imp_lev_t, 2) if imp_lev_t is not None else None,
            "bvps": round(bvps_t, 4),
            "eps": round(eps_t, 4),
            "roe": round(roe_t, 4),
            "equity_charge": round(eff_re * open_bv_t, 2),
            "ri": round(ri_t, 2),
            "discount_factor": round(df_t, 6),
            "pv_ri": round(pv_ri_t, 2),
            "pv_div": round(pv_div_t, 2),
        }
        if mode == "bottom_up":
            detail_row.update(
                {
                    "interest_earning_assets": round(iea_t, 2),
                    "nim": round(nim_t, 6),
                    "net_interest_income": round(nii_t, 2),
                    "non_interest_income": round(non_int_t, 2),
                    "revenue": round(rev_t, 2),
                    "cost_to_income": round(cir_t, 4),
                    "operating_expenses": round(opex_t, 2),
                    "ppop": round(ppop_t, 2),
                    "credit_cost_rate": round(ccr_t, 6),
                    "provision_expense": round(prov_t, 2),
                    "ebt": round(ebt_t, 2),
                    "minority_profit": round(min_p_t, 2),
                    "preferred_dividends": round(pref_div_t, 2),
                }
            )
        detail_rows.append(detail_row)

    bv_anchor = raw_close_bvs[0] if base_is_transition else opening_bv
    last_close_bv = raw_close_bvs[-1]
    last_roe = raw_roes[-1]
    last_payout = raw_payouts[-1] if raw_payouts else 0.30
    term_roe = float(ov.get("terminal_roe", fm.get("terminal_roe", last_roe)))
    term_payout = float(ov.get("terminal_payout", fm.get("terminal_payout", last_payout)))
    max_sustainable_g = term_roe * (1.0 - term_payout)
    sustainable_g_ok = term_g <= max_sustainable_g + 1e-6

    warranted_pb = (term_roe - term_g) / (eff_re - term_g)
    exit_pb_explicit = (ov.get("exit_pb") is not None) or (fm.get("exit_pb") is not None)
    m2_is_identity_check = not exit_pb_explicit
    exit_pb = float(ov.get("exit_pb", fm.get("exit_pb", warranted_pb)))
    exit_pb_premium_pct = (
        round((exit_pb / warranted_pb - 1.0) * 100.0, 2)
        if abs(warranted_pb) > 1e-6
        else None
    )

    n_disc = (H - 1) if base_is_transition else H
    disc_n = (1.0 + eff_re) ** n_disc

    # 方法 1 (pgm 槽): RI-PGM
    tv_ri = last_close_bv * (term_roe - eff_re) / (eff_re - term_g)
    pv_tv_ri = tv_ri / disc_n
    eq_m1 = bv_anchor + pv_explicit_ri + pv_tv_ri
    vps_m1_rep = eq_m1 / shares
    vps_m1 = vps_m1_rep / fx_rate
    tv_share_m1 = (pv_tv_ri / eq_m1) if eq_m1 != 0 else 0.0

    # 方法 2 (em 槽): 退出 P/B + DDM
    tv_pb = last_close_bv * exit_pb
    pv_tv_pb = tv_pb / disc_n
    eq_m2 = pv_explicit_div + pv_tv_pb
    vps_m2_rep = eq_m2 / shares
    vps_m2 = vps_m2_rep / fx_rate
    tv_share_m2 = (pv_tv_pb / eq_m2) if eq_m2 != 0 else 0.0

    term_imp_lev = detail_rows[-1].get("implied_leverage") if detail_rows else None

    return {
        "pnl_mode": f"financials_{mode}",
        "da_mode": "not_applicable",
        "nwc_mode": "not_applicable",
        "base_is_transition": base_is_transition,
        "discount_periods": n_disc,
        "segment_projections": [],
        "projections": projections,
        "pv_explicit_fcf": round(pv_explicit_ri, 2),
        "pgm": {
            "terminal_value": round(tv_ri, 2),
            "pv_terminal_value": round(pv_tv_ri, 2),
            "ev": round(eq_m1, 2),
            "equity_value": round(eq_m1, 2),
            "value_per_share_reporting": round(vps_m1_rep, 4),
            "value_per_share": round(vps_m1, 4),
            "terminal_value_share_of_ev": round(tv_share_m1, 4),
        },
        "em": {
            "terminal_bv": round(last_close_bv, 2),
            "exit_pb": round(exit_pb, 4),
            "warranted_pb": round(warranted_pb, 4),
            "exit_pb_premium_vs_warranted_pct": exit_pb_premium_pct,
            "m2_is_identity_check": m2_is_identity_check,
            "terminal_value": round(tv_pb, 2),
            "pv_terminal_value": round(pv_tv_pb, 2),
            "ev": round(eq_m2, 2),
            "equity_value": round(eq_m2, 2),
            "value_per_share_reporting": round(vps_m2_rep, 4),
            "value_per_share": round(vps_m2, 4),
            "terminal_value_share_of_ev": round(tv_share_m2, 4),
        },
        "assumptions_used": {
            "re": eff_re,
            "wacc": eff_re,
            "terminal_roe": term_roe,
            "terminal_payout": term_payout,
            "terminal_g": term_g,
            "max_sustainable_g": max_sustainable_g,
            "exit_pb": exit_pb,
            "warranted_pb": warranted_pb,
        },
        "financials_detail": {
            "sub_sector": sub_sector,
            "coverage_status": coverage_status,
            "mode": mode,
            "opening_bv": round(opening_bv, 2),
            "bv_anchor": round(bv_anchor, 2),
            "closing_bv_last": round(last_close_bv, 2),
            "bvps_current": round((opening_bv / shares) / fx_rate, 4),
            "bvps_current_reporting": round(opening_bv / shares, 4),
            "bvps_terminal_reporting": round(last_close_bv / shares, 4),
            "terminal_roe": round(term_roe, 6),
            "terminal_payout": round(term_payout, 4),
            "terminal_g": round(term_g, 6),
            "max_sustainable_g": round(max_sustainable_g, 6),
            "sustainable_g_ok": sustainable_g_ok,
            "warranted_pb": round(warranted_pb, 4),
            "exit_pb": round(exit_pb, 4),
            "exit_pb_premium_vs_warranted_pct": exit_pb_premium_pct,
            "m2_is_identity_check": m2_is_identity_check,
            "terminal_implied_leverage": term_imp_lev,
            "pv_explicit_ri": round(pv_explicit_ri, 2),
            "pv_explicit_div": round(pv_explicit_div, 2),
            "projections_detail": detail_rows,
        },
        "_raw": {
            "eff_re": eff_re,
            "term_g": term_g,
            "term_roe": term_roe,
            "term_payout": term_payout,
            "max_sustainable_g": max_sustainable_g,
            "sustainable_g_ok": sustainable_g_ok,
            "exit_pb": exit_pb,
            "warranted_pb": warranted_pb,
            "exit_pb_premium_pct": exit_pb_premium_pct,
            "m2_is_identity_check": m2_is_identity_check,
            "coverage_status": coverage_status,
            "sub_sector": sub_sector,
            "bv_anchor": bv_anchor,
            "last_close_bv": last_close_bv,
            "pv_explicit_ri": pv_explicit_ri,
            "pv_explicit_div": pv_explicit_div,
            "open_bvs": raw_open_bvs,
            "attr_nis": raw_attr_nis,
            "n_disc": n_disc,
            "base_is_transition": base_is_transition,
        },
    }


def _compute_ri_reverse_implied(
    m: Dict[str, Any],
    base_res: Dict[str, Any],
) -> Dict[str, Any]:
    cur_px = float(m["current_price"])
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    raw = base_res["_raw"]
    re = raw["eff_re"]
    term_g = raw["term_g"]
    term_roe = raw["term_roe"]
    bv_anchor = raw["bv_anchor"]
    last_close_bv = raw["last_close_bv"]
    pv_exp_ri = raw["pv_explicit_ri"]
    pv_exp_div = raw["pv_explicit_div"]
    n_disc = raw["n_disc"]
    disc_n = (1.0 + re) ** n_disc

    mkt_cap_primary = cur_px * fx_rate * shares
    opening_bv = float(m["financials_model"]["opening_bv"])
    implied_pb = (mkt_cap_primary / opening_bv) if opening_bv > 0 else None
    implied_roe_gordon = (implied_pb * (re - term_g) + term_g) if implied_pb is not None else None

    if last_close_bv > 0:
        req_tv_ri = (mkt_cap_primary - bv_anchor - pv_exp_ri) * disc_n
        implied_terminal_roe = re + req_tv_ri * (re - term_g) / last_close_bv
        implied_exit_pb = ((mkt_cap_primary - pv_exp_div) * disc_n) / last_close_bv
    else:
        implied_terminal_roe = None
        implied_exit_pb = None

    # 二分法反推现价隐含股权成本 re
    open_bvs = raw["open_bvs"]
    attr_nis = raw["attr_nis"]
    base_is_trans = raw["base_is_transition"]

    def vps_at_re(r: float) -> float:
        pv_ri = 0.0
        for idx, (obv, ni) in enumerate(zip(open_bvs, attr_nis)):
            dt = (0 if idx == 0 else idx) if base_is_trans else (idx + 1)
            if dt > 0:
                pv_ri += (ni - r * obv) / ((1.0 + r) ** dt)
        tv = last_close_bv * (term_roe - r) / (r - term_g)
        eq = bv_anchor + pv_ri + tv / ((1.0 + r) ** n_disc)
        return (eq / shares) / fx_rate

    implied_re: Optional[float] = None
    if cur_px > 0 and last_close_bv > 0:
        lo = max(term_g + 0.0025, 0.005)
        hi = 0.60
        v_lo = vps_at_re(lo)
        v_hi = vps_at_re(hi)
        if v_lo >= cur_px >= v_hi:
            for _ in range(70):
                mid = (lo + hi) / 2.0
                if vps_at_re(mid) > cur_px:
                    lo = mid
                else:
                    hi = mid
            implied_re = round((lo + hi) / 2.0, 6)

    out: Dict[str, Any] = {
        "primary_basis_mkt_cap": round(mkt_cap_primary, 2),
        "implied_pb": round(implied_pb, 4) if implied_pb is not None else None,
        "warranted_pb": round(raw["warranted_pb"], 4),
        "implied_roe": round(implied_roe_gordon, 4) if implied_roe_gordon is not None else None,
        "implied_terminal_roe": round(implied_terminal_roe, 4) if implied_terminal_roe is not None else None,
        "model_terminal_roe": round(term_roe, 4),
        "implied_exit_pb": round(implied_exit_pb, 4) if implied_exit_pb is not None else None,
        "model_exit_pb": round(raw["exit_pb"], 4),
        "implied_re": implied_re,
        "implied_wacc": implied_re,
        "model_re": round(re, 6),
        "model_wacc": round(re, 6),
    }
    dl_chk = _resolve_dual_listing_check(
        m,
        float(base_res["pgm"]["value_per_share_reporting"]),
        float(base_res["em"]["value_per_share_reporting"]),
    )
    if dl_chk is not None:
        out["dual_listing_check"] = dl_chk
    return out


def _compute_ri_sensitivity(
    m: Dict[str, Any],
    fm: Dict[str, Any],
    years: List[int],
    base_res: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    raw = base_res["_raw"]
    base_re = raw["eff_re"]
    term_g = raw["term_g"]
    base_term_roe = raw["term_roe"]
    base_exit_pb = raw["exit_pb"]

    re_lo, re_hi, re_st = fm.get("re_range", m.get("re_range", [-0.02, 0.02, 0.005]))
    roe_lo, roe_hi, roe_st = fm.get("terminal_roe_range", [-0.02, 0.02, 0.005])
    pb_lo, pb_hi, pb_st = fm.get("exit_pb_range", [-0.20, 0.20, 0.05])

    re_axis = [round(base_re + d, 6) for d in frange(re_lo, re_hi, re_st)]
    roe_axis = [round(base_term_roe + d, 6) for d in frange(roe_lo, roe_hi, roe_st)]
    pb_axis = [round(max(0.05, base_exit_pb + d), 4) for d in frange(pb_lo, pb_hi, pb_st)]

    pgm_rows = []
    for tr in roe_axis:
        vals = []
        for r in re_axis:
            if r <= term_g + 1e-6:
                vals.append(None)
            else:
                res = _run_single_ri(m, fm, years, {"re": r, "terminal_roe": tr})
                vals.append(res["pgm"]["value_per_share"])
        pgm_rows.append({"axis_value": tr, "values": vals})

    em_rows = []
    for epb in pb_axis:
        vals = []
        for r in re_axis:
            if r <= term_g + 1e-6:
                vals.append(None)
            else:
                res = _run_single_ri(m, fm, years, {"re": r, "exit_pb": epb})
                vals.append(res["em"]["value_per_share"])
        em_rows.append({"axis_value": epb, "values": vals})

    return (
        {"kind": "pgm", "axis_name": "terminal_roe", "wacc_axis": re_axis, "rows": pgm_rows},
        {"kind": "em", "axis_name": "exit_pb", "wacc_axis": re_axis, "rows": em_rows},
    )


def _evaluate_ri_rigor(
    m: Dict[str, Any],
    fm: Dict[str, Any],
    base_res: Dict[str, Any],
    cons_comp: Optional[List[Dict[str, Any]]] = None,
    ytd_out: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    fin_d = base_res["financials_detail"]
    mode = fin_d["mode"]
    rat = str(fm.get("rationale") or fm.get("note") or fm.get("basis") or "").strip()
    valid_ids = _valid_source_id_set(m)
    fm_fk_ok, fm_valid_refs, fm_invalid_refs = _validate_source_refs(fm, valid_ids)
    ind_fk_ok, ind_valid_refs, ind_invalid_refs = _validate_source_refs(m.get("industry_model"), valid_ids)
    all_invalid_refs = sorted(set(fm_invalid_refs + ind_invalid_refs))

    is_bu = mode == "bottom_up"
    has_rat = len(rat) >= 10
    c1_pass = is_bu and has_rat and fm_fk_ok

    has_bv = float(fm.get("opening_bv", 0.0)) > 0
    has_payout = fm.get("payout_ratio") is not None
    has_term = (fm.get("terminal_roe") is not None) and (
        fm.get("terminal_g") is not None or m.get("terminal_growth") is not None
    )
    has_horizon = len(base_res["projections"]) >= 3
    sust_g_ok = bool(fin_d.get("sustainable_g_ok", False))
    m2_identity = bool(fin_d.get("m2_is_identity_check", True))
    c2_pass = has_bv and has_payout and has_term and has_horizon and sust_g_ok and (not m2_identity)

    ind = m.get("industry_model") or {}
    has_real_ind = bool(
        ind.get("demand_segments")
        or ind.get("cross_checks")
        or ind.get("definitions")
    )
    has_ind_or_peer = (
        has_real_ind
        or bool(fm.get("peer_benchmarks"))
        or bool(fm.get("industry_anchors"))
        or bool(fm.get("cross_checks"))
    )
    c3_pass = has_ind_or_peer

    has_credit_driver = (
        fm.get("credit_cost_rate") is not None
        or fm.get("provision_expense") is not None
        or fm.get("combined_ratio") is not None
    )
    has_cap_logic = bool(
        fm.get("capital_adequacy_note")
        or fm.get("credit_rationale")
        or fm.get("cet1_ratio") is not None
        or fm.get("solvency_ratio") is not None
        or fm.get("npl_coverage_ratio") is not None
    )
    c4_pass = has_credit_driver and has_cap_logic

    has_cons, has_ytd = _has_valid_consensus_or_ytd(cons_comp, ytd_out)
    c5_pass = has_cons or has_ytd

    driver_keys = {
        "nim_add",
        "credit_cost_add",
        "cost_to_income_add",
        "iea_scale",
        "non_interest_scale",
        "payout_ratio",
        "terminal_roe",
        "exit_pb",
    }
    if mode == "explicit_roe":
        driver_keys.add("roe_add")
    scens = m.get("scenarios", [])
    scen_struct_ok, scen_struct_msg = _validate_scenarios_structure(scens)
    driver_scen_cnt = sum(
        1
        for sc in scens
        if any(k in (sc.get("overrides") or {}) for k in driver_keys)
    )
    has_driver_scen = driver_scen_cnt >= 2
    n_sources = len(m.get("sources", []))
    has_valid_refs = (len(fm_valid_refs) + len(ind_valid_refs) > 0) and (len(all_invalid_refs) == 0)
    c6_pass = scen_struct_ok and has_driver_scen and (n_sources >= 4) and has_valid_refs

    fk_note = f"，无效source_id={','.join(all_invalid_refs)}" if all_invalid_refs else ""
    checks = [
        {
            "id": "R1",
            "name": "金融自下而上利润驱动拆解、依据与有效外键引用",
            "pass": c1_pass,
            "detail": f"mode={mode}(需bottom_up), rationale={len(rat)}字(≥10), 有效外键source_ids={'是' if fm_fk_ok else '否'}{fk_note}",
        },
        {
            "id": "R2",
            "name": "完整权益滚动 + 可持续增长约束 + 独立退出 P/B",
            "pass": c2_pass,
            "detail": (
                f"opening_bv={'有' if has_bv else '缺'}, payout={'显式' if has_payout else '缺'}, "
                f"终值={'完整' if has_term else '缺'}, 预测年数={len(base_res['projections'])}, "
                f"g≤ROE*(1-payout)={'通过' if sust_g_ok else '超限FAIL'}, "
                f"独立exit_pb={'有' if not m2_identity else '缺(伪双方法FAIL)'}"
            ),
        },
        {
            "id": "R3",
            "name": "行业/同业估值与 ROE 锚定",
            "pass": c3_pass,
            "detail": f"industry_model实数={'有' if has_real_ind else '无'}, 同业/锚点={'有' if has_ind_or_peer else '缺失'}",
        },
        {
            "id": "R4",
            "name": "信用成本/拨备或资本充足率约束逻辑",
            "pass": c4_pass,
            "detail": f"信用/赔付驱动={'已配' if has_credit_driver else '缺'}, 资本充足/拨备说明={'已配' if has_cap_logic else '缺'}",
        },
        {
            "id": "R5",
            "name": "一致预期分歧校验 / YTD 桥接",
            "pass": c5_pass,
            "detail": f"consensus有效行={'有' if has_cons else '无'}, ytd_bridge实数={'有' if has_ytd else '无'}",
        },
        {
            "id": "R6",
            "name": "≥3 业务驱动情景 + 来源外键可追溯",
            "pass": c6_pass,
            "detail": (
                f"{scen_struct_msg}, 经营驱动情景={driver_scen_cnt}(≥2), "
                f"来源数={n_sources}(≥4), 外键引用={'有效' if has_valid_refs else '缺失/无效'}{fk_note}"
            ),
        },
    ]
    return _pack_rigor(checks, 100.0 if is_bu else 0.0, 100.0 if (is_bu and has_rat and fm_fk_ok) else 0.0)


def run_residual_income(m: Dict[str, Any], strict_depth: bool = False) -> Dict[str, Any]:
    """金融行业（银行完整支持 / 保险与券商有限覆盖）剩余收益法 (RI-PGM) + 退出 P/B & DDM 估值主入口。"""
    _validate_ri_model(m)
    fm = m["financials_model"]
    years = _alt_forecast_years(
        m,
        fm,
        ("interest_earning_assets", "roe", "nim", "payout_ratio"),
        default_horizon=5,
    )
    mc = _compute_dual_listing_mktcap(m)
    ind_res = compute_industry_model(m) if m.get("industry_model") else None
    base_res = _run_single_ri(m, fm, years, None)
    rev_imp = _compute_ri_reverse_implied(m, base_res)

    eff_re = base_res["_raw"]["eff_re"]
    cur_price = float(m["current_price"])
    pgm_vps = base_res["pgm"]["value_per_share"]
    em_vps = base_res["em"]["value_per_share"]
    mid_vps = round((pgm_vps + em_vps) / 2.0, 4)

    warnings: List[str] = []
    fin_d = base_res["financials_detail"]
    coverage_status = fin_d["coverage_status"]
    sub_sector = fin_d["sub_sector"]
    m2_is_identity = bool(fin_d["m2_is_identity_check"])
    method_div_pct = _compute_method_divergence_pct(pgm_vps, em_vps)

    if coverage_status == "limited":
        warnings.append(
            f"子行业 sub_sector='{sub_sector}' 覆盖状态为 limited：当前金融引擎基于银行 IEA/NIM 骨架，"
            f"保险（NBV/EV/CSM）与券商（ADT/两融/自营）尚未建专属子模型，严禁输出高置信度评级。"
        )
    if not fin_d["sustainable_g_ok"]:
        warnings.append(
            f"可持续增长约束失败：terminal_g ({fin_d['terminal_g']*100:.2f}%) > "
            f"terminal_roe*(1-terminal_payout) ({fin_d['max_sustainable_g']*100:.2f}%)，L0 R2 判定 FAIL。"
        )
    if m2_is_identity:
        warnings.append(
            "未显式提供独立可比 exit_pb，M2 默认回退为理论 Warranted P/B 并退化为 M1 代数恒等式（m2_is_identity_check=True），L0 R2 判定 FAIL。"
        )
    exit_prem = fin_d.get("exit_pb_premium_vs_warranted_pct")
    if exit_prem is not None and abs(exit_prem) > 20.0:
        warnings.append(
            f"退出 P/B ({fin_d['exit_pb']:.2f}x) 相对理论 Warranted P/B ({fin_d['warranted_pb']:.2f}x) 偏离 {exit_prem:+.1f}%（>20%），请核验终值 ROE 与折现假设。"
        )
    if method_div_pct is not None and method_div_pct > 25.0:
        warnings.append(
            f"RI-PGM ({pgm_vps:.2f}) 与 退出 P/B+DDM ({em_vps:.2f}) 方法分歧达 {method_div_pct:.1f}%（>25%），请复核终值 ROE 与退出 P/B 口径。"
        )
    if base_res["pgm"]["terminal_value_share_of_ev"] > 0.65:
        warnings.append(
            f"RI-PGM 终值现值占股权价值 {base_res['pgm']['terminal_value_share_of_ev']*100:.1f}%，估值对终值 ROE 与 re 较敏感。"
        )

    sens_pgm, sens_em = _compute_ri_sensitivity(m, fm, years, base_res)

    scenarios_out = []
    w_pgm_sum = 0.0
    w_em_sum = 0.0
    w_total = 0.0
    for sc in m.get("scenarios", []):
        wt = float(sc["weight"])
        sc_res = _run_single_ri(m, fm, years, sc.get("overrides", {}))
        p_v = sc_res["pgm"]["value_per_share"]
        e_v = sc_res["em"]["value_per_share"]
        m_v = round((p_v + e_v) / 2.0, 4)
        w_pgm_sum += wt * p_v
        w_em_sum += wt * e_v
        w_total += wt
        first_p = sc_res["projections"][0]
        last_p = sc_res["projections"][-1]
        key_p = sc_res["projections"][1] if (base_res["base_is_transition"] and len(sc_res["projections"]) > 1) else first_p
        scenarios_out.append(
            {
                "name": sc["name"],
                "weight": wt,
                "note": sc.get("note", ""),
                "wacc": round(sc_res["assumptions_used"]["re"], 6),
                "re": round(sc_res["assumptions_used"]["re"], 6),
                "first_disc_year": key_p["year"],
                "first_disc_revenue": key_p["revenue"],
                "first_disc_attr_ni": key_p.get("attributable_net_income"),
                "terminal_year": last_p["year"],
                "terminal_revenue": last_p["revenue"],
                "terminal_ebit_margin": last_p["ebit_margin"],
                "terminal_attr_ni": last_p.get("attributable_net_income"),
                "terminal_roe": round(sc_res["assumptions_used"]["terminal_roe"], 4),
                "exit_pb": round(sc_res["assumptions_used"]["exit_pb"], 4),
                "pgm_vps": p_v,
                "em_vps": e_v,
                "mid_vps": m_v,
                "upside_vs_current_pct": round((m_v / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
            }
        )

    weighted_summary = _build_weighted_summary(scenarios_out, w_pgm_sum, w_em_sum, w_total, cur_price)
    cons_comp = compute_consensus_comparison(m, base_res)
    ytd_out = compute_ytd_bridge(m, base_res)
    research_depth = compute_research_depth(m, method="residual_income")
    for hw in research_depth.get("source_hygiene_warnings", []):
        if hw not in warnings:
            warnings.append(hw)
    depth_active = is_depth_gate_active(m, strict_depth=strict_depth)
    r7 = evaluate_research_depth_gate(m, research_depth, method="residual_income", base_res=base_res, extra_detail=fin_d)
    research_depth["depth_gate"] = r7
    rigor = _evaluate_ri_rigor(m, fm, base_res, cons_comp, ytd_out)
    apply_depth_gate_to_rigor(rigor, r7, depth_active)

    clean_base = {k: v for k, v in base_res.items() if not k.startswith("_") and k != "financials_detail"}
    clean_ind = {k: v for k, v in ind_res.items() if not k.startswith("_")} if ind_res is not None else None

    return {
        "schema_version": "4.0",
        "valuation_method": "residual_income",
        "archetype": "financials",
        "coverage_status": coverage_status,
        "valuation_roles": {
            "m1": "primary_ri_pgm",
            "m2": "identity_check_only" if m2_is_identity else "cross_check_exit_pb_ddm",
        },
        "method_divergence_pct": method_div_pct,
        "m2_is_identity_check": m2_is_identity,
        "method_labels": {
            "method_title": "剩余收益与 PB-ROE 估值（金融行业）",
            "m1_name": "剩余收益永续法 (RI-PGM)",
            "m2_name": "退出 P/B + DDM",
            "m1_short": "RI-PGM",
            "m2_short": "退出P/B+DDM",
            "disc_rate_name": "股权成本 re",
            "sens1_corner": "终值ROE / re",
            "sens2_corner": "退出P/B / re",
            "sens1_row_fmt": "pct",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "chart4_title": "剩余收益 (RI) 与折现现值轨迹",
            "chart4_s1": "剩余收益 RI",
            "chart4_s2": "PV(RI)",
        },
        "code": m.get("code"),
        "name": m.get("name"),
        "currency": m.get("currency", "CNY"),
        "price_currency": m.get("price_currency", m.get("currency", "CNY")),
        "unit": m.get("unit", f"百万{m.get('currency', 'CNY')}"),
        "fx_rate": float(m.get("fx_rate", 1.0)),
        "base_year": int(m["base_year"]),
        "forecast_years": years,
        "wacc": round(eff_re, 6),
        "cost_of_equity_re": round(eff_re, 6),
        "rd_after_tax": 0.0,
        "equity_weight": 1.0,
        "debt_weight": 0.0,
        "equity_mkt_cap_rep": round(mc["equity_mkt_cap_rep"], 2),
        "total_cash": 0.0,
        "total_debt": 0.0,
        "associates": 0.0,
        "non_operating_assets": 0.0,
        "net_debt": 0.0,
        "minority": 0.0,
        "minority_valuation_basis": "equity_method_excluded",
        "industry": clean_ind,
        "base": clean_base,
        "financials": fin_d,
        "rnpv": None,
        "sotp": None,
        "reverse_implied": rev_imp,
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
        "consensus_comparison": cons_comp,
        "ytd_bridge": ytd_out,
        "research_depth": research_depth,
        "rigor_check": rigor,
    }


# ==============================================================================
# 2. 创新药管线估值引擎：逐管线风险调整净现值 (rNPV) + 峰值销售倍数
# ==============================================================================

def _validate_rnpv_model(m: Dict[str, Any]) -> None:
    required = ["base_year", "shares", "current_price", "rnpv_model"]
    missing = [k for k in required if m.get(k) is None]
    if missing:
        raise ValueError(f"rnpv model.json 缺少必需字段: {', '.join(missing)}")
    if float(m["shares"]) <= 0:
        raise ValueError(f"shares 必须大于 0，收到: {m['shares']}")
    if float(m.get("fx_rate", 1.0)) <= 0:
        raise ValueError(f"fx_rate 必须大于 0，收到: {m.get('fx_rate')}")
    rm = m["rnpv_model"]
    if not isinstance(rm, dict) or not isinstance(rm.get("pipelines"), list) or not rm["pipelines"]:
        raise ValueError("rnpv_model 必须包含非空 pipelines 数组")
    for idx, p in enumerate(rm["pipelines"]):
        for k in ("name", "launch_year", "peak_year", "loe_year"):
            if p.get(k) is None:
                raise ValueError(f"rnpv_model.pipelines[{idx}] 缺少必需字段: {k}")


def _resolve_rnpv_wacc(
    m: Dict[str, Any],
    rm: Dict[str, Any],
    cap_info: Dict[str, Any],
    ov: Dict[str, Any],
) -> float:
    if ov.get("wacc") is not None:
        return float(ov["wacc"])
    if ov.get("wacc_add") is not None:
        return float(cap_info["wacc"]) + float(ov["wacc_add"])
    capm_keys = ("beta", "rf", "erp", "size_premium", "specific_premium", "rd", "tax_rate")
    if any(k in ov and ov[k] is not None for k in capm_keys):
        rf = float(ov.get("rf", m.get("rf", 0.03)))
        erp = float(ov.get("erp", m.get("erp", 0.06)))
        beta = float(ov.get("beta", m.get("beta", 1.1)))
        size_p = float(ov.get("size_premium", m.get("size_premium", 0.0)))
        spec_p = float(ov.get("specific_premium", m.get("specific_premium", 0.0)))
        rd = float(ov.get("rd", m.get("rd", 0.04)))
        tr_src = ov.get("tax_rate", rm.get("tax_rate", m.get("tax_rate", 0.15)))
        tr = float(tr_src[-1]) if isinstance(tr_src, list) and tr_src else float(tr_src)
        re = rf + beta * erp + size_p + spec_p
        rd_at = rd * (1.0 - tr)
        return cap_info["w_e"] * re + cap_info["w_d"] * rd_at
    return float(cap_info["wacc"])


def _rnpv_forecast_years(
    m: Dict[str, Any],
    rm: Dict[str, Any],
) -> Tuple[List[int], int, int, bool]:
    """
    动态延展 rNPV 模拟年限：max(horizon, max(loe_year + tail_years) - base_year)，上限 25 年，
    防止 12 年硬截断切掉晚上市管线的专利期现金流。
    """
    base_year = int(m["base_year"])
    if m.get("forecast_years"):
        base_h = max(len(m["forecast_years"]), max(int(y) for y in m["forecast_years"]) - base_year)
    elif rm.get("forecast_years"):
        base_h = max(len(rm["forecast_years"]), max(int(y) for y in rm["forecast_years"]) - base_year)
    elif rm.get("horizon_years") is not None:
        base_h = int(rm["horizon_years"])
    elif rm.get("horizon") is not None:
        base_h = int(rm["horizon"])
    elif m.get("horizon") is not None:
        base_h = int(m["horizon"])
    else:
        base_h = 12

    default_tail = int(rm.get("loe_tail_years", rm.get("tail_years", 3)))
    max_pipe_end = base_year + base_h
    for p in rm.get("pipelines", []):
        tail_y = int(p.get("tail_years", p.get("loe_tail_years", default_tail)))
        end_y = int(p["loe_year"]) + max(0, tail_y)
        if end_y > max_pipe_end:
            max_pipe_end = end_y

    for sc in m.get("scenarios", []):
        povs = (sc.get("overrides") or {}).get("pipeline_overrides") or {}
        if isinstance(povs, dict):
            for pov in povs.values():
                if isinstance(pov, dict) and pov.get("loe_year") is not None:
                    tail_y = int(pov.get("tail_years", pov.get("loe_tail_years", default_tail)))
                    end_y = int(pov["loe_year"]) + max(0, tail_y)
                    if end_y > max_pipe_end:
                        max_pipe_end = end_y

    needed_h = max(base_h, max_pipe_end - base_year)
    capped = needed_h > 25
    eff_h = min(25, max(1, needed_h))
    years = [base_year + t + 1 for t in range(eff_h)]
    return years, base_h, max_pipe_end, capped


def _resolve_rnpv_accounting_ni(
    acct_ni_cfg: Any,
    idx: int,
    yr: int,
) -> Optional[float]:
    if acct_ni_cfg is None:
        return None
    if isinstance(acct_ni_cfg, dict):
        if yr in acct_ni_cfg and acct_ni_cfg[yr] is not None:
            return float(acct_ni_cfg[yr])
        if str(yr) in acct_ni_cfg and acct_ni_cfg[str(yr)] is not None:
            return float(acct_ni_cfg[str(yr)])
        return None
    if isinstance(acct_ni_cfg, list):
        if idx < len(acct_ni_cfg) and acct_ni_cfg[idx] is not None:
            return float(acct_ni_cfg[idx])
        return None
    return float(acct_ni_cfg)


def _run_single_rnpv(
    m: Dict[str, Any],
    rm: Dict[str, Any],
    cap_info: Dict[str, Any],
    years: List[int],
    overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    ov = overrides or {}
    H = len(years)
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    cur_px = float(m["current_price"])

    eff_wacc = _resolve_rnpv_wacc(m, rm, cap_info, ov)
    if eff_wacc <= -0.99:
        raise ValueError(f"非法 WACC: {eff_wacc}")

    tax_rate_cfg = ov.get("tax_rate", rm.get("tax_rate", m.get("tax_rate", 0.15)))
    peak_mult = float(ov.get("peak_sales_multiple", rm.get("peak_sales_multiple", 3.0)))
    global_pos_scale = float(ov.get("pos_scale", 1.0))
    global_peak_scale = float(ov.get("peak_sales_scale", 1.0))
    global_delay = int(ov.get("launch_delay_years", 0))
    global_rd_scale = float(ov.get("rd_scale", 1.0))
    global_opm_add = float(ov.get("op_margin_add", 0.0))
    pipe_ovs = ov.get("pipeline_overrides") or {}

    net_debt = float(cap_info["net_debt"])
    minority = float(cap_info["minority"])

    tot_risk_adj_sales = [0.0] * H
    tot_com_nopat = [0.0] * H
    tot_com_capex = [0.0] * H
    tot_com_dnwc = [0.0] * H
    tot_pipe_milestones = [0.0] * H
    tot_rd_eff = [0.0] * H
    tot_pipe_cf = [0.0] * H

    pipelines_summary: List[Dict[str, Any]] = []
    seg_projs: List[Dict[str, Any]] = []
    timeline_warnings: List[str] = []
    rd_pos_warnings: List[str] = []
    total_pipeline_rnpv = 0.0
    total_risk_adj_peak = 0.0
    total_unadj_peak = 0.0

    for idx, p in enumerate(rm["pipelines"]):
        pname = p["name"]
        pov = pipe_ovs.get(pname) or pipe_ovs.get(str(idx)) or {}

        base_pos = float(pov.get("pos", p.get("pos", 0.0)))
        eff_pos = max(0.0, min(1.0, base_pos * float(pov.get("pos_scale", global_pos_scale))))

        patients = float(pov.get("target_patients", p.get("target_patients", 0.0)))
        diag_rate = float(pov.get("diagnosis_treat_rate", p.get("diagnosis_treat_rate", 1.0)))
        peak_share = float(pov.get("peak_share", p.get("peak_share", 0.0)))
        annual_price = float(pov.get("annual_price", p.get("annual_price", 0.0)))
        scale_factor = float(pov.get("scale_factor", p.get("scale_factor", 1.0)))
        ps_scale = float(pov.get("peak_sales_scale", global_peak_scale))

        peak_unadj = patients * diag_rate * peak_share * annual_price * scale_factor * ps_scale
        royalty_rate = float(pov.get("royalty_rate", p.get("royalty_rate", 0.0)))
        risk_adj_peak = peak_unadj * eff_pos * (1.0 - royalty_rate)

        delay = int(pov.get("launch_delay_years", global_delay))
        launch_y = int(pov.get("launch_year", p["launch_year"])) + delay
        if pov.get("peak_year") is not None:
            peak_y = int(pov["peak_year"])
        else:
            peak_y = int(p["peak_year"]) + delay
        loe_y = int(pov.get("loe_year", p["loe_year"]))
        if not (launch_y <= peak_y < loe_y):
            timeline_warnings.append(
                f"管线「{pname}」时间轴告警：launch_year={launch_y}, peak_year={peak_y}, loe_year={loe_y} 不满足 launch_y <= peak_y < loe_y。"
            )
        loe_decay = float(pov.get("loe_decay_rate", p.get("loe_decay_rate", 0.30)))
        ramp_curve = pov.get("ramp_curve", p.get("ramp_curve"))

        op_margin_cfg = pov.get("commercial_op_margin", p.get("commercial_op_margin", 0.35))
        opm_add = float(pov.get("op_margin_add", global_opm_add))
        com_capex_cfg = pov.get("commercial_capex_pct", p.get("commercial_capex_pct", rm.get("commercial_capex_pct", 0.0)))
        com_nwc_cfg = pov.get("commercial_nwc_pct", p.get("commercial_nwc_pct", rm.get("commercial_nwc_pct", 0.0)))
        rd_costs_cfg = pov.get("rd_costs", p.get("rd_costs", 0.0))
        rd_pos_weighted_req = bool(pov.get("rd_pos_weighted", p.get("rd_pos_weighted", False)))
        rd_stage_probs = pov.get("rd_stage_probs", p.get("rd_stage_probs"))
        if rd_pos_weighted_req and rd_stage_probs is None:
            rd_pos_warnings.append(
                f"管线「{pname}」设置了 rd_pos_weighted=True 但未提供 rd_stage_probs[]；v3.1 严禁用最终上市 PoS 折减研发费，已按全额研发投入计入（请改用 rd_stage_probs[] 表示各年到达阶段概率）。"
            )
        rd_sc = float(pov.get("rd_scale", global_rd_scale))

        milestones_cfg = pov.get("milestones", p.get("milestones")) or []
        ms_by_year: Dict[int, List[Dict[str, Any]]] = {}
        for ms in milestones_cfg:
            if isinstance(ms, dict) and ms.get("year") is not None:
                ms_by_year.setdefault(int(ms["year"]), []).append(ms)

        y_factors: List[float] = []
        y_sales: List[float] = []
        y_rd: List[float] = []
        y_capex: List[float] = []
        y_dnwc: List[float] = []
        y_ms: List[float] = []
        y_cf: List[float] = []
        y_pv: List[float] = []
        pipe_rnpv = 0.0
        prev_nwc_bal = 0.0

        for t in range(H):
            yr = years[t]
            disc_t = t + 1
            if yr < launch_y:
                cf_fac = 0.0
            elif yr >= loe_y:
                cf_fac = (1.0 - loe_decay) ** (yr - loe_y + 1)
            elif yr <= peak_y:
                if isinstance(ramp_curve, list) and ramp_curve:
                    age = yr - launch_y
                    cf_fac = float(ramp_curve[age]) if age < len(ramp_curve) else float(ramp_curve[-1])
                else:
                    span = max(1, peak_y - launch_y + 1)
                    cf_fac = (yr - launch_y + 1) / span
            else:
                cf_fac = 1.0

            ra_sales_t = peak_unadj * cf_fac * eff_pos * (1.0 - royalty_rate)
            opm_t = val_at(op_margin_cfg, t, 0.35) + opm_add
            tr_t = val_at(tax_rate_cfg, t, 0.15)
            nopat_t = ra_sales_t * opm_t * (1.0 - tr_t)

            com_capex_t = ra_sales_t * val_at(com_capex_cfg, t, 0.0)
            nwc_bal_t = ra_sales_t * val_at(com_nwc_cfg, t, 0.0)
            com_dnwc_t = nwc_bal_t - prev_nwc_bal
            prev_nwc_bal = nwc_bal_t

            ms_cf_t = 0.0
            for ms in ms_by_year.get(yr, []):
                ms_amt = float(ms.get("amount", 0.0))
                ms_prob = eff_pos if bool(ms.get("use_pipeline_pos", False)) else float(ms.get("prob", ms.get("probability", 1.0)))
                ms_tax_mult = (1.0 - tr_t) if bool(ms.get("taxable", True)) else 1.0
                ms_cf_t += ms_amt * ms_prob * ms_tax_mult

            # 有限期研发费超长自动补 0；仅按显式 rd_stage_probs 到达阶段概率折算，严禁用最终上市 PoS 折减研发
            rd_raw_t = _val_at_zero_pad(rd_costs_cfg, t, yr, 0.0) * rd_sc
            if rd_stage_probs is not None:
                rd_eff_t = rd_raw_t * val_at(rd_stage_probs, t, 1.0)
            else:
                rd_eff_t = rd_raw_t

            cf_t = nopat_t - com_capex_t - com_dnwc_t + ms_cf_t - rd_eff_t
            df_t = 1.0 / ((1.0 + eff_wacc) ** disc_t)
            pv_t = cf_t * df_t
            pipe_rnpv += pv_t

            y_factors.append(round(cf_fac, 4))
            y_sales.append(round(ra_sales_t, 2))
            y_rd.append(round(rd_eff_t, 2))
            y_capex.append(round(com_capex_t, 2))
            y_dnwc.append(round(com_dnwc_t, 2))
            y_ms.append(round(ms_cf_t, 2))
            y_cf.append(round(cf_t, 2))
            y_pv.append(round(pv_t, 2))

            tot_risk_adj_sales[t] += ra_sales_t
            tot_com_nopat[t] += nopat_t
            tot_com_capex[t] += com_capex_t
            tot_com_dnwc[t] += com_dnwc_t
            tot_pipe_milestones[t] += ms_cf_t
            tot_rd_eff[t] += rd_eff_t
            tot_pipe_cf[t] += cf_t

        total_pipeline_rnpv += pipe_rnpv
        total_risk_adj_peak += risk_adj_peak
        total_unadj_peak += peak_unadj

        pipelines_summary.append(
            {
                "name": pname,
                "indication": p.get("indication", ""),
                "stage": p.get("stage", ""),
                "pos": round(eff_pos, 4),
                "launch_year": launch_y,
                "peak_year": peak_y,
                "loe_year": loe_y,
                "royalty_rate": round(royalty_rate, 4),
                "peak_unadj_sales": round(peak_unadj, 2),
                "risk_adj_peak_sales": round(risk_adj_peak, 2),
                "rnpv": round(pipe_rnpv, 2),
                "rnpv_per_share": round((pipe_rnpv / shares) / fx_rate, 4),
                "yearly_curve_factors": y_factors,
                "yearly_risk_adj_sales": y_sales,
                "yearly_rd_costs": y_rd,
                "yearly_capex": y_capex,
                "yearly_delta_nwc": y_dnwc,
                "yearly_milestones": y_ms,
                "yearly_cf": y_cf,
                "yearly_pv_cf": y_pv,
                "rationale": p.get("rationale", ""),
                "source_ids": p.get("source_ids") or ([p["source_id"]] if p.get("source_id") else []),
                "has_deep_dive": bool(isinstance(p.get("deep_dive"), dict) and p.get("deep_dive")),
            }
        )
        seg_projs.append(
            {
                "name": pname,
                "driver_type": "rnpv_pipeline",
                "gm_mode": "rnpv_op_margin",
                "base_revenue": 0.0,
                "revenues": y_sales,
                "gross_margins": None,
                "gross_profits": None,
            }
        )

    # 公司级里程碑收入（可选）
    corp_ms_cfg = ov.get("milestones", rm.get("milestones")) or []
    corp_ms_by_year: Dict[int, List[Dict[str, Any]]] = {}
    for ms in corp_ms_cfg:
        if isinstance(ms, dict) and ms.get("year") is not None:
            corp_ms_by_year.setdefault(int(ms["year"]), []).append(ms)
    corp_milestones = [0.0] * H
    pv_corp_milestones = 0.0
    for t in range(H):
        yr = years[t]
        tr_t = val_at(tax_rate_cfg, t, 0.15)
        c_ms_t = 0.0
        for ms in corp_ms_by_year.get(yr, []):
            ms_amt = float(ms.get("amount", 0.0))
            ms_prob = float(ms.get("prob", ms.get("probability", 1.0)))
            ms_tax_mult = (1.0 - tr_t) if bool(ms.get("taxable", True)) else 1.0
            c_ms_t += ms_amt * ms_prob * ms_tax_mult
        corp_milestones[t] = c_ms_t
        pv_corp_milestones += c_ms_t / ((1.0 + eff_wacc) ** (t + 1))

    # 既有商业化业务现值
    ex_fcf_cfg = ov.get("existing_commercial_fcf", rm.get("existing_commercial_fcf"))
    ex_rev_cfg = ov.get("existing_commercial_revenue", rm.get("existing_commercial_revenue"))
    if ex_fcf_cfg is not None:
        existing_fcf = [val_at(ex_fcf_cfg, t, 0.0) for t in range(H)]
        pv_existing = sum(existing_fcf[t] / ((1.0 + eff_wacc) ** (t + 1)) for t in range(H))
    else:
        existing_fcf = [0.0] * H
        pv_existing = float(ov.get("existing_commercial_pv", rm.get("existing_commercial_pv", 0.0)))

    existing_rev = [val_at(ex_rev_cfg, t, 0.0) for t in range(H)] if ex_rev_cfg is not None else [0.0] * H

    # 总部未分配费用现值
    overhead_cfg = ov.get("corporate_overhead", rm.get("corporate_overhead", 0.0))
    ovh_shield = bool(rm.get("corporate_overhead_tax_shield", True))
    overhead_eff = []
    pv_overhead = 0.0
    for t in range(H):
        tr_t = val_at(tax_rate_cfg, t, 0.15)
        oh_t = val_at(overhead_cfg, t, 0.0) * ((1.0 - tr_t) if ovh_shield else 1.0)
        overhead_eff.append(oh_t)
        pv_overhead += oh_t / ((1.0 + eff_wacc) ** (t + 1))

    # 聚合年度预测序列（严格区分风险调整现金流 risk_adjusted_cf 与会计净利润 accounting_ni）
    acct_ni_cfg = ov.get("accounting_ni", rm.get("accounting_ni"))
    projections: List[Dict[str, Any]] = []
    prev_rev = float(rm.get("base_revenue", 0.0))
    raw_net_cfs: List[float] = []
    for t in range(H):
        yr = years[t]
        disc_t = t + 1
        df_t = 1.0 / ((1.0 + eff_wacc) ** disc_t)
        rev_t = tot_risk_adj_sales[t] + existing_rev[t]
        yoy_t = ((rev_t / prev_rev) - 1.0) if prev_rev > 0 else 0.0
        prev_rev = rev_t
        ms_tot_t = tot_pipe_milestones[t] + corp_milestones[t]
        net_cf_t = tot_pipe_cf[t] + existing_fcf[t] + corp_milestones[t] - overhead_eff[t]
        raw_net_cfs.append(net_cf_t)
        pv_cf_t = net_cf_t * df_t
        acct_ni_t = _resolve_rnpv_accounting_ni(acct_ni_cfg, t, yr)
        eps_t = (acct_ni_t / shares) if acct_ni_t is not None else None
        pe_t = ((cur_px * fx_rate) / eps_t) if (eps_t is not None and eps_t > 0) else None
        ebit_proxy = tot_com_nopat[t] - tot_rd_eff[t] - overhead_eff[t]
        ebit_m = (ebit_proxy / rev_t) if rev_t > 0 else 0.0
        projections.append(
            {
                "year": yr,
                "disc_t": disc_t,
                "revenue": round(rev_t, 2),
                "yoy_pct": round(yoy_t * 100.0, 2),
                "ebit": round(ebit_proxy, 2),
                "ebit_margin": round(ebit_m, 4),
                "nopat": round(tot_com_nopat[t], 2),
                "da": 0.0,
                "capex": round(tot_com_capex[t], 2),
                "delta_nwc": round(tot_com_dnwc[t], 2),
                "milestones_cf": round(ms_tot_t, 2),
                "rd_expense": round(tot_rd_eff[t], 2),
                "overhead_after_tax": round(overhead_eff[t], 2),
                "risk_adjusted_cf": round(net_cf_t, 2),
                "ufcf": round(net_cf_t, 2),
                "ebitda": round(ebit_proxy, 2),
                "discount_factor": round(df_t, 6),
                "pv_ufcf": round(pv_cf_t, 2),
                "attributable_net_income": round(acct_ni_t, 2) if acct_ni_t is not None else None,
                "eps": round(eps_t, 4) if eps_t is not None else None,
                "implied_pe": round(pe_t, 2) if pe_t is not None else None,
            }
        )

    # 方法 1 (pgm 槽): 管线基准 rNPV
    ev_m1 = total_pipeline_rnpv + pv_existing + pv_corp_milestones - pv_overhead
    eq_m1 = ev_m1 - net_debt - minority
    vps_m1_rep = eq_m1 / shares
    vps_m1 = vps_m1_rep / fx_rate

    # 方法 2 (em 槽): 风险调整峰值销售倍数
    ev_m2 = total_risk_adj_peak * peak_mult + pv_existing + pv_corp_milestones - pv_overhead
    eq_m2 = ev_m2 - net_debt - minority
    vps_m2_rep = eq_m2 / shares
    vps_m2 = vps_m2_rep / fx_rate

    # 逐年现金余额法现金跑道测算（计入三期研发峰值与到期债务）
    cs = m.get("capital_structure") or {}
    unrestricted_cash = float(
        ov.get(
            "unrestricted_cash",
            rm.get("unrestricted_cash", cs.get("unrestricted_cash", cap_info["total_cash"])),
        )
    )
    safety_floor = float(ov.get("safety_cash_floor", rm.get("safety_cash_floor", rm.get("min_cash_buffer", 0.0))))
    debt_mat_cfg = ov.get("debt_maturities", rm.get("debt_maturities"))
    default_y0_debt = float(cs.get("short_debt", 0.0)) + float(cs.get("current_noncurrent_debt", 0.0))

    cur_cash = unrestricted_cash
    cash_runway_years: Optional[float] = None
    cash_balance_schedule: List[Dict[str, Any]] = []
    for t in range(H):
        yr = years[t]
        if debt_mat_cfg is not None:
            debt_mat_t = max(0.0, _val_at_zero_pad(debt_mat_cfg, t, yr, 0.0))
        else:
            debt_mat_t = default_y0_debt if t == 0 else 0.0
        open_cash_t = cur_cash
        net_delta_t = raw_net_cfs[t] - debt_mat_t
        close_cash_t = open_cash_t + net_delta_t
        cash_balance_schedule.append(
            {
                "year": yr,
                "opening_cash": round(open_cash_t, 2),
                "risk_adjusted_cf": round(raw_net_cfs[t], 2),
                "debt_maturity": round(debt_mat_t, 2),
                "closing_cash": round(close_cash_t, 2),
            }
        )
        if cash_runway_years is None and close_cash_t < safety_floor:
            if open_cash_t <= safety_floor:
                cash_runway_years = round(float(t), 2)
            elif net_delta_t < 0:
                frac = (open_cash_t - safety_floor) / (-net_delta_t)
                cash_runway_years = round(t + frac, 2)
        cur_cash = close_cash_t

    earliest_launch_year = min(ps["launch_year"] for ps in pipelines_summary)
    overall_trough = min((r["closing_cash"] for r in cash_balance_schedule), default=unrestricted_cash)
    peak_funding_gap = round(max(0.0, safety_floor - overall_trough), 2)
    pre_launch_rows = [r for r in cash_balance_schedule if r["year"] < earliest_launch_year]
    if pre_launch_rows:
        pre_launch_trough = min(r["closing_cash"] for r in pre_launch_rows)
        pre_launch_funding_gap = round(max(0.0, safety_floor - pre_launch_trough), 2)
    else:
        pre_launch_funding_gap = peak_funding_gap
    cash_self_sufficient = cash_runway_years is None

    first_yr_debt = cash_balance_schedule[0]["debt_maturity"] if cash_balance_schedule else 0.0
    if rm.get("annual_cash_burn") is not None:
        burn = float(rm["annual_cash_burn"])
    else:
        burn = max(0.0, -(raw_net_cfs[0] - first_yr_debt)) if raw_net_cfs else 0.0

    for ps in pipelines_summary:
        ps["rnpv_share_of_pipeline_pct"] = (
            round(ps["rnpv"] / total_pipeline_rnpv * 100.0, 2) if total_pipeline_rnpv != 0 else 0.0
        )

    return {
        "pnl_mode": "rnpv_pipeline",
        "da_mode": "not_applicable",
        "nwc_mode": "not_applicable",
        "base_is_transition": False,
        "discount_periods": H,
        "segment_projections": seg_projs,
        "projections": projections,
        "pv_explicit_fcf": round(total_pipeline_rnpv, 2),
        "pgm": {
            "terminal_value": 0.0,
            "pv_terminal_value": 0.0,
            "ev": round(ev_m1, 2),
            "equity_value": round(eq_m1, 2),
            "value_per_share_reporting": round(vps_m1_rep, 4),
            "value_per_share": round(vps_m1, 4),
            "terminal_value_share_of_ev": 0.0,
        },
        "em": {
            "terminal_ebitda": round(total_risk_adj_peak, 2),
            "peak_sales_multiple": round(peak_mult, 4),
            "terminal_value": round(total_risk_adj_peak * peak_mult, 2),
            "pv_terminal_value": round(total_risk_adj_peak * peak_mult, 2),
            "ev": round(ev_m2, 2),
            "equity_value": round(eq_m2, 2),
            "value_per_share_reporting": round(vps_m2_rep, 4),
            "value_per_share": round(vps_m2, 4),
            "terminal_value_share_of_ev": round(
                (total_risk_adj_peak * peak_mult / ev_m2) if ev_m2 != 0 else 0.0,
                4,
            ),
        },
        "assumptions_used": {
            "wacc": eff_wacc,
            "peak_sales_multiple": peak_mult,
            "pos_scale": global_pos_scale,
            "peak_sales_scale": global_peak_scale,
        },
        "rnpv_detail": {
            "pipelines_summary": pipelines_summary,
            "total_pipeline_rnpv": round(total_pipeline_rnpv, 2),
            "pv_existing": round(pv_existing, 2),
            "pv_milestones_corp": round(pv_corp_milestones, 2),
            "pv_overhead": round(pv_overhead, 2),
            "total_unadj_peak_sales": round(total_unadj_peak, 2),
            "total_risk_adj_peak_sales": round(total_risk_adj_peak, 2),
            "peak_sales_multiple": round(peak_mult, 4),
            "net_cash": round(-net_debt, 2),
            "unrestricted_cash": round(unrestricted_cash, 2),
            "safety_cash_floor": round(safety_floor, 2),
            "annual_cash_burn": round(burn, 2),
            "cash_runway_years": cash_runway_years,
            "cash_self_sufficient": cash_self_sufficient,
            "pre_launch_funding_gap": pre_launch_funding_gap,
            "peak_funding_gap": peak_funding_gap,
            "cash_balance_schedule": cash_balance_schedule,
            "horizon_years": H,
        },
        "_raw": {
            "eff_wacc": eff_wacc,
            "total_pipeline_rnpv": total_pipeline_rnpv,
            "pv_existing": pv_existing,
            "pv_corp_milestones": pv_corp_milestones,
            "pv_overhead": pv_overhead,
            "total_risk_adj_peak": total_risk_adj_peak,
            "peak_mult": peak_mult,
            "timeline_warnings": timeline_warnings,
            "rd_pos_warnings": rd_pos_warnings,
        },
    }


def _compute_rnpv_reverse_implied(
    m: Dict[str, Any],
    rm: Dict[str, Any],
    cap_info: Dict[str, Any],
    years: List[int],
    base_res: Dict[str, Any],
) -> Dict[str, Any]:
    cur_px = float(m["current_price"])
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    net_debt = float(cap_info["net_debt"])
    minority = float(cap_info["minority"])
    raw = base_res["_raw"]

    mkt_cap_primary = cur_px * fx_rate * shares
    implied_ev = mkt_cap_primary + net_debt + minority
    implied_pipeline_ev = implied_ev - raw["pv_existing"] - raw.get("pv_corp_milestones", 0.0) + raw["pv_overhead"]
    implied_peak_mult = (
        implied_pipeline_ev / raw["total_risk_adj_peak"]
        if raw["total_risk_adj_peak"] > 0
        else None
    )

    # 二分法反推现价隐含 WACC
    implied_wacc: Optional[float] = None
    if cur_px > 0:
        lo, hi = 0.01, 0.60
        v_lo = _run_single_rnpv(m, rm, cap_info, years, {"wacc": lo})["pgm"]["value_per_share"]
        v_hi = _run_single_rnpv(m, rm, cap_info, years, {"wacc": hi})["pgm"]["value_per_share"]
        if v_lo >= cur_px >= v_hi:
            for _ in range(50):
                mid = (lo + hi) / 2.0
                if _run_single_rnpv(m, rm, cap_info, years, {"wacc": mid})["pgm"]["value_per_share"] > cur_px:
                    lo = mid
                else:
                    hi = mid
            implied_wacc = round((lo + hi) / 2.0, 6)

    # 二分法反推现价隐含 PoS 乘数
    implied_pos_mult: Optional[float] = None
    if cur_px > 0:
        lo_p, hi_p = 0.0, 3.0
        vp_lo = _run_single_rnpv(m, rm, cap_info, years, {"pos_scale": lo_p})["pgm"]["value_per_share"]
        vp_hi = _run_single_rnpv(m, rm, cap_info, years, {"pos_scale": hi_p})["pgm"]["value_per_share"]
        if vp_lo <= cur_px <= vp_hi:
            for _ in range(50):
                mid = (lo_p + hi_p) / 2.0
                if _run_single_rnpv(m, rm, cap_info, years, {"pos_scale": mid})["pgm"]["value_per_share"] < cur_px:
                    lo_p = mid
                else:
                    hi_p = mid
            implied_pos_mult = round((lo_p + hi_p) / 2.0, 4)

    out: Dict[str, Any] = {
        "primary_basis_mkt_cap": round(mkt_cap_primary, 2),
        "implied_ev": round(implied_ev, 2),
        "implied_pipeline_ev": round(implied_pipeline_ev, 2),
        "model_pipeline_rnpv": round(raw["total_pipeline_rnpv"], 2),
        "implied_peak_sales_multiple": round(implied_peak_mult, 2) if implied_peak_mult is not None else None,
        "model_peak_sales_multiple": round(raw["peak_mult"], 2),
        "implied_pos_multiplier": implied_pos_mult,
        "implied_wacc": implied_wacc,
        "model_wacc": round(raw["eff_wacc"], 6),
    }
    dl_chk = _resolve_dual_listing_check(
        m,
        float(base_res["pgm"]["value_per_share_reporting"]),
        float(base_res["em"]["value_per_share_reporting"]),
    )
    if dl_chk is not None:
        out["dual_listing_check"] = dl_chk
    return out


def _compute_rnpv_sensitivity(
    m: Dict[str, Any],
    rm: Dict[str, Any],
    cap_info: Dict[str, Any],
    years: List[int],
    base_res: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    base_wacc = base_res["_raw"]["eff_wacc"]
    w_lo, w_hi, w_st = rm.get("wacc_range", m.get("wacc_range", [-0.02, 0.02, 0.005]))
    wacc_axis = [round(max(0.01, base_wacc + d), 6) for d in frange(w_lo, w_hi, w_st)]

    pos_axis = [round(float(x), 4) for x in rm.get("pos_mult_axis", [0.7, 0.85, 1.0, 1.15, 1.3])]
    peak_axis = [round(float(x), 4) for x in rm.get("peak_sales_mult_axis", [0.7, 0.85, 1.0, 1.15, 1.3])]

    pgm_rows = []
    for pm in pos_axis:
        vals = []
        for w in wacc_axis:
            res = _run_single_rnpv(m, rm, cap_info, years, {"wacc": w, "pos_scale": pm})
            vals.append(res["pgm"]["value_per_share"])
        pgm_rows.append({"axis_value": pm, "values": vals})

    em_rows = []
    for sm in peak_axis:
        vals = []
        for w in wacc_axis:
            res = _run_single_rnpv(m, rm, cap_info, years, {"wacc": w, "peak_sales_scale": sm})
            vals.append(res["pgm"]["value_per_share"])
        em_rows.append({"axis_value": sm, "values": vals})

    return (
        {"kind": "pgm", "axis_name": "pos_multiplier", "wacc_axis": wacc_axis, "rows": pgm_rows},
        {"kind": "em", "axis_name": "peak_sales_multiplier", "wacc_axis": wacc_axis, "rows": em_rows},
    )


def _evaluate_rnpv_rigor(
    m: Dict[str, Any],
    rm: Dict[str, Any],
    cap_info: Dict[str, Any],
    base_res: Dict[str, Any],
    cons_comp: Optional[List[Dict[str, Any]]] = None,
    ytd_out: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    pipes = rm.get("pipelines", [])
    summaries = base_res["rnpv_detail"]["pipelines_summary"]
    valid_ids = _valid_source_id_set(m)
    rm_fk_ok, rm_valid_refs, rm_invalid_refs = _validate_source_refs(rm, valid_ids)
    ind_fk_ok, ind_valid_refs, ind_invalid_refs = _validate_source_refs(m.get("industry_model"), valid_ids)
    all_invalid_refs = sorted(set(rm_invalid_refs + ind_invalid_refs))

    tot_weight = sum(max(0.0, float(s["risk_adj_peak_sales"])) for s in summaries)
    epi_weight = 0.0
    rat_weight = 0.0
    missing_rat: List[str] = []

    timeline_ok_all = bool(pipes)
    for p, s in zip(pipes, summaries):
        w = max(0.0, float(s["risk_adj_peak_sales"]))
        epi_ok = (
            float(p.get("target_patients", 0.0)) > 0
            and float(p.get("diagnosis_treat_rate", 0.0)) > 0
            and float(p.get("peak_share", 0.0)) > 0
            and float(p.get("annual_price", 0.0)) > 0
            and 0.0 < float(p.get("pos", 0.0)) <= 1.0
        )
        if epi_ok:
            epi_weight += w
            rat = str(p.get("rationale") or p.get("note") or p.get("basis") or "").strip()
            p_sids = _extract_direct_source_ids(p)
            p_fk_valid = (all(sid in valid_ids for sid in p_sids) if p_sids else True)
            if len(rat) >= 10 and p_fk_valid:
                rat_weight += w
            else:
                missing_rat.append(p.get("name", "?"))
        if not (
            int(p["launch_year"]) <= int(p["peak_year"]) < int(p["loe_year"])
            and p.get("commercial_op_margin") is not None
            and p.get("rd_costs") is not None
        ):
            timeline_ok_all = False

    epi_cov = (epi_weight / tot_weight * 100.0) if tot_weight > 0 else 0.0
    rat_cov = (rat_weight / tot_weight * 100.0) if tot_weight > 0 else 0.0
    c1_pass = (epi_cov >= 70.0) and (rat_cov >= 70.0) and rm_fk_ok

    has_overhead = rm.get("corporate_overhead") is not None
    c2_pass = timeline_ok_all and has_overhead

    ind = m.get("industry_model") or {}
    has_real_ind = bool(
        ind.get("demand_segments")
        or ind.get("cross_checks")
        or ind.get("definitions")
    )
    has_anchor = (
        has_real_ind
        or bool(rm.get("epidemiology_anchors"))
        or bool(rm.get("competitor_benchmarks"))
        or bool(rm.get("cross_checks"))
    )
    c3_pass = has_anchor

    rnpv_d = base_res["rnpv_detail"]
    has_cash = float(rnpv_d.get("unrestricted_cash", cap_info["total_cash"])) > 0
    runway = rnpv_d["cash_runway_years"]
    cash_self_suff = bool(rnpv_d.get("cash_self_sufficient", False))
    runway_ok = (runway is not None) or cash_self_suff or bool(rm.get("cash_runway_note"))
    c4_pass = has_cash and runway_ok

    has_cons, has_ytd = _has_valid_consensus_or_ytd(cons_comp, ytd_out)
    c5_pass = has_cons or has_ytd or bool(rm.get("peer_benchmarks"))

    scens = m.get("scenarios", [])
    scen_struct_ok, scen_struct_msg = _validate_scenarios_structure(scens)
    pipe_scen_cnt = sum(
        1
        for sc in scens
        if bool((sc.get("overrides") or {}).get("pipeline_overrides"))
        or ((sc.get("overrides") or {}).get("launch_delay_years") is not None)
    )
    has_pipe_scen = pipe_scen_cnt >= 2
    n_sources = len(m.get("sources", []))
    has_valid_refs = (len(rm_valid_refs) + len(ind_valid_refs) > 0) and (len(all_invalid_refs) == 0)
    c6_pass = scen_struct_ok and has_pipe_scen and (n_sources >= 4) and has_valid_refs

    r1_extra = f"，缺依据/无效外键管线={','.join(missing_rat)}" if missing_rat else ""
    fk_note = f"，无效source_id={','.join(all_invalid_refs)}" if all_invalid_refs else ""
    checks = [
        {
            "id": "R1",
            "name": "管线流行病学拆解、依据与有效外键引用",
            "pass": c1_pass,
            "detail": (
                f"流行病学覆盖 {epi_cov:.1f}%、依据覆盖 {rat_cov:.1f}%（≥70%），"
                f"有效外键source_ids={'是' if rm_fk_ok else '否'}{r1_extra}{fk_note}"
            ),
        },
        {
            "id": "R2",
            "name": "上市≤峰值<LOE 时间轴 + 商业化利润率 + 研发与总部费用",
            "pass": c2_pass,
            "detail": f"管线时间轴(launch≤peak<loe)/利润率/RD完整={'是' if timeline_ok_all else '否'}, corporate_overhead={'已配' if has_overhead else '缺失'}",
        },
        {
            "id": "R3",
            "name": "流行病学与竞品格局锚定",
            "pass": c3_pass,
            "detail": f"industry_model实数={'有' if has_real_ind else '无'}, 流行病学/竞品锚点={'已配' if has_anchor else '缺失'}",
        },
        {
            "id": "R4",
            "name": "现金/债务桥接与逐年现金跑道核验",
            "pass": c4_pass,
            "detail": (
                f"非受限现金={rnpv_d.get('unrestricted_cash', cap_info['total_cash']):.1f}, "
                f"现金跑道={f'{runway:.2f}年' if runway is not None else ('全周期充足' if cash_self_suff else '未核验')}, "
                f"上市前缺口={rnpv_d.get('pre_launch_funding_gap', 0.0):.1f}"
            ),
        },
        {
            "id": "R5",
            "name": "一致预期 / YTD / 竞品对标校验",
            "pass": c5_pass,
            "detail": f"consensus有效行={'有' if has_cons else '无'}, ytd_bridge实数={'有' if has_ytd else '无'}, peer_benchmarks={'已配' if rm.get('peer_benchmarks') else '无'}",
        },
        {
            "id": "R6",
            "name": "≥3 管线级临床情景 + 来源外键可追溯",
            "pass": c6_pass,
            "detail": (
                f"{scen_struct_msg}, 管线/延迟情景={pipe_scen_cnt}(≥2), "
                f"来源数={n_sources}(≥4), 外键引用={'有效' if has_valid_refs else '缺失/无效'}{fk_note}"
            ),
        },
    ]
    return _pack_rigor(checks, epi_cov, rat_cov)


def run_rnpv(m: Dict[str, Any], strict_depth: bool = False) -> Dict[str, Any]:
    """创新药管线（Biotech / Pharma）rNPV + 风险调整峰值销售倍数估值主入口。"""
    _validate_rnpv_model(m)
    rm = m["rnpv_model"]
    wacc_ov = rm.get("wacc_override", m.get("wacc_override"))
    cap_info = _compute_safe_cap_info(m, wacc_override=wacc_ov, allow_missing_capm=(wacc_ov is not None))
    years, base_h, max_pipe_end, horizon_capped = _rnpv_forecast_years(m, rm)

    ind_res = compute_industry_model(m) if m.get("industry_model") else None
    base_res = _run_single_rnpv(m, rm, cap_info, years, None)
    rev_imp = _compute_rnpv_reverse_implied(m, rm, cap_info, years, base_res)

    cur_price = float(m["current_price"])
    pgm_vps = base_res["pgm"]["value_per_share"]
    em_vps = base_res["em"]["value_per_share"]
    mid_vps = round((pgm_vps + em_vps) / 2.0, 4)
    method_div_pct = _compute_method_divergence_pct(pgm_vps, em_vps)

    warnings: List[str] = []
    rnpv_d = base_res["rnpv_detail"]
    rnpv_d["horizon_auto_extended"] = len(years) > base_h
    rnpv_d["max_pipeline_end_year"] = max_pipe_end
    if horizon_capped:
        warnings.append(f"管线最长周期延至 {max_pipe_end} 年，模拟窗口已按上限 25 年截断至 {years[-1]} 年。")
    warnings.extend(base_res["_raw"].get("timeline_warnings", []))
    warnings.extend(base_res["_raw"].get("rd_pos_warnings", []))

    runway = rnpv_d["cash_runway_years"]
    if runway is not None and runway < 2.0:
        warnings.append(f"逐年现金余额法测算现金跑道仅 {runway:.2f} 年（<2 年），存在较高短期股权融资稀释风险。")
    if rnpv_d.get("pre_launch_funding_gap", 0.0) > 0:
        warnings.append(
            f"核心管线上市前预计累计资金缺口 {rnpv_d['pre_launch_funding_gap']:.2f} {m.get('unit', '')}，需提前规划融资或对外授权。"
        )
    if method_div_pct is not None and method_div_pct > 25.0:
        warnings.append(
            f"管线基准 rNPV ({pgm_vps:.2f}) 与 峰值销售倍数交叉校验 ({em_vps:.2f}) 分歧达 {method_div_pct:.1f}%（>25%），请复核商业化利润率、PoS 与峰值倍数假设。"
        )
    if rnpv_d["pipelines_summary"]:
        top_pipe = max(rnpv_d["pipelines_summary"], key=lambda x: x["rnpv"])
        if rnpv_d["total_pipeline_rnpv"] > 0 and top_pipe["rnpv"] / rnpv_d["total_pipeline_rnpv"] > 0.70:
            warnings.append(
                f"单一核心管线「{top_pipe['name']}」贡献 {top_pipe['rnpv_share_of_pipeline_pct']:.1f}% 管线 rNPV，存在较高单一临床失败风险。"
            )

    # Biotech v3.2: 全管线台账透传 + 反打包告警
    if isinstance(rm.get("pipeline_catalog"), list):
        rnpv_d["pipeline_catalog"] = rm["pipeline_catalog"]
    rnpv_by_name = {ps["name"]: float(ps.get("rnpv", 0.0)) for ps in rnpv_d.get("pipelines_summary", [])}
    blob_warns = _detect_pipeline_blobs(
        rm.get("pipelines", []),
        rnpv_by_name=rnpv_by_name,
        total_rnpv=float(rnpv_d.get("total_pipeline_rnpv", 0.0)),
    )
    for bw in blob_warns:
        if bw not in warnings:
            warnings.append(bw)

    sens_pgm, sens_em = _compute_rnpv_sensitivity(m, rm, cap_info, years, base_res)

    scenarios_out = []
    w_pgm_sum = 0.0
    w_em_sum = 0.0
    w_total = 0.0
    for sc in m.get("scenarios", []):
        wt = float(sc["weight"])
        sc_res = _run_single_rnpv(m, rm, cap_info, years, sc.get("overrides", {}))
        for tw in sc_res["_raw"].get("timeline_warnings", []):
            msg = f"[情景:{sc['name']}] {tw}"
            if msg not in warnings:
                warnings.append(msg)
        p_v = sc_res["pgm"]["value_per_share"]
        e_v = sc_res["em"]["value_per_share"]
        m_v = round((p_v + e_v) / 2.0, 4)
        w_pgm_sum += wt * p_v
        w_em_sum += wt * e_v
        w_total += wt
        first_p = sc_res["projections"][0]
        last_p = sc_res["projections"][-1]
        scenarios_out.append(
            {
                "name": sc["name"],
                "weight": wt,
                "note": sc.get("note", ""),
                "wacc": round(sc_res["assumptions_used"]["wacc"], 6),
                "first_disc_year": first_p["year"],
                "first_disc_revenue": first_p["revenue"],
                "first_disc_risk_adjusted_cf": first_p.get("risk_adjusted_cf"),
                "first_disc_attr_ni": first_p.get("attributable_net_income"),
                "terminal_year": last_p["year"],
                "terminal_revenue": last_p["revenue"],
                "terminal_ebit_margin": last_p["ebit_margin"],
                "terminal_risk_adjusted_cf": last_p.get("risk_adjusted_cf"),
                "terminal_attr_ni": last_p.get("attributable_net_income"),
                "total_pipeline_rnpv": sc_res["rnpv_detail"]["total_pipeline_rnpv"],
                "total_risk_adj_peak_sales": sc_res["rnpv_detail"]["total_risk_adj_peak_sales"],
                "pgm_vps": p_v,
                "em_vps": e_v,
                "mid_vps": m_v,
                "upside_vs_current_pct": round((m_v / cur_price - 1.0) * 100.0, 2) if cur_price > 0 else None,
            }
        )

    weighted_summary = _build_weighted_summary(scenarios_out, w_pgm_sum, w_em_sum, w_total, cur_price)
    cons_comp = compute_consensus_comparison(m, base_res)
    ytd_out = compute_ytd_bridge(m, base_res)
    research_depth = compute_research_depth(m, method="rnpv", blob_warnings=blob_warns)
    for hw in research_depth.get("source_hygiene_warnings", []):
        if hw not in warnings:
            warnings.append(hw)
    depth_active = is_depth_gate_active(m, strict_depth=strict_depth)
    r7 = evaluate_research_depth_gate(m, research_depth, method="rnpv", base_res=base_res, extra_detail=rnpv_d)
    research_depth["depth_gate"] = r7
    rigor = _evaluate_rnpv_rigor(m, rm, cap_info, base_res, cons_comp, ytd_out)
    apply_depth_gate_to_rigor(rigor, r7, depth_active)

    clean_base = {k: v for k, v in base_res.items() if not k.startswith("_") and k != "rnpv_detail"}
    clean_ind = {k: v for k, v in ind_res.items() if not k.startswith("_")} if ind_res is not None else None

    return {
        "schema_version": "4.0",
        "valuation_method": "rnpv",
        "archetype": "biotech_pipeline",
        "coverage_status": "full",
        "valuation_roles": {
            "m1": "primary_rnpv",
            "m2": "relative_peak_sales_check",
        },
        "method_divergence_pct": method_div_pct,
        "method_labels": {
            "method_title": "创新药管线风险调整净现值 (rNPV)",
            "m1_name": "管线基准 rNPV",
            "m2_name": "风险调整峰值销售倍数",
            "m1_short": "管线rNPV",
            "m2_short": "峰值销售倍数",
            "disc_rate_name": "折现率 WACC",
            "sens1_corner": "PoS乘数 / WACC",
            "sens2_corner": "峰值销售乘数 / WACC",
            "sens1_row_fmt": "mult",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "chart4_title": "管线组合净现金流与折现现值轨迹",
            "chart4_s1": "组合净现金流",
            "chart4_s2": "PV(净现金流)",
        },
        "code": m.get("code"),
        "name": m.get("name"),
        "currency": m.get("currency", "CNY"),
        "price_currency": m.get("price_currency", m.get("currency", "CNY")),
        "unit": m.get("unit", f"百万{m.get('currency', 'CNY')}"),
        "fx_rate": float(m.get("fx_rate", 1.0)),
        "base_year": int(m["base_year"]),
        "forecast_years": years,
        "wacc": round(cap_info["wacc"], 6),
        "cost_of_equity_re": round(cap_info["re"], 6),
        "rd_after_tax": round(cap_info["rd_after_tax"], 6),
        "equity_weight": round(cap_info["w_e"], 6),
        "debt_weight": round(cap_info["w_d"], 6),
        "equity_mkt_cap_rep": round(cap_info["equity_mkt_cap_rep"], 2),
        "total_cash": round(cap_info["total_cash"], 2),
        "total_debt": round(cap_info["total_debt"], 2),
        "associates": round(cap_info["associates"], 2),
        "non_operating_assets": round(cap_info["non_operating_assets"], 2),
        "raw_net_debt": round(cap_info.get("raw_net_debt", cap_info["net_debt"]), 2),
        "cash_haircut_pct": round(cap_info.get("cash_haircut_pct", 0.0), 4),
        "cash_haircut_amount": round(cap_info.get("cash_haircut_amount", 0.0), 2),
        "net_debt": round(cap_info["net_debt"], 2),
        "minority": round(cap_info["minority"], 2),
        "minority_valuation_basis": cap_info["minority_valuation_basis"],
        "industry": clean_ind,
        "base": clean_base,
        "financials": None,
        "rnpv": rnpv_d,
        "sotp": None,
        "reverse_implied": rev_imp,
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
        "consensus_comparison": cons_comp,
        "ytd_bridge": ytd_out,
        "research_depth": research_depth,
        "rigor_check": rigor,
    }


# ==============================================================================
# 3. 综合集团 / 地产开发估值引擎：分部加总与重估净资产 (SOTP / RNAV)
# ==============================================================================

SOTP_VALID_METHODS = {
    "ev_ebitda",
    "pe",
    "ps",
    "pb",
    "dcf_explicit",
    "property_rnav",
    "market_value",
}


def _validate_sotp_model(m: Dict[str, Any]) -> None:
    required = ["base_year", "shares", "current_price", "sotp_model"]
    missing = [k for k in required if m.get(k) is None]
    if missing:
        raise ValueError(f"sotp model.json 缺少必需字段: {', '.join(missing)}")
    if float(m["shares"]) <= 0:
        raise ValueError(f"shares 必须大于 0，收到: {m['shares']}")
    if float(m.get("fx_rate", 1.0)) <= 0:
        raise ValueError(f"fx_rate 必须大于 0，收到: {m.get('fx_rate')}")
    sm = m["sotp_model"]
    if not isinstance(sm, dict) or not isinstance(sm.get("parts"), list) or not sm["parts"]:
        raise ValueError("sotp_model 必须包含非空 parts 数组")
    for idx, p in enumerate(sm["parts"]):
        if not p.get("name"):
            raise ValueError(f"sotp_model.parts[{idx}] 缺少 name")
        meth = p.get("method")
        if meth not in SOTP_VALID_METHODS:
            raise ValueError(f"sotp_model.parts[{idx}] method 非法: {meth}（允许: {sorted(SOTP_VALID_METHODS)}）")


def _build_sotp_projections(
    m: Dict[str, Any],
    sm: Dict[str, Any],
    years: List[int],
    cur_px: float,
    shares: float,
    fx_rate: float,
) -> List[Dict[str, Any]]:
    """为 SOTP 构造统一的年度财务摘要序列（优先使用 sotp_model.projections，供一致预期/YTD/HTML 消费）。"""
    raw_projs = sm.get("projections")
    out: List[Dict[str, Any]] = []
    if isinstance(raw_projs, list) and raw_projs:
        prev_rev = float(sm.get("base_revenue", 0.0))
        for idx, row in enumerate(raw_projs):
            yr = int(row.get("year", years[idx] if idx < len(years) else int(m["base_year"]) + idx + 1))
            rev = float(row.get("revenue", 0.0))
            ni = row.get("attributable_net_income")
            ni_f = float(ni) if ni is not None else None
            yoy = ((rev / prev_rev) - 1.0) * 100.0 if prev_rev > 0 else float(row.get("yoy_pct", 0.0))
            prev_rev = rev
            eps = (ni_f / shares) if (ni_f is not None and shares > 0) else None
            pe = ((cur_px * fx_rate) / eps) if (eps is not None and eps > 0) else None
            ufcf = float(row.get("ufcf", ni_f if ni_f is not None else 0.0))
            out.append(
                {
                    "year": yr,
                    "disc_t": idx + 1,
                    "revenue": round(rev, 2),
                    "yoy_pct": round(yoy, 2),
                    "ebit": round(float(row.get("ebit", ni_f if ni_f is not None else 0.0)), 2),
                    "ebit_margin": round(float(row.get("ebit_margin", (ni_f / rev) if (ni_f is not None and rev > 0) else 0.0)), 4),
                    "nopat": round(ni_f if ni_f is not None else 0.0, 2),
                    "da": 0.0,
                    "capex": 0.0,
                    "delta_nwc": 0.0,
                    "ufcf": round(ufcf, 2),
                    "ebitda": round(float(row.get("ebitda", ni_f if ni_f is not None else 0.0)), 2),
                    "discount_factor": 1.0,
                    "pv_ufcf": round(ufcf, 2),
                    "attributable_net_income": round(ni_f, 2) if ni_f is not None else None,
                    "eps": round(eps, 4) if eps is not None else None,
                    "implied_pe": round(pe, 2) if pe is not None else None,
                }
            )
        return out

    # 回退：从分部属性汇总单年预测（或基准年+1）
    yr0 = years[0] if years else int(m["base_year"]) + 1
    tot_rev = float(sm.get("consolidated_revenue", sum(float(p.get("revenue", 0.0)) for p in sm.get("parts", []))))
    tot_ni_raw = sm.get("consolidated_ni")
    if tot_ni_raw is None:
        ni_vals = [float(p["net_income"]) for p in sm.get("parts", []) if p.get("net_income") is not None]
        tot_ni = sum(ni_vals) if ni_vals else None
    else:
        tot_ni = float(tot_ni_raw)
    eps0 = (tot_ni / shares) if (tot_ni is not None and shares > 0) else None
    pe0 = ((cur_px * fx_rate) / eps0) if (eps0 is not None and eps0 > 0) else None
    out.append(
        {
            "year": yr0,
            "disc_t": 1,
            "revenue": round(tot_rev, 2),
            "yoy_pct": 0.0,
            "ebit": round(tot_ni if tot_ni is not None else 0.0, 2),
            "ebit_margin": round((tot_ni / tot_rev) if (tot_ni is not None and tot_rev > 0) else 0.0, 4),
            "nopat": round(tot_ni if tot_ni is not None else 0.0, 2),
            "da": 0.0,
            "capex": 0.0,
            "delta_nwc": 0.0,
            "ufcf": round(tot_ni if tot_ni is not None else 0.0, 2),
            "ebitda": round(tot_ni if tot_ni is not None else 0.0, 2),
            "discount_factor": 1.0,
            "pv_ufcf": round(tot_ni if tot_ni is not None else 0.0, 2),
            "attributable_net_income": round(tot_ni, 2) if tot_ni is not None else None,
            "eps": round(eps0, 4) if eps0 is not None else None,
            "implied_pe": round(pe0, 2) if pe0 is not None else None,
        }
    )
    return out


SOTP_VALID_VALUE_BASES = {"enterprise", "equity", "attributable_equity"}


def _resolve_sotp_value_basis(
    p: Dict[str, Any],
    pov: Dict[str, Any],
    meth: str,
) -> str:
    explicit = pov.get("value_basis", p.get("value_basis"))
    if explicit is not None and str(explicit).strip():
        vb = str(explicit).strip().lower()
        if vb not in SOTP_VALID_VALUE_BASES:
            raise ValueError(
                f"SOTP 分部 '{p.get('name', '?')}' value_basis 非法: {explicit}（允许: {sorted(SOTP_VALID_VALUE_BASES)}）"
            )
        return vb
    if meth in ("ev_ebitda", "dcf_explicit"):
        return "enterprise"
    if meth in ("pe", "pb", "ps", "property_rnav"):
        return "equity"
    if meth == "market_value":
        if pov.get("market_cap", p.get("market_cap")) is not None:
            return "equity"
        return "attributable_equity"
    return "enterprise"


def _run_single_sotp(
    m: Dict[str, Any],
    sm: Dict[str, Any],
    cap_info: Dict[str, Any],
    years: List[int],
    overrides: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    ov = overrides or {}
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    cur_px = float(m["current_price"])

    part_ovs = ov.get("part_overrides") or {}
    parts_summary: List[Dict[str, Any]] = []
    part_warnings: List[str] = []
    raw_gross_asset_val = 0.0
    raw_listed_gav = 0.0
    raw_unlisted_gav = 0.0
    has_static_property_rnav = False

    for idx, p in enumerate(sm["parts"]):
        pname = p["name"]
        pov = part_ovs.get(pname) or part_ovs.get(str(idx)) or {}
        meth = str(pov.get("method", p["method"]))
        value_basis = _resolve_sotp_value_basis(p, pov, meth)
        has_explicit_stake = ("equity_stake" in pov and pov["equity_stake"] is not None) or (
            "equity_stake" in p and p["equity_stake"] is not None
        )
        equity_stake = float(pov.get("equity_stake", p.get("equity_stake", 1.0)))
        part_net_debt = float(pov.get("part_net_debt", p.get("part_net_debt", 0.0)))
        part_scale = float(pov.get("part_scale", 1.0))

        metric_val_disp: Optional[float] = None
        mult_disp: Optional[float] = None
        metric_name = str(p.get("metric_name", ""))
        extra_part_fields: Dict[str, Any] = {}

        if meth in ("ev_ebitda", "pe", "ps", "pb"):
            mv = float(pov.get("metric_value", p.get("metric_value", 0.0))) * float(pov.get("metric_scale", 1.0))
            mult = float(pov.get("multiple", p.get("multiple", 0.0))) + float(pov.get("multiple_add", 0.0))
            gross_val = mv * mult
            metric_val_disp = mv
            mult_disp = mult
            if not metric_name:
                metric_name = {"ev_ebitda": "EBITDA", "pe": "净利润", "ps": "营业收入", "pb": "净资产"}[meth]

        elif meth == "dcf_explicit":
            if pov.get("dcf_ev", p.get("dcf_ev")) is not None:
                gross_val = float(pov.get("dcf_ev", p["dcf_ev"]))
            elif pov.get("fcf_series", p.get("fcf_series")) is not None:
                fcfs = [float(x) * float(pov.get("fcf_scale", 1.0)) for x in pov.get("fcf_series", p["fcf_series"])]
                dr = float(pov.get("discount_rate", p.get("discount_rate", 0.09))) + float(pov.get("discount_rate_add", 0.0))
                tg = float(pov.get("terminal_g", p.get("terminal_g", 0.025)))
                if dr <= tg:
                    raise ValueError(f"SOTP 分部 '{pname}' dcf_explicit 折现率 ({dr:.4f}) 必须大于终值增速 ({tg:.4f})")
                pv_e = sum(fcfs[i] / ((1.0 + dr) ** (i + 1)) for i in range(len(fcfs)))
                tv = fcfs[-1] * (1.0 + tg) / (dr - tg)
                gross_val = pv_e + tv / ((1.0 + dr) ** len(fcfs))
            else:
                gross_val = float(pov.get("metric_value", p.get("metric_value", 0.0)))
            metric_val_disp = gross_val
            if not metric_name:
                metric_name = "DCF现值"

        elif meth == "property_rnav":
            dr = float(pov.get("discount_rate", p.get("discount_rate", 0.08))) + float(pov.get("discount_rate_add", 0.0))
            undev_land = float(pov.get("undeveloped_land_value", p.get("undeveloped_land_value", 0.0)))
            dev_cfs_raw = pov.get("dev_cashflows", p.get("dev_cashflows"))
            if isinstance(dev_cfs_raw, list) and len(dev_cfs_raw) > 0:
                cf_sc = float(pov.get("cf_scale", 1.0))
                cfs = [float(x) * cf_sc for x in dev_cfs_raw]
                dev_pv = sum(cfs[i] / ((1.0 + dr) ** (i + 1)) for i in range(len(cfs)))
                gross_val = dev_pv + undev_land
                metric_val_disp = sum(cfs)
                mult_disp = dr
                extra_part_fields["property_rnav_mode"] = "dev_cashflows"
                extra_part_fields["undeveloped_land_value"] = round(undev_land, 2)
                if not metric_name:
                    metric_name = "逐年开发净现金流(RNAV)"
            else:
                has_static_property_rnav = True
                gfa = float(pov.get("saleable_gfa", p.get("saleable_gfa", 0.0)))
                asp = float(pov.get("asp", p.get("asp", 0.0))) * float(pov.get("asp_scale", 1.0))
                sf = float(pov.get("scale_factor", p.get("scale_factor", 1.0)))
                nm = float(pov.get("net_margin", p.get("net_margin", 0.0))) + float(pov.get("net_margin_add", 0.0))
                dev_y = float(pov.get("avg_dev_years", p.get("avg_dev_years", 2.0)))
                land_included = bool(
                    pov.get("land_cost_included_in_margin", p.get("land_cost_included_in_margin", True))
                )
                book_land = float(pov.get("book_land_value", p.get("book_land_value", 0.0)))
                dev_pv = (gfa * asp * sf * nm) / ((1.0 + dr) ** dev_y)
                if land_included:
                    # 默认净利润率已扣除地价成本，严禁再叠加 book_land_value；仅允许独立字段 undeveloped_land_value
                    if abs(book_land) > 1e-9:
                        part_warnings.append(
                            f"地产分部「{pname}」land_cost_included_in_margin=True（净利润率已含地价成本），"
                            f"已忽略 book_land_value={book_land:.2f} 防止重复计土地；未开发土储请使用 undeveloped_land_value。"
                        )
                    gross_val = dev_pv + undev_land
                else:
                    part_warnings.append(
                        f"地产分部「{pname}」显式设 land_cost_included_in_margin=False 并叠加 book_land_value={book_land:.2f}，"
                        f"请确认 net_margin 为扣地价前口径。"
                    )
                    gross_val = dev_pv + book_land + undev_land
                metric_val_disp = gfa * asp * sf
                mult_disp = nm
                extra_part_fields["property_rnav_mode"] = "static_margin"
                extra_part_fields["land_cost_included_in_margin"] = land_included
                extra_part_fields["undeveloped_land_value"] = round(undev_land, 2)
                if not metric_name:
                    metric_name = "可售货值(RNAV)"

        elif meth == "market_value":
            liq_disc = float(pov.get("liquidity_discount", p.get("liquidity_discount", 0.0))) + float(pov.get("liquidity_discount_add", 0.0))
            if pov.get("market_cap", p.get("market_cap")) is not None:
                mc_val = float(pov.get("market_cap", p["market_cap"])) * float(pov.get("market_cap_scale", 1.0))
                gross_val = mc_val * (1.0 - liq_disc)
                metric_val_disp = mc_val
            else:
                sh_held = float(pov.get("shares_held", p.get("shares_held", 0.0)))
                sh_px = float(pov.get("share_price", p.get("share_price", 0.0))) * float(pov.get("share_price_scale", 1.0))
                fx_p = float(pov.get("fx_rate_part", p.get("fx_rate_part", 1.0)))
                mc_val = sh_held * sh_px * fx_p
                gross_val = mc_val * (1.0 - liq_disc)
                metric_val_disp = mc_val
            mult_disp = 1.0 - liq_disc
            if not metric_name:
                metric_name = "上市持仓市值"
        else:
            raise ValueError(f"不支持的 SOTP 分部方法: {meth}")

        gross_val *= part_scale

        # 严格按 value_basis 分流归母价值，杜绝股权口径重复扣债与 shares_held 二次乘股权比例
        if value_basis == "enterprise":
            attr_val = (gross_val - part_net_debt) * equity_stake
            eff_net_debt = part_net_debt
            eff_stake = equity_stake
        elif value_basis == "equity":
            if abs(part_net_debt) > 1e-9:
                part_warnings.append(
                    f"SOTP 分部「{pname}」value_basis='equity'（方法 {meth}），已忽略误传的 part_net_debt={part_net_debt:.2f} 防止重复扣债。"
                )
            attr_val = gross_val * equity_stake
            eff_net_debt = 0.0
            eff_stake = equity_stake
        else:  # attributable_equity
            if abs(part_net_debt) > 1e-9:
                part_warnings.append(
                    f"SOTP 分部「{pname}」value_basis='attributable_equity'（方法 {meth}），已忽略误传的 part_net_debt={part_net_debt:.2f}。"
                )
            if has_explicit_stake and abs(equity_stake - 1.0) > 1e-6:
                part_warnings.append(
                    f"SOTP 分部「{pname}」value_basis='attributable_equity'（如 shares_held 持仓），已直接取归母价值，未二次乘以 equity_stake={equity_stake:.4f}。"
                )
            attr_val = gross_val
            eff_net_debt = 0.0
            eff_stake = 1.0

        raw_gross_asset_val += attr_val
        is_listed_part = (meth == "market_value")
        if is_listed_part:
            raw_listed_gav += attr_val
        else:
            raw_unlisted_gav += attr_val

        part_rec: Dict[str, Any] = {
            "name": pname,
            "category": p.get("category", ""),
            "method": meth,
            "value_basis": value_basis,
            "is_listed": is_listed_part,
            "metric_name": metric_name,
            "metric_value": round(metric_val_disp, 2) if metric_val_disp is not None else None,
            "multiple": round(mult_disp, 4) if mult_disp is not None else None,
            "gross_val": round(gross_val, 2),
            "part_net_debt": round(eff_net_debt, 2),
            "raw_part_net_debt_input": round(part_net_debt, 2),
            "equity_stake": round(eff_stake, 4),
            "attributable_val": round(attr_val, 2),
            "value_per_share": round((attr_val / shares) / fx_rate, 4),
            "rationale": p.get("rationale", ""),
            "source_ids": p.get("source_ids") or ([p["source_id"]] if p.get("source_id") else []),
        }
        part_rec.update(extra_part_fields)
        parts_summary.append(part_rec)

    val_scale = float(ov.get("valuation_scale", 1.0))
    listed_gav = raw_listed_gav * val_scale
    unlisted_gav = raw_unlisted_gav * val_scale
    gross_asset_value = listed_gav + unlisted_gav

    if ov.get("hq_pv_override", sm.get("hq_pv_override")) is not None:
        hq_pv = float(ov.get("hq_pv_override", sm["hq_pv_override"]))
    else:
        hq_cost = float(ov.get("hq_annual_cost", sm.get("hq_annual_cost", 0.0)))
        hq_tax = float(ov.get("hq_tax_rate", sm.get("hq_tax_rate", 0.0)))
        hq_mult = float(ov.get("hq_multiple", sm.get("hq_multiple", 10.0)))
        hq_pv = hq_cost * (1.0 - hq_tax) * hq_mult
    hq_pv *= float(ov.get("hq_pv_scale", 1.0))

    group_net_debt = (
        float(ov["group_net_debt"])
        if ov.get("group_net_debt") is not None
        else (float(sm["group_net_debt"]) if sm.get("group_net_debt") is not None else float(cap_info["net_debt"]))
    )
    top_minority = (
        float(ov["top_level_minority"])
        if ov.get("top_level_minority") is not None
        else (float(sm["top_level_minority"]) if sm.get("top_level_minority") is not None else float(cap_info["minority"]))
    )

    pre_discount_nav = gross_asset_value - hq_pv - group_net_debt - top_minority
    non_listed_nav = unlisted_gav - hq_pv - group_net_debt - top_minority

    apply_hd_listed = bool(
        ov.get("apply_holding_discount_to_listed", sm.get("apply_holding_discount_to_listed", False))
    )
    base_hd = float(sm.get("holding_discount", 0.15))
    eff_hd = max(0.0, min(0.95, float(ov.get("holding_discount", base_hd)) + float(ov.get("holding_discount_add", 0.0))))

    base_shd = float(sm.get("stress_holding_discount", min(0.60, base_hd + 0.10)))
    eff_shd = max(
        0.0,
        min(0.95, float(ov.get("stress_holding_discount", base_shd)) + float(ov.get("stress_holding_discount_add", 0.0))),
    )
    method2_mode = str(ov.get("method2_mode", sm.get("method2_mode", "stress_discount")))

    # 方法 1 (pgm 槽): 基准折价 SOTP/RNAV（默认不对上市持仓二次打折，仅对非上市净资产与总部层套用 holding_discount）
    if apply_hd_listed:
        eq_m1 = pre_discount_nav * (1.0 - eff_hd)
    else:
        eq_m1 = listed_gav + (non_listed_nav * (1.0 - eff_hd) if non_listed_nav > 0 else non_listed_nav)
    ev_m1 = eq_m1 + group_net_debt + top_minority
    vps_m1_rep = eq_m1 / shares
    vps_m1 = vps_m1_rep / fx_rate

    # 方法 2 (em 槽): 压力折价 SOTP/RNAV 或 市场可比估值法
    stress_scale = float(ov.get("stress_scale", 1.0))
    if method2_mode == "peer_multiple":
        pm_val = float(ov.get("peer_metric_value", sm.get("peer_metric_value", 0.0))) * stress_scale
        pm_mult = float(ov.get("peer_multiple", sm.get("peer_multiple", 0.0)))
        pm_nd = float(ov.get("peer_net_debt_adj", sm.get("peer_net_debt_adj", 0.0)))
        eq_m2 = pm_val * pm_mult - pm_nd
        if ov.get("peer_discount_override") is not None:
            eq_m2 *= 1.0 - float(ov["peer_discount_override"])
        ev_m2 = eq_m2 + group_net_debt + top_minority
    else:
        if apply_hd_listed:
            pre_nav_m2 = (gross_asset_value * stress_scale) - hq_pv - group_net_debt - top_minority
            eq_m2 = pre_nav_m2 * (1.0 - eff_shd)
        else:
            listed_m2 = listed_gav * stress_scale
            non_listed_m2 = (unlisted_gav * stress_scale) - hq_pv - group_net_debt - top_minority
            eq_m2 = listed_m2 + (non_listed_m2 * (1.0 - eff_shd) if non_listed_m2 > 0 else non_listed_m2)
        ev_m2 = eq_m2 + group_net_debt + top_minority

    vps_m2_rep = eq_m2 / shares
    vps_m2 = vps_m2_rep / fx_rate

    for ps in parts_summary:
        ps["share_of_gav_pct"] = (
            round(ps["attributable_val"] / raw_gross_asset_val * 100.0, 2)
            if raw_gross_asset_val != 0
            else 0.0
        )

    pre_disc_vps = (pre_discount_nav / shares) / fx_rate
    implied_hd = (1.0 - cur_px / pre_disc_vps) if pre_disc_vps > 0 else None
    coverage_status = "limited" if has_static_property_rnav else "full"

    projs = _build_sotp_projections(m, sm, years, cur_px, shares, fx_rate)

    return {
        "pnl_mode": "sotp_parts",
        "da_mode": "not_applicable",
        "nwc_mode": "not_applicable",
        "base_is_transition": False,
        "discount_periods": len(projs),
        "segment_projections": [],
        "projections": projs,
        "pv_explicit_fcf": round(gross_asset_value, 2),
        "pgm": {
            "terminal_value": round(pre_discount_nav, 2),
            "pv_terminal_value": round(eq_m1, 2),
            "ev": round(ev_m1, 2),
            "equity_value": round(eq_m1, 2),
            "value_per_share_reporting": round(vps_m1_rep, 4),
            "value_per_share": round(vps_m1, 4),
            "terminal_value_share_of_ev": 0.0,
        },
        "em": {
            "terminal_ebitda": round(pre_discount_nav, 2),
            "terminal_value": round(eq_m2, 2),
            "pv_terminal_value": round(eq_m2, 2),
            "ev": round(ev_m2, 2),
            "equity_value": round(eq_m2, 2),
            "value_per_share_reporting": round(vps_m2_rep, 4),
            "value_per_share": round(vps_m2, 4),
            "terminal_value_share_of_ev": 0.0,
        },
        "assumptions_used": {
            "wacc": float(cap_info["wacc"]),
            "holding_discount": eff_hd,
            "stress_holding_discount": eff_shd,
            "apply_holding_discount_to_listed": apply_hd_listed,
            "method2_mode": method2_mode,
            "valuation_scale": val_scale,
        },
        "sotp_detail": {
            "coverage_status": coverage_status,
            "parts_summary": parts_summary,
            "listed_gross_asset_value": round(listed_gav, 2),
            "unlisted_gross_asset_value": round(unlisted_gav, 2),
            "gross_asset_value": round(gross_asset_value, 2),
            "hq_pv": round(hq_pv, 2),
            "group_net_debt": round(group_net_debt, 2),
            "top_level_minority": round(top_minority, 2),
            "pre_discount_nav": round(pre_discount_nav, 2),
            "non_listed_pre_discount_nav": round(non_listed_nav, 2),
            "pre_discount_nav_per_share": round(pre_disc_vps, 4),
            "apply_holding_discount_to_listed": apply_hd_listed,
            "holding_discount": round(eff_hd, 4),
            "stress_holding_discount": round(eff_shd, 4),
            "method2_mode": method2_mode,
            "implied_holding_discount": round(implied_hd, 4) if implied_hd is not None else None,
        },
        "_raw": {
            "listed_gav": listed_gav,
            "unlisted_gav": unlisted_gav,
            "gross_asset_value": gross_asset_value,
            "hq_pv": hq_pv,
            "group_net_debt": group_net_debt,
            "top_minority": top_minority,
            "pre_discount_nav": pre_discount_nav,
            "non_listed_nav": non_listed_nav,
            "apply_hd_listed": apply_hd_listed,
            "holding_discount": eff_hd,
            "stress_holding_discount": eff_shd,
            "method2_mode": method2_mode,
            "implied_hd": implied_hd,
            "coverage_status": coverage_status,
            "has_static_property_rnav": has_static_property_rnav,
            "part_warnings": part_warnings,
        },
    }


def _compute_sotp_reverse_implied(
    m: Dict[str, Any],
    base_res: Dict[str, Any],
) -> Dict[str, Any]:
    cur_px = float(m["current_price"])
    shares = float(m["shares"])
    fx_rate = float(m.get("fx_rate", 1.0))
    raw = base_res["_raw"]

    mkt_cap_primary = cur_px * fx_rate * shares
    implied_ev = mkt_cap_primary + raw["group_net_debt"] + raw["top_minority"]
    pre_nav = raw["pre_discount_nav"]
    implied_hd = raw["implied_hd"]
    apply_hd_listed = raw["apply_hd_listed"]
    listed_gav = raw["listed_gav"]
    non_listed_nav = raw["non_listed_nav"]

    implied_non_listed_hd: Optional[float] = None
    if (not apply_hd_listed) and non_listed_nav > 0:
        implied_non_listed_hd = 1.0 - (mkt_cap_primary - listed_gav) / non_listed_nav

    if raw["holding_discount"] < 0.999:
        if apply_hd_listed:
            implied_gav_at_base_hd = (
                (mkt_cap_primary / (1.0 - raw["holding_discount"]))
                + raw["hq_pv"]
                + raw["group_net_debt"]
                + raw["top_minority"]
            )
        else:
            implied_unlisted_gav = (
                ((mkt_cap_primary - listed_gav) / (1.0 - raw["holding_discount"]))
                + raw["hq_pv"]
                + raw["group_net_debt"]
                + raw["top_minority"]
            )
            implied_gav_at_base_hd = listed_gav + implied_unlisted_gav
    else:
        implied_gav_at_base_hd = None

    implied_gav_ratio = (
        (implied_gav_at_base_hd / raw["gross_asset_value"])
        if (implied_gav_at_base_hd is not None and raw["gross_asset_value"] > 0)
        else None
    )

    out: Dict[str, Any] = {
        "primary_basis_mkt_cap": round(mkt_cap_primary, 2),
        "implied_ev": round(implied_ev, 2),
        "pre_discount_nav": round(pre_nav, 2),
        "implied_holding_discount": round(implied_hd, 4) if implied_hd is not None else None,
        "implied_non_listed_discount": round(implied_non_listed_hd, 4) if implied_non_listed_hd is not None else None,
        "model_holding_discount": round(raw["holding_discount"], 4),
        "implied_gav_at_base_discount": round(implied_gav_at_base_hd, 2) if implied_gav_at_base_hd is not None else None,
        "implied_gav_vs_model_ratio": round(implied_gav_ratio, 4) if implied_gav_ratio is not None else None,
    }
    dl_chk = _resolve_dual_listing_check(
        m,
        float(base_res["pgm"]["value_per_share_reporting"]),
        float(base_res["em"]["value_per_share_reporting"]),
    )
    if dl_chk is not None:
        out["dual_listing_check"] = dl_chk
    return out


def _compute_sotp_sensitivity(
    m: Dict[str, Any],
    sm: Dict[str, Any],
    cap_info: Dict[str, Any],
    years: List[int],
    base_res: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    raw = base_res["_raw"]
    base_hd = raw["holding_discount"]
    base_shd = raw["stress_holding_discount"]
    method2_mode = raw["method2_mode"]

    hd_lo, hd_hi, hd_st = sm.get("holding_discount_range", [-0.10, 0.10, 0.05])
    disc_axis = [round(max(0.0, min(0.80, base_hd + d)), 6) for d in frange(hd_lo, hd_hi, hd_st)]
    stress_disc_axis = [round(max(0.0, min(0.80, base_shd + d)), 6) for d in frange(hd_lo, hd_hi, hd_st)]

    scale_axis = [round(float(x), 4) for x in sm.get("valuation_scale_axis", [0.8, 0.9, 1.0, 1.1, 1.2])]
    stress_scale_axis = [round(float(x), 4) for x in sm.get("stress_scale_axis", [0.8, 0.9, 1.0, 1.1, 1.2])]

    pgm_rows = []
    for vs in scale_axis:
        vals = []
        for hd in disc_axis:
            res = _run_single_sotp(m, sm, cap_info, years, {"holding_discount": hd, "valuation_scale": vs})
            vals.append(res["pgm"]["value_per_share"])
        pgm_rows.append({"axis_value": vs, "values": vals})

    em_axis_cols = stress_disc_axis if method2_mode != "peer_multiple" else disc_axis
    em_rows = []
    for ss in stress_scale_axis:
        vals = []
        for hd in em_axis_cols:
            if method2_mode == "peer_multiple":
                res = _run_single_sotp(
                    m,
                    sm,
                    cap_info,
                    years,
                    {"stress_scale": ss, "peer_discount_override": hd - base_hd},
                )
            else:
                res = _run_single_sotp(
                    m,
                    sm,
                    cap_info,
                    years,
                    {"stress_holding_discount": hd, "stress_scale": ss},
                )
            vals.append(res["em"]["value_per_share"])
        em_rows.append({"axis_value": ss, "values": vals})

    return (
        {"kind": "pgm", "axis_name": "valuation_scale", "wacc_axis": disc_axis, "rows": pgm_rows},
        {"kind": "em", "axis_name": "stress_scale", "wacc_axis": em_axis_cols, "rows": em_rows},
    )


def _evaluate_sotp_rigor(
    m: Dict[str, Any],
    sm: Dict[str, Any],
    base_res: Dict[str, Any],
    cons_comp: Optional[List[Dict[str, Any]]] = None,
    ytd_out: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    parts = sm.get("parts", [])
    summaries = base_res["sotp_detail"]["parts_summary"]
    valid_ids = _valid_source_id_set(m)
    sm_fk_ok, sm_valid_refs, sm_invalid_refs = _validate_source_refs(sm, valid_ids)
    ind_fk_ok, ind_valid_refs, ind_invalid_refs = _validate_source_refs(m.get("industry_model"), valid_ids)
    all_invalid_refs = sorted(set(sm_invalid_refs + ind_invalid_refs))

    # 按绝对风险敞口 abs(attr_val) 统计，绝不漏掉亏损负值资产
    tot_abs = sum(abs(float(s["attributable_val"])) for s in summaries)
    rat_abs = 0.0
    struct_abs = 0.0
    missing_rat: List[str] = []

    for p, s in zip(parts, summaries):
        av = abs(float(s["attributable_val"]))
        rat = str(p.get("rationale") or p.get("note") or p.get("basis") or "").strip()
        p_sids = _extract_direct_source_ids(p)
        p_fk_valid = (all(sid in valid_ids for sid in p_sids) if p_sids else True)
        if len(rat) >= 10 and p_fk_valid:
            rat_abs += av
        else:
            missing_rat.append(p.get("name", "?"))

        vb = s.get("value_basis")
        has_stake = (vb == "attributable_equity") or (p.get("equity_stake") is not None)
        meth = p.get("method")
        if meth == "property_rnav":
            has_dev_cf = isinstance(p.get("dev_cashflows"), list) and len(p.get("dev_cashflows")) > 0
            has_static = (
                float(p.get("saleable_gfa", 0.0)) > 0
                and float(p.get("asp", 0.0)) > 0
                and p.get("net_margin") is not None
            )
            has_under = has_dev_cf or has_static
        elif meth == "market_value":
            has_under = (p.get("market_cap") is not None) or (
                p.get("shares_held") is not None and p.get("share_price") is not None
            )
        elif meth == "dcf_explicit":
            has_under = (p.get("fcf_series") is not None) or (p.get("dcf_ev") is not None)
        else:
            has_under = (
                p.get("metric_value") is not None
                and float(p.get("metric_value", 0.0)) != 0
                and p.get("multiple") is not None
                and bool(p.get("metric_name"))
            )
        if has_stake and has_under:
            struct_abs += av

    rat_cov = (rat_abs / tot_abs * 100.0) if tot_abs > 0 else 0.0
    struct_cov = (struct_abs / tot_abs * 100.0) if tot_abs > 0 else 0.0
    c1_pass = (len(parts) >= 2) and (rat_cov >= 70.0) and sm_fk_ok

    has_hd = sm.get("holding_discount") is not None
    has_hq = (sm.get("hq_annual_cost") is not None) or (sm.get("hq_pv_override") is not None)
    has_bridge = (
        sm.get("group_net_debt") is not None
        or (isinstance(m.get("capital_structure"), dict) and len(m["capital_structure"]) > 0)
    )
    c2_pass = has_hd and has_hq and has_bridge

    ind = m.get("industry_model") or {}
    has_real_ind = bool(
        ind.get("demand_segments")
        or ind.get("cross_checks")
        or ind.get("definitions")
    )
    has_anchor = (
        has_real_ind
        or bool(sm.get("peer_benchmarks"))
        or bool(sm.get("valuation_anchors"))
        or bool(sm.get("cross_checks"))
    )
    c3_pass = has_anchor

    c4_pass = struct_cov >= 70.0
    has_cons, has_ytd = _has_valid_consensus_or_ytd(cons_comp, ytd_out)
    c5_pass = has_cons or has_ytd

    scens = m.get("scenarios", [])
    scen_struct_ok, scen_struct_msg = _validate_scenarios_structure(scens)
    part_scen_cnt = sum(
        1
        for sc in scens
        if bool((sc.get("overrides") or {}).get("part_overrides"))
    )
    has_part_scen = part_scen_cnt >= 2
    n_sources = len(m.get("sources", []))
    has_valid_refs = (len(sm_valid_refs) + len(ind_valid_refs) > 0) and (len(all_invalid_refs) == 0)
    c6_pass = scen_struct_ok and has_part_scen and (n_sources >= 4) and has_valid_refs

    r1_extra = f"，缺依据/无效外键分部={','.join(missing_rat)}" if missing_rat else ""
    fk_note = f"，无效source_id={','.join(all_invalid_refs)}" if all_invalid_refs else ""
    checks = [
        {
            "id": "R1",
            "name": "分部拆解、绝对敞口依据覆盖与有效外键引用",
            "pass": c1_pass,
            "detail": (
                f"分部数={len(parts)}(≥2), 按abs(attr_val)含依据占比={rat_cov:.1f}%(≥70%), "
                f"有效外键source_ids={'是' if sm_fk_ok else '否'}{r1_extra}{fk_note}"
            ),
        },
        {
            "id": "R2",
            "name": "控股折价 + 总部费用 + 净负债/少数股东完整桥接",
            "pass": c2_pass,
            "detail": f"holding_discount={'已配' if has_hd else '缺'}, HQ费用={'已配' if has_hq else '缺'}, 负债桥接={'已配' if has_bridge else '缺'}",
        },
        {
            "id": "R3",
            "name": "行业或可比公司估值锚定",
            "pass": c3_pass,
            "detail": f"industry_model实数={'有' if has_real_ind else '无'}, 同业/估值锚点={'已配' if has_anchor else '缺失'}",
        },
        {
            "id": "R4",
            "name": "底层资产/盈利拆解与权益比例明确（按绝对敞口）",
            "pass": c4_pass,
            "detail": f"底层拆解+显式权益口径占比={struct_cov:.1f}%(≥70%)",
        },
        {
            "id": "R5",
            "name": "一致预期分歧校验 / YTD 桥接",
            "pass": c5_pass,
            "detail": f"consensus有效行={'有' if has_cons else '无'}, ytd_bridge实数={'有' if has_ytd else '无'}",
        },
        {
            "id": "R6",
            "name": "≥3 分部级情景覆盖 + 来源外键可追溯",
            "pass": c6_pass,
            "detail": (
                f"{scen_struct_msg}, part_overrides情景={part_scen_cnt}(≥2), "
                f"来源数={n_sources}(≥4), 外键引用={'有效' if has_valid_refs else '缺失/无效'}{fk_note}"
            ),
        },
    ]
    return _pack_rigor(checks, struct_cov, rat_cov)


def run_sotp(m: Dict[str, Any], strict_depth: bool = False) -> Dict[str, Any]:
    """综合集团 / 地产开发 SOTP & RNAV 估值主入口。"""
    _validate_sotp_model(m)
    sm = m["sotp_model"]
    cap_info = _compute_safe_cap_info(m, wacc_override=sm.get("wacc_override"), allow_missing_capm=True)
    years = _alt_forecast_years(m, sm, ("projections",), default_horizon=3)

    ind_res = compute_industry_model(m) if m.get("industry_model") else None
    base_res = _run_single_sotp(m, sm, cap_info, years, None)
    rev_imp = _compute_sotp_reverse_implied(m, base_res)

    cur_price = float(m["current_price"])
    pgm_vps = base_res["pgm"]["value_per_share"]
    em_vps = base_res["em"]["value_per_share"]
    mid_vps = round((pgm_vps + em_vps) / 2.0, 4)
    method_div_pct = _compute_method_divergence_pct(pgm_vps, em_vps)

    warnings: List[str] = list(base_res["_raw"].get("part_warnings", []))
    sotp_d = base_res["sotp_detail"]
    coverage_status = sotp_d["coverage_status"]
    if coverage_status == "limited":
        warnings.append(
            "SOTP 包含未提供逐年预售净现金流 (dev_cashflows) 的地产 property_rnav 静态测算分部，覆盖状态为 limited（置信度上限为 medium）。"
        )
    if sotp_d["pre_discount_nav"] <= 0:
        warnings.append("折前 NAV 为非正值，净负债/总部费用高于分部资产总值，存在较高财务杠杆风险。")
    if sotp_d["holding_discount"] > 0.40:
        warnings.append(f"基准控股折价率高达 {sotp_d['holding_discount']*100:.1f}%（>40%），需核实治理折价与资产变现路径。")
    if method_div_pct is not None and method_div_pct > 25.0:
        warnings.append(
            f"基准 SOTP ({pgm_vps:.2f}) 与 压力/可比校验 ({em_vps:.2f}) 方法分歧达 {method_div_pct:.1f}%（>25%），请复核控股折价与分部倍数。"
        )

    sens_pgm, sens_em = _compute_sotp_sensitivity(m, sm, cap_info, years, base_res)

    scenarios_out = []
    w_pgm_sum = 0.0
    w_em_sum = 0.0
    w_total = 0.0
    for sc in m.get("scenarios", []):
        wt = float(sc["weight"])
        sc_res = _run_single_sotp(m, sm, cap_info, years, sc.get("overrides", {}))
        p_v = sc_res["pgm"]["value_per_share"]
        e_v = sc_res["em"]["value_per_share"]
        m_v = round((p_v + e_v) / 2.0, 4)
        w_pgm_sum += wt * p_v
        w_em_sum += wt * e_v
        w_total += wt
        first_p = sc_res["projections"][0]
        last_p = sc_res["projections"][-1]
        scenarios_out.append(
            {
                "name": sc["name"],
                "weight": wt,
                "note": sc.get("note", ""),
                "wacc": round(sc_res["assumptions_used"]["wacc"], 6),
                "holding_discount": round(sc_res["assumptions_used"]["holding_discount"], 4),
                "gross_asset_value": sc_res["sotp_detail"]["gross_asset_value"],
                "pre_discount_nav": sc_res["sotp_detail"]["pre_discount_nav"],
                "first_disc_year": first_p["year"],
                "first_disc_revenue": first_p["revenue"],
                "first_disc_attr_ni": first_p.get("attributable_net_income"),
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

    weighted_summary = _build_weighted_summary(scenarios_out, w_pgm_sum, w_em_sum, w_total, cur_price)
    cons_comp = compute_consensus_comparison(m, base_res)
    ytd_out = compute_ytd_bridge(m, base_res)
    research_depth = compute_research_depth(m, method="sotp")
    for hw in research_depth.get("source_hygiene_warnings", []):
        if hw not in warnings:
            warnings.append(hw)
    depth_active = is_depth_gate_active(m, strict_depth=strict_depth)
    r7 = evaluate_research_depth_gate(m, research_depth, method="sotp", base_res=base_res, extra_detail=sotp_d)
    research_depth["depth_gate"] = r7
    sotp_cc = compute_sotp_cross_check(m, cap_info)
    rigor = _evaluate_sotp_rigor(m, sm, base_res, cons_comp, ytd_out)
    apply_depth_gate_to_rigor(rigor, r7, depth_active)

    clean_base = {k: v for k, v in base_res.items() if not k.startswith("_") and k != "sotp_detail"}
    clean_ind = {k: v for k, v in ind_res.items() if not k.startswith("_")} if ind_res is not None else None

    is_peer = sotp_d["method2_mode"] == "peer_multiple"
    return {
        "schema_version": "4.0",
        "valuation_method": "sotp",
        "archetype": "sotp_rnav",
        "coverage_status": coverage_status,
        "valuation_roles": {
            "m1": "primary_sotp",
            "m2": "stress_or_peer_check",
        },
        "method_divergence_pct": method_div_pct,
        "method_labels": {
            "method_title": "分部加总与重估净资产估值 (SOTP / RNAV)",
            "m1_name": "基准折价 SOTP/RNAV",
            "m2_name": "可比估值法 SOTP" if is_peer else "压力折价 SOTP/RNAV",
            "m1_short": "基准SOTP",
            "m2_short": "可比SOTP" if is_peer else "压力SOTP",
            "disc_rate_name": "控股折价率",
            "sens1_corner": "资产估值系数 / 控股折价",
            "sens2_corner": "可比系数 / 折价变动" if is_peer else "压力估值系数 / 压力折价",
            "sens1_row_fmt": "mult",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "chart4_title": "各业务分部归母估值贡献",
            "chart4_s1": "归母估值",
            "chart4_s2": "占总资产比 (%)",
        },
        "code": m.get("code"),
        "name": m.get("name"),
        "currency": m.get("currency", "CNY"),
        "price_currency": m.get("price_currency", m.get("currency", "CNY")),
        "unit": m.get("unit", f"百万{m.get('currency', 'CNY')}"),
        "fx_rate": float(m.get("fx_rate", 1.0)),
        "base_year": int(m["base_year"]),
        "forecast_years": years,
        "wacc": round(cap_info["wacc"], 6),
        "cost_of_equity_re": round(cap_info["re"], 6),
        "rd_after_tax": round(cap_info["rd_after_tax"], 6),
        "equity_weight": round(cap_info["w_e"], 6),
        "debt_weight": round(cap_info["w_d"], 6),
        "equity_mkt_cap_rep": round(cap_info["equity_mkt_cap_rep"], 2),
        "total_cash": round(cap_info["total_cash"], 2),
        "total_debt": round(cap_info["total_debt"], 2),
        "associates": round(cap_info["associates"], 2),
        "non_operating_assets": round(cap_info["non_operating_assets"], 2),
        "raw_net_debt": round(cap_info.get("raw_net_debt", sotp_d["group_net_debt"]), 2),
        "cash_haircut_pct": round(cap_info.get("cash_haircut_pct", 0.0), 4),
        "cash_haircut_amount": round(cap_info.get("cash_haircut_amount", 0.0), 2),
        "net_debt": round(sotp_d["group_net_debt"], 2),
        "minority": round(sotp_d["top_level_minority"], 2),
        "minority_valuation_basis": cap_info["minority_valuation_basis"],
        "industry": clean_ind,
        "base": clean_base,
        "financials": None,
        "rnpv": None,
        "sotp": sotp_d,
        "reverse_implied": rev_imp,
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
        "consensus_comparison": cons_comp,
        "ytd_bridge": ytd_out,
        "sotp_cross_check": sotp_cc,
        "research_depth": research_depth,
        "rigor_check": rigor,
    }
