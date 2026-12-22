#!/usr/bin/env python3
"""
逆向 DCF / 市场隐含业务预期拆解引擎 (reverse_dcf_engine.py)

纯 Python 标准库实现，零外部依赖。
核心能力：
  1. 分部级业务预期反解：保留各业务板块近 3 年逐年节奏 + 第 4 年起年化 CAGR，反解隐含增长兑现度与各板块隐含收入/增速，
     同时测算“价格战利润率压力”（按一致预期增速反解整体及主业分部隐含 EBIT/毛利率折让）。
  2. 双久期自动选型：mature -> 5 年显式双终值（ufcf_5y）；growth -> 10 年两阶段淡出（ufcf_10y_fade）。
  3. 资产底价与“类房企现金流断裂”排雷：三层实在底价（净现金底价 / 挤水分清算底价 / 账面净资产）+ 现金短债比、OCF/FCF 造血、
     现金跑道、经营负债挤兑五维自动体检。
  4. 特殊行业分流：financial_ri（金融逆向剩余收益 ROE）与 commodity_reverse（周期逆向商品价）。
  5. 无缝适配 stock-rating 的 model.json（--from-model-json）。
"""

import argparse
import json
import math
import os
from typing import Any, Callable, Dict, List, Optional, Tuple


# ---------------------------------------------------------------------------
# 通用数学工具
# ---------------------------------------------------------------------------

def val_at(param: Any, idx: int) -> float:
    if isinstance(param, list):
        if not param:
            return 0.0
        return float(param[min(idx, len(param) - 1)])
    return float(param)


def cagr_from_rates(rates: List[float]) -> float:
    if not rates:
        return 0.0
    prod = 1.0
    for r in rates:
        prod *= (1.0 + float(r))
    if prod <= 0:
        return -1.0
    return prod ** (1.0 / len(rates)) - 1.0


def solve_root(
    fn: Callable[[float], Optional[float]],
    lo: float,
    hi: float,
    target_hint: Optional[float] = None,
    grid_steps: int = 80,
    tol: float = 1e-8,
    max_iter: int = 100,
) -> Tuple[Optional[float], str]:
    xs = [lo + (hi - lo) * i / grid_steps for i in range(grid_steps + 1)]
    vals: List[Optional[float]] = []
    for x in xs:
        try:
            v = fn(x)
            if v is not None and (math.isnan(v) or math.isinf(v)):
                v = None
        except Exception:
            v = None
        vals.append(v)

    brackets: List[Tuple[float, float, float, float]] = []
    for i in range(grid_steps):
        v1, v2 = vals[i], vals[i + 1]
        if v1 is None or v2 is None:
            continue
        if abs(v1) <= tol:
            return xs[i], "ok"
        if v1 * v2 <= 0:
            brackets.append((xs[i], xs[i + 1], v1, v2))

    if not brackets:
        valid_vals = [(xs[i], vals[i]) for i in range(len(xs)) if vals[i] is not None]
        if not valid_vals:
            return None, "invalid_domain"
        if all(v < 0 for _, v in valid_vals):
            return None, "below_target_across_range"
        if all(v > 0 for _, v in valid_vals):
            return None, "above_target_across_range"
        return None, "no_bracket"

    if target_hint is not None and len(brackets) > 1:
        brackets.sort(key=lambda b: abs(0.5 * (b[0] + b[1]) - target_hint))

    a, b, fa, fb = brackets[0]
    for _ in range(max_iter):
        mid = 0.5 * (a + b)
        try:
            fm = fn(mid)
        except Exception:
            return None, "eval_error"
        if fm is None or math.isnan(fm) or math.isinf(fm):
            return None, "eval_error"
        if abs(fm) <= tol or abs(b - a) <= tol:
            return mid, "ok"
        if fa * fm <= 0:
            b, fb = mid, fm
        else:
            a, fa = mid, fm
    return 0.5 * (a + b), "ok"


# ---------------------------------------------------------------------------
# stock-rating model.json 适配器（保留完整分部与历史现金流）
# ---------------------------------------------------------------------------

def _safe_float(v: Any, default: Optional[float] = None) -> Optional[float]:
    if v is None or isinstance(v, bool):
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def convert_from_stock_rating_model(
    m: Dict[str, Any],
    dcf_res: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """将 stock-rating 的 model.json（可选配合 dcf_result.json）无损转换为 reverse_dcf_input.json。

    兼容：
      - v1 model.json（含 s["growth"] 与 m["ebit_margin"]）；
      - v3.x model.json + dcf_result.json（支持 composite_streams / index_index / user_funnel /
        store_rollforward / tam_share / driver_product / volume_price 等全部结构化驱动）。
    """
    # E3: 按估值方法自动识别并安全适配非 DCF 原型（避免 KeyError: 'terminal_growth'）
    vm_raw = str((dcf_res or {}).get("valuation_method") or m.get("valuation_method") or "").strip().lower()
    if not vm_raw:
        if m.get("rnpv_model"):
            vm_raw = "rnpv"
        elif m.get("financials_model"):
            vm_raw = "residual_income"
        elif m.get("sotp_model"):
            vm_raw = "sotp"
        else:
            vm_raw = "dcf"

    if vm_raw in ("rnpv", "sotp"):
        return {
            "model_type": "skipped",
            "skipped": True,
            "valuation_method": vm_raw,
            "reason": "该估值方法已在主模型 reverse_implied 中内置专属反推（PoS倍数/控股折价），不适用通用 UFCF 逆向简化模型",
            "meta": {
                "name": m.get("name", ""),
                "code": m.get("code", ""),
                "price_date": m.get("price_date") or m.get("as_of") or "",
                "current_price": m.get("current_price"),
                "price_currency": m.get("price_currency", m.get("currency", "CNY")),
                "valuation_method": vm_raw,
            },
        }

    if vm_raw == "residual_income":
        fm = m.get("financials_model") or {}
        fin_d = (dcf_res or {}).get("financials") or {}
        bvps = _safe_float(fin_d.get("bvps_current"), _safe_float(fm.get("bvps_current")))
        if bvps is None or bvps <= 0:
            sh = _safe_float(m.get("shares"), 1.0) or 1.0
            bv0 = _safe_float(fm.get("opening_bv"), _safe_float(fm.get("base_bv"), 0.0)) or 0.0
            bvps = bv0 / sh if sh > 0 else 1.0
        re_ovr = _safe_float((dcf_res or {}).get("cost_of_equity_re"), _safe_float(m.get("re_override")))
        cons_roe = _safe_float(fm.get("terminal_roe"), _safe_float(fm.get("roe_base"), 0.11)) or 0.11
        tg_ri = _safe_float(fm.get("terminal_growth"), _safe_float(m.get("terminal_growth"), 0.03)) or 0.03
        ri_inp: Dict[str, Any] = {
            "model_type": "financial_ri",
            "name": m.get("name", ""),
            "code": m.get("code", ""),
            "price_date": m.get("price_date") or m.get("as_of") or "",
            "current_price": float(m["current_price"]),
            "price_currency": m.get("price_currency", m.get("currency", "CNY")),
            "fx_rate": float(m.get("fx_rate", 1.0)),
            "rf": float(m.get("rf", 0.025)),
            "erp": float(m.get("erp", 0.055)),
            "beta": float(m.get("beta", 1.0)),
            "size_premium": float(m.get("size_premium", 0.0)),
            "specific_premium": float(m.get("specific_premium", 0.0)),
            "bvps": float(bvps),
            "consensus_roe": float(cons_roe),
            "terminal_growth": float(tg_ri),
        }
        if re_ovr is not None and re_ovr > 0:
            ri_inp["re_override"] = float(re_ovr)
        return ri_inp

    base_res = (dcf_res or {}).get("base") or {}
    projs = base_res.get("projections") or []
    seg_dets = base_res.get("segment_projections") or base_res.get("segments_detail") or []
    use_dcf_res = bool(projs) and vm_raw == "dcf"

    segs_raw = m.get("segments", [])
    hist = m.get("historical", {}) or {}
    base_is_transition = bool(m.get("base_is_transition", False))
    base_year = int(m.get("base_year", 2025))

    def _pad5(vals: List[float], default_v: float = 0.0) -> List[float]:
        if not vals:
            return [default_v] * 5
        return [round(float(vals[min(i, len(vals) - 1)]), 6) for i in range(5)]

    segments: List[Dict[str, Any]] = []
    cons_growth: List[float] = []
    ebit_path: List[float] = []
    da_p: Any = m.get("da_pct_revenue", 0.05)
    capex_p: Any = m.get("capex_pct_revenue", 0.05)
    nwc_p: Any = m.get("nwc_pct_revenue", 0.05)
    base_rev = 0.0
    base_ebit: Optional[float] = None
    base_gross_margin: Optional[float] = None

    transition_degraded = False
    if use_dcf_res:
        # 过渡年处理：若 base_is_transition=True 且预测年>=6，以首年(当年预计完整口径)作为基期基准，取后续 5 年作预测期
        if base_is_transition and len(projs) >= 6:
            offset = 1
            p_base = projs[0]
            p_fwd = projs[1:6]
            base_year = int(p_base.get("year", base_year))
            base_rev = float(p_base.get("revenue") or 0.0)
            base_ebit = _safe_float(p_base.get("ebit"))
            base_gp = _safe_float(p_base.get("gross_profit"))
            if base_gp is not None and base_rev > 0:
                base_gross_margin = round(base_gp / base_rev, 4)
        else:
            if base_is_transition and len(projs) < 6:
                transition_degraded = True
                print(
                    f"[WARN] reverse_dcf_engine: base_is_transition=True 但预测年仅 {len(projs)} 年(<6)，"
                    "无法剔除过渡年，按常规首年推进。",
                )
            offset = 0
            p_fwd = projs[:5]
            base_rev = sum(float(s.get("base_revenue", 0.0) or 0.0) for s in segs_raw)
            if base_rev <= 0:
                base_rev = float(m.get("base_revenue") or m.get("revenue_base") or 0.0)
            if base_rev <= 0 and hist.get("revenue"):
                valid_h_revs = [float(x) for x in hist["revenue"] if x is not None]
                if valid_h_revs:
                    base_rev = valid_h_revs[-1]
            if base_rev <= 0:
                raise ValueError(
                    "convert_from_stock_rating_model: 无法确定基期营收 base_revenue（分部合计/顶层/历史收入均缺失或≤0）"
                )

        prev_r = base_rev
        for p in p_fwd:
            r_cur = float(p.get("revenue") or 0.0)
            g = (r_cur / prev_r - 1.0) if prev_r > 0 else 0.0
            cons_growth.append(round(g, 6))
            if p.get("ebit_margin") is not None:
                eb_m = float(p["ebit_margin"])
            elif p.get("ebit") is not None and r_cur > 0:
                eb_m = float(p["ebit"]) / r_cur
            else:
                raise ValueError(f"convert_from_stock_rating_model: 预测年 {p.get('year')} 缺少 ebit_margin 与 ebit")
            ebit_path.append(round(eb_m, 6))
            prev_r = r_cur
        cons_growth = _pad5(cons_growth, 0.0)
        ebit_path = _pad5(ebit_path, 0.10)

        # 提取有效 D&A / CapEx / NWC 占营收比例（兼容 asset_roll / capex_amount / balance_pct）
        da_ratios = [
            round(float(p["da"]) / float(p["revenue"]), 5)
            for p in p_fwd
            if p.get("da") is not None and p.get("revenue") and float(p["revenue"]) > 0
        ]
        cx_ratios = [
            round(float(p["capex"]) / float(p["revenue"]), 5)
            for p in p_fwd
            if p.get("capex") is not None and p.get("revenue") and float(p["revenue"]) > 0
        ]
        if da_ratios:
            da_p = _pad5(da_ratios, 0.05)
        if cx_ratios:
            capex_p = _pad5(cx_ratios, 0.05)

        if m.get("nwc_pct_revenue") is not None:
            raw_nwc = m.get("nwc_pct_revenue")
            if isinstance(raw_nwc, list):
                nwc_p = _pad5([float(x) for x in raw_nwc], 0.05)
            else:
                nwc_p = float(raw_nwc)

        # 构建分部预测增速与毛利路径
        raw_by_name = {str(s.get("name") or ""): s for s in segs_raw if isinstance(s, dict)}
        if seg_dets:
            for sd in seg_dets:
                sname = str(sd.get("name") or "分部")
                sraw = raw_by_name.get(sname, {})
                revs_all = [float(x) for x in (sd.get("revenues") or [])]
                gms_all = sd.get("gross_margins") or []
                if offset == 1 and len(revs_all) >= 6:
                    s_base_rev = revs_all[0]
                    s_fwd_revs = revs_all[1:6]
                    s_fwd_gms = gms_all[1:6] if len(gms_all) >= 6 else gms_all
                else:
                    s_base_rev = float(sd.get("base_revenue", sraw.get("base_revenue", 0.0)) or 0.0)
                    s_fwd_revs = revs_all[:5]
                    s_fwd_gms = gms_all[:5]
                s_growth: List[float] = []
                sprev = s_base_rev
                for rv in s_fwd_revs:
                    if sprev > 0:
                        s_growth.append(round(rv / sprev - 1.0, 6))
                    else:
                        s_growth.append(0.0)
                    sprev = rv
                # 限制极端跳变避免求解器在基期极小分部上失真
                s_growth_clean = [max(-0.80, min(2.00, g)) for g in _pad5(s_growth, 0.0)]
                gm_clean: Any = None
                if any(x is not None for x in s_fwd_gms):
                    # 按位前向填充，避免先过滤 None 导致年份错位
                    last_gm = next((float(x) for x in s_fwd_gms if x is not None), 0.30)
                    filled_gms: List[float] = []
                    for x in s_fwd_gms:
                        if x is not None:
                            last_gm = float(x)
                        filled_gms.append(last_gm)
                    gm_clean = _pad5(filled_gms, last_gm)
                else:
                    raw_gm = sraw.get("gross_margin")
                    if isinstance(raw_gm, list) and any(x is not None for x in raw_gm):
                        last_gm = next((float(x) for x in raw_gm if x is not None), 0.30)
                        gm_clean = _pad5([float(x) if x is not None else last_gm for x in raw_gm], last_gm)
                    elif raw_gm is not None and not isinstance(raw_gm, list):
                        gm_clean = [round(float(raw_gm), 6)] * 5
                segments.append({
                    "name": sname,
                    "base_revenue": round(s_base_rev, 4),
                    "growth": s_growth_clean,
                    "gross_margin": gm_clean,
                    "ebit_margin": sraw.get("ebit_margin"),
                    "note": str(sraw.get("note") or sraw.get("rationale") or "")[:180],
                })
        else:
            for s in segs_raw:
                g_raw = [float(x) for x in (s.get("growth") or [])]
                segments.append({
                    "name": s["name"],
                    "base_revenue": float(s.get("base_revenue", 0.0)),
                    "growth": _pad5(g_raw, 0.0),
                    "gross_margin": s.get("gross_margin"),
                    "ebit_margin": s.get("ebit_margin"),
                    "note": str(s.get("note") or s.get("rationale") or "")[:180],
                })
    else:
        # 向下兼容 v1 model.json
        base_rev = sum(float(s.get("base_revenue", 0.0)) for s in segs_raw)
        ebit_raw = m.get("ebit_margin", [0.10] * 5)
        ebit_path = [float(x) for x in (ebit_raw if isinstance(ebit_raw, list) else [ebit_raw] * 5)]
        horizon = len(ebit_path) or 5

        seg_cur = [float(s.get("base_revenue", 0.0)) for s in segs_raw]
        prev_rev = base_rev
        for t in range(horizon):
            nxt = []
            for si, s in enumerate(segs_raw):
                s_g = s.get("growth") or [0.0]
                nxt.append(seg_cur[si] * (1.0 + val_at(s_g, t)))
            tot = sum(nxt)
            cons_growth.append(round((tot / prev_rev - 1.0) if prev_rev > 0 else 0.0, 6))
            seg_cur = nxt
            prev_rev = tot
        cons_growth = _pad5(cons_growth, 0.0)
        ebit_path = _pad5(ebit_path, 0.10)

        for s in segs_raw:
            g_list = [float(x) for x in (s.get("growth") or [0.0] * 5)]
            g5 = _pad5(g_list, 0.0)
            segments.append({
                "name": s["name"],
                "base_revenue": float(s.get("base_revenue", 0.0)),
                "growth": g5,
                "gross_margin": s.get("gross_margin"),
                "ebit_margin": s.get("ebit_margin"),
                "note": str(s.get("note") or s.get("basis") or "")[:180],
            })

    target_margin = ebit_path[-1]

    # 从 historical 补充基期指标与现金流排雷历史
    hist_cagr = None
    hist_ebit_margin = None
    if hist and hist.get("revenue"):
        revs = [float(x) for x in hist["revenue"] if x is not None]
        if len(revs) >= 2 and revs[0] > 0 and revs[-1] > 0:
            hist_cagr = round((revs[-1] / revs[0]) ** (1.0 / (len(revs) - 1)) - 1.0, 4)
        if base_gross_margin is None:
            gms = hist.get("gross_margin")
            if gms:
                valid_gms = [float(x) for x in gms if x is not None]
                if valid_gms:
                    base_gross_margin = valid_gms[-1]
            elif hist.get("gross_profit") and len(hist["gross_profit"]) == len(revs) and revs[-1] > 0:
                base_gross_margin = round(float(hist["gross_profit"][-1]) / revs[-1], 4)
        ebits = hist.get("ebit_normalized") or hist.get("ebit") or hist.get("operating_income")
        if ebits:
            valid_ebits = [float(x) for x in ebits if x is not None]
            if valid_ebits:
                if base_ebit is None:
                    base_ebit = valid_ebits[-1]
                if len(ebits) == len(revs):
                    ratios = [float(e) / r for e, r in zip(ebits, revs) if e is not None and r > 0]
                    if ratios:
                        hist_ebit_margin = round(sum(ratios) / len(ratios), 4)

    if base_ebit is None:
        base_ebit = round(base_rev * ebit_path[0], 4)

    cashflow_history: Dict[str, Any] = {}
    if hist and hist.get("years") and hist.get("ocf"):
        cashflow_history = {
            "years": hist["years"],
            "ocf": hist.get("ocf", []),
            "capex": hist.get("capex", []),
            "net_income": hist.get("net_income", []),
            "revenue": hist.get("revenue", []),
        }

    cons_cagr = round(cagr_from_rates(cons_growth[:5]), 4)
    benchmarks: Dict[str, Any] = {
        "consensus": {
            "label": "基准模型/卖方一致预期",
            "cagr": cons_cagr,
            "ebit_margin": round(target_margin, 4),
        }
    }
    if hist_cagr is not None:
        benchmarks["historical_5y"] = {
            "label": f"近{len(hist.get('revenue', []))}年历史均值",
            "cagr": hist_cagr,
            "ebit_margin": hist_ebit_margin if hist_ebit_margin is not None else round(ebit_path[0], 4),
        }

    for sc in m.get("scenarios", []):
        ov = sc.get("overrides", {}) or {}
        sname = sc.get("name", "")
        if "growth_scale" in ov:
            g_scale = float(ov.get("growth_scale", 1.0))
            m_add = float(ov.get("ebit_margin_add", 0.0))
            sc_cagr = round(cagr_from_rates([g * g_scale for g in cons_growth[:5]]), 4)
            sc_margin = round(target_margin + m_add, 4)
            if "乐观" in sname or "bull" in sname.lower():
                benchmarks["bull_case"] = {"label": sname, "cagr": sc_cagr, "ebit_margin": sc_margin}
            elif "悲观" in sname or "bear" in sname.lower():
                benchmarks["bear_case"] = {"label": sname, "cagr": sc_cagr, "ebit_margin": sc_margin}

    # 从 dcf_result 补充无 growth_scale 的真实驱动情景基准
    if use_dcf_res:
        for sc_out in (dcf_res or {}).get("scenarios") or []:
            sname = str(sc_out.get("name") or "")
            t_rev = _safe_float(sc_out.get("terminal_revenue"))
            f_em = _safe_float(sc_out.get("terminal_ebit_margin"), target_margin)
            if t_rev and base_rev > 0:
                sc_cagr = round((t_rev / base_rev) ** (1.0 / max(1, len(p_fwd))) - 1.0, 4)
                if "乐观" in sname or "bull" in sname.lower():
                    benchmarks["bull_case"] = {"label": sname, "cagr": sc_cagr, "ebit_margin": round(float(f_em), 4)}
                elif "悲观" in sname or "bear" in sname.lower():
                    benchmarks["bear_case"] = {"label": sname, "cagr": sc_cagr, "ebit_margin": round(float(f_em), 4)}

    cs = dict(m.get("capital_structure") or {})
    balance_sheet = dict(m.get("balance_sheet") or {})
    if "restricted_cash_excluded" in cs and "restricted_cash" not in balance_sheet:
        balance_sheet["restricted_cash"] = cs["restricted_cash_excluded"]

    # 若未显式声明竞争地位，默认按行业龙头处理（可在 input JSON 显式覆盖）
    comp_pos = m.get("competitive_position", "leader")

    inp_out: Dict[str, Any] = {
        "name": m["name"],
        "code": m["code"],
        "price_date": m.get("price_date", ""),
        "currency": m.get("currency", "CNY"),
        "unit": m.get("unit", "亿元"),
        "price_currency": m.get("price_currency", m.get("currency", "CNY")),
        "fx_rate": float(m.get("fx_rate", 1.0)),
        "current_price": float(m["current_price"]),
        "shares": float(m["shares"]),
        "base_year": base_year,
        "model_type": "ufcf",
        "horizon_mode": "auto",
        "primary_tv_method": "blend",
        "competitive_position": comp_pos,
        "base_revenue": round(base_rev, 4),
        "base_ebit": round(base_ebit, 4),
        "base_gross_margin": base_gross_margin,
        "segments": segments,
        "rf": float(m["rf"]),
        "erp": float(m["erp"]),
        "beta": float(m["beta"]),
        "size_premium": float(m.get("size_premium", 0.0)),
        "specific_premium": float(m.get("specific_premium", 0.0)),
        "rd": float(m["rd"]),
        "tax_rate": float(m["tax_rate"]),
        "terminal_growth": float(m["terminal_growth"]),
        "exit_multiple": float(m["exit_multiple"]),
        "consensus_growth": cons_growth[:5],
        "ebit_margin_path": ebit_path[:5],
        "target_ebit_margin": target_margin,
        "da_pct_revenue": da_p,
        "capex_pct_revenue": capex_p,
        "nwc_pct_revenue": nwc_p,
        "steady_da_pct": val_at(da_p, 99),
        "steady_capex_pct": val_at(capex_p, 99),
        "steady_nwc_pct": val_at(nwc_p, 99),
        "capital_structure": cs,
        "balance_sheet": balance_sheet,
        "cashflow_history": cashflow_history,
        "benchmarks": benchmarks,
        "sources": m.get("sources", []),
        "notes": {
            "source": "converted_from_stock_rating_v3_with_dcf_result" if use_dcf_res else "converted_from_stock_rating_model_json",
            "transition_degraded": transition_degraded,
            "price_note": m.get("price_note", ""),
            "wacc_note": m.get("wacc_note", ""),
            "ebit_note": m.get("ebit_note", ""),
        },
    }
    if m.get("dual_listing"):
        inp_out["dual_listing"] = m["dual_listing"]
    if m.get("gross_margin_path"):
        inp_out["gross_margin_path"] = m["gross_margin_path"]
    return inp_out


# ---------------------------------------------------------------------------
# WACC、EV 桥接 与 资产底价/现金流排雷模块
# ---------------------------------------------------------------------------

def compute_wacc_and_bridge(inp: Dict[str, Any]) -> Dict[str, Any]:
    rf = float(inp["rf"])
    erp = float(inp["erp"])
    beta = float(inp["beta"])
    size_premium = float(inp.get("size_premium", 0.0))
    specific_premium = float(inp.get("specific_premium", 0.0))
    rd = float(inp.get("rd", 0.04))
    tax_rate = float(inp.get("tax_rate", 0.20))

    re = rf + beta * erp + size_premium + specific_premium
    rd_after_tax = rd * (1.0 - tax_rate)

    cs = inp.get("capital_structure", {})
    cash = float(cs.get("cash", 0.0))
    st_inv = float(cs.get("short_term_investments", 0.0))
    non_op_assets = float(cs.get("non_operating_assets", 0.0))
    total_cash_and_st = cash + st_inv + non_op_assets

    short_debt = float(cs.get("short_debt", 0.0))
    curr_noncurr = float(cs.get("current_noncurrent_debt", 0.0))
    long_debt = float(cs.get("long_debt", 0.0))
    bonds = float(cs.get("bonds_payable", 0.0))
    leases = float(cs.get("lease_liabilities", 0.0))
    hedged_op_sd = max(0.0, float(cs.get("hedged_operating_short_debt", 0.0)))
    hedged_op_sd_note = str(cs.get("hedged_operating_short_debt_note") or "经营性对冲短债").strip()
    associates = float(cs.get("associates_book", 0.0))
    minority = float(cs.get("minority", 0.0))

    total_debt = short_debt + curr_noncurr + long_debt + bonds + leases
    net_debt = total_debt - total_cash_and_st - associates
    pure_net_cash = total_cash_and_st - total_debt  # 不含联营投资的纯粹净现金

    fx_rate = float(inp.get("fx_rate", 1.0))
    current_price = float(inp["current_price"])
    shares = float(inp["shares"])
    equity_mkt_cap_price_ccy = current_price * shares
    equity_mkt_cap_rep = equity_mkt_cap_price_ccy * fx_rate
    market_ev = equity_mkt_cap_rep + total_debt + minority - total_cash_and_st - associates

    # 双重上市（如 A+H）按合并市值计算 WACC 权重，而 market_ev 保持主定价口径
    wacc_equity_mkt_cap = equity_mkt_cap_rep
    dl = inp.get("dual_listing") or {}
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
        wacc_equity_mkt_cap = current_price * fx_rate * p_sh + s_px * s_fx * s_sh

    total_cap = wacc_equity_mkt_cap + total_debt
    w_e = wacc_equity_mkt_cap / total_cap if total_cap > 0 else 1.0
    w_d = total_debt / total_cap if total_cap > 0 else 0.0

    wacc_calc = w_e * re + w_d * rd_after_tax
    if inp.get("wacc_override") is not None:
        wacc = float(inp["wacc_override"])
        wacc_source = f"手动指定 WACC {wacc*100:.2f}%（CAPM 参考 {wacc_calc*100:.2f}%）"
    elif bool(inp.get("use_capm_wacc", False)):
        wacc = wacc_calc
        wacc_source = f"CAPM 推导 WACC {wacc*100:.2f}%"
    else:
        wacc = 0.10
        wacc_source = f"统一默认折现率 10.00%（CAPM 参考 {wacc_calc*100:.2f}%，rₑ {re*100:.2f}%）"

    return {
        "re": re,
        "rd_after_tax": rd_after_tax,
        "w_e": w_e,
        "w_d": w_d,
        "wacc": wacc,
        "capm_wacc": wacc_calc,
        "wacc_source": wacc_source,
        "equity_mkt_cap_price_ccy": equity_mkt_cap_price_ccy,
        "equity_mkt_cap_rep": equity_mkt_cap_rep,
        "wacc_equity_mkt_cap_rep": wacc_equity_mkt_cap,
        "cash": cash,
        "short_term_investments": st_inv,
        "non_operating_assets": non_op_assets,
        "total_cash_and_st": total_cash_and_st,
        "short_debt": short_debt + curr_noncurr,
        "long_debt": long_debt,
        "bonds_payable": bonds,
        "lease_liabilities": leases,
        "hedged_operating_short_debt": hedged_op_sd,
        "hedged_operating_short_debt_note": hedged_op_sd_note,
        "total_debt": total_debt,
        "associates": associates,
        "minority": minority,
        "net_debt": net_debt,
        "pure_net_cash": pure_net_cash,
        "market_ev": market_ev,
    }


def compute_asset_floor_and_cashflow(inp: Dict[str, Any], bridge: Dict[str, Any]) -> Dict[str, Any]:
    """
    计算三层“实在底价” + 五维现金流与“房企式资金链断裂”排雷体检。
    """
    price = float(inp["current_price"])
    shares = float(inp["shares"])
    fx_rate = float(inp.get("fx_rate", 1.0))
    base_rev = float(inp.get("base_revenue", 0.0))
    bs = inp.get("balance_sheet", {}) or {}
    cf = inp.get("cashflow_history", {}) or {}

    def rep_to_ps(rep_val: Optional[float]) -> Optional[float]:
        if rep_val is None or shares <= 0 or fx_rate <= 0:
            return None
        return rep_val / shares / fx_rate

    # 底价 1：纯净现金底价（非受限现金 - 全部有息负债）
    pure_net_cash_ps = rep_to_ps(bridge["pure_net_cash"])
    net_cash_with_assoc_ps = rep_to_ps(-bridge["net_debt"])
    pure_net_cash_pct_of_price = (pure_net_cash_ps / price * 100.0) if (pure_net_cash_ps is not None and price > 0) else None

    # 底价 2：挤水分清算底价（需 balance_sheet 完整字段；缺字段时诚实标 None）
    total_liab = bs.get("total_liabilities")
    book_equity = bs.get("book_equity")
    receivables = bs.get("receivables")
    inventory = bs.get("inventory")
    ppe = bs.get("ppe_and_investment_prop")
    payables = bs.get("payables_and_contract_liab")
    total_assets = bs.get("total_assets")
    restricted_cash = bs.get("restricted_cash")

    bvps = rep_to_ps(float(book_equity)) if book_equity is not None else None
    pb_ratio = (price / bvps) if (bvps is not None and bvps > 0) else None

    liquidation_value_rep = None
    liquidation_ps = None
    liquidation_pct_of_price = None
    liquidation_breakdown = None
    if total_liab is not None and receivables is not None and inventory is not None:
        ppe_v = float(ppe) if ppe is not None else 0.0
        other_cur = float(bs.get("other_tangible_assets", 0.0))
        cash_total = float(bridge.get("total_cash_and_st", bridge["cash"]))
        haircut_assets = (
            cash_total * 1.00
            + float(receivables) * 0.70
            + float(inventory) * 0.50
            + ppe_v * 0.40
            + bridge["associates"] * 0.50
            + other_cur * 0.30
        )
        liquidation_value_rep = haircut_assets - float(total_liab) - bridge["minority"]
        liquidation_ps = rep_to_ps(liquidation_value_rep)
        if liquidation_ps is not None and price > 0:
            liquidation_pct_of_price = round(liquidation_ps / price * 100.0, 1)
        liquidation_breakdown = {
            "cash_100": round(cash_total, 2),
            "receivables_70": round(float(receivables) * 0.70, 2),
            "inventory_50": round(float(inventory) * 0.50, 2),
            "ppe_40": round(ppe_v * 0.40, 2),
            "associates_50": round(bridge["associates"] * 0.50, 2),
            "haircut_assets_total": round(haircut_assets, 2),
            "total_liabilities_100": round(float(total_liab), 2),
            "minority_100": round(bridge["minority"], 2),
            "liquidation_net_value": round(liquidation_value_rep, 2),
        }

    # --- 五维现金流与流动性排雷 ---
    checks: List[Dict[str, Any]] = []
    risk_points = 0  # 0-1 低风险, 2-3 中等关注, >=4 高风险

    # 1. 现金短债比（支持可选剔除黄金租赁等经营性对冲短债，同时保留全口径披露）
    raw_sd = float(bridge["short_debt"])
    raw_hedged = max(0.0, float(bridge.get("hedged_operating_short_debt", 0.0)))
    hedged_note = str(bridge.get("hedged_operating_short_debt_note") or "经营性对冲短债")
    hedged_exceeds = raw_hedged > raw_sd + 1e-6
    hedged_op_sd = min(raw_hedged, raw_sd) if raw_hedged > 0 else 0.0
    sd = max(0.0, raw_sd - hedged_op_sd) if hedged_op_sd > 0 else raw_sd
    cash = float(bridge.get("total_cash_and_st", bridge["cash"]))
    cash_to_sd_raw = (cash / raw_sd) if raw_sd > 1e-6 else None
    hedged_disclosure = ""
    if hedged_op_sd > 0 and raw_sd > 1e-6:
        hedged_disclosure = f"（已剔除{hedged_note} {hedged_op_sd:,.1f}，不改总负债/EV；含该项全口径为 {cash_to_sd_raw:.2f}x）"
        if hedged_exceeds:
            hedged_disclosure += f" [注意：输入值 {raw_hedged:,.1f} 超出短期有息债 {raw_sd:,.1f}，已按上限截断]"
    if sd <= 1e-6:
        cash_to_sd = None
        c1_status, c1_level = ("剔除对冲短债后无短债" if hedged_op_sd > 0 else "无短期有息负债"), "ok"
        c1_val = "无短债"
        c1_note = f"非受限现金及短投 {cash:,.1f}，几乎无短期到期刚兑压力。{hedged_disclosure}"
    else:
        cash_to_sd = cash / sd
        c1_val = f"{cash_to_sd:.2f}x"
        if cash_to_sd >= 2.0:
            c1_status, c1_level = "充裕安全", "ok"
            c1_note = f"现金 {cash:,.1f} 足以覆盖短期有息负债 {sd:,.1f} 的 {cash_to_sd:.1f} 倍。{hedged_disclosure}"
        elif cash_to_sd >= 1.0:
            c1_status, c1_level = "基本覆盖", "warn"
            risk_points += 1
            c1_note = f"现金勉强覆盖短期有息负债（{cash_to_sd:.2f}x），需关注再融资与账期波动。{hedged_disclosure}"
        else:
            c1_status, c1_level = "短债警戒红线", "danger"
            risk_points += 3
            c1_note = f"非受限现金不足以覆盖短期有息负债（<1.0x），存在刚性兑付压力！{hedged_disclosure}"
    checks.append({
        "metric": "① 现金短债比（防刚兑违约）",
        "value": c1_val,
        "status": c1_status,
        "level": c1_level,
        "detail": c1_note,
        "cash_to_short_debt_raw": round(cash_to_sd_raw, 2) if cash_to_sd_raw is not None else None,
        "hedged_operating_short_debt": round(hedged_op_sd, 2),
    })

    # 2. 净现金 / 总市值 与受限资金核查
    mkt_cap = bridge["equity_mkt_cap_rep"]
    net_cash_ratio = (bridge["pure_net_cash"] / mkt_cap * 100.0) if mkt_cap > 0 else 0.0
    rc_note = f"（已剔除受限资金 {float(restricted_cash):,.1f}）" if restricted_cash is not None else ""
    if net_cash_ratio >= 20.0:
        c2_status, c2_level = "净现金厚实", "ok"
        c2_note = f"纯粹净现金 {bridge['pure_net_cash']:,.1f} 占总市值 {net_cash_ratio:.1f}%{rc_note}，资产底垫非常扎实。"
    elif net_cash_ratio >= 0.0:
        c2_status, c2_level = "净现金为正", "ok"
        c2_note = f"纯粹净现金 {bridge['pure_net_cash']:,.1f} 占总市值 {net_cash_ratio:.1f}%{rc_note}，整体财务杠杆可控。"
    elif net_cash_ratio >= -35.0:
        c2_status, c2_level = "净负债可控", "warn"
        risk_points += 1
        c2_note = f"处于净负债状态（{-bridge['pure_net_cash']:,.1f}，占市值 {-net_cash_ratio:.1f}%），需结合造血能力评估偿债节奏。"
    else:
        c2_status, c2_level = "高金融杠杆", "danger"
        risk_points += 2
        c2_note = f"净金融负债高达 {-bridge['pure_net_cash']:,.1f}（占市值 {-net_cash_ratio:.1f}%），下行周期易触发再融资风险。"
    checks.append({
        "metric": "② 净现金安全垫（纯净现金 / 市值）",
        "value": f"{net_cash_ratio:+.1f}%",
        "status": c2_status,
        "level": c2_level,
        "detail": c2_note,
    })

    # 3 & 4. 经营现金流 OCF、自由现金流 FCF 与现金跑道
    cf_years = cf.get("years", [])
    ocf_list = [float(x) for x in cf.get("ocf", []) if x is not None]
    capex_list = [float(x) for x in cf.get("capex", []) if x is not None]
    ni_list = [float(x) for x in cf.get("net_income", []) if x is not None]
    fcf_series: List[Dict[str, Any]] = []
    if cf_years and len(cf.get("ocf", [])) == len(cf_years) and len(cf.get("capex", [])) == len(cf_years):
        for y, o, c in zip(cf_years, cf["ocf"], cf["capex"]):
            if o is not None and c is not None:
                fcf_series.append({"year": y, "ocf": round(float(o), 2), "capex": round(float(c), 2), "fcf": round(float(o) - float(c), 2)})

    latest_ocf = ocf_list[-1] if ocf_list else None
    latest_capex = capex_list[-1] if capex_list else None
    latest_fcf = (latest_ocf - latest_capex) if (latest_ocf is not None and latest_capex is not None) else None
    latest_ni = ni_list[-1] if ni_list else None
    ocf_ni_ratio = (latest_ocf / latest_ni) if (latest_ocf is not None and latest_ni is not None and latest_ni > 0) else None

    if latest_ocf is None:
        checks.append({
            "metric": "③ 经营造血与盈利含金量（OCF / 净利）",
            "value": "待补充",
            "status": "缺历史现金流",
            "level": "warn",
            "detail": "请在 cashflow_history 中补充近 3 年 OCF 与 CapEx 数据以完成造血核验。",
        })
    else:
        if latest_ocf > 0 and (ocf_ni_ratio is None or ocf_ni_ratio >= 0.8):
            c3_status, c3_level = "造血扎实", "ok"
            c3_note = f"最近一年 OCF {latest_ocf:,.1f}" + (f"（OCF/净利 {ocf_ni_ratio:.2f}x），利润含金量高。" if ocf_ni_ratio else "，经营现金流为正。")
        elif latest_ocf > 0:
            c3_status, c3_level = "净利现金比偏低", "warn"
            risk_points += 1
            c3_note = f"最近一年 OCF {latest_ocf:,.1f}，但仅占净利润的 {ocf_ni_ratio*100:.0f}%，需排查应收/存货扩张占用现金。"
        else:
            c3_status, c3_level = "经营现金流失血", "danger"
            risk_points += 2
            c3_note = f"最近一年 OCF 为负（{latest_ocf:,.1f}），主业尚未实现经营性净流入，高度依赖存量现金或外部融资。"
        checks.append({
            "metric": "③ 经营造血与盈利含金量（OCF）",
            "value": f"{latest_ocf:,.1f}" + (f" ({ocf_ni_ratio:.2f}x)" if ocf_ni_ratio else ""),
            "status": c3_status,
            "level": c3_level,
            "detail": c3_note,
        })

    runway_years = None
    if latest_fcf is not None:
        if latest_fcf >= 0:
            c4_val = f"FCF +{latest_fcf:,.1f}"
            c4_status, c4_level = "正向自造血", "ok"
            c4_note = f"扣除资本开支 {latest_capex:,.1f} 后自由现金流仍为正（+{latest_fcf:,.1f}），无需外部输血。"
        else:
            burn = abs(latest_fcf)
            runway_years = round(cash / burn, 1) if burn > 1e-6 else None
            c4_val = f"FCF {latest_fcf:,.1f} / 跑道 {runway_years}年" if runway_years else f"FCF {latest_fcf:,.1f}"
            if runway_years is not None and runway_years >= 5.0:
                c4_status, c4_level = "扩张期可控烧钱", "ok"
                c4_note = f"因 CapEx（{latest_capex:,.1f}）致 FCF 为负，但现有现金按当前速率可撑 {runway_years} 年，短期无断流风险。"
            elif runway_years is not None and runway_years >= 2.0:
                c4_status, c4_level = "需盯 FCF 转正", "warn"
                risk_points += 1
                c4_note = f"自由现金流为负，现有现金跑道约 {runway_years} 年，需跟踪 CapEx 收缩或经营现金流爬坡。"
            else:
                c4_status, c4_level = "资金链告警", "danger"
                risk_points += 3
                c4_note = f"自由现金流大幅失血，现金跑道不足 2 年（约 {runway_years} 年），存在融资断裂风险！"
        checks.append({
            "metric": "④ 自由现金流（FCF）与现金跑道",
            "value": c4_val,
            "status": c4_status,
            "level": c4_level,
            "detail": c4_note,
        })

    # 5. 类房企经营负债挤兑与负债率排查
    debt_to_assets = (float(total_liab) / float(total_assets) * 100.0) if (total_liab is not None and total_assets is not None and float(total_assets) > 0) else None
    payables_to_rev = (float(payables) / base_rev * 100.0) if (payables is not None and base_rev > 0) else None
    liq_neg = liquidation_ps is not None and liquidation_ps < 0
    if debt_to_assets is not None or payables_to_rev is not None:
        parts = []
        if debt_to_assets is not None:
            parts.append(f"负债率 {debt_to_assets:.1f}%")
        if payables_to_rev is not None:
            parts.append(f"应付+预收/营收 {payables_to_rev:.1f}%")
        c5_val = " ｜ ".join(parts)
        if (debt_to_assets is not None and debt_to_assets >= 75.0) or (payables_to_rev is not None and payables_to_rev >= 65.0 and net_cash_ratio < 0):
            c5_status, c5_level = "类房企挤兑警惕", "danger"
            risk_points += 3
            c5_note = "广义负债与供应链占款极高，若销量/营收骤降易引发应付账款到期挤兑，切勿单看账面低 PB 抄底！"
        elif (debt_to_assets is not None and debt_to_assets >= 60.0) or (payables_to_rev is not None and payables_to_rev >= 40.0) or liq_neg:
            c5_status, c5_level = "关注经营负债抽血", "warn"
            risk_points += 2 if liq_neg else 1
            extra = f"挤水分清算底价为负（{liquidation_ps:.2f}），账面现金很大程度由经营负债垫付，" if liq_neg else ""
            c5_note = f"{extra}若主业销量下滑或存货积压，营运资本反转会一次性抽血现金，须严盯单季 OCF 与去库周转。"
        else:
            c5_status, c5_level = "负债结构健康", "ok"
            c5_note = "广义负债率与经营负债占比温和，不存在房企式高杠杆挤兑特征。"
        checks.append({
            "metric": "⑤ 广义负债与类房企挤兑排查",
            "value": c5_val,
            "status": c5_status,
            "level": c5_level,
            "detail": c5_note,
        })
    else:
        checks.append({
            "metric": "⑤ 广义负债与类房企挤兑排查",
            "value": "待补总负债/应付",
            "status": "待补充明细",
            "level": "warn",
            "detail": "补充 balance_sheet（总资产、总负债、应付及合同负债、应收、存货）后可自动计算挤水分清算底价与挤兑风险。",
        })

    if risk_points >= 4:
        overall_level, overall_label = "danger", "高风险 · 警惕类房企资金链断裂"
    elif risk_points >= 2:
        overall_level, overall_label = "warn", "中等关注 · 需盯周转与现金流兑现"
    else:
        overall_level, overall_label = "ok", "低风险 · 资产安全垫与现金流稳健"

    return {
        "overall_risk_level": overall_level,
        "overall_risk_label": overall_label,
        "risk_points": risk_points,
        "floors_per_share": {
            "current_price": round(price, 2),
            "pure_net_cash_ps": round(pure_net_cash_ps, 2) if pure_net_cash_ps is not None else None,
            "pure_net_cash_pct_of_price": round(pure_net_cash_pct_of_price, 1) if pure_net_cash_pct_of_price is not None else None,
            "net_cash_with_assoc_ps": round(net_cash_with_assoc_ps, 2) if net_cash_with_assoc_ps is not None else None,
            "liquidation_floor_ps": round(liquidation_ps, 2) if liquidation_ps is not None else None,
            "liquidation_pct_of_price": liquidation_pct_of_price,
            "bvps": round(bvps, 2) if bvps is not None else None,
            "pb_ratio": round(pb_ratio, 2) if pb_ratio is not None else None,
        },
        "liquidation_breakdown": liquidation_breakdown,
        "fcf_history": fcf_series,
        "runway_years": runway_years,
        "cash_to_short_debt": round(cash_to_sd, 2) if cash_to_sd is not None else None,
        "checks": checks,
    }


# ---------------------------------------------------------------------------
# 5 年后永续增长率推导（基于行业稳态增速 × 竞争地位）
# ---------------------------------------------------------------------------

def resolve_terminal_growth(inp: Dict[str, Any]) -> Tuple[float, Dict[str, Any]]:
    """
    统一 5 年后永续增长率规则（简洁硬锚，防主观操纵）：
      - 行业龙头（leader）  : 2.0%
      - 非行业龙头（non_leader / challenger / laggard）: 1.0%
    仅当显式传入 terminal_growth_override 时才覆写。
    """
    pos = str(inp.get("competitive_position", "non_leader")).lower().strip()
    is_leader = pos in ("leader", "dragon", "head", "top", "龙头", "行业龙头")
    pos_key = "leader" if is_leader else "non_leader"
    pos_label = "行业龙头" if is_leader else "非行业龙头"
    tg = 0.02 if is_leader else 0.01
    rule = (
        "行业龙头统一取 2.00% 永续增长（非龙头统一取 1.00%）"
        if is_leader
        else "非行业龙头统一取 1.00% 永续增长（行业龙头统一取 2.00%）"
    )
    if inp.get("terminal_growth_override") is not None:
        tg = float(inp["terminal_growth_override"])
        rule += f"；本次手动覆写为 {tg*100:.2f}%"
    return round(tg, 5), {
        "competitive_position": pos_key,
        "competitive_position_label": pos_label,
        "terminal_growth": round(tg, 5),
        "rule_note": rule,
    }


# ---------------------------------------------------------------------------
# 自动判定 5Y vs 10Y-Fade
# ---------------------------------------------------------------------------

def determine_horizon_mode(inp: Dict[str, Any]) -> Tuple[str, List[str]]:
    requested = str(inp.get("horizon_mode", "auto")).lower()
    if requested in ("ufcf_5y", "5y"):
        return "ufcf_5y", ["显式指定 5 年期预测模式（成熟稳态框架）"]
    if requested in ("ufcf_10y_fade", "10y", "10y_fade"):
        return "ufcf_10y_fade", ["显式指定 10 年两阶段淡出模式（高成长爬坡框架）"]

    stage = str(inp.get("growth_stage", "auto")).lower()
    if stage == "mature":
        return "ufcf_5y", ["成长阶段=成熟稳态 → 采用 5 年期预测"]
    if stage == "growth":
        return "ufcf_10y_fade", ["成长阶段=高速成长 → 采用 10 年两阶段淡出（前 5 年成长 + 后 5 年淡出）"]

    cons_g = [float(x) for x in inp.get("consensus_growth", [0.08] * 5)]
    ebit_p = [float(x) for x in inp.get("ebit_margin_path", [float(inp.get("target_ebit_margin", 0.10))] * 5)]
    target_m = float(inp.get("target_ebit_margin", ebit_p[-1]))
    base_rev = float(inp["base_revenue"])
    base_ebit = float(inp.get("base_ebit", base_rev * ebit_p[0]))
    base_m = base_ebit / base_rev if base_rev > 0 else ebit_p[0]

    avg_3y_g = sum(cons_g[:3]) / max(1, len(cons_g[:3]))
    margin_ramp = max(ebit_p + [target_m]) - min(ebit_p)
    capex_y1 = val_at(inp.get("capex_pct_revenue", 0.05), 0)
    da_y1 = val_at(inp.get("da_pct_revenue", 0.05), 0)

    triggers: List[str] = []
    if avg_3y_g >= 0.18:
        triggers.append(f"近3年预期年均增速 {avg_3y_g*100:.1f}% ≥ 18%")
    if margin_ramp >= 0.04 or (base_m < 0.05 and target_m >= 0.10):
        triggers.append(f"利润率处于明显爬坡期（基期 {base_m*100:.1f}% → 稳态 {target_m*100:.1f}%）")
    if capex_y1 >= 0.08 and (capex_y1 - da_y1) >= 0.03:
        triggers.append(f"扩张性资本开支较重（CapEx/营收 {capex_y1*100:.1f}% vs 折旧 {da_y1*100:.1f}%）")

    if len(triggers) >= 2:
        return "ufcf_10y_fade", ["高成长/爬坡期企业，自动采用「近3年详细 + 远期淡出（10年期）」模型"] + triggers
    return "ufcf_5y", ["成熟/稳态业务结构，自动采用「近3年详细 + 第4-5年年化（5年期）」模型"]


# ---------------------------------------------------------------------------
# 分部级正向 UFCF 估值核（支持按分部缩放 或 统一 CAGR）
# ---------------------------------------------------------------------------

def build_margin_schedule(ebit_margin_path: List[float], target_margin: float, horizon_mode: str) -> List[float]:
    p5 = [float(ebit_margin_path[min(i, len(ebit_margin_path) - 1)]) for i in range(5)]
    base_y5 = p5[-1]
    diff = target_margin - base_y5
    spread = max(p5) - min(p5)
    if spread < 0.015:
        s5 = [p5[i] + diff for i in range(5)]
    else:
        s5 = [p5[i] + diff * ((i + 1) / 5.0) for i in range(5)]
    if horizon_mode == "ufcf_10y_fade":
        return s5 + [target_margin] * 5
    return s5


def project_segments_and_ufcf(
    inp: Dict[str, Any],
    bridge: Dict[str, Any],
    horizon_mode: str,
    growth_scale: Optional[float] = None,
    growth_shift: Optional[float] = None,
    explicit_cagr: Optional[float] = None,
    target_margin: Optional[float] = None,
    wacc: Optional[float] = None,
    terminal_growth: Optional[float] = None,
    exit_multiple: Optional[float] = None,
    capex_scale: float = 1.0,
) -> Dict[str, Any]:
    """
    若传入 growth_scale：按分部原始 5 年增长节奏同比缩放；
    若传入 growth_shift：按分部原始增速整体平移（适合低增速/深度收缩标的，保留各分部相对强弱差）；
    若传入 explicit_cagr：汇总营收按统一前 5 年 CAGR 推进；
    都不传：按基准分部/一致预期推进。
    """
    base_year = int(inp["base_year"])
    base_rev = float(inp["base_revenue"])
    tax_rate = float(inp["tax_rate"])
    eff_wacc = float(wacc if wacc is not None else bridge["wacc"])
    term_g = float(terminal_growth if terminal_growth is not None else inp["terminal_growth"])
    exit_m = float(exit_multiple if exit_multiple is not None else inp["exit_multiple"])
    fx_rate = float(inp.get("fx_rate", 1.0))
    shares = float(inp["shares"])

    segs = inp.get("segments") or []
    cons_g = [float(x) for x in inp.get("consensus_growth", [0.08] * 5)]
    ebit_p = [float(x) for x in inp.get("ebit_margin_path", [float(inp.get("target_ebit_margin", 0.10))] * 5)]
    t_margin = float(target_margin if target_margin is not None else inp.get("target_ebit_margin", ebit_p[-1]))
    margins = build_margin_schedule(ebit_p, t_margin, horizon_mode)

    da_p = inp.get("da_pct_revenue", 0.05)
    capex_p = inp.get("capex_pct_revenue", 0.05)
    nwc_p = inp.get("nwc_pct_revenue", 0.05)
    steady_da = float(inp.get("steady_da_pct", val_at(da_p, 4)))
    steady_capex = float(inp.get("steady_capex_pct", val_at(capex_p, 4)))
    steady_nwc = float(inp.get("steady_nwc_pct", val_at(nwc_p, 4)))

    # 构造前 5 年分部及汇总营收
    segment_yearly: List[Dict[str, Any]] = []
    if explicit_cagr is not None or not segs:
        g5 = [explicit_cagr] * 5 if explicit_cagr is not None else [cons_g[min(i, len(cons_g) - 1)] for i in range(5)]
        rev5 = []
        pr = base_rev
        for g in g5:
            pr = pr * (1.0 + g)
            rev5.append(pr)
    else:
        scale = 1.0 if growth_scale is None else float(growth_scale)
        shift = 0.0 if growth_shift is None else float(growth_shift)
        rev5 = [0.0] * 5
        for s in segs:
            s_base = float(s["base_revenue"])
            s_g_raw = [float(val_at(s["growth"], i)) for i in range(5)]
            s_g_eff = []
            for g in s_g_raw:
                if growth_shift is not None:
                    ge = g + shift
                elif g >= 0:
                    ge = g * scale
                else:
                    ge = max(-0.45, g * (2.0 - scale)) if scale < 1.0 else g / max(scale, 1.0)
                s_g_eff.append(max(-0.55, ge))
            s_revs = []
            cur = s_base
            for t in range(5):
                cur = cur * (1.0 + s_g_eff[t])
                s_revs.append(cur)
                rev5[t] += cur
            gm_path = s.get("gross_margin_path")
            if not gm_path and isinstance(s.get("gross_margin"), list):
                gm_path = s.get("gross_margin")
            if gm_path and isinstance(gm_path, list):
                gm_y1_y3 = [round(float(val_at(gm_path, i)), 4) for i in range(3)]
                gm_steady = round(float(val_at(gm_path, 4)), 4)
            elif s.get("gross_margin") is not None:
                gm_v = round(float(s["gross_margin"]), 4)
                gm_y1_y3 = [gm_v, gm_v, gm_v]
                gm_steady = gm_v
            else:
                gm_y1_y3 = None
                gm_steady = None

            em_path = s.get("ebit_margin_path")
            if not em_path and isinstance(s.get("ebit_margin"), list):
                em_path = s.get("ebit_margin")
            if em_path and isinstance(em_path, list):
                em_y1_y3 = [round(float(val_at(em_path, i)), 4) for i in range(3)]
                em_steady = round(float(val_at(em_path, 4)), 4)
            elif s.get("ebit_margin") is not None:
                em_v = round(float(s["ebit_margin"]), 4)
                em_y1_y3 = [em_v, em_v, em_v]
                em_steady = em_v
            else:
                em_y1_y3 = None
                em_steady = None

            segment_yearly.append({
                "name": s["name"],
                "base_revenue": round(s_base, 2),
                "base_share_pct": round(s_base / base_rev * 100.0, 1) if base_rev > 0 else 0.0,
                "baseline_growth_y1_y3": [round(s_g_raw[0], 4), round(s_g_raw[1], 4), round(s_g_raw[2], 4)],
                "baseline_outer_cagr": round(cagr_from_rates(s_g_raw[3:5]), 4),
                "implied_growth_y1_y3": [round(s_g_eff[0], 4), round(s_g_eff[1], 4), round(s_g_eff[2], 4)],
                "implied_outer_cagr": round(cagr_from_rates(s_g_eff[3:5]), 4),
                "implied_5y_cagr": round((s_revs[4] / s_base) ** 0.2 - 1.0, 4) if s_base > 0 and s_revs[4] > 0 else None,
                "implied_revenues": [round(x, 2) for x in s_revs],
                "gross_margin": s.get("gross_margin"),
                "ebit_margin": s.get("ebit_margin"),
                "gross_margin_y1_y3": gm_y1_y3,
                "gross_margin_steady": gm_steady,
                "ebit_margin_y1_y3": em_y1_y3,
                "ebit_margin_steady": em_steady,
                "note": s.get("note", ""),
            })
        g5 = []
        pr = base_rev
        for r in rev5:
            g5.append((r / pr - 1.0) if pr > 0 else 0.0)
            pr = r

    if horizon_mode == "ufcf_10y_fade":
        g_y5 = g5[-1]
        g_fade = [g_y5 + (term_g - g_y5) * (k / 5.0) for k in range(1, 6)]
        growths = g5 + g_fade
        horizon = 10
    else:
        growths = g5
        horizon = 5

    prev_rev = base_rev
    pv_explicit = 0.0
    projections: List[Dict[str, Any]] = []

    for t in range(horizon):
        year = base_year + t + 1
        g = growths[t]
        rev = prev_rev * (1.0 + g)
        delta_rev = rev - prev_rev
        em = margins[t]
        ebit = rev * em
        nopat = ebit * (1.0 - tax_rate)

        if t < 5:
            da_r = val_at(da_p, t)
            capex_r = val_at(capex_p, t) * capex_scale
            nwc_r = val_at(nwc_p, t)
        else:
            frac = (t - 4) / 5.0
            da_r = val_at(da_p, 4) + (steady_da - val_at(da_p, 4)) * frac
            capex_r = (val_at(capex_p, 4) + (steady_capex - val_at(capex_p, 4)) * frac) * capex_scale
            nwc_r = val_at(nwc_p, 4) + (steady_nwc - val_at(nwc_p, 4)) * frac

        da = rev * da_r
        capex = rev * capex_r
        delta_nwc = delta_rev * nwc_r
        ufcf = nopat + da - capex - delta_nwc
        ebitda = ebit + da

        df = (1.0 + eff_wacc) ** (t + 1)
        pv_ufcf = ufcf / df
        pv_explicit += pv_ufcf

        projections.append({
            "year": year,
            "stage": "explicit" if t < 5 else "fade",
            "growth": round(g, 6),
            "revenue": round(rev, 4),
            "ebit_margin": round(em, 6),
            "ebit": round(ebit, 4),
            "nopat": round(nopat, 4),
            "da": round(da, 4),
            "capex": round(capex, 4),
            "delta_nwc": round(delta_nwc, 4),
            "ufcf": round(ufcf, 4),
            "ebitda": round(ebitda, 4),
            "pv_ufcf": round(pv_ufcf, 4),
            "_ufcf_raw": ufcf,
            "_ebitda_raw": ebitda,
        })
        prev_rev = rev

    last_ufcf = projections[-1]["_ufcf_raw"]
    last_ebitda = projections[-1]["_ebitda_raw"]
    df_end = (1.0 + eff_wacc) ** horizon

    if eff_wacc > term_g + 1e-4:
        tv_pgm = last_ufcf * (1.0 + term_g) / (eff_wacc - term_g)
        pv_tv_pgm = tv_pgm / df_end
        ev_pgm = pv_explicit + pv_tv_pgm
    else:
        pv_tv_pgm = None
        ev_pgm = None

    tv_em = last_ebitda * exit_m
    pv_tv_em = tv_em / df_end
    ev_em = pv_explicit + pv_tv_em
    ev_blend = 0.5 * (ev_pgm + ev_em) if (ev_pgm is not None and ev_em is not None) else (ev_pgm if ev_pgm is not None else ev_em)

    def ev_to_price(ev_val: Optional[float]) -> Optional[float]:
        if ev_val is None or shares <= 0 or fx_rate <= 0:
            return None
        return (ev_val - bridge["net_debt"] - bridge["minority"]) / shares / fx_rate

    return {
        "horizon": horizon,
        "pv_explicit": pv_explicit,
        "pv_tv_pgm": pv_tv_pgm,
        "pv_tv_em": pv_tv_em,
        "ev_pgm": ev_pgm,
        "ev_em": ev_em,
        "ev_blend": ev_blend,
        "price_pgm": ev_to_price(ev_pgm),
        "price_em": ev_to_price(ev_em),
        "price_blend": ev_to_price(ev_blend),
        "tv_pct_pgm": (pv_tv_pgm / ev_pgm * 100.0) if (pv_tv_pgm is not None and ev_pgm and ev_pgm > 0) else None,
        "tv_pct_em": (pv_tv_em / ev_em * 100.0) if (ev_em and ev_em > 0) else None,
        "projections": projections,
        "segments_projection": segment_yearly,
    }


def pick_ev(res: Dict[str, Any], method: str) -> Optional[float]:
    if method == "pgm":
        return res["ev_pgm"]
    if method == "em":
        return res["ev_em"]
    return res["ev_blend"]


# ---------------------------------------------------------------------------
# MICAP 求解
# ---------------------------------------------------------------------------

def solve_micap_years(inp: Dict[str, Any], bridge: Dict[str, Any], g_high: float, target_margin: float) -> Dict[str, Any]:
    term_g = float(inp["terminal_growth"])
    wacc = bridge["wacc"]
    market_ev = bridge["market_ev"]
    base_rev = float(inp["base_revenue"])
    tax_rate = float(inp["tax_rate"])
    ebit_p = [float(x) for x in inp.get("ebit_margin_path", [target_margin] * 5)]
    da_p = inp.get("da_pct_revenue", 0.05)
    capex_p = inp.get("capex_pct_revenue", 0.05)
    nwc_p = inp.get("nwc_pct_revenue", 0.05)
    steady_da = float(inp.get("steady_da_pct", val_at(da_p, 4)))
    steady_capex = float(inp.get("steady_capex_pct", val_at(capex_p, 4)))
    steady_nwc = float(inp.get("steady_nwc_pct", val_at(nwc_p, 4)))

    if wacc <= term_g + 1e-4:
        return {"years": None, "status": "wacc_le_terminal_g", "g_high_used": round(g_high, 4)}
    if g_high <= term_g + 0.005:
        return {"years": None, "status": "consensus_growth_not_above_terminal", "g_high_used": round(g_high, 4), "note": "基准增速不高于永续增速"}

    def ev_for_int_years(n: int) -> float:
        prev_rev = base_rev
        pv_exp = 0.0
        for t in range(n):
            rev = prev_rev * (1.0 + g_high)
            delta_rev = rev - prev_rev
            em = ebit_p[t] if t < len(ebit_p) else target_margin
            nopat = rev * em * (1.0 - tax_rate)
            da_r = val_at(da_p, t) if t < 5 else steady_da
            capex_r = val_at(capex_p, t) if t < 5 else steady_capex
            nwc_r = val_at(nwc_p, t) if t < 5 else steady_nwc
            ufcf = nopat + rev * da_r - rev * capex_r - delta_rev * nwc_r
            pv_exp += ufcf / ((1.0 + wacc) ** (t + 1))
            prev_rev = rev
        if n == 0:
            steady_ufcf = base_rev * (target_margin * (1.0 - tax_rate) + steady_da - steady_capex - term_g * steady_nwc)
            return steady_ufcf * (1.0 + term_g) / (wacc - term_g)
        steady_ufcf_n = prev_rev * (target_margin * (1.0 - tax_rate) + steady_da - steady_capex) - (prev_rev * term_g) * steady_nwc
        tv = steady_ufcf_n * (1.0 + term_g) / (wacc - term_g)
        return pv_exp + tv / ((1.0 + wacc) ** n)

    ev_series = [ev_for_int_years(k) for k in range(31)]
    if ev_series[0] >= market_ev:
        return {"years": 0.0, "status": "already_covered_at_zero_years", "g_high_used": round(g_high, 4)}
    for k in range(30):
        if ev_series[k] <= market_ev <= ev_series[k + 1]:
            span = ev_series[k + 1] - ev_series[k]
            frac = (market_ev - ev_series[k]) / span if span > 1e-9 else 0.0
            return {"years": round(k + frac, 2), "status": "ok", "g_high_used": round(g_high, 4)}
    return {"years": None, "status": "exceeds_30_years", "g_high_used": round(g_high, 4), "note": ">30年"}


# ---------------------------------------------------------------------------
# UFCF 主逆向求解流程
# ---------------------------------------------------------------------------

def run_ufcf_reverse(inp: Dict[str, Any]) -> Dict[str, Any]:
    # 先按竞争地位与行业稳态锚解析 5 年后永续增速，写回工作副本供全链路一致使用
    inp = dict(inp)
    resolved_tg, tg_meta = resolve_terminal_growth(inp)
    inp["terminal_growth"] = resolved_tg

    bridge = compute_wacc_and_bridge(inp)
    asset_cf = compute_asset_floor_and_cashflow(inp, bridge)
    horizon_mode, horizon_reasons = determine_horizon_mode(inp)
    primary_method = str(inp.get("primary_tv_method", "blend")).lower()
    if primary_method not in ("pgm", "em", "blend"):
        primary_method = "blend"

    market_ev = bridge["market_ev"]
    base_rev = float(inp["base_revenue"])
    ebit_p = [float(x) for x in inp.get("ebit_margin_path", [float(inp.get("target_ebit_margin", 0.10))] * 5)]
    target_margin = float(inp.get("target_ebit_margin", ebit_p[-1]))
    base_gm = inp.get("base_gross_margin")
    if inp.get("gross_margin_path"):
        gm_p = [float(val_at(inp["gross_margin_path"], i)) for i in range(5)]
    elif base_gm is not None:
        # 若未提供逐年毛利率，按基期毛利率 + 营业利润率变化同步推演
        gm_p = [round(float(base_gm) + (ebit_p[i] - ebit_p[0]), 4) for i in range(5)]
    else:
        gm_p = None
    base_ebit = float(inp.get("base_ebit", base_rev * ebit_p[0]))
    tax_rate = float(inp["tax_rate"])
    cons_g = [float(x) for x in inp.get("consensus_growth", [0.08] * 5)]
    cons_cagr = cagr_from_rates(cons_g[:5])
    segs = inp.get("segments") or []

    # --- Layer 1: SSV vs FGV ---
    base_nopat = base_ebit * (1.0 - tax_rate)
    if base_nopat > 0 and bridge["wacc"] > 0:
        ssv = base_nopat / bridge["wacc"]
        ssv_note = "不假设任何增长时，仅靠当前盈利能力折现对应的企业价值"
    else:
        ssv = 0.0
        ssv_note = "基期经营利润非正，现价全部押注未来盈利释放与成长"
    fgv = market_ev - ssv
    fgv_pct = (fgv / market_ev * 100.0) if market_ev > 0 else None

    # 基准正向 DCF（保留分部明细）
    baseline_fwd = project_segments_and_ufcf(inp, bridge, horizon_mode)

    # --- Layer 2A: 统一 5Y 收入 CAGR / 稳态利润率 / IRR 反解 ---
    def solve_cagr(method: str, **kw: Any) -> Tuple[Optional[float], str]:
        def fn(g: float) -> Optional[float]:
            r = project_segments_and_ufcf(inp, bridge, horizon_mode, explicit_cagr=g, **kw)
            ev = pick_ev(r, method)
            return None if ev is None else ev - market_ev
        return solve_root(fn, -0.35, 1.20, target_hint=cons_cagr)

    def solve_margin(method: str) -> Tuple[Optional[float], str]:
        def fn(m_val: float) -> Optional[float]:
            r = project_segments_and_ufcf(inp, bridge, horizon_mode, target_margin=m_val)
            ev = pick_ev(r, method)
            return None if ev is None else ev - market_ev
        return solve_root(fn, -0.10, 0.75, target_hint=target_margin)

    def solve_irr(method: str) -> Dict[str, Any]:
        term_g = float(inp["terminal_growth"])
        lo_w = (term_g + 0.005) if method in ("pgm", "blend") else 0.015
        def fn(w_val: float) -> Optional[float]:
            r = project_segments_and_ufcf(inp, bridge, horizon_mode, wacc=w_val)
            ev = pick_ev(r, method)
            return None if ev is None else ev - market_ev
        w_star, st = solve_root(fn, lo_w, 0.50, target_hint=bridge["wacc"])
        if w_star is None:
            return {"wacc": None, "equity_irr": None, "status": st}
        re_star = (w_star - bridge["w_d"] * bridge["rd_after_tax"]) / bridge["w_e"] if bridge["w_e"] > 1e-6 else w_star
        return {"wacc": round(w_star, 6), "equity_irr": round(re_star, 6), "status": st}

    cagr_sol, margin_sol, irr_sol = {}, {}, {}
    for meth in ("blend", "pgm", "em"):
        g_star, g_st = solve_cagr(meth)
        verify_err = None
        if g_star is not None:
            chk = project_segments_and_ufcf(inp, bridge, horizon_mode, explicit_cagr=g_star)
            p_chk = chk[f"price_{meth}"]
            if p_chk is not None and inp["current_price"] > 0:
                verify_err = round(abs(p_chk - float(inp["current_price"])) / float(inp["current_price"]) * 100.0, 5)
        cagr_sol[meth] = {"value": round(g_star, 6) if g_star is not None else None, "status": g_st, "verify_error_pct": verify_err}

        m_star, m_st = solve_margin(meth)
        margin_sol[meth] = {"value": round(m_star, 6) if m_star is not None else None, "status": m_st}
        irr_sol[meth] = solve_irr(meth)

    # --- Layer 2B: 分部节奏反解（优先乘法缩放；若低增速标的乘法无解，自动切换为分部平移保留强弱差）---
    seg_scale_val = None
    seg_shift_val = None
    seg_scale_status = "no_segments"
    seg_implied_run = None
    if segs:
        def fn_scale(sc: float) -> Optional[float]:
            r = project_segments_and_ufcf(inp, bridge, horizon_mode, growth_scale=sc)
            ev = pick_ev(r, primary_method)
            return None if ev is None else ev - market_ev
        seg_scale_val, seg_scale_status = solve_root(fn_scale, 0.0, 2.8, target_hint=1.0)
        if seg_scale_val is not None:
            seg_implied_run = project_segments_and_ufcf(inp, bridge, horizon_mode, growth_scale=seg_scale_val)
        else:
            def fn_shift(sh: float) -> Optional[float]:
                r = project_segments_and_ufcf(inp, bridge, horizon_mode, growth_shift=sh)
                ev = pick_ev(r, primary_method)
                return None if ev is None else ev - market_ev
            seg_shift_val, seg_scale_status = solve_root(fn_shift, -0.50, 0.60, target_hint=0.0)
            if seg_shift_val is not None:
                seg_implied_run = project_segments_and_ufcf(inp, bridge, horizon_mode, growth_shift=seg_shift_val)
                seg_scale_status = "ok_shift"

    # --- Layer 2C: 量价联合竞争剧本反解（同时调整增速与利润率，避免单一维度极端失真）---
    # 定义 1 个单位压力 = 营收增速平移 8pct + 稳态利润率平移 3pct（价格战+需求放缓并发）
    joint_scenario = None
    def fn_joint(alpha: float) -> Optional[float]:
        sh_g = alpha * 0.08
        sh_m = alpha * 0.03
        r = project_segments_and_ufcf(
            inp, bridge, horizon_mode,
            growth_shift=sh_g if segs else None,
            explicit_cagr=None if segs else (cons_cagr + sh_g),
            target_margin=target_margin + sh_m,
        )
        ev = pick_ev(r, primary_method)
        return None if ev is None else ev - market_ev

    j_alpha, j_st = solve_root(fn_joint, -4.5, 4.5, target_hint=0.0)
    if j_alpha is not None:
        j_sh_g = j_alpha * 0.08
        j_sh_m = j_alpha * 0.03
        j_run = project_segments_and_ufcf(
            inp, bridge, horizon_mode,
            growth_shift=j_sh_g if segs else None,
            explicit_cagr=None if segs else (cons_cagr + j_sh_g),
            target_margin=target_margin + j_sh_m,
        )
        jp = j_run["projections"]
        j_ebit_y1_y3 = [round(jp[i]["ebit_margin"], 4) for i in range(3)]
        j_gm_y1_y3 = (
            [round(gm_p[i] + (jp[i]["ebit_margin"] - ebit_p[i]), 4) for i in range(3)]
            if gm_p is not None else None
        )
        j_gm_steady = round(gm_p[4] + j_sh_m, 4) if gm_p is not None else None
        # 为各分部也附上量价联合剧本下的近 3 年毛利率/营业利润率推演
        j_segs = []
        for s in j_run["segments_projection"]:
            sc = dict(s)
            if sc.get("gross_margin_y1_y3") is not None:
                sc["joint_gross_margin_y1_y3"] = [round(sc["gross_margin_y1_y3"][i] + (jp[i]["ebit_margin"] - ebit_p[i]), 4) for i in range(3)]
            if sc.get("ebit_margin_y1_y3") is not None:
                sc["joint_ebit_margin_y1_y3"] = [round(sc["ebit_margin_y1_y3"][i] + (jp[i]["ebit_margin"] - ebit_p[i]), 4) for i in range(3)]
            j_segs.append(sc)
        joint_scenario = {
            "status": j_st,
            "alpha": round(j_alpha, 4),
            "growth_shift": round(j_sh_g, 4),
            "margin_shift": round(j_sh_m, 4),
            "y1_y3_growth": [round(jp[i]["growth"], 4) for i in range(3)],
            "outer_cagr": round(cagr_from_rates([jp[3]["growth"], jp[4]["growth"]]), 4),
            "y1_y3_revenue": [round(jp[i]["revenue"], 1) for i in range(3)],
            "y1_y3_ebit_margin": j_ebit_y1_y3,
            "steady_ebit_margin": round(target_margin + j_sh_m, 4),
            "y1_y3_gross_margin": j_gm_y1_y3,
            "steady_gross_margin": j_gm_steady,
            "y1_y3_ebit": [round(jp[i]["ebit"], 1) for i in range(3)],
            "segments": j_segs,
        }

    # --- 公司整体近 3 年核心 P&L 假设对照（基准 vs 量价联合现价剧本 vs 纯价格战利润率底线）---
    pm_margin = margin_sol[primary_method]["value"]
    margin_compression_pct = round((pm_margin - target_margin) * 100.0, 2) if pm_margin is not None else None
    pure_price_war_run = (
        project_segments_and_ufcf(inp, bridge, horizon_mode, target_margin=pm_margin)
        if pm_margin is not None else None
    )
    bp = baseline_fwd["projections"]
    pp = pure_price_war_run["projections"] if pure_price_war_run else None
    near3y_summary = {
        "years": [bp[0]["year"], bp[1]["year"], bp[2]["year"]],
        "outer_label": f"{bp[3]['year']}–{bp[4]['year']}E年化",
        "baseline": {
            "growth": [round(bp[i]["growth"], 4) for i in range(3)],
            "outer_cagr": round(cagr_from_rates([bp[3]["growth"], bp[4]["growth"]]), 4),
            "revenue": [round(bp[i]["revenue"], 1) for i in range(3)],
            "gross_margin": [round(gm_p[i], 4) for i in range(3)] if gm_p is not None else None,
            "steady_gross_margin": round(gm_p[4], 4) if gm_p is not None else None,
            "ebit_margin": [round(bp[i]["ebit_margin"], 4) for i in range(3)],
            "steady_ebit_margin": round(target_margin, 4),
            "ebit": [round(bp[i]["ebit"], 1) for i in range(3)],
        },
        "joint_implied": joint_scenario,
        "pure_margin_implied": {
            "growth": [round(pp[i]["growth"], 4) for i in range(3)],
            "outer_cagr": round(cagr_from_rates([pp[3]["growth"], pp[4]["growth"]]), 4),
            "ebit_margin": [round(pp[i]["ebit_margin"], 4) for i in range(3)],
            "steady_ebit_margin": round(pm_margin, 4),
            "gross_margin": [round(gm_p[i] + (pp[i]["ebit_margin"] - ebit_p[i]), 4) for i in range(3)] if gm_p is not None else None,
            "steady_gross_margin": round(gm_p[4] + (pm_margin - target_margin), 4) if gm_p is not None else None,
            "ebit": [round(pp[i]["ebit"], 1) for i in range(3)],
        } if pp is not None else None,
    }

    # 主隐含轨迹：优先用分部缩放的真实逐年节奏（若无解则回退到统一 CAGR）
    primary_cagr = cagr_sol[primary_method]["value"]
    implied_run = seg_implied_run or (
        project_segments_and_ufcf(inp, bridge, horizon_mode, explicit_cagr=primary_cagr)
        if primary_cagr is not None else None
    )

    # 价格战利润率压力分析（如果增速按基准/指引实现，主营最大业务相当于被压低多少利润率/毛利率）
    largest_seg_margin_impact = None
    if margin_compression_pct is not None and segs:
        largest = max(segs, key=lambda s: float(s["base_revenue"]))
        l_share = float(largest["base_revenue"]) / base_rev if base_rev > 0 else 1.0
        largest_seg_margin_impact = {
            "segment_name": largest["name"],
            "revenue_share_pct": round(l_share * 100.0, 1),
            "overall_ebit_margin_gap_pct": margin_compression_pct,
            "if_absorbed_by_largest_seg_pct": round(margin_compression_pct / l_share, 2) if l_share > 0.05 else None,
        }

    micap_sol = solve_micap_years(inp, bridge, cons_cagr, target_margin)

    # 物理规模推演
    physical_scale: Dict[str, Any] = {}
    if implied_run:
        projs = implied_run["projections"]
        y3, y5 = projs[2], projs[4]
        physical_scale["year3"] = {"year": y3["year"], "revenue": round(y3["revenue"], 2), "ebit": round(y3["ebit"], 2)}
        physical_scale["year5"] = {
            "year": y5["year"],
            "revenue": round(y5["revenue"], 2),
            "rev_multiple_vs_base": round(y5["revenue"] / base_rev, 2) if base_rev > 0 else None,
            "ebit": round(y5["ebit"], 2),
            "ufcf": round(y5["ufcf"], 2),
        }
        if len(projs) >= 10:
            y10 = projs[9]
            physical_scale["year10"] = {
                "year": y10["year"],
                "revenue": round(y10["revenue"], 2),
                "rev_multiple_vs_base": round(y10["revenue"] / base_rev, 2) if base_rev > 0 else None,
                "ebit": round(y10["ebit"], 2),
                "ufcf": round(y10["ufcf"], 2),
            }

    # --- Layer 3: 二维等现价前沿 & 敏感性网格 ---
    m_span = max(0.06, min(0.12, target_margin * 0.6))
    m_lo = max(0.015, round(target_margin - m_span, 3))
    m_hi = min(0.70, round(target_margin + m_span, 3))
    n_pts = 13
    margin_axis = [round(m_lo + (m_hi - m_lo) * i / (n_pts - 1), 4) for i in range(n_pts)]
    frontier_points = []
    for mv in margin_axis:
        g_b, _ = solve_cagr("blend", target_margin=mv)
        g_p, _ = solve_cagr("pgm", target_margin=mv)
        g_e, _ = solve_cagr("em", target_margin=mv)
        frontier_points.append({
            "target_ebit_margin": mv,
            "cagr_blend": round(g_b, 5) if g_b is not None else None,
            "cagr_pgm": round(g_p, 5) if g_p is not None else None,
            "cagr_em": round(g_e, 5) if g_e is not None else None,
        })

    w0 = bridge["wacc"]
    wacc_axis = [round(w0 + d, 4) for d in (-0.015, -0.0075, 0.0, 0.0075, 0.015) if (w0 + d) > 0.02]
    g0 = float(inp["terminal_growth"])
    tg_axis = [round(g0 + d, 4) for d in (-0.01, -0.005, 0.0, 0.005, 0.01) if (g0 + d) >= 0.0]
    m0 = float(inp["exit_multiple"])
    m_step = max(1.0, round(m0 * 0.15, 1))
    em_axis = [round(m0 + d * m_step, 2) for d in (-2, -1, 0, 1, 2) if (m0 + d * m_step) > 1.0]

    pgm_grid = [
        [None if wv <= tgv + 0.005 else (round(gv, 5) if (gv := solve_cagr("pgm", wacc=wv, terminal_growth=tgv)[0]) is not None else None) for tgv in tg_axis]
        for wv in wacc_axis
    ]
    em_grid = [
        [round(gv, 5) if (gv := solve_cagr("em", wacc=wv, exit_multiple=emv)[0]) is not None else None for emv in em_axis]
        for wv in wacc_axis
    ]

    auto_signal = compute_auto_feasibility_hint(
        implied_cagr=primary_cagr,
        cons_cagr=cons_cagr,
        implied_irr=irr_sol[primary_method]["equity_irr"],
        capm_re=bridge["re"],
        fgv_pct=fgv_pct,
    )

    def clean_projs(run: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
        if not run:
            return []
        return [{k: v for k, v in p.items() if not k.startswith("_")} for p in run["projections"]]

    imp_cagr_val = cagr_sol[primary_method]["value"]
    imp_cagr_pct = round(imp_cagr_val * 100.0, 2) if imp_cagr_val is not None else None
    base_cagr_pct = round(cons_cagr * 100.0, 2)
    unit_lbl = inp.get("unit", "亿元")
    pccy_lbl = inp.get("price_currency", inp.get("currency", "CNY"))
    pnc_ps = (asset_cf.get("floors_per_share") or {}).get("pure_net_cash_ps")
    pnc_pct = (asset_cf.get("floors_per_share") or {}).get("pure_net_cash_pct_of_price")
    m_gap = (largest_seg_margin_impact or {}).get("overall_ebit_margin_gap_pct") if isinstance(largest_seg_margin_impact, dict) else None
    seg_nm_largest = (largest_seg_margin_impact or {}).get("segment_name") if isinstance(largest_seg_margin_impact, dict) else None
    seg_m_gap = (largest_seg_margin_impact or {}).get("if_absorbed_by_largest_seg_pct") if isinstance(largest_seg_margin_impact, dict) else None

    summary_parts: List[str] = []
    if bridge["pure_net_cash"] >= 0:
        pnc_note = f"（每股 {pnc_ps:.2f} {pccy_lbl}，占现价 {pnc_pct:.1f}%）" if (pnc_ps is not None and pnc_pct is not None) else ""
        summary_parts.append(
            f"扣除纯净现金 {bridge['pure_net_cash']:,.1f} {unit_lbl}{pnc_note}与少数股东/联营调整后，"
            f"现价隐含主业估值 {market_ev:,.1f} {unit_lbl}"
        )
    else:
        summary_parts.append(
            f"计入净负债 {-bridge['pure_net_cash']:,.1f} {unit_lbl}与少数股东/联营调整后，"
            f"现价隐含主业估值 {market_ev:,.1f} {unit_lbl}"
        )
    if market_ev <= 0:
        summary_parts.append("——核心主业已被市场定价为零甚至负值，隐含高度悲观预期（需重点核查现金可回收性与资本开支消耗）。")
    elif imp_cagr_pct is not None:
        summary_parts.append(
            f"；按 {bridge['wacc']*100:.1f}% 统一折现率与 {resolved_tg*100:.1f}% 永续增速，"
            f"现价隐含 5Y 收入 CAGR {imp_cagr_pct:+.1f}%（基准 {base_cagr_pct:+.1f}%，差 {imp_cagr_pct - base_cagr_pct:+.1f}pct）"
        )
        if m_gap is not None:
            if m_gap < -0.5:
                seg_txt = f"（若全由「{seg_nm_largest}」承担约 {seg_m_gap:+.1f}pct）" if (seg_nm_largest and seg_m_gap is not None) else ""
                summary_parts.append(f"，若收入达标则等价定价了整体稳态营业利润率下压 {m_gap:+.1f}pct{seg_txt}")
            elif m_gap > 0.5:
                summary_parts.append(f"，若收入达标则需整体稳态营业利润率改善 {m_gap:+.1f}pct")
        summary_parts.append(f"；资金链排雷：{asset_cf['overall_risk_label']}。")
    else:
        summary_parts.append(
            f"；按当前成本与利润率路径，现价已超出常规增速求解区间（隐含高度悲观或主业近零价值定价）；"
            f"资金链排雷：{asset_cf['overall_risk_label']}。"
        )
    auto_plain_summary = "".join(summary_parts)

    brief_summary: Dict[str, Any] = {
        "market_ev": round(market_ev, 2),
        "pure_net_cash": round(bridge["pure_net_cash"], 2),
        "net_debt": round(bridge["net_debt"], 2),
        "wacc": round(bridge["wacc"], 6),
        "capm_wacc": round(bridge["capm_wacc"], 6),
        "horizon_mode": horizon_mode,
        "terminal_growth": round(resolved_tg, 6),
        "implied_5y_cagr_pct": imp_cagr_pct,
        "baseline_5y_cagr_pct": base_cagr_pct,
        "implied_growth_scale": round(seg_scale_val, 4) if seg_scale_val is not None else None,
        "implied_growth_shift_pct": round(seg_shift_val * 100.0, 2) if seg_shift_val is not None else None,
        "margin_pressure": largest_seg_margin_impact,
        "floors_per_share": asset_cf.get("floors_per_share") or {},
        "cashflow_risk_level": asset_cf.get("overall_risk_level"),
        "cashflow_risk_label": asset_cf.get("overall_risk_label"),
        "cash_to_short_debt": asset_cf.get("cash_to_short_debt"),
        "cashflow_checks": [
            {"metric": ck.get("metric"), "value": ck.get("value"), "status": ck.get("status"), "level": ck.get("level")}
            for ck in (asset_cf.get("checks") or [])
        ],
        "verdict": auto_signal.get("verdict"),
        "auto_plain_summary": auto_plain_summary,
    }

    return {
        "meta": {
            "name": inp["name"],
            "code": inp["code"],
            "price_date": inp.get("price_date", ""),
            "currency": inp.get("currency", "CNY"),
            "unit": inp.get("unit", "亿元"),
            "price_currency": inp.get("price_currency", inp.get("currency", "CNY")),
            "fx_rate": float(inp.get("fx_rate", 1.0)),
            "current_price": float(inp["current_price"]),
            "shares": float(inp["shares"]),
            "base_year": int(inp["base_year"]),
            "model_type": "ufcf",
            "horizon_mode": horizon_mode,
            "horizon_years": 10 if horizon_mode == "ufcf_10y_fade" else 5,
            "horizon_selection_reasons": horizon_reasons,
            "primary_tv_method": primary_method,
            "terminal_growth_meta": tg_meta,
        },
        "bridge": {k: round(v, 6) if isinstance(v, float) else v for k, v in bridge.items()},
        "brief_summary": brief_summary,
        "asset_floor_and_cashflow": asset_cf,
        "near3y_pnl_summary": near3y_summary,
        "value_decomposition": {
            "base_revenue": round(base_rev, 4),
            "base_ebit": round(base_ebit, 4),
            "base_nopat": round(base_nopat, 4),
            "base_gross_margin": inp.get("base_gross_margin"),
            "ssv": round(ssv, 4),
            "fgv": round(fgv, 4),
            "fgv_pct": round(fgv_pct, 2) if fgv_pct is not None else None,
            "ssv_pct": round(100.0 - fgv_pct, 2) if fgv_pct is not None else None,
            "ssv_note": ssv_note,
        },
        "assumptions": {
            "rf": float(inp["rf"]),
            "erp": float(inp["erp"]),
            "beta": float(inp["beta"]),
            "size_premium": float(inp.get("size_premium", 0.0)),
            "specific_premium": float(inp.get("specific_premium", 0.0)),
            "rd": float(inp.get("rd", 0.04)),
            "tax_rate": tax_rate,
            "terminal_growth": float(inp["terminal_growth"]),
            "exit_multiple": float(inp["exit_multiple"]),
            "consensus_growth": cons_g,
            "consensus_5y_cagr": round(cons_cagr, 6),
            "ebit_margin_path": ebit_p,
            "target_ebit_margin": target_margin,
            "da_pct_revenue": inp.get("da_pct_revenue", 0.05),
            "capex_pct_revenue": inp.get("capex_pct_revenue", 0.05),
            "nwc_pct_revenue": inp.get("nwc_pct_revenue", 0.05),
            "steady_da_pct": float(inp.get("steady_da_pct", val_at(inp.get("da_pct_revenue", 0.05), 4))),
            "steady_capex_pct": float(inp.get("steady_capex_pct", val_at(inp.get("capex_pct_revenue", 0.05), 4))),
            "steady_nwc_pct": float(inp.get("steady_nwc_pct", val_at(inp.get("nwc_pct_revenue", 0.05), 4))),
            "segments": segs,
        },
        "segment_reverse": {
            "implied_growth_scale": round(seg_scale_val, 4) if seg_scale_val is not None else None,
            "implied_growth_shift": round(seg_shift_val, 4) if seg_shift_val is not None else None,
            "status": seg_scale_status,
            "segments": seg_implied_run["segments_projection"] if seg_implied_run else baseline_fwd["segments_projection"],
            "margin_pressure_analysis": largest_seg_margin_impact,
        },
        "baseline_forward": {
            "price_pgm": round(baseline_fwd["price_pgm"], 4) if baseline_fwd["price_pgm"] is not None else None,
            "price_em": round(baseline_fwd["price_em"], 4) if baseline_fwd["price_em"] is not None else None,
            "price_blend": round(baseline_fwd["price_blend"], 4) if baseline_fwd["price_blend"] is not None else None,
            "tv_pct_pgm": round(baseline_fwd["tv_pct_pgm"], 2) if baseline_fwd["tv_pct_pgm"] is not None else None,
            "tv_pct_em": round(baseline_fwd["tv_pct_em"], 2) if baseline_fwd["tv_pct_em"] is not None else None,
            "projections": clean_projs(baseline_fwd),
        },
        "reverse_solutions": {
            "implied_revenue_cagr": cagr_sol,
            "implied_target_ebit_margin": margin_sol,
            "implied_micap": micap_sol,
            "implied_irr": irr_sol,
        },
        "implied_trajectory": clean_projs(implied_run),
        "physical_scale": physical_scale,
        "iso_price_frontier": {
            "points": frontier_points,
            "benchmarks": inp.get("benchmarks", {}),
        },
        "sensitivity_grids": {
            "wacc_axis": wacc_axis,
            "pgm_terminal_growth_axis": tg_axis,
            "pgm_implied_cagr": pgm_grid,
            "em_exit_multiple_axis": em_axis,
            "em_implied_cagr": em_grid,
        },
        "auto_feasibility_hint": auto_signal,
        "sources": inp.get("sources", []),
    }


def compute_auto_feasibility_hint(
    implied_cagr: Optional[float],
    cons_cagr: float,
    implied_irr: Optional[float],
    capm_re: float,
    fgv_pct: Optional[float],
) -> Dict[str, Any]:
    if implied_cagr is None:
        return {"verdict": "待人工核查", "code": "unsolved", "reason": "隐含收入 CAGR 超出常规求解区间"}

    cagr_gap = (implied_cagr - cons_cagr) * 100.0
    irr_gap = ((implied_irr - capm_re) * 100.0) if implied_irr is not None else 0.0

    score = 0
    if cagr_gap <= -6.0:
        score -= 2
    elif cagr_gap <= -2.0:
        score -= 1
    elif cagr_gap >= 8.0:
        score += 2
    elif cagr_gap >= 3.0:
        score += 1

    if irr_gap >= 4.0:
        score -= 1
    elif irr_gap <= -3.0:
        score += 1

    if fgv_pct is not None and fgv_pct >= 85.0 and cagr_gap > 0:
        score += 1

    if score <= -2:
        verdict, code = "定价偏悲观", "deeply_conservative"
    elif score == -1:
        verdict, code = "预期偏保守", "conservative"
    elif score == 0:
        verdict, code = "预期基本合理", "fairly_priced"
    elif score == 1:
        verdict, code = "预期偏乐观", "optimistic"
    else:
        verdict, code = "预期高度透支", "priced_for_perfection"

    return {
        "verdict": verdict,
        "code": code,
        "cagr_gap_vs_consensus_pct": round(cagr_gap, 2),
        "irr_spread_vs_re_pct": round(irr_gap, 2) if implied_irr is not None else None,
    }


# ---------------------------------------------------------------------------
# 特殊模式 1：金融股逆向剩余收益 (financial_ri)
# ---------------------------------------------------------------------------

def run_financial_ri_reverse(inp: Dict[str, Any]) -> Dict[str, Any]:
    rf, erp, beta = float(inp["rf"]), float(inp["erp"]), float(inp["beta"])
    re = float(inp.get("re_override", rf + beta * erp + float(inp.get("size_premium", 0.0)) + float(inp.get("specific_premium", 0.0))))
    g = float(inp.get("terminal_growth", 0.03))
    bvps = float(inp["bvps"])
    price = float(inp["current_price"])
    fx_rate = float(inp.get("fx_rate", 1.0))
    pb = (price * fx_rate) / bvps
    base_roe = float(inp.get("consensus_roe", 0.11))

    implied_roe = g + pb * (re - g)
    implied_re = g + (base_roe - g) / pb if pb > 0 else None
    implied_g = (pb * re - base_roe) / (pb - 1.0) if abs(pb - 1.0) > 1e-4 else None

    re_axis = [round(re + d, 4) for d in (-0.02, -0.01, 0.0, 0.01, 0.02) if (re + d) > g + 0.005]
    g_axis = [round(g + d, 4) for d in (-0.01, -0.005, 0.0, 0.005, 0.01) if (g + d) >= 0.0]
    roe_grid = [[round(gv + pb * (rv - gv), 5) if rv > gv else None for gv in g_axis] for rv in re_axis]

    return {
        "meta": {"name": inp["name"], "code": inp["code"], "price_date": inp.get("price_date", ""), "model_type": "financial_ri", "current_price": price, "price_currency": inp.get("price_currency", "CNY"), "bvps": bvps, "pb": round(pb, 4)},
        "reverse_solutions": {
            "capm_re": round(re, 5), "terminal_growth": round(g, 5), "consensus_roe": round(base_roe, 5),
            "implied_sustainable_roe": round(implied_roe, 5),
            "roe_gap_vs_consensus_pct": round((implied_roe - base_roe) * 100.0, 2),
            "implied_equity_irr": round(implied_re, 5) if implied_re is not None else None,
            "implied_growth_at_consensus_roe": round(implied_g, 5) if implied_g is not None else None,
        },
        "sensitivity_grid": {"re_axis": re_axis, "g_axis": g_axis, "implied_roe_grid": roe_grid},
    }


# ---------------------------------------------------------------------------
# 特殊模式 2：强周期资源股逆向商品价 (commodity_reverse)
# ---------------------------------------------------------------------------

def run_commodity_reverse(inp: Dict[str, Any]) -> Dict[str, Any]:
    bridge = compute_wacc_and_bridge(inp)
    c = inp["commodity"]
    vol = float(c["steady_annual_volume"])
    unit_cost = float(c["aisc_per_unit"])
    spot_price = float(c["spot_price"])
    price_to_rep_fx = float(c.get("price_to_rep_fx", 1.0))
    tax_rate = float(inp.get("tax_rate", 0.25))
    mine_life = int(c.get("mine_life_years", 15))
    use_perpetuity = bool(c.get("use_perpetuity", False))
    term_g = float(inp.get("terminal_growth", 0.0))
    extra_capex = float(c.get("annual_growth_capex", 0.0))
    wacc, market_ev = bridge["wacc"], bridge["market_ev"]

    def ev_at_price(p_comm: float, w_val: float = wacc, cost_val: float = unit_cost) -> float:
        ufcf = vol * (p_comm - cost_val) * price_to_rep_fx * (1.0 - tax_rate) - extra_capex
        if use_perpetuity:
            return ufcf * (1.0 + term_g) / (w_val - term_g) if w_val > term_g + 1e-4 else float("nan")
        annuity = (1.0 - (1.0 + w_val) ** (-mine_life)) / w_val if w_val > 1e-6 else float(mine_life)
        return ufcf * annuity

    p_star, st = solve_root(lambda p: ev_at_price(p) - market_ev, unit_cost * 0.5, max(spot_price * 4.0, unit_cost * 5.0), target_hint=spot_price)
    w_axis = [round(wacc + d, 4) for d in (-0.015, -0.0075, 0.0, 0.0075, 0.015) if (wacc + d) > 0.02]
    cost_axis = [round(unit_cost * f, 2) for f in (0.90, 0.95, 1.00, 1.05, 1.10)]
    grid = [
        [round(pv, 2) if (pv := solve_root(lambda p: ev_at_price(p, w_val=wv, cost_val=cv) - market_ev, cv * 0.5, max(spot_price * 5.0, cv * 6.0), target_hint=spot_price)[0]) is not None else None for cv in cost_axis]
        for wv in w_axis
    ]

    return {
        "meta": {"name": inp["name"], "code": inp["code"], "price_date": inp.get("price_date", ""), "model_type": "commodity_reverse", "commodity_name": c.get("name", "核心商品"), "commodity_unit": c.get("price_unit", ""), "current_price": float(inp["current_price"]), "price_currency": inp.get("price_currency", "CNY")},
        "bridge": {k: round(v, 4) if isinstance(v, float) else v for k, v in bridge.items()},
        "reverse_solutions": {
            "spot_price": spot_price, "aisc_per_unit": unit_cost,
            "implied_commodity_price": round(p_star, 2) if p_star is not None else None,
            "discount_vs_spot_pct": round((p_star / spot_price - 1.0) * 100.0, 2) if (p_star is not None and spot_price > 0) else None,
            "status": st,
        },
        "sensitivity_grid": {"wacc_axis": w_axis, "cost_axis": cost_axis, "implied_price_grid": grid},
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="逆向 DCF / 市场隐含业务预期拆解引擎")
    parser.add_argument("input_json", nargs="?", help="reverse_dcf_input.json 路径")
    parser.add_argument("--from-model-json", help="直接从 stock-rating 的 model.json 转换并求解")
    parser.add_argument("--from-dcf-result", help="与 --from-model-json 联用，传入 dcf_result.json 以无损适配 v3.x 全部业务驱动")
    parser.add_argument("--dump-input", help="与 --from-model-json 联用，保存转换后的 reverse_dcf_input.json")
    parser.add_argument("--horizon", choices=["auto", "ufcf_5y", "ufcf_10y_fade"], help="覆盖自动预测久期判定")
    parser.add_argument("-o", "--output", help="输出 reverse_dcf_result.json 路径")
    args = parser.parse_args()

    if args.from_model_json:
        with open(args.from_model_json, "r", encoding="utf-8") as f:
            raw_m = json.load(f)
        raw_dcf = None
        if args.from_dcf_result:
            with open(args.from_dcf_result, "r", encoding="utf-8") as f:
                raw_dcf = json.load(f)
        inp = convert_from_stock_rating_model(raw_m, dcf_res=raw_dcf)
        if args.dump_input:
            os.makedirs(os.path.dirname(os.path.abspath(args.dump_input)), exist_ok=True)
            with open(args.dump_input, "w", encoding="utf-8") as f:
                json.dump(inp, f, ensure_ascii=False, indent=2)
                f.write("\n")
    elif args.input_json:
        with open(args.input_json, "r", encoding="utf-8") as f:
            inp = json.load(f)
    else:
        parser.error("必须提供 input_json 或 --from-model-json")

    if args.horizon:
        inp["horizon_mode"] = args.horizon

    mtype = str(inp.get("model_type", "ufcf")).lower()
    if inp.get("skipped") or mtype == "skipped":
        res = inp
    elif mtype == "financial_ri":
        res = run_financial_ri_reverse(inp)
    elif mtype == "commodity_reverse":
        res = run_commodity_reverse(inp)
    else:
        res = run_ufcf_reverse(inp)

    text = json.dumps(res, ensure_ascii=False, indent=2)
    if args.output:
        os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(text + "\n")
        meta = res["meta"]
        if res.get("skipped") or mtype == "skipped":
            print(f"[reverse_dcf_engine] SKIPPED: {meta.get('name', '')} ({meta.get('code', '')}) | method={meta.get('valuation_method')} | {res.get('reason', '')}")
            return
        print(f"[reverse_dcf_engine] OK: {meta['name']} ({meta['code']}) | mode={meta.get('horizon_mode', meta['model_type'])}")
        if mtype == "ufcf":
            sr = res["segment_reverse"]
            ac = res["asset_floor_and_cashflow"]
            pm = meta["primary_tv_method"]
            cagr = res["reverse_solutions"]["implied_revenue_cagr"][pm]["value"]
            cagr_s = f"{cagr*100:.2f}%" if cagr is not None else "N/A"
            print(
                f"  主业估值={res['bridge']['market_ev']:.1f} {meta['unit']} | "
                f"分部增长兑现度={sr['implied_growth_scale']} | 隐含5Y CAGR={cagr_s} | "
                f"纯净现金底价={ac['floors_per_share']['pure_net_cash_ps']} {meta['price_currency']} | "
                f"资金链体检={ac['overall_risk_label']}"
            )
    else:
        print(text)


if __name__ == "__main__":
    main()
