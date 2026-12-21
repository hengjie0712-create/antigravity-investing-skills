#!/usr/bin/env python3
"""
三维股票评级体系 · 非传统 DCF 机构级活公式 Excel 工作簿生成器 v3.1 (xlsx_alt_builders.py)

供 scripts/build_dcf_xlsx.py 按 valuation_method 延迟路由调用，导出三大全原生 Excel 活公式生成器：
  1. build_residual_income_wb(M, out_path, manifest_path=None) : 金融行业（银行完整支持 / 保险与券商有限覆盖）剩余收益法 (RI-PGM) + 退出 P/B & DDM
  2. build_rnpv_wb(M, out_path, manifest_path=None)            : 创新药管线（Biotech/Pharma）逐管线风险调整净现值 (rNPV) + 峰值销售倍数
  3. build_sotp_wb(M, out_path, manifest_path=None)            : 综合集团/地产开发 分部加总与重估净资产 (SOTP / RNAV)

机构级工程规范：
  - 统一沿用 build_dcf_xlsx.py 配色：蓝=输入、黑=同表公式、绿=跨表引用、浅蓝/浅灰=汇总
  - 0 硬编码计算结果、0 循环引用、0 Excel 错误码、LibreOffice 100% 缓存覆盖、坐标级 L1 镜像误差 < 0.1%
  - 与 scripts/alt_valuations.py v3.1 计算公式 1:1 严格对拍，并支持输出坐标级 audit_manifest.json
"""

import json
import os
import sys
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import alt_valuations  # noqa: E402
import dcf_engine  # noqa: E402
from build_dcf_xlsx import (  # noqa: E402
    banner,
    build_historical_and_sources,
    fmt_rationale,
    fmt_source_ids,
    frange,
    make_styles,
    qsh,
    set_widths,
    style_row,
    sum_cells_expr,
    tbl_hdr,
    val_at,
)
from xlsx_layout_and_deepdive import (  # noqa: E402
    auto_fit_workbook,
    build_pipeline_catalog_sheet,
    build_pipeline_deep_dive_sheet,
    build_segment_deep_dive_sheet,
    build_sotp_cross_check_sheet,
    move_sources_last,
)


# =============================================================================
# 通用辅助函数（导读、一致预期与 YTD、双重上市对比）
# =============================================================================

def _safe_float(v: Any, default: float = 0.0) -> float:
    if v is None:
        return default
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def _write_alt_manifest(
    manifest_path: Optional[str],
    valuation_method: str,
    checks: List[Dict[str, Any]],
) -> None:
    """写出坐标级审计清单 audit_manifest.json，供 audit_xlsx.py --manifest 精确核验。"""
    if not manifest_path:
        return
    manifest = {
        "schema_version": "3.1",
        "valuation_method": valuation_method,
        "checks": checks,
    }
    os.makedirs(os.path.dirname(os.path.abspath(manifest_path)), exist_ok=True)
    with open(manifest_path, "w", encoding="utf-8") as mf:
        json.dump(manifest, mf, ensure_ascii=False, indent=2)


def _write_coverage_alert_row(
    ws,
    S: Dict[str, Any],
    row: int,
    n_cols: int,
    coverage_status: str,
    alert_text: str,
) -> int:
    """在工作表顶部写入覆盖状态提示条（limited 时用醒目警示红底），返回下一可用行号。"""
    if coverage_status == "limited":
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
        c = ws.cell(row, 1, f"⚠ 有限覆盖警示 (coverage_status=limited)：{alert_text}")
        c.font = S["f_warn"]
        c.alignment = S["al_l"]
        style_row(ws, S, row, n_cols, fill_key="fill_lo", height=26)
        return row + 1
    return row


def _cell_set(
    ws,
    row: int,
    col: int,
    value: Any,
    font=None,
    align=None,
    num_fmt: Optional[str] = None,
):
    c = ws.cell(row, col, value)
    if font is not None:
        c.font = font
    if align is not None:
        c.alignment = align
    if num_fmt is not None:
        c.number_format = num_fmt
    return c


def _write_dual_listing_on_summary(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    start_row: int,
    m1_rep_cell: str,
    m2_rep_cell: str,
    mid_rep_cell: str,
    px_cell: str,
    fx_cell: str,
    sec_px_cell: str,
    sec_fx_cell: str,
    m1_short: str,
    m2_short: str,
) -> Tuple[int, Optional[Dict[str, int]]]:
    """在估值汇总表尾部写入双重上市折算校验块（全活公式）。"""
    dl = M.get("dual_listing") or {}
    if not dl or dl.get("secondary_price") is None:
        return start_row, None

    sec_code = dl.get("secondary_code", "第二上市")
    sec_ccy = dl.get("secondary_currency", M.get("currency", "CNY"))
    r = start_row + 1
    ws.cell(r, 1, f"双重上市折算估值校验（{M['code']} vs {sec_code}）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["双重上市指标", f"{m1_short} 口径", f"{m2_short} 口径", "均值 / 比价", "说明"])
    r += 1

    r_px = r
    ws.cell(r_px, 1, f"{sec_code} 折算理论价 ({sec_ccy})").font = S["f_sub"]
    for ci, ref_c in ((2, m1_rep_cell), (3, m2_rep_cell), (4, mid_rep_cell)):
        _cell_set(ws, r_px, ci, f"=IF({sec_fx_cell}>0,{ref_c}/{sec_fx_cell},0)", S["f_calc_b"], S["al_r"], S["FMT_PX"])
    ws.cell(r_px, 5, "同股同权归母每股价值折算至第二上市币种").font = S["f_note"]
    style_row(ws, S, r_px, 5, fill_key="fill_zebra")
    r += 1

    r_cur = r
    ws.cell(r_cur, 1, f"{sec_code} 当前现价 / 主次比价").font = S["f_sub"]
    _cell_set(ws, r_cur, 2, f"={sec_px_cell}", S["f_link"], S["al_r"], S["FMT_PX"])
    _cell_set(ws, r_cur, 3, f"={sec_px_cell}", S["f_link"], S["al_r"], S["FMT_PX"])
    _cell_set(
        ws,
        r_cur,
        4,
        f"=IF({sec_px_cell}*{sec_fx_cell}>0,({px_cell}*{fx_cell})/({sec_px_cell}*{sec_fx_cell}),0)",
        S["f_calc_b"],
        S["al_r"],
        S["FMT_NUM4"],
    )
    ws.cell(r_cur, 5, "第 4 列为主上市/次上市同币种股价比值").font = S["f_note"]
    style_row(ws, S, r_cur, 5)
    r += 1

    r_dev = r
    ws.cell(r_dev, 1, f"{sec_code} 现价溢折价 (%)").font = S["f_sub"]
    for ci, col_l in ((2, "B"), (3, "C"), (4, "D")):
        _cell_set(
            ws,
            r_dev,
            ci,
            f"=IF({col_l}{r_px}>0,{sec_px_cell}/{col_l}{r_px}-1,0)",
            S["f_calc_b"],
            S["al_r"],
            S["FMT_DIFF"],
        )
    ws.cell(r_dev, 5, "负值代表第二上市折价低估").font = S["f_note"]
    style_row(ws, S, r_dev, 5)
    return r + 1, {"px": r_px, "cur": r_cur, "dev": r_dev}


def _build_alt_consensus_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    rev_links: Dict[int, str],
    ni_links: Dict[int, str],
    gp_links: Optional[Dict[int, str]],
    val_mid_ref: str,
    scen_wavg_mid_ref: str,
    source_sheet_label: str,
    R: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """通用一致预期与 YTD 桥接表（适用于金融 RI / 创新药 rNPV / 集团地产 SOTP · v4.0 12列同口径）。"""
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    cons = M.get("consensus") or {}
    src_s, norm_cons_rows = dcf_engine.normalize_consensus_years(M)
    ytd = dcf_engine.normalize_ytd_bridge(M) or {}
    cons_refs: Dict[str, Any] = {"ni_diff_cells": []}
    proj_by_yr = {
        int(p["year"]): p for p in ((R or {}).get("base") or {}).get("projections", []) if isinstance(p, dict) and p.get("year") is not None
    }
    comp_by_yr = {
        int(c["year"]): (ci, c)
        for ci, c in enumerate((R or {}).get("consensus_comparison") or [])
        if isinstance(c, dict) and c.get("year") is not None
    }

    banner(
        ws,
        S,
        12,
        f"{name}（{code}）· 市场一致预期分歧校验与 YTD 桥接",
        f"单位：{unit} ｜ 模型列绿色跨表引用 {source_sheet_label}，SBC/调整项仅用于利润同口径对照",
    )

    r = 4
    if cons and norm_cons_rows:
        src_disp = src_s or "市场一致预期"
        as_of = cons.get("as_of", "")
        ws.cell(r, 1, f"一、模型预测 vs 市场一致预期（来源：{src_disp} {as_of}）").font = S["f_sec"]
        r += 1
        tbl_hdr(
            ws,
            S,
            r,
            [
                "年份",
                f"模型营收({unit})",
                f"一致营收({unit})",
                "营收偏差(%)",
                f"模型净利/净CF({unit})",
                f"SBC/调整项({unit})",
                f"同口径调整净利({unit})",
                f"一致净利({unit})",
                "净利偏差(%)",
                "一致EPS",
                "一致净利区间",
                "分歧核心逻辑",
            ],
        )
        r += 1

        for item in norm_cons_rows:
            yr = int(item["year"])
            proj_y = proj_by_yr.get(yr) or {}
            rm = dcf_engine.resolve_consensus_row_metrics(
                item,
                proj_y.get("revenue"),
                proj_y.get("attributable_net_income"),
            )
            ws.cell(r, 1, f"{yr}E").alignment, ws.cell(r, 1).font = S["al_c"], S["f_sub"]

            rev_ref = rev_links.get(yr)
            if rev_ref:
                _cell_set(ws, r, 2, f"={rev_ref}", S["f_link"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, r, 2, "—", S["f_note"], S["al_c"])

            c_rev = item.get("revenue")
            if c_rev is not None:
                _cell_set(ws, r, 3, float(c_rev), S["f_in"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, r, 4, f'=IF(AND(ISNUMBER(B{r}),C{r}>0),B{r}/C{r}-1,"—")', S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
            else:
                _cell_set(ws, r, 3, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 4, "—", S["f_note"], S["al_c"])

            ni_ref = ni_links.get(yr)
            if ni_ref:
                _cell_set(ws, r, 5, f"={ni_ref}", S["f_link"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, r, 5, "—", S["f_note"], S["al_c"])

            sbc_v = rm["sbc_addback"]
            raw_adj_v = float(item["model_adjusted_ni"]) if dcf_engine._is_numeric(item.get("model_adjusted_ni")) else None
            if raw_adj_v is not None:
                _cell_set(ws, r, 6, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 7, float(raw_adj_v), S["f_in"], S["al_r"], S["FMT_NUM"])
            elif sbc_v is not None:
                _cell_set(ws, r, 6, float(sbc_v), S["f_in"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, r, 7, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),E{r}+F{r},"—")', S["f_calc"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, r, 6, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 7, "—", S["f_note"], S["al_c"])

            c_ni = item.get("attributable_net_income")
            if c_ni is not None:
                _cell_set(ws, r, 8, float(c_ni), S["f_in"], S["al_r"], S["FMT_NUM"])
                _cell_set(
                    ws,
                    r,
                    9,
                    f'=IF(AND(ISNUMBER(G{r}),H{r}>0),G{r}/H{r}-1,IF(AND(ISNUMBER(E{r}),H{r}>0),E{r}/H{r}-1,"—"))',
                    S["f_calc_b"],
                    S["al_r"],
                    S["FMT_DIFF"],
                )
                if yr in comp_by_yr and comp_by_yr[yr][1].get("ni_diff_pct") is not None:
                    cons_refs["ni_diff_cells"].append((comp_by_yr[yr][0], yr, f"I{r}"))
            else:
                _cell_set(ws, r, 8, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 9, "—", S["f_note"], S["al_c"])

            if item.get("eps") is not None:
                _cell_set(ws, r, 10, float(item["eps"]), S["f_in"], S["al_r"], S["FMT_NUM4"])
            else:
                _cell_set(ws, r, 10, "—", S["f_note"], S["al_c"])

            lo, hi = item.get("ni_low"), item.get("ni_high")
            rng_s = f"{lo:.2f} ~ {hi:.2f}" if (lo is not None and hi is not None) else "—"
            _cell_set(ws, r, 11, rng_s, S["f_note"], S["al_c"])
            ws.cell(r, 12, str(item.get("note", ""))[:800]).font = S["f_note"]
            style_row(ws, S, r, 12)
            r += 1

        if cons.get("target_price_consensus") is not None:
            r += 1
            ws.cell(r, 1, f"一致目标价 ({p_ccy})").font = S["f_sub"]
            _cell_set(ws, r, 2, float(cons["target_price_consensus"]), S["f_in_b"], S["al_r"], S["FMT_PX"])
            _cell_set(ws, r, 3, "模型基准均值", S["f_note"], S["al_c"])
            _cell_set(ws, r, 4, f"={val_mid_ref}", S["f_link_b"], S["al_r"], S["FMT_PX"])
            _cell_set(ws, r, 5, "模型vs一致(%)", S["f_note"], S["al_c"])
            _cell_set(ws, r, 6, f"=IF(B{r}>0,D{r}/B{r}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
            _cell_set(ws, r, 7, "概率加权中枢", S["f_note"], S["al_c"])
            if scen_wavg_mid_ref:
                _cell_set(ws, r, 8, f"={scen_wavg_mid_ref}", S["f_link_b"], S["al_r"], S["FMT_PX"])
                _cell_set(ws, r, 9, f"=IF(B{r}>0,H{r}/B{r}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
            else:
                _cell_set(ws, r, 8, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 9, "—", S["f_note"], S["al_c"])
            ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
            ws.cell(r, 10, str(cons.get("target_price_note", ""))[:800]).font = S["f_note"]
            style_row(ws, S, r, 12, fill_key="fill_key")
            r += 1
        r += 1

    if ytd:
        period = ytd.get("period", "YTD")
        all_yrs = sorted(set(rev_links.keys()) | set(ni_links.keys()))
        target_yr = int(ytd["year"]) if ytd.get("year") is not None else (all_yrs[0] if all_yrs else int(M["base_year"]))
        has_model_yr = (target_yr in rev_links) or (target_yr in ni_links)
        tgt_hdr = f"全年模型预测({target_yr}E)" if has_model_yr else f"全年一致/基准目标({target_yr}E)"
        ws.cell(r, 1, f"二、YTD 已披露业绩与隐含余期桥接（{target_yr}E ｜ {period}）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["核心科目", tgt_hdr, f"YTD 实际({period})", "隐含余期(全年−YTD)", "YTD 完成度(%)", "季节性与合理性说明", "", "", "", "", "", ""])
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
        r += 1

        fallback_rev = ytd.get("full_year_target_revenue")
        if fallback_rev is None:
            fallback_rev = (M.get("rnpv_model") or {}).get("base_revenue")
        fallback_ni = ytd.get("full_year_target_ni")

        ytd_items = [
            ("营业收入", rev_links.get(target_yr), fallback_rev, ytd.get("actual_revenue")),
            ("毛利 / 拨备前利润", (gp_links or {}).get(target_yr), None, ytd.get("actual_gp")),
            ("归母净利润 / 净CF", ni_links.get(target_yr), fallback_ni, ytd.get("actual_ni")),
        ]
        for lbl, cell_ref, fb_tgt, act_v in ytd_items:
            if act_v is None:
                continue
            if cell_ref:
                ws.cell(r, 1, lbl).font = S["f_sub"]
                _cell_set(ws, r, 2, f"={cell_ref}", S["f_link_b"], S["al_r"], S["FMT_NUM"])
            elif fb_tgt is not None:
                ws.cell(r, 1, lbl).font = S["f_sub"]
                _cell_set(ws, r, 2, float(fb_tgt), S["f_in_b"], S["al_r"], S["FMT_NUM"])
            else:
                ws.cell(r, 1, lbl).font = S["f_sub"]
                _cell_set(ws, r, 2, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 3, float(act_v), S["f_in"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, r, 4, "—", S["f_note"], S["al_c"])
                _cell_set(ws, r, 5, "—", S["f_note"], S["al_c"])
                ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
                ws.cell(r, 6, str(ytd.get("note", ""))[:800]).font = S["f_note"]
                style_row(ws, S, r, 12)
                r += 1
                continue
            _cell_set(ws, r, 3, float(act_v), S["f_in"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r, 4, f"=B{r}-C{r}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r, 5, f"=IF(B{r}>0,C{r}/B{r},0)", S["f_calc"], S["al_r"], S["FMT_PCT"])
            ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
            ws.cell(r, 6, str(ytd.get("note", ""))[:800]).font = S["f_note"]
            style_row(ws, S, r, 12)
            r += 1
        r += 1

    # 三、可选卖方逐家观点明细
    brokers = cons.get("broker_forecasts") or []
    if isinstance(brokers, list) and brokers:
        ws.cell(r, 1, "三、卖方券商最新观点与盈利预测明细").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["券商机构", "报告日期", "评级", f"目标价({p_ccy})", "关键预测/营收净利", "", "核心观点摘要", "", "", "", "", ""])
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=12)
        r += 1
        for bk in brokers:
            if not isinstance(bk, dict):
                continue
            ws.cell(r, 1, str(bk.get("broker") or "")).font = S["f_sub"]
            _cell_set(ws, r, 2, str(bk.get("date") or ""), S["f_calc"], S["al_c"])
            _cell_set(ws, r, 3, str(bk.get("rating") or ""), S["f_calc"], S["al_c"])
            tp_v = bk.get("target_price")
            if tp_v is not None:
                _cell_set(ws, r, 4, float(tp_v), S["f_in"], S["al_r"], S["FMT_PX"])
            else:
                _cell_set(ws, r, 4, "—", S["f_note"], S["al_c"])
            ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
            ws.cell(r, 5, str(bk.get("forecast_summary") or "")).font = S["f_calc"]
            ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=12)
            ws.cell(r, 7, str(bk.get("thesis") or bk.get("note") or "")[:800]).font = S["f_note"]
            style_row(ws, S, r, 12)
            r += 1

    set_widths(ws, [15, 13, 13, 11.5, 13, 12.5, 14, 13, 11.5, 11, 14, 30])
    return cons_refs


def _build_alt_guide_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    sheet_names: List[str],
    method_subtitle: str,
    m1_short: str,
    m2_short: str,
    core_rows: List[Tuple[str, str, str, str, str, str, str]],
    rev_rows: List[Tuple[str, str, str, str, str, str, str, str]],
    dl_rows: Optional[Dict[str, int]],
    gate_reqs: Dict[str, str],
    nav_desc: Dict[str, str],
    coverage_alert: str = "",
) -> None:
    """通用机构级导读页：核心双方法结论 + 有限覆盖警示 + 双重上市 + 现价隐含预期 + L0 扎实度面板 + 目录导航。"""
    name, code = M["name"], M["code"]
    price_date = M.get("price_date", "最新收盘")
    n_sheets = len(sheet_names)
    cov_status = str(R.get("coverage_status", "full"))

    banner(
        ws,
        S,
        6,
        f"{name}（{code}）· 机构级 {n_sheets}-Sheet {method_subtitle}",
        f"stock-rating v{R.get('schema_version', '4.0')} 自动生成 ｜ 覆盖状态：{cov_status} ｜ 基准日：{price_date} ｜ 蓝=输入、黑=同表公式、绿=跨表链接 ｜ 全表 0 硬编码计算结果",
    )

    r = 4
    if cov_status == "limited" and coverage_alert:
        r = _write_coverage_alert_row(ws, S, r, 6, cov_status, coverage_alert)
        r += 1

    # 一、核心估值结论
    tbl_hdr(ws, S, r, ["核心估值指标", f"方法1: {m1_short}", f"方法2: {m2_short}", "基准均值", "概率加权中枢", "说明"])
    r += 1
    for idx, (lbl, fb, fc, fd, fe, fmt, desc) in enumerate(core_rows):
        ws.cell(r, 1, lbl).font = S["f_sub"]
        for ci, ex in ((2, fb), (3, fc), (4, fd), (5, fe)):
            is_dash = ex == "—"
            c = ws.cell(r, ci, ex)
            c.font = S["f_link_b"] if idx in (0, 2) else (S["f_note"] if is_dash else S["f_link"])
            c.alignment = S["al_c"] if is_dash else S["al_r"]
            if not is_dash and fmt:
                c.number_format = fmt
        ws.cell(r, 6, desc).font = S["f_note"]
        style_row(
            ws,
            S,
            r,
            6,
            border_key="b_tot" if idx in (0, 2) else "b_grid",
            fill_key="fill_key" if idx in (0, 2) else None,
            height=22,
        )
        r += 1

    # 双重上市摘要（可选）
    if dl_rows:
        dl = M["dual_listing"]
        sec_code = dl.get("secondary_code", "第二上市")
        sec_ccy = dl.get("secondary_currency", M.get("currency", "CNY"))
        r += 1
        ws.cell(r, 1, f"双重上市估值对比（{code} vs {sec_code}）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["双重上市指标", f"{m1_short} 口径", f"{m2_short} 口径", "均值/比价", "第二上市现价", "说明"])
        r += 1
        ws.cell(r, 1, f"{sec_code} 折算理论价 ({sec_ccy})").font = S["f_sub"]
        for ci, ex, fmt in (
            (2, f"=估值汇总!B{dl_rows['px']}", S["FMT_PX"]),
            (3, f"=估值汇总!C{dl_rows['px']}", S["FMT_PX"]),
            (4, f"=估值汇总!D{dl_rows['px']}", S["FMT_PX"]),
            (5, f"=估值汇总!B{dl_rows['cur']}", S["FMT_PX"]),
        ):
            _cell_set(ws, r, ci, ex, S["f_link_b"], S["al_r"], fmt)
        ws.cell(r, 6, "同股同权归母每股价值折算至第二上市币种").font = S["f_note"]
        style_row(ws, S, r, 6, fill_key="fill_zebra")
        r += 1
        ws.cell(r, 1, f"{sec_code} 现价溢折价 (%)").font = S["f_sub"]
        for ci, ex, fmt in (
            (2, f"=估值汇总!B{dl_rows['dev']}", S["FMT_DIFF"]),
            (3, f"=估值汇总!C{dl_rows['dev']}", S["FMT_DIFF"]),
            (4, f"=估值汇总!D{dl_rows['dev']}", S["FMT_DIFF"]),
            (5, f"=估值汇总!D{dl_rows['cur']}", S["FMT_NUM4"]),
        ):
            _cell_set(ws, r, ci, ex, S["f_link"], S["al_r"], fmt)
        ws.cell(r, 6, "第5列为主/次上市同币种股价比值").font = S["f_note"]
        style_row(ws, S, r, 6)
        r += 1

    # 二、现价隐含预期摘要
    r += 1
    ws.cell(r, 1, "二、现价隐含预期摘要（Reverse Implied · 跨表引用估值汇总）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["逆向校验指标", "现价隐含值", "模型基准值", "偏差/利差", "单位", "结论提示"])
    r += 1
    for lbl, f_imp, f_mod, f_diff, fmt, dfmt, u_s, desc in rev_rows:
        ws.cell(r, 1, lbl).font = S["f_sub"]
        for ci, ex, ff, fm_s in ((2, f_imp, S["f_link_b"], fmt), (3, f_mod, S["f_link"], fmt), (4, f_diff, S["f_link_b"], dfmt)):
            is_na = (ex == "—" or ex == "N/A")
            c = ws.cell(r, ci, ex)
            c.font = S["f_note"] if is_na else ff
            c.alignment = S["al_c"] if is_na else S["al_r"]
            if not is_na and fm_s:
                c.number_format = fm_s
        _cell_set(ws, r, 5, u_s, S["f_note"], S["al_c"])
        ws.cell(r, 6, desc).font = S["f_note"]
        style_row(ws, S, r, 6)
        r += 1

    # 三、L0 建模扎实度 6 项仪表面板
    rigor = R.get("rigor_check") or {}
    r += 1
    score = rigor.get("score", 0)
    mx = rigor.get("max_score", 6)
    grade = rigor.get("grade", "")
    ws.cell(
        r,
        1,
        f"三、L0 建模扎实度 {mx} 项质检仪表面板：{score}/{mx}（{grade}）｜ valuation_method={R.get('valuation_method')}",
    ).font = S["f_sec"]
    r += 1
    gate_reqs = dict(gate_reqs)
    gate_reqs.setdefault("R8", "极端偏离触发时须补齐 variant_perception 预期差三问与证伪催化（v3.6+/v4.0必过）")
    tbl_hdr(ws, S, r, ["质检编号", "扎实度维度", "状态", "量化覆盖 / 核验明细", "门禁要求", "备注"])
    r += 1
    for ck in rigor.get("checks", []):
        cid = ck.get("id", "")
        passed = bool(ck.get("pass", False))
        _cell_set(ws, r, 1, cid, S["f_sub"], S["al_c"])
        ws.cell(r, 2, ck.get("name", "")).font = S["f_calc"]
        cs = _cell_set(ws, r, 3, "PASS ✓" if passed else "WARN !", S["f_pass"] if passed else S["f_warn"], S["al_c"])
        ws.cell(r, 4, ck.get("detail", "")).font = S["f_calc"]
        ws.cell(r, 5, gate_reqs.get(cid, "")).font = S["f_note"]
        _cell_set(ws, r, 6, "L0 单源镜像同算", S["f_note"], S["al_c"])
        style_row(ws, S, r, 6)
        cs.fill = S["fill_hi"] if passed else S["fill_lo"]
        r += 1

    # 四、工作簿目录导航
    r += 1
    ws.cell(r, 1, f"四、工作簿目录导航（共 {n_sheets} 张工作表）").font = S["f_sec"]
    r += 1
    for idx, shn in enumerate(sheet_names, 1):
        ws.cell(r, 1, f"{idx}. {shn}").font = S["f_sub"]
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        desc_s = nav_desc.get(shn, "")
        if not desc_s:
            if shn == "全管线资产清单":
                desc_s = "全量研发管线台账：覆盖已上市/临床各期/临床前全部药物，防打包遗漏"
            elif shn.startswith("管线_"):
                desc_s = "Biotech 单药/适应症深拆页：流行病学漏斗 + 头对头临床疗效对比 + BD 条款 + 全周期现金流"
            elif shn == "SOTP交叉验证":
                desc_s = "分部可比估值交叉验证与现价隐含核心业务倍数反推"
            elif shn.startswith("分部_"):
                desc_s = "分部深拆页：上半部量化预测，下半部商业本质/行业数据/竞品/指引"
        ws.cell(r, 2, desc_s).font = S["f_calc"]
        style_row(ws, S, r, 6)
        r += 1

    set_widths(ws, [28, 20, 18, 36, 24, 30])


# =============================================================================
# BUILDER 1: 金融行业（银行/保险/券商）剩余收益法 (RI-PGM + 退出 P/B & DDM)
# =============================================================================

def _ri_build_assumptions(ws, M: Dict[str, Any], S: Dict[str, Any], years: List[int]) -> Dict[str, Any]:
    fm = M["financials_model"]
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    ccy = M.get("currency", "CNY")
    p_ccy = M.get("price_currency", ccy)
    H = len(years)
    mode = str(fm.get("mode", "bottom_up" if fm.get("interest_earning_assets") is not None else "explicit_roe"))
    sub_sector = str(fm.get("sub_sector", "bank")).strip().lower()
    coverage_status = "full" if sub_sector == "bank" else "limited"
    base_is_trans = bool(fm.get("base_is_transition", M.get("base_is_transition", False)))
    has_split_eq = any(k in fm for k in ("oci_changes", "capital_injection_buyback"))

    banner(
        ws,
        S,
        max(6, H + 3),
        f"{name}（{code}）· 金融估值核心假设与 CAPM 股权成本（Assumptions）",
        f"子行业：{sub_sector}（覆盖状态：{coverage_status}） ｜ 模式：{mode} ｜ 单位：{unit} ｜ 全模型唯一蓝色输入区（股权口径 re，不混用 WACC）",
    )

    refs: Dict[str, Any] = {
        "mode": mode,
        "sub_sector": sub_sector,
        "coverage_status": coverage_status,
        "has_split_eq": has_split_eq,
        "years": years,
        "year_to_col": {years[t]: get_column_letter(3 + t) for t in range(H)},
        "base_is_transition": base_is_trans,
        "use_explicit_opex": (fm.get("operating_expenses") is not None and fm.get("cost_to_income") is None),
        "use_explicit_prov": (fm.get("provision_expense") is not None and fm.get("credit_cost_rate") is None),
        "use_explicit_min": (fm.get("minority_profit") is not None),
        "has_explicit_term_roe": (fm.get("terminal_roe") is not None),
        "has_explicit_term_payout": (fm.get("terminal_payout") is not None),
        "has_explicit_exit_pb": (fm.get("exit_pb") is not None),
        "has_explicit_rev": (fm.get("revenue") is not None),
    }

    r = 4
    ws.cell(r, 1, "一、基本估值、CAPM 股权成本 (re) 与终值参数").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["参数名称", "数值", "单位/口径", "逻辑说明", "来源编号"])
    r += 1

    term_g_val = _safe_float(fm.get("terminal_g", M.get("terminal_growth", 0.03)), 0.03)
    top_items = [
        ("r_shares", "总股本 (Shares)", float(M["shares"]), f"与{unit}匹配", "股本口径", "", S["FMT_NUM4"], "in"),
        ("r_px", f"当前收盘价 ({p_ccy})", float(M["current_price"]), p_ccy, M.get("price_date", "最新收盘"), "", S["FMT_PX"], "in"),
        ("r_fx", f"汇率 ({ccy}/{p_ccy})", float(M.get("fx_rate", 1.0)), f"{ccy}/{p_ccy}", "交易币种换算汇报币种", "", S["FMT_FX"], "in"),
        ("r_rf", "无风险利率 (Rf)", float(M["rf"]), "%", "10Y 国债收益率基准", "", S["FMT_PCT2"], "in"),
        ("r_erp", "股权风险溢价 (ERP)", float(M["erp"]), "%", "市场股权风险溢价", "", S["FMT_PCT2"], "in"),
        ("r_beta", "Beta 系数", float(M["beta"]), "倍", "金融股权益 Beta", "", S["FMT_NUM"], "in"),
        ("r_size", "规模溢价 (Size Premium)", _safe_float(M.get("size_premium", 0.0)), "%", "可选小盘溢价", "", S["FMT_PCT2"], "in"),
        ("r_spec", "特定风险溢价 (Specific)", _safe_float(M.get("specific_premium", 0.0)), "%", "可选特定风险溢价", "", S["FMT_PCT2"], "in"),
        ("r_re", "股权资本成本 (Cost of Equity, re)", None, "%", "CAPM：Rf + β×ERP + Size + Specific（金融唯一折现率）", "", S["FMT_PCT2"], "re_calc"),
        ("r_obv", f"期初归母净资产 (Opening BV0)", float(fm["opening_bv"]), unit, "基期末归母普通股净资产", fmt_source_ids(fm), S["FMT_NUM"], "in"),
        ("r_trans", "基期过渡年开关 (1=是 / 0=否)", 1 if base_is_trans else 0, "0/1", "为 1 时首年不折现且以首年末 BV 作估值锚点", "", "0", "in"),
        ("r_troe", "终值可持续 ROE (Terminal ROE)", float(fm["terminal_roe"]) if fm.get("terminal_roe") is not None else None, "%", "显式输入或默认引用预测末年 ROE", "", S["FMT_PCT2"], "troe"),
        ("r_tpay", "终值分红率 (Terminal Payout)", float(fm["terminal_payout"]) if fm.get("terminal_payout") is not None else None, "%", "显式输入或默认引用预测末年分红率", "", S["FMT_PCT2"], "tpay"),
        ("r_tg", "永续增长率 (Terminal g)", term_g_val, "%", "须严格满足 re > g 且 g ≤ ROE_T×(1−Payout_T)", "", S["FMT_PCT2"], "in"),
        ("r_maxg", "可持续增长上限 (Max Sustainable g)", None, "%", "活公式：终值ROE × (1 − 终值分红率)", "", S["FMT_PCT2"], "maxg_calc"),
        ("r_wpb", "理论 Warranted P/B", None, "x", "活公式：(终值ROE − g) / (re − g)", "", S["FMT_MULT"], "wpb_calc"),
        ("r_epb", "退出市净率 (Exit P/B)", float(fm["exit_pb"]) if fm.get("exit_pb") is not None else None, "x", "须提供独立可比退出 P/B（缺省退化为恒等式）", "", S["FMT_MULT"], "epb"),
        ("r_base_rev", f"基期营业收入 ({M['base_year']}A)", _safe_float(fm.get("base_revenue", 0.0)), unit, "用于计算首年营收同比增速", "", S["FMT_NUM"], "in"),
    ]

    for key, lbl, val, u_s, desc, src_s, fmt, kind in top_items:
        refs[key] = r
        ws.cell(r, 1, lbl).font = S["f_calc_b"] if kind in ("re_calc", "wpb_calc", "maxg_calc") else S["f_sub"]
        if kind == "re_calc":
            expr = f"=B{refs['r_rf']}+B{refs['r_beta']}*B{refs['r_erp']}+B{refs['r_size']}+B{refs['r_spec']}"
            _cell_set(ws, r, 2, expr, S["f_calc_b"], S["al_r"], fmt)
        elif kind == "maxg_calc":
            expr = f"=B{refs['r_troe']}*(1-B{refs['r_tpay']})"
            _cell_set(ws, r, 2, expr, S["f_calc_b"], S["al_r"], fmt)
        elif kind == "wpb_calc":
            expr = f"=(B{refs['r_troe']}-B{refs['r_tg']})/(B{refs['r_re']}-B{refs['r_tg']})"
            _cell_set(ws, r, 2, expr, S["f_calc_b"], S["al_r"], fmt)
        elif kind == "epb":
            if val is not None:
                _cell_set(ws, r, 2, val, S["f_in"], S["al_r"], fmt)
            else:
                _cell_set(ws, r, 2, f"=B{refs['r_wpb']}", S["f_calc"], S["al_r"], fmt)
        elif kind in ("troe", "tpay"):
            if val is not None:
                _cell_set(ws, r, 2, val, S["f_in"], S["al_r"], fmt)
            else:
                _cell_set(ws, r, 2, 0.0, S["f_link"], S["al_r"], fmt)  # 稍后回填公式链接
        else:
            _cell_set(ws, r, 2, val, S["f_in"], S["al_r"], fmt)
        _cell_set(ws, r, 3, u_s, S["f_note"], S["al_c"])
        ws.cell(r, 4, desc).font = S["f_note"]
        _cell_set(ws, r, 5, src_s, S["f_note"], S["al_c"])
        style_row(ws, S, r, 5, fill_key="fill_key" if kind in ("re_calc", "wpb_calc") else ("fill_zebra" if kind == "maxg_calc" else None))
        r += 1

    # 双重上市参数（可选）
    dl = M.get("dual_listing") or {}
    if dl and dl.get("secondary_price") is not None:
        r += 1
        ws.cell(r, 1, f"双重上市参数（{dl.get('secondary_code', '第二上市')}）").font = S["f_sec"]
        r += 1
        for key, lbl, val, u_s, fmt in (
            ("r_sec_px", "第二上市当前股价", float(dl["secondary_price"]), dl.get("secondary_currency", ccy), S["FMT_PX"]),
            ("r_sec_fx", "第二上市汇率", float(dl.get("secondary_fx_rate", 1.0)), f"{ccy}/{dl.get('secondary_currency', ccy)}", S["FMT_FX"]),
        ):
            refs[key] = r
            ws.cell(r, 1, lbl).font = S["f_sub"]
            _cell_set(ws, r, 2, val, S["f_in"], S["al_r"], fmt)
            _cell_set(ws, r, 3, u_s, S["f_note"], S["al_c"])
            style_row(ws, S, r, 5)
            r += 1

    # 二、年度经营与分红驱动假设
    r += 1
    ws.cell(r, 1, f"二、年度经营驱动与权益分配假设（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["驱动参数", "单位"] + [f"{y}E" for y in years] + ["依据 / 来源"])
    r += 1

    def _add_yr_row(key: str, lbl: str, u_s: str, cfg: Any, default_v: float, fmt: str, note: str = "") -> None:
        nonlocal r
        refs[key] = r
        ws.cell(r, 1, lbl).font = S["f_sub"]
        _cell_set(ws, r, 2, u_s, S["f_note"], S["al_c"])
        for t in range(H):
            _cell_set(ws, r, 3 + t, val_at(cfg, t, default_v), S["f_in"], S["al_r"], fmt)
        ws.cell(r, 3 + H, note).font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

    if mode == "bottom_up":
        _add_yr_row("r_iea", "生息资产 (IEA)", unit, fm["interest_earning_assets"], 0.0, S["FMT_NUM"], fmt_rationale(fm, 70))
        _add_yr_row("r_nim", "净息差 (NIM)", "%", fm["nim"], 0.0, S["FMT_PCT2"], "NII = 生息资产 × NIM")
        _add_yr_row("r_nonint", "非息收入 (Non-Interest Income)", unit, fm.get("non_interest_income", 0.0), 0.0, S["FMT_NUM"], "手续费/佣金/投资净收益")
        if refs["use_explicit_opex"]:
            _add_yr_row("r_opex_in", "营业费用 (Operating Expenses)", unit, fm["operating_expenses"], 0.0, S["FMT_NUM"], "显式营业费用输入")
        else:
            _add_yr_row("r_cir_in", "成本收入比 (Cost-to-Income)", "%", fm.get("cost_to_income", 0.30), 0.30, S["FMT_PCT2"], "OpEx = 营收 × CIR")
        if refs["use_explicit_prov"]:
            _add_yr_row("r_prov_in", "信用减值/拨备费用", unit, fm["provision_expense"], 0.0, S["FMT_NUM"], "显式拨备输入")
        else:
            _add_yr_row("r_ccr_in", "信用成本率 (Credit Cost Rate)", "%", fm.get("credit_cost_rate", 0.0), 0.0, S["FMT_PCT2"], str(fm.get("credit_rationale") or "拨备 = IEA × 信用成本率")[:70])
        _add_yr_row("r_tax", "有效所得税率", "%", fm.get("tax_rate", M.get("tax_rate", 0.20)), 0.20, S["FMT_PCT2"], "所得税 = MAX(0, EBT) × 税率")
        if refs["use_explicit_min"]:
            _add_yr_row("r_minp_in", "少数股东损益", unit, fm["minority_profit"], 0.0, S["FMT_NUM"], "显式少数股东损益")
        else:
            _add_yr_row("r_minpct_in", "少数股东损益占比", "%", fm.get("minority_profit_pct", 0.0), 0.0, S["FMT_PCT2"], "少数股东损益 = 净利润 × 占比")
        _add_yr_row("r_pref", "优先股/永续债股息", unit, fm.get("preferred_dividends", 0.0), 0.0, S["FMT_NUM"], "归属于其他权益工具持有者")
    else:
        _add_yr_row("r_roe_in", "预测 ROE (归母净利/期初BV)", "%", fm["roe"], 0.10, S["FMT_PCT2"], fmt_rationale(fm, 70))
        if refs["has_explicit_rev"]:
            _add_yr_row("r_rev_in", "营业收入 (参考预测)", unit, fm["revenue"], 0.0, S["FMT_NUM"], "显式营收参考序列")

    _add_yr_row("r_pay", "普通股现金分红率 (Payout Ratio)", "%", fm.get("payout_ratio", 0.30), 0.30, S["FMT_PCT2"], "Div = MAX(0, 归母净利) × 分红率")
    if not refs["has_explicit_term_payout"]:
        last_pay_col = get_column_letter(2 + H)
        _cell_set(ws, refs["r_tpay"], 2, f"={last_pay_col}{refs['r_pay']}", S["f_calc"], S["al_r"], S["FMT_PCT2"])
    oci_cfg = fm.get("oci_changes", 0.0) if has_split_eq else fm.get("other_equity_changes", 0.0)
    cap_inj_cfg = fm.get("capital_injection_buyback", 0.0) if has_split_eq else 0.0
    _add_yr_row("r_oci", "其他综合收益变动 (OCI Changes)", unit, oci_cfg, 0.0, S["FMT_NUM"], "Clean-Surplus OCI 项（兼容旧 other_equity_changes）")
    _add_yr_row("r_capinj", "资本注入 / 股份回购 (Cap Inj / Buyback)", unit, cap_inj_cfg, 0.0, S["FMT_NUM"], "正=增资/负=回购；调期末 BV 与股东净CF，不污染 RI")

    # 资本充足与逻辑依据备注
    cap_notes = [
        ("核心逻辑依据 (Rationale)", fmt_rationale(fm, 200)),
        ("资本充足 / 拨备约束说明", str(fm.get("capital_adequacy_note") or fm.get("credit_rationale") or "")),
    ]
    if any(v for _, v in cap_notes):
        r += 1
        ws.cell(r, 1, "三、关键建模依据与资本充足约束说明").font = S["f_sec"]
        r += 1
        for k_lbl, txt in cap_notes:
            if not txt:
                continue
            ws.cell(r, 1, k_lbl).font = S["f_sub"]
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=max(5, 3 + H))
            ws.cell(r, 2, txt).font = S["f_note"]
            style_row(ws, S, r, max(5, 3 + H), height=28)
            r += 1

    set_widths(ws, [30, 14] + [14] * max(3, H) + [34])
    return refs


def _ri_build_drivers_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    fm = M["financials_model"]
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    H = len(years)
    mode = ass["mode"]

    banner(
        ws,
        S,
        H + 3,
        f"{name}（{code}）· 金融核心盈利驱动与 ROE 推演",
        f"模式：{mode} ｜ 单位：{unit} ｜ 绿=引用 Assumptions/权益表，黑=同表活公式",
    )

    refs: Dict[str, Any] = {"year_to_col": {years[t]: get_column_letter(3 + t) for t in range(H)}}
    r = 4
    ws.cell(r, 1, f"一、金融盈利核心驱动表（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["核心利润科目", "单位"] + [f"{y}E" for y in years] + ["公式 / 口径说明"])
    r += 1

    if mode == "bottom_up":
        # 生息资产 / NIM / NII / 非息 / 营收
        for key, lbl, u_s, a_key, fmt, desc in (
            ("r_iea", "生息资产 (IEA)", unit, "r_iea", S["FMT_NUM"], "引用 Assumptions"),
            ("r_nim", "净息差 (NIM)", "%", "r_nim", S["FMT_PCT2"], "引用 Assumptions"),
        ):
            refs[key] = r
            ws.cell(r, 1, lbl).font = S["f_sub"]
            _cell_set(ws, r, 2, u_s, S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass[a_key]}", S["f_link"], S["al_r"], fmt)
            ws.cell(r, 3 + H, desc).font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        refs["r_nii"] = r
        ws.cell(r, 1, "净利息收入 (NII)").font = S["f_calc_b"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"={cl}{refs['r_iea']}*{cl}{refs['r_nim']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：生息资产 × NIM").font = S["f_note"]
        style_row(ws, S, r, 3 + H, fill_key="fill_zebra")
        r += 1

        refs["r_nonint"] = r
        ws.cell(r, 1, "非息收入").font = S["f_sub"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass['r_nonint']}", S["f_link"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "引用 Assumptions").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_rev"] = r
        ws.cell(r, 1, "营业收入合计 (Total Revenue)").font = S["f_calc_b"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"={cl}{refs['r_nii']}+{cl}{refs['r_nonint']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：NII + 非息收入").font = S["f_note"]
        style_row(ws, S, r, 3 + H, fill_key="fill_key")
        r += 1

        refs["r_yoy"] = r
        ws.cell(r, 1, "营业收入同比增速 (YoY)").font = S["f_note"]
        _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            if t == 0:
                expr = f"=IF(Assumptions!$B${ass['r_base_rev']}>0,{cl}{refs['r_rev']}/Assumptions!$B${ass['r_base_rev']}-1,0)"
            else:
                pl = get_column_letter(2 + t)
                expr = f"=IF({pl}{refs['r_rev']}>0,{cl}{refs['r_rev']}/{pl}{refs['r_rev']}-1,0)"
            _cell_set(ws, r, 3 + t, expr, S["f_calc"], S["al_r"], S["FMT_PCT"])
        ws.cell(r, 3 + H, "同比变化").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        # 营业费用与成本收入比
        if ass["use_explicit_opex"]:
            refs["r_opex"] = r
            ws.cell(r, 1, "营业费用 (OpEx)").font = S["f_sub"]
            _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass['r_opex_in']}", S["f_link"], S["al_r"], S["FMT_NUM"])
            ws.cell(r, 3 + H, "引用显式费用").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

            refs["r_cir"] = r
            ws.cell(r, 1, "成本收入比 (CIR)").font = S["f_note"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=IF({cl}{refs['r_rev']}<>0,{cl}{refs['r_opex']}/{cl}{refs['r_rev']},0)", S["f_calc"], S["al_r"], S["FMT_PCT2"])
            ws.cell(r, 3 + H, "公式：营业费用 / 营收").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1
        else:
            refs["r_cir"] = r
            ws.cell(r, 1, "成本收入比 (CIR)").font = S["f_sub"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass['r_cir_in']}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            ws.cell(r, 3 + H, "引用 Assumptions").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

            refs["r_opex"] = r
            ws.cell(r, 1, "营业费用 (OpEx)").font = S["f_calc"]
            _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"={cl}{refs['r_rev']}*{cl}{refs['r_cir']}", S["f_calc"], S["al_r"], S["FMT_NUM"])
            ws.cell(r, 3 + H, "公式：营收 × 成本收入比").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        refs["r_ppop"] = r
        ws.cell(r, 1, "拨备前利润 (PPOP)").font = S["f_calc_b"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"={cl}{refs['r_rev']}-{cl}{refs['r_opex']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：营业收入 − 营业费用").font = S["f_note"]
        style_row(ws, S, r, 3 + H, fill_key="fill_zebra")
        r += 1

        # 信用成本与拨备
        if ass["use_explicit_prov"]:
            refs["r_prov"] = r
            ws.cell(r, 1, "信用减值损失 / 拨备").font = S["f_sub"]
            _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass['r_prov_in']}", S["f_link"], S["al_r"], S["FMT_NUM"])
            ws.cell(r, 3 + H, "引用显式拨备").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

            refs["r_ccr"] = r
            ws.cell(r, 1, "信用成本率 (CCR)").font = S["f_note"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=IF({cl}{refs['r_iea']}<>0,{cl}{refs['r_prov']}/{cl}{refs['r_iea']},0)", S["f_calc"], S["al_r"], S["FMT_PCT2"])
            ws.cell(r, 3 + H, "公式：拨备 / 生息资产").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1
        else:
            refs["r_ccr"] = r
            ws.cell(r, 1, "信用成本率 (CCR)").font = S["f_sub"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass['r_ccr_in']}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            ws.cell(r, 3 + H, "引用 Assumptions").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

            refs["r_prov"] = r
            ws.cell(r, 1, "信用减值损失 / 拨备").font = S["f_calc"]
            _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
            for t in range(H):
                cl = get_column_letter(3 + t)
                _cell_set(ws, r, 3 + t, f"={cl}{refs['r_iea']}*{cl}{refs['r_ccr']}", S["f_calc"], S["al_r"], S["FMT_NUM"])
            ws.cell(r, 3 + H, "公式：生息资产 × 信用成本率").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        refs["r_ebt"] = r
        ws.cell(r, 1, "税前利润 (EBT)").font = S["f_calc_b"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"={cl}{refs['r_ppop']}-{cl}{refs['r_prov']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：PPOP − 拨备").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_tax_amt"] = r
        ws.cell(r, 1, "所得税费用").font = S["f_calc"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"=MAX(0,{cl}{refs['r_ebt']})*Assumptions!{cl}{ass['r_tax']}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：MAX(0, EBT) × 税率").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_ni"] = r
        ws.cell(r, 1, "净利润 (Net Income)").font = S["f_calc_b"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"={cl}{refs['r_ebt']}-{cl}{refs['r_tax_amt']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：EBT − 所得税").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_minp"] = r
        ws.cell(r, 1, "减：少数股东损益").font = S["f_calc"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            if ass["use_explicit_min"]:
                expr = f"=Assumptions!{cl}{ass['r_minp_in']}"
                fnt = S["f_link"]
            else:
                expr = f"={cl}{refs['r_ni']}*Assumptions!{cl}{ass['r_minpct_in']}"
                fnt = S["f_calc"]
            _cell_set(ws, r, 3 + t, expr, fnt, S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "少数股东损益").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_pref"] = r
        ws.cell(r, 1, "减：优先股/永续债股息").font = S["f_sub"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"=Assumptions!{cl}{ass['r_pref']}", S["f_link"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "归属于其他权益工具").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_ani"] = r
        ws.cell(r, 1, "归母普通股净利润 (Attr NI)").font = S["f_calc_b"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws, r, 3 + t, f"={cl}{refs['r_ni']}-{cl}{refs['r_minp']}-{cl}{refs['r_pref']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "公式：净利润 − 少数股东 − 优先股息").font = S["f_note"]
        style_row(ws, S, r, 3 + H, border_key="b_tot", fill_key="fill_key")
        r += 1

        # 预留一行 ROE（稍后链接至 权益与剩余收益，避免循环引用）
        refs["r_roe_disp"] = r
        ws.cell(r, 1, "隐含净资产收益率 (ROE)").font = S["f_link_b"]
        _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
        ws.cell(r, 3 + H, "引用 权益与剩余收益 表计算结果").font = S["f_note"]
        style_row(ws, S, r, 3 + H, fill_key="fill_zebra")
        r += 1
    else:
        # explicit_roe 模式：本表引用 Assumptions 与 权益与剩余收益（无循环）
        for key, lbl, u_s, fmt, desc in (
            ("r_roe_disp", "显式预测 ROE", "%", S["FMT_PCT2"], "引用 Assumptions"),
            ("r_rev", "参考营业收入", unit, S["FMT_NUM"], "显式输入或等于归母净利"),
            ("r_ani", "归母普通股净利润 (Attr NI)", unit, S["FMT_NUM"], "引用 权益与剩余收益 (= 期初BV × ROE)"),
        ):
            refs[key] = r
            ws.cell(r, 1, lbl).font = S["f_calc_b"] if key == "r_ani" else S["f_sub"]
            _cell_set(ws, r, 2, u_s, S["f_note"], S["al_c"])
            ws.cell(r, 3 + H, desc).font = S["f_note"]
            style_row(ws, S, r, 3 + H, fill_key="fill_key" if key == "r_ani" else None)
            r += 1

    # 同业对标 / 行业锚点（可选）
    peers = fm.get("peer_benchmarks") or fm.get("industry_anchors") or []
    if isinstance(peers, list) and peers:
        r += 1
        ws.cell(r, 1, "二、同业估值与 ROE 锚定参考").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["可比公司/锚点", "ROE(%)", "P/B(x)", "股息率(%)", "说明/来源"])
        r += 1
        for p in peers:
            if isinstance(p, dict):
                ws.cell(r, 1, str(p.get("name") or p.get("item") or "")).font = S["f_sub"]
                for ci, k, fm_s in ((2, "roe", S["FMT_PCT2"]), (3, "pb", S["FMT_MULT"]), (4, "dividend_yield", S["FMT_PCT2"])):
                    v = p.get(k)
                    if isinstance(v, (int, float)):
                        _cell_set(ws, r, ci, float(v), S["f_in"], S["al_r"], fm_s)
                    else:
                        _cell_set(ws, r, ci, "—", S["f_note"], S["al_c"])
                ws.cell(r, 5, str(p.get("note") or p.get("source") or fmt_source_ids(p))[:80]).font = S["f_note"]
            else:
                ws.cell(r, 1, str(p)).font = S["f_calc"]
            style_row(ws, S, r, 5)
            r += 1

    set_widths(ws, [30, 10] + [14] * H + [34])
    return refs


def _ri_build_equity_sheet(
    ws,
    ws_drv,
    ws_ass,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
    drv: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    H = len(years)
    mode = ass["mode"]
    sum_col = 3 + H
    sum_l = get_column_letter(sum_col)
    last_l = get_column_letter(2 + H)
    drv_q = qsh("金融核心驱动与ROE")

    banner(
        ws,
        S,
        H + 4,
        f"{name}（{code}）· Clean-Surplus 权益滚动、剩余收益 (RI) 与 DDM 折现表",
        f"单位：{unit} ｜ 恒等式：期末BV = 期初BV + 归母净利 − 分红 + OCI + 资本注入/回购 ｜ 股东净CF = 分红 − 资本注入 ｜ 折现率：re",
    )

    refs: Dict[str, Any] = {
        "year_to_col": {years[t]: get_column_letter(3 + t) for t in range(H)},
        "sum_col": sum_col,
        "sum_col_l": sum_l,
        "last_col_l": last_l,
    }

    r = 4
    ws.cell(r, 1, f"一、Clean-Surplus 净资产滚动表（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["权益与剩余收益科目", "单位"] + [f"{y}E" for y in years] + ["显式期合计", "公式说明"])
    r += 1

    # 预先分配行号，确保零引用偏差
    r_obv = r
    r_ani = r + 1
    r_pay = r + 2
    r_div = r + 3
    r_oci = r + 4
    r_capinj = r + 5
    r_nshcf = r + 6
    r_cbv = r + 7
    r_roe = r + 8
    r_lev = r + 9
    r_eps = r + 10
    r_bvps = r + 11
    r_pe = r + 12
    r_pb = r + 13
    r_eqc = r + 15
    r_ri = r + 16
    r_dt = r + 17
    r_df = r + 18
    r_pvri = r + 19
    r_pvdiv = r + 20

    refs.update({
        "r_obv": r_obv, "r_ani": r_ani, "r_pay": r_pay, "r_div": r_div,
        "r_oci": r_oci, "r_capinj": r_capinj, "r_nshcf": r_nshcf,
        "r_cbv": r_cbv, "r_roe": r_roe, "r_lev": r_lev,
        "r_eps": r_eps, "r_bvps": r_bvps, "r_pe": r_pe, "r_pb": r_pb,
        "r_eqc": r_eqc, "r_ri": r_ri, "r_dt": r_dt, "r_df": r_df, "r_pvri": r_pvri, "r_pvdiv": r_pvdiv,
    })

    # 行标题与单位
    row_meta = [
        (r_obv, "期初归母净资产 (Opening BV)", unit, "首年引 BV0，次年起引上年末 BV", "f_sub", None, "b_grid"),
        (r_ani, "归母普通股净利润 (Attr NI)", unit, "引自驱动表或 = 期初BV × ROE", "f_calc_b", "fill_zebra", "b_grid"),
        (r_pay, "现金分红率 (Payout Ratio)", "%", "引用 Assumptions", "f_sub", None, "b_grid"),
        (r_div, "普通股现金分红 (Dividends)", unit, "公式：MAX(0, 归母净利) × 分红率", "f_calc", None, "b_grid"),
        (r_oci, "其他综合收益变动 (OCI Changes)", unit, "引用 Assumptions（Clean-Surplus）", "f_sub", None, "b_grid"),
        (r_capinj, "资本注入 / 股份回购 (Cap Inj / Buyback)", unit, "引用 Assumptions（不污染 RI）", "f_sub", None, "b_grid"),
        (r_nshcf, "股东净现金流 (Div − Cap Inj)", unit, "公式：分红 − 资本注入/回购（供 DDM 折现）", "f_calc_b", None, "b_grid"),
        (r_cbv, "期末归母净资产 (Closing BV)", unit, "公式：期初BV + 归母净利 − 分红 + OCI + 资本注入", "f_calc_b", "fill_key", "b_tot"),
        (r_roe, "净资产收益率 (ROE)", "%", "公式：归母净利 / 期初BV", "f_calc_b", None, "b_grid"),
        (r_lev, "隐含财务杠杆 (Implied Leverage = IEA/BV)", "x", "公式：生息资产 / 期末BV（银行资本充足监控）", "f_calc", None, "b_grid"),
        (r_eps, "每股收益 (EPS, 汇报币种)", "元/股", "公式：归母净利 / 总股本", "f_calc", None, "b_grid"),
        (r_bvps, "每股净资产 (BVPS, 汇报币种)", "元/股", "公式：期末BV / 总股本", "f_calc", None, "b_grid"),
        (r_pe, "现价隐含市盈率 (P/E)", "x", "公式：现价(汇报币) / EPS", "f_note", None, "b_grid"),
        (r_pb, "现价隐含市净率 (P/B)", "x", "公式：现价(汇报币) / BVPS", "f_note", None, "b_grid"),
    ]
    for rr, lbl, u_s, desc, fk, fill_k, bdr_k in row_meta:
        ws.cell(rr, 1, lbl).font = S[fk]
        _cell_set(ws, rr, 2, u_s, S["f_note"], S["al_c"])
        ws.cell(rr, sum_col + 1, desc).font = S["f_note"]
        style_row(ws, S, rr, sum_col + 1, border_key=bdr_k, fill_key=fill_k)

    for t in range(H):
        ci = 3 + t
        cl = get_column_letter(ci)
        pl = get_column_letter(ci - 1)
        _cell_set(ws, r_obv, ci, f"=Assumptions!$B${ass['r_obv']}" if t == 0 else f"={pl}{r_cbv}", S["f_link"] if t == 0 else S["f_calc"], S["al_r"], S["FMT_NUM"])
        if mode == "bottom_up":
            _cell_set(ws, r_ani, ci, f"={drv_q}!{cl}{drv['r_ani']}", S["f_link_b"], S["al_r"], S["FMT_NUM"])
        else:
            _cell_set(ws, r_ani, ci, f"={cl}{r_obv}*Assumptions!{cl}{ass['r_roe_in']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_pay, ci, f"=Assumptions!{cl}{ass['r_pay']}", S["f_link"], S["al_r"], S["FMT_PCT2"])
        _cell_set(ws, r_div, ci, f"=MAX(0,{cl}{r_ani})*{cl}{r_pay}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_oci, ci, f"=Assumptions!{cl}{ass['r_oci']}", S["f_link"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_capinj, ci, f"=Assumptions!{cl}{ass['r_capinj']}", S["f_link"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_nshcf, ci, f"={cl}{r_div}-{cl}{r_capinj}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_cbv, ci, f"={cl}{r_obv}+{cl}{r_ani}-{cl}{r_div}+{cl}{r_oci}+{cl}{r_capinj}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_roe, ci, f"=IF({cl}{r_obv}>0,{cl}{r_ani}/{cl}{r_obv},0)", S["f_calc_b"], S["al_r"], S["FMT_PCT2"])
        if mode == "bottom_up":
            _cell_set(ws, r_lev, ci, f"=IF({cl}{r_cbv}>0,{drv_q}!{cl}{drv['r_iea']}/{cl}{r_cbv},0)", S["f_calc"], S["al_r"], S["FMT_MULT"])
        else:
            _cell_set(ws, r_lev, ci, "—", S["f_note"], S["al_c"])
        _cell_set(ws, r_eps, ci, f"={cl}{r_ani}/Assumptions!$B${ass['r_shares']}", S["f_calc"], S["al_r"], S["FMT_NUM4"])
        _cell_set(ws, r_bvps, ci, f"={cl}{r_cbv}/Assumptions!$B${ass['r_shares']}", S["f_calc"], S["al_r"], S["FMT_NUM4"])
        _cell_set(ws, r_pe, ci, f"=IF({cl}{r_eps}>0,(Assumptions!$B${ass['r_px']}*Assumptions!$B${ass['r_fx']})/{cl}{r_eps},0)", S["f_note"], S["al_r"], S["FMT_MULT"])
        _cell_set(ws, r_pb, ci, f"=IF({cl}{r_bvps}>0,(Assumptions!$B${ass['r_px']}*Assumptions!$B${ass['r_fx']})/{cl}{r_bvps},0)", S["f_note"], S["al_r"], S["FMT_MULT"])

    _cell_set(ws, r_ani, sum_col, f"=SUM(C{r_ani}:{last_l}{r_ani})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_div, sum_col, f"=SUM(C{r_div}:{last_l}{r_div})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_nshcf, sum_col, f"=SUM(C{r_nshcf}:{last_l}{r_nshcf})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    # 二、剩余收益与折现区
    ws.cell(r_eqc - 1, 1, "二、剩余收益 (Residual Income) 与股东净现金流折现表（以股权成本 re 折现）").font = S["f_sec"]
    ri_meta = [
        (r_eqc, "股权资本成本 (re × 期初BV)", unit, "公式：re × 期初BV", "f_calc", None, "b_grid"),
        (r_ri, "剩余收益 (RI = 归母净利 − re×期初BV)", unit, "超额股东价值创造（不受增资/回购污染）", "f_calc_b", "fill_zebra", "b_grid"),
        (r_dt, "折现期数 (t)", "年", "支持基期过渡年开关", "f_note", None, "b_grid"),
        (r_df, "折现因子 (1 / (1+re)^t)", "系数", "t=0 时不折现（0）", "f_calc", None, "b_grid"),
        (r_pvri, "剩余收益折现现值 PV(RI)", unit, "公式：RI × 折现因子", "f_calc_b", "fill_key", "b_tot"),
        (r_pvdiv, "股东净现金流折现现值 PV(Div − CapInj)", unit, "公式：股东净CF × 折现因子", "f_calc_b", "fill_key", "b_tot"),
    ]
    for rr, lbl, u_s, desc, fk, fill_k, bdr_k in ri_meta:
        ws.cell(rr, 1, lbl).font = S[fk]
        _cell_set(ws, rr, 2, u_s, S["f_note"], S["al_c"])
        ws.cell(rr, sum_col + 1, desc).font = S["f_note"]
        style_row(ws, S, rr, sum_col + 1, border_key=bdr_k, fill_key=fill_k)

    for t in range(H):
        ci = 3 + t
        cl = get_column_letter(ci)
        _cell_set(ws, r_eqc, ci, f"=Assumptions!$B${ass['r_re']}*{cl}{r_obv}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_ri, ci, f"={cl}{r_ani}-{cl}{r_eqc}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        dt_expr = f"=IF(Assumptions!$B${ass['r_trans']}=1,{0 if t == 0 else t},{t + 1})"
        _cell_set(ws, r_dt, ci, dt_expr, S["f_note"], S["al_r"], "0")
        _cell_set(ws, r_df, ci, f"=IF({cl}{r_dt}>0,1/((1+Assumptions!$B${ass['r_re']})^{cl}{r_dt}),0)", S["f_calc"], S["al_r"], S["FMT_NUM4"])
        _cell_set(ws, r_pvri, ci, f"={cl}{r_ri}*{cl}{r_df}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_pvdiv, ci, f"={cl}{r_nshcf}*{cl}{r_df}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    _cell_set(ws, r_ri, sum_col, f"=SUM(C{r_ri}:{last_l}{r_ri})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_pvri, sum_col, f"=SUM(C{r_pvri}:{last_l}{r_pvri})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_pvdiv, sum_col, f"=SUM(C{r_pvdiv}:{last_l}{r_pvdiv})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    # 回填 金融核心驱动与ROE 的 ROE/explicit_roe 引用（严格无循环）
    eq_q = qsh("权益与剩余收益")
    if mode == "bottom_up":
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws_drv, drv["r_roe_disp"], 3 + t, f"={eq_q}!{cl}{r_roe}", S["f_link_b"], S["al_r"], S["FMT_PCT2"])
    else:
        for t in range(H):
            cl = get_column_letter(3 + t)
            _cell_set(ws_drv, drv["r_roe_disp"], 3 + t, f"=Assumptions!{cl}{ass['r_roe_in']}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            if ass["has_explicit_rev"]:
                _cell_set(ws_drv, drv["r_rev"], 3 + t, f"=Assumptions!{cl}{ass['r_rev_in']}", S["f_link"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws_drv, drv["r_rev"], 3 + t, f"={eq_q}!{cl}{r_ani}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws_drv, drv["r_ani"], 3 + t, f"={eq_q}!{cl}{r_ani}", S["f_link_b"], S["al_r"], S["FMT_NUM"])

    # 若 model.json 未显式指定 terminal_roe，则回填 Assumptions 中 terminal_roe 链接至预测末年 ROE（无循环）
    if not ass["has_explicit_term_roe"]:
        _cell_set(ws_ass, ass["r_troe"], 2, f"={eq_q}!{last_l}{r_roe}", S["f_link"], S["al_r"], S["FMT_PCT2"])

    set_widths(ws, [34, 10] + [14] * H + [15, 34])
    return refs


def _ri_build_valuation_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    H: int,
    ass: Dict[str, Any],
    eq: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    ccy = M.get("currency", "CNY")
    p_ccy = M.get("price_currency", ccy)
    eq_q = qsh("权益与剩余收益")
    ndisc_expr = f"IF(Assumptions!$B${ass['r_trans']}=1,{H - 1},{H})"

    cov_status = ass["coverage_status"]
    sub_sector = ass["sub_sector"]
    banner(
        ws,
        S,
        5,
        f"{name}（{code}）· 金融双方法估值汇总（RI-PGM + 退出 P/B & DDM）",
        f"子行业：{sub_sector}（覆盖状态：{cov_status}） ｜ 单位：{unit} ｜ 汇报币种：{ccy} / 交易币种：{p_ccy} ｜ 折现率：股权成本 re",
    )

    refs: Dict[str, Any] = {}
    r = 4
    if cov_status == "limited":
        r = _write_coverage_alert_row(
            ws, S, r, 5, cov_status,
            f"sub_sector={sub_sector} 当前基于银行 IEA/NIM 骨架，保险（NBV/EV/CSM）与券商（ADT/两融/自营）尚未建专属子模型，严禁输出高置信度评级。",
        )
        r += 1
    ws.cell(r, 1, "一、剩余收益永续法 (RI-PGM) 与退出 P/B + DDM 双方法估值桥接").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["估值桥接科目", "方法1: RI-PGM", "方法2: 退出P/B+DDM", "基准均值", "说明"])
    r += 1

    r_bva, r_pvri, r_pvdiv, r_cbvn = r, r + 1, r + 2, r + 3
    r_tv, r_pvtv, r_eqv, r_tvsh = r + 4, r + 5, r + 6, r + 7
    r_vrep, r_vps, r_cur, r_dev = r + 8, r + 9, r + 10, r + 11

    refs.update({
        "r_bva": r_bva, "r_pvri": r_pvri, "r_pvdiv": r_pvdiv, "r_cbvn": r_cbvn,
        "r_tv": r_tv, "r_pvtv": r_pvtv, "r_eqv": r_eqv, "r_tvsh": r_tvsh,
        "r_vrep": r_vrep, "r_vps": r_vps, "r_cur": r_cur, "r_dev": r_dev,
    })

    rows_spec = [
        (r_bva, f"估值锚点净资产 (BV Anchor, {unit})", f"=IF(Assumptions!$B${ass['r_trans']}=1,{eq_q}!C{eq['r_cbv']},Assumptions!$B${ass['r_obv']})", "—", "—", S["FMT_NUM"], "过渡年用首年末BV，否则用BV0", None, "b_grid"),
        (r_pvri, f"显式期剩余收益现值 ΣPV(RI) ({unit})", f"={eq_q}!{eq['sum_col_l']}{eq['r_pvri']}", "—", "—", S["FMT_NUM"], "显式期超额收益折现合计", None, "b_grid"),
        (r_pvdiv, f"显式期分红现值 ΣPV(Div) ({unit})", "—", f"={eq_q}!{eq['sum_col_l']}{eq['r_pvdiv']}", "—", S["FMT_NUM"], "显式期分红折现合计", None, "b_grid"),
        (r_cbvn, f"终年期末归母净资产 BV_N ({unit})", f"={eq_q}!{eq['last_col_l']}{eq['r_cbv']}", f"={eq_q}!{eq['last_col_l']}{eq['r_cbv']}", "—", S["FMT_NUM"], "预测期末净资产基数", None, "b_grid"),
        (r_tv, f"永续 / 退出终值 ({unit})", f"=B{r_cbvn}*(Assumptions!$B${ass['r_troe']}-Assumptions!$B${ass['r_re']})/(Assumptions!$B${ass['r_re']}-Assumptions!$B${ass['r_tg']})", f"=C{r_cbvn}*Assumptions!$B${ass['r_epb']}", "—", S["FMT_NUM"], "RI: BV_N*(ROE_T-re)/(re-g) ｜ PB: BV_N*ExitPB", None, "b_grid"),
        (r_pvtv, f"终值折现现值 PV(TV) ({unit})", f"=B{r_tv}/((1+Assumptions!$B${ass['r_re']})^{ndisc_expr})", f"=C{r_tv}/((1+Assumptions!$B${ass['r_re']})^{ndisc_expr})", "—", S["FMT_NUM"], "按有效折现期数折现至当前", None, "b_grid"),
        (r_eqv, f"归母股权总价值 ({unit})", f"=B{r_bva}+B{r_pvri}+B{r_pvtv}", f"=C{r_pvdiv}+C{r_pvtv}", f"=AVERAGE(B{r_eqv}:C{r_eqv})", S["FMT_NUM"], "金融股直接得出股权价值（无需减净债）", "fill_zebra", "b_tot"),
        (r_tvsh, "终值现值占股权价值比例 (%)", f"=IF(B{r_eqv}<>0,B{r_pvtv}/B{r_eqv},0)", f"=IF(C{r_eqv}<>0,C{r_pvtv}/C{r_eqv},0)", f"=AVERAGE(B{r_tvsh}:C{r_tvsh})", S["FMT_PCT"], ">65% 需重点核验终值 ROE 与 re", None, "b_grid"),
        (r_vrep, f"每股价值 ({ccy})", f"=B{r_eqv}/Assumptions!$B${ass['r_shares']}", f"=C{r_eqv}/Assumptions!$B${ass['r_shares']}", f"=AVERAGE(B{r_vrep}:C{r_vrep})", S["FMT_PX"], "汇报币种每股内在价值", None, "b_grid"),
        (r_vps, f"每股理论价值 ({p_ccy})", f"=B{r_vrep}/Assumptions!$B${ass['r_fx']}", f"=C{r_vrep}/Assumptions!$B${ass['r_fx']}", f"=AVERAGE(B{r_vps}:C{r_vps})", S["FMT_PX"], "交易币种每股内在价值（核心估值锚）", "fill_key", "b_tot"),
        (r_cur, f"当前收盘价 ({p_ccy})", f"=Assumptions!$B${ass['r_px']}", f"=Assumptions!$B${ass['r_px']}", f"=Assumptions!$B${ass['r_px']}", S["FMT_PX"], M.get("price_date", "最新收盘"), None, "b_grid"),
        (r_dev, "现价偏离度 (%)", f"=IF(B{r_vps}>0,(B{r_cur}-B{r_vps})/B{r_vps},0)", f"=IF(C{r_vps}>0,(C{r_cur}-C{r_vps})/C{r_vps},0)", f"=IF(D{r_vps}>0,(D{r_cur}-D{r_vps})/D{r_vps},0)", S["FMT_DIFF"], "负值=低估，正值=高估", "fill_key", "b_tot"),
    ]
    for rr, lbl, fb, fc, fd, fmt, desc, fill_k, bdr_k in rows_spec:
        is_key = rr in (r_eqv, r_vps, r_dev)
        ws.cell(rr, 1, lbl).font = S["f_calc_b"] if is_key else S["f_sub"]
        for ci, ex in ((2, fb), (3, fc), (4, fd)):
            if ex == "—":
                _cell_set(ws, rr, ci, "—", S["f_note"], S["al_c"])
            else:
                is_lnk = "!" in ex and not any(op in ex for op in ("+", "-", "*", "/"))
                fnt = (S["f_link_b"] if is_key else S["f_link"]) if is_lnk else (S["f_calc_b"] if is_key else S["f_calc"])
                _cell_set(ws, rr, ci, ex, fnt, S["al_r"], fmt)
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, border_key=bdr_k, fill_key=fill_k, height=22 if is_key else 20)

    # 二、Warranted P/B 理论校验与现价隐含预期
    r = r_dev + 2
    ws.cell(r, 1, "二、Warranted P/B 理论校验与现价隐含预期（Reverse Implied）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["逆向校验指标", "隐含值 / 理论值", "模型基准值", "偏差 / 利差", "说明"])
    r += 1

    r_wpb = r
    r_sust_g = r + 1
    r_tlev = r + 2 if ass["mode"] == "bottom_up" else None
    off = 3 if ass["mode"] == "bottom_up" else 2
    r_mc = r + off
    r_ipb = r + off + 1
    r_iroe = r + off + 2
    r_itroe = r + off + 3
    r_iepb = r + off + 4
    r_ire = r + off + 5
    refs.update({
        "r_wpb": r_wpb, "r_sust_g": r_sust_g, "r_tlev": r_tlev,
        "r_mc": r_mc, "r_ipb": r_ipb, "r_iroe": r_iroe, "r_itroe": r_itroe, "r_iepb": r_iepb, "r_ire": r_ire,
    })

    rev_imp = R.get("reverse_implied") or {}
    imp_re_val = rev_imp.get("implied_re")

    chk_rows = [
        (r_wpb, "理论 Warranted P/B vs 退出 P/B（溢折价%）", f"=(Assumptions!$B${ass['r_troe']}-Assumptions!$B${ass['r_tg']})/(Assumptions!$B${ass['r_re']}-Assumptions!$B${ass['r_tg']})", f"=Assumptions!$B${ass['r_epb']}", f"=IF(ABS(B{r_wpb})>0.000001,C{r_wpb}/B{r_wpb}-1,0)", S["FMT_MULT"], S["FMT_DIFF"], "右列=退出P/B相对理论P/B溢折价（|偏离|>20% 需核验）"),
        (r_sust_g, "可持续增长约束校验 (Terminal g vs 上限)", f"=Assumptions!$B${ass['r_tg']}", f"=Assumptions!$B${ass['r_maxg']}", f'=IF(B{r_sust_g}<=C{r_sust_g}+0.000001,"PASS ✓","FAIL 超限!")', S["FMT_PCT2"], None, "须满足 g ≤ 终值ROE × (1 − 终值分红率)"),
    ]
    if r_tlev is not None:
        chk_rows.append(
            (r_tlev, "终年隐含财务杠杆 (IEA / Closing BV)", f"={eq_q}!{eq['last_col_l']}{eq['r_lev']}", f"={eq_q}!C{eq['r_lev']}", f"=B{r_tlev}-C{r_tlev}", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "左=终年隐含杠杆，中=首年隐含杠杆，右=变化")
        )
    chk_rows.extend([
        (r_mc, f"现价对应市值 ({unit})", f"=Assumptions!$B${ass['r_px']}*Assumptions!$B${ass['r_fx']}*Assumptions!$B${ass['r_shares']}", f"=D{r_eqv}", f"=IF(C{r_mc}>0,B{r_mc}/C{r_mc}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "现价总市值 vs 模型均值股权价值"),
        (r_ipb, "现价隐含市净率 (Implied P/B vs BV0)", f"=IF(Assumptions!$B${ass['r_obv']}>0,B{r_mc}/Assumptions!$B${ass['r_obv']},0)", f"=B{r_wpb}", f"=B{r_ipb}-C{r_ipb}", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "现价 P/B 低于理论 P/B 代表低估"),
        (r_iroe, "现价隐含永续 ROE (Gordon)", f"=B{r_ipb}*(Assumptions!$B${ass['r_re']}-Assumptions!$B${ass['r_tg']})+Assumptions!$B${ass['r_tg']}", f"=Assumptions!$B${ass['r_troe']}", f"=B{r_iroe}-C{r_iroe}", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "P/B*(re-g)+g 反推市场隐含 ROE"),
        (r_itroe, "现价隐含终值 ROE (RI-PGM 反推)", f"=IF(B{r_cbvn}>0,Assumptions!$B${ass['r_re']}+((B{r_mc}-B{r_bva}-B{r_pvri})*((1+Assumptions!$B${ass['r_re']})^{ndisc_expr}))*(Assumptions!$B${ass['r_re']}-Assumptions!$B${ass['r_tg']})/B{r_cbvn},0)", f"=Assumptions!$B${ass['r_troe']}", f"=B{r_itroe}-C{r_itroe}", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "隐含终值ROE < 模型终值ROE 代表市场偏悲观"),
        (r_iepb, "现价隐含退出 P/B (DDM 反推)", f"=IF(C{r_cbvn}>0,((B{r_mc}-C{r_pvdiv})*((1+Assumptions!$B${ass['r_re']})^{ndisc_expr}))/C{r_cbvn},0)", f"=Assumptions!$B${ass['r_epb']}", f"=B{r_iepb}-C{r_iepb}", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "反推市场隐含终期退出倍数"),
        (r_ire, "现价隐含股权成本 re [外部反推快照]", imp_re_val if imp_re_val is not None else "N/A", f"=Assumptions!$B${ass['r_re']}", f"=B{r_ire}-C{r_ire}" if imp_re_val is not None else "N/A", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "Python 二分法求解 [外部反推快照]，隐含 re > 模型 re 代表低估"),
    ])
    for rr, lbl, fb, fc, fd, fmt, dfmt, desc in chk_rows:
        ws.cell(rr, 1, lbl).font = S["f_sub"]
        if fb == "N/A":
            _cell_set(ws, rr, 2, "N/A", S["f_note"], S["al_c"])
        elif isinstance(fb, (int, float)):
            _cell_set(ws, rr, 2, float(fb), S["f_in_b"], S["al_r"], fmt)
        else:
            _cell_set(ws, rr, 2, fb, S["f_calc_b"], S["al_r"], fmt)
        _cell_set(ws, rr, 3, fc, S["f_link"] if "!" in str(fc) else S["f_calc"], S["al_r"], fmt)
        if fd == "N/A":
            _cell_set(ws, rr, 4, "N/A", S["f_note"], S["al_c"])
        elif dfmt is None:
            _cell_set(ws, rr, 4, fd, S["f_calc_b"], S["al_c"])
        else:
            _cell_set(ws, rr, 4, fd, S["f_calc_b"], S["al_r"], dfmt)
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, fill_key="fill_zebra" if rr in (r_wpb, r_sust_g) else None)

    next_r = r_ire + 1
    if "r_sec_px" in ass:
        _, dl_rows = _write_dual_listing_on_summary(
            ws, M, S, next_r,
            f"B{r_vrep}", f"C{r_vrep}", f"D{r_vrep}",
            f"Assumptions!$B${ass['r_px']}", f"Assumptions!$B${ass['r_fx']}",
            f"Assumptions!$B${ass['r_sec_px']}", f"Assumptions!$B${ass['r_sec_fx']}",
            "RI-PGM", "退出P/B+DDM",
        )
        refs["dl_rows"] = dl_rows
    else:
        refs["dl_rows"] = None

    set_widths(ws, [34, 18, 18, 16, 40])
    return refs


def _ri_build_sensitivity_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    H: int,
    ass: Dict[str, Any],
    eq: Dict[str, Any],
) -> Dict[str, Optional[str]]:
    fm = M["financials_model"]
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    eq_q = qsh("权益与剩余收益")
    sens_refs: Dict[str, Optional[str]] = {"pgm_base_cell": None, "em_base_cell": None}

    s_pgm = R["sensitivity_pgm"]
    s_em = R["sensitivity_em"]
    re_axis = s_pgm["wacc_axis"]
    roe_axis = [row["axis_value"] for row in s_pgm["rows"]]
    pb_axis = [row["axis_value"] for row in s_em["rows"]]
    n_re = len(re_axis)
    base_is_trans = ass["base_is_transition"]
    n_disc = (H - 1) if base_is_trans else H

    banner(
        ws,
        S,
        max(6, n_re + 1),
        f"{name}（{code}）· 金融双维度全活公式敏感性分析（{p_ccy}/股）",
        "表1：股权成本 re × 终值 ROE（RI-PGM） ｜ 表2：股权成本 re × 退出 P/B（退出 P/B + DDM） ｜ 100% 活公式",
    )

    bva_expr = f"{eq_q}!$C${eq['r_cbv']}" if base_is_trans else f"Assumptions!$B${ass['r_obv']}"
    cbvn_ref = f"{eq_q}!${eq['last_col_l']}${eq['r_cbv']}"
    sh_ref = f"Assumptions!$B${ass['r_shares']}"
    fx_ref = f"Assumptions!$B${ass['r_fx']}"
    tg_ref = f"Assumptions!$B${ass['r_tg']}"

    # 表 1: re × terminal_roe (RI-PGM)
    r = 4
    ws.cell(r, 1, f"一、RI-PGM 每股价值敏感性：终值 ROE（行） × 股权成本 re（列）（单位：{p_ccy}）").font = S["f_sec"]
    r += 1
    hdr_r1 = r
    _cell_set(ws, hdr_r1, 1, "终值ROE \\ re", S["f_hdr"], S["al_c"]).fill = S["fill_navy"]
    ws.cell(hdr_r1, 1).border = S["b_grid"]
    for j, r_val in enumerate(re_axis):
        c = _cell_set(ws, hdr_r1, 2 + j, r_val, S["f_hdr"], S["al_c"], S["FMT_PCT2"])
        c.fill, c.border = S["fill_navy"], S["b_grid"]
    ws.row_dimensions[hdr_r1].height = 22
    r += 1

    base_re = float(R["wacc"])
    base_troe = float(R["financials"]["terminal_roe"])
    base_epb = float(R["financials"]["exit_pb"])

    for i, troe_v in enumerate(roe_axis):
        rr = r + i
        c_ax = _cell_set(ws, rr, 1, troe_v, S["f_in_b"], S["al_c"], S["FMT_PCT2"])
        c_ax.fill, c_ax.border = S["fill_sub"], S["b_grid"]
        for j, r_val in enumerate(re_axis):
            ci = 2 + j
            col_l = get_column_letter(ci)
            r_cell = f"{col_l}${hdr_r1}"
            ri_terms = []
            for t in range(H):
                dt = (0 if t == 0 else t) if base_is_trans else (t + 1)
                if dt > 0:
                    tcl = get_column_letter(3 + t)
                    ri_terms.append(f"({eq_q}!${tcl}${eq['r_ani']}-{r_cell}*{eq_q}!${tcl}${eq['r_obv']})/((1+{r_cell})^{dt})")
            pv_ri_expr = "+".join(ri_terms) if ri_terms else "0"
            tv_expr = f"({cbvn_ref}*($A{rr}-{r_cell})/({r_cell}-{tg_ref}))/((1+{r_cell})^{n_disc})"
            expr = f'=IF({r_cell}<={tg_ref}+0.000001,"N/A",({bva_expr}+{pv_ri_expr}+{tv_expr})/{sh_ref}/{fx_ref})'
            c = _cell_set(ws, rr, ci, expr, S["f_calc_b"] if (abs(r_val - base_re) < 1e-5 and abs(troe_v - base_troe) < 1e-5) else S["f_calc"], S["al_r"], S["FMT_PX"])
            is_center = abs(r_val - base_re) < 1e-5 and abs(troe_v - base_troe) < 1e-5
            if is_center:
                sens_refs["pgm_base_cell"] = f"{col_l}{rr}"
            c.fill = S["fill_key"] if is_center else (S["fill_zebra"] if i % 2 == 1 else openpyxl.styles.PatternFill(fill_type=None))
            c.border = S["b_base"] if is_center else S["b_grid"]
        ws.row_dimensions[rr].height = 20

    # 表 2: re × exit_pb (退出 P/B + DDM)
    r = r + len(roe_axis) + 2
    ws.cell(r, 1, f"二、退出 P/B + DDM 每股价值敏感性：退出 P/B（行） × 股权成本 re（列）（单位：{p_ccy}）").font = S["f_sec"]
    r += 1
    hdr_r2 = r
    _cell_set(ws, hdr_r2, 1, "退出P/B \\ re", S["f_hdr"], S["al_c"]).fill = S["fill_navy"]
    ws.cell(hdr_r2, 1).border = S["b_grid"]
    for j, r_val in enumerate(re_axis):
        c = _cell_set(ws, hdr_r2, 2 + j, r_val, S["f_hdr"], S["al_c"], S["FMT_PCT2"])
        c.fill, c.border = S["fill_navy"], S["b_grid"]
    ws.row_dimensions[hdr_r2].height = 22
    r += 1

    for i, pb_v in enumerate(pb_axis):
        rr = r + i
        c_ax = _cell_set(ws, rr, 1, pb_v, S["f_in_b"], S["al_c"], S["FMT_MULT"])
        c_ax.fill, c_ax.border = S["fill_sub"], S["b_grid"]
        for j, r_val in enumerate(re_axis):
            ci = 2 + j
            col_l = get_column_letter(ci)
            r_cell = f"{col_l}${hdr_r2}"
            div_terms = []
            for t in range(H):
                dt = (0 if t == 0 else t) if base_is_trans else (t + 1)
                if dt > 0:
                    tcl = get_column_letter(3 + t)
                    div_terms.append(f"{eq_q}!${tcl}${eq['r_nshcf']}/((1+{r_cell})^{dt})")
            pv_div_expr = "+".join(div_terms) if div_terms else "0"
            tv_expr = f"({cbvn_ref}*$A{rr})/((1+{r_cell})^{n_disc})"
            expr = f'=IF({r_cell}<={tg_ref}+0.000001,"N/A",({pv_div_expr}+{tv_expr})/{sh_ref}/{fx_ref})'
            is_center = abs(r_val - base_re) < 1e-5 and abs(pb_v - base_epb) < 1e-4
            if is_center:
                sens_refs["em_base_cell"] = f"{col_l}{rr}"
            c = _cell_set(ws, rr, ci, expr, S["f_calc_b"] if is_center else S["f_calc"], S["al_r"], S["FMT_PX"])
            c.fill = S["fill_key"] if is_center else (S["fill_zebra"] if i % 2 == 1 else openpyxl.styles.PatternFill(fill_type=None))
            c.border = S["b_base"] if is_center else S["b_grid"]
        ws.row_dimensions[rr].height = 20

    set_widths(ws, [16] + [12] * n_re)
    return sens_refs


def _ri_build_scenarios_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    fm = M["financials_model"]
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    H = len(years)
    mode = ass["mode"]
    base_is_trans = ass["base_is_transition"]
    n_disc = (H - 1) if base_is_trans else H
    scens = M.get("scenarios") or []

    banner(
        ws,
        S,
        12,
        f"{name}（{code}）· 金融业务驱动多情景推演与概率加权估值（Scenarios）",
        f"每情景独立按真实驱动（NIM/信用成本/CIR/ROE/分红/re/退出P/B）活公式推演 ｜ 汇总采用 SUMPRODUCT 加权",
    )

    tbl_hdr(
        ws,
        S,
        4,
        [
            "情景名称",
            "概率权重",
            "核心业务驱动假设",
            "股权成本 re",
            "终值 ROE",
            "退出 P/B",
            "终年归母净利",
            "终年期末BV",
            f"RI-PGM ({p_ccy})",
            f"退出P/B+DDM ({p_ccy})",
            f"情景中枢 ({p_ccy})",
            "较现价空间(%)",
        ],
    )

    if not scens:
        ws.cell(5, 1, "未配置 scenarios 情景数组，默认引用基准估值。").font = S["f_note"]
        set_widths(ws, [22, 10, 34, 11, 11, 10, 14, 14, 13, 14, 13, 13])
        return {"wavg_row": None, "wavg_mid_cell": None}

    r_wavg = 5 + len(scens)
    calc_r = r_wavg + 2
    sum_col_s = 3 + H
    sum_l_s = get_column_letter(sum_col_s)
    last_l_s = get_column_letter(2 + H)

    for si, sc in enumerate(scens):
        sum_r = 5 + si
        ov = sc.get("overrides") or {}
        ws.cell(sum_r, 1, sc["name"]).font = S["f_sub"]
        _cell_set(ws, sum_r, 2, float(sc["weight"]), S["f_in"], S["al_r"], S["FMT_PCT"])
        ws.cell(sum_r, 3, str(sc.get("note", ""))[:90]).font = S["f_note"]

        # 情景 re 公式
        if ov.get("re") is not None:
            _cell_set(ws, sum_r, 4, float(ov["re"]), S["f_in"], S["al_r"], S["FMT_PCT2"])
        elif any(k in ov for k in ("rf", "erp", "beta", "size_premium", "specific_premium", "re_add")):
            rf_e = str(float(ov["rf"])) if ov.get("rf") is not None else f"Assumptions!$B${ass['r_rf']}"
            erp_e = str(float(ov["erp"])) if ov.get("erp") is not None else f"Assumptions!$B${ass['r_erp']}"
            b_e = str(float(ov["beta"])) if ov.get("beta") is not None else f"Assumptions!$B${ass['r_beta']}"
            sz_e = str(float(ov["size_premium"])) if ov.get("size_premium") is not None else f"Assumptions!$B${ass['r_size']}"
            sp_e = str(float(ov["specific_premium"])) if ov.get("specific_premium") is not None else f"Assumptions!$B${ass['r_spec']}"
            ra_e = float(ov.get("re_add", 0.0))
            _cell_set(ws, sum_r, 4, f"={rf_e}+{b_e}*{erp_e}+{sz_e}+{sp_e}+({ra_e})", S["f_calc"], S["al_r"], S["FMT_PCT2"])
        else:
            _cell_set(ws, sum_r, 4, f"=Assumptions!$B${ass['r_re']}", S["f_link"], S["al_r"], S["FMT_PCT2"])

        # 情景 terminal_g 表达式
        if ov.get("terminal_g") is not None or ov.get("terminal_growth") is not None:
            tg_e = str(float(ov.get("terminal_g", ov.get("terminal_growth"))))
        else:
            tg_e = f"Assumptions!$B${ass['r_tg']}"

        # 情景独立推演区块
        ws.cell(calc_r, 1, f"【情景推演 #{si + 1}】{sc['name']}（权重 {float(sc['weight'])*100:.0f}%）").font = S["f_sec"]
        calc_r += 1
        tbl_hdr(ws, S, calc_r, ["情景推演科目", "参数/单位"] + [f"{y}E" for y in years] + ["显式期合计"])
        calc_r += 1

        nim_add = float(ov.get("nim_add", 0.0))
        ccr_add = float(ov.get("credit_cost_add", 0.0))
        cir_add = float(ov.get("cost_to_income_add", 0.0))
        roe_add = float(ov.get("roe_add", 0.0))
        iea_sc = float(ov.get("iea_scale", 1.0))
        ni_sc = float(ov.get("non_interest_scale", 1.0))

        r_s_obv = calc_r
        r_s_ani = calc_r + 1
        r_s_div = calc_r + 2
        r_s_cbv = calc_r + 3
        r_s_roe = calc_r + 4
        r_s_pvri = calc_r + 5
        r_s_pvdiv = calc_r + 6

        if mode == "bottom_up":
            r_s_iea = calc_r
            r_s_rev = calc_r + 1
            r_s_ppop = calc_r + 2
            r_s_ebt = calc_r + 3
            r_s_obv = calc_r + 4
            r_s_ani = calc_r + 5
            r_s_div = calc_r + 6
            r_s_cbv = calc_r + 7
            r_s_roe = calc_r + 8
            r_s_pvri = calc_r + 9
            r_s_pvdiv = calc_r + 10

            ws.cell(r_s_iea, 1, "生息资产 (IEA)").font = S["f_note"]
            ws.cell(r_s_rev, 1, "营业收入").font = S["f_note"]
            ws.cell(r_s_ppop, 1, "拨备前利润 (PPOP)").font = S["f_note"]
            ws.cell(r_s_ebt, 1, "税前利润 (EBT)").font = S["f_note"]

            for t in range(H):
                ci = 3 + t
                cl = get_column_letter(ci)
                iea_base = str(val_at(ov["interest_earning_assets"], t)) if ov.get("interest_earning_assets") is not None else f"Assumptions!{cl}{ass['r_iea']}"
                nim_base = str(val_at(ov["nim"], t)) if ov.get("nim") is not None else f"Assumptions!{cl}{ass['r_nim']}"
                noni_base = str(val_at(ov["non_interest_income"], t)) if ov.get("non_interest_income") is not None else f"Assumptions!{cl}{ass['r_nonint']}"

                _cell_set(ws, r_s_iea, ci, f"=({iea_base})*{iea_sc}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, r_s_rev, ci, f"={cl}{r_s_iea}*(({nim_base})+({nim_add}))+({noni_base})*{ni_sc}", S["f_calc"], S["al_r"], S["FMT_NUM"])

                if ass["use_explicit_opex"] and ov.get("cost_to_income") is None:
                    op_b = str(val_at(ov["operating_expenses"], t)) if ov.get("operating_expenses") is not None else f"Assumptions!{cl}{ass['r_opex_in']}"
                    opex_e = f"(({op_b})+{cl}{r_s_rev}*({cir_add}))"
                else:
                    cir_b = str(val_at(ov["cost_to_income"], t)) if ov.get("cost_to_income") is not None else f"Assumptions!{cl}{ass['r_cir_in']}"
                    opex_e = f"({cl}{r_s_rev}*(({cir_b})+({cir_add})))"
                _cell_set(ws, r_s_ppop, ci, f"={cl}{r_s_rev}-{opex_e}", S["f_calc"], S["al_r"], S["FMT_NUM"])

                if ass["use_explicit_prov"] and ov.get("credit_cost_rate") is None:
                    pr_b = str(val_at(ov["provision_expense"], t)) if ov.get("provision_expense") is not None else f"Assumptions!{cl}{ass['r_prov_in']}"
                    prov_e = f"(({pr_b})+{cl}{r_s_iea}*({ccr_add}))"
                else:
                    ccr_b = str(val_at(ov["credit_cost_rate"], t)) if ov.get("credit_cost_rate") is not None else f"Assumptions!{cl}{ass['r_ccr_in']}"
                    prov_e = f"({cl}{r_s_iea}*(({ccr_b})+({ccr_add})))"
                _cell_set(ws, r_s_ebt, ci, f"={cl}{r_s_ppop}-{prov_e}", S["f_calc"], S["al_r"], S["FMT_NUM"])

            for rr in (r_s_iea, r_s_rev, r_s_ppop, r_s_ebt):
                style_row(ws, S, rr, sum_col_s)

        ws.cell(r_s_obv, 1, "期初归母净资产 (Opening BV)").font = S["f_note"]
        ws.cell(r_s_ani, 1, "归母普通股净利润 (Attr NI)").font = S["f_sub"]
        ws.cell(r_s_div, 1, "现金分红 (Dividends)").font = S["f_note"]
        ws.cell(r_s_cbv, 1, "期末归母净资产 (Closing BV)").font = S["f_sub"]
        ws.cell(r_s_roe, 1, "净资产收益率 (ROE)").font = S["f_note"]
        ws.cell(r_s_pvri, 1, "PV(RI)").font = S["f_sub"]
        ws.cell(r_s_pvdiv, 1, "PV(Dividends)").font = S["f_sub"]

        for t in range(H):
            ci = 3 + t
            cl = get_column_letter(ci)
            pl = get_column_letter(ci - 1)
            _cell_set(ws, r_s_obv, ci, f"=Assumptions!$B${ass['r_obv']}" if t == 0 else f"={pl}{r_s_cbv}", S["f_calc"], S["al_r"], S["FMT_NUM"])

            if mode == "bottom_up":
                tr_e = str(val_at(ov["tax_rate"], t)) if ov.get("tax_rate") is not None else f"Assumptions!{cl}{ass['r_tax']}"
                ni_expr = f"({cl}{r_s_ebt}-MAX(0,{cl}{r_s_ebt})*{tr_e})"
                if ov.get("minority_profit") is not None:
                    min_e = str(val_at(ov["minority_profit"], t))
                elif ass["use_explicit_min"]:
                    min_e = f"Assumptions!{cl}{ass['r_minp_in']}"
                else:
                    mpct_e = str(val_at(ov["minority_profit_pct"], t)) if ov.get("minority_profit_pct") is not None else f"Assumptions!{cl}{ass['r_minpct_in']}"
                    min_e = f"({ni_expr}*{mpct_e})"
                pref_e = str(val_at(ov["preferred_dividends"], t)) if ov.get("preferred_dividends") is not None else f"Assumptions!{cl}{ass['r_pref']}"
                ani_expr = f"={ni_expr}-{min_e}-{pref_e}"
            else:
                roe_b = str(val_at(ov["roe"], t)) if ov.get("roe") is not None else f"Assumptions!{cl}{ass['r_roe_in']}"
                ani_expr = f"={cl}{r_s_obv}*(({roe_b})+({roe_add}))"
            _cell_set(ws, r_s_ani, ci, ani_expr, S["f_calc_b"], S["al_r"], S["FMT_NUM"])

            pay_e = str(val_at(ov["payout_ratio"], t)) if ov.get("payout_ratio") is not None else f"Assumptions!{cl}{ass['r_pay']}"
            has_split_sc = any(k in ov or k in fm for k in ("oci_changes", "capital_injection_buyback"))
            if has_split_sc:
                if ov.get("oci_changes") is not None:
                    oci_e = str(val_at(ov["oci_changes"], t, 0.0))
                elif ass["has_split_eq"]:
                    oci_e = f"Assumptions!{cl}{ass['r_oci']}"
                else:
                    oci_e = "0"
                if ov.get("capital_injection_buyback") is not None:
                    cap_e = str(val_at(ov["capital_injection_buyback"], t, 0.0))
                else:
                    cap_e = f"Assumptions!{cl}{ass['r_capinj']}"
            else:
                oci_e = str(val_at(ov["other_equity_changes"], t, 0.0)) if ov.get("other_equity_changes") is not None else f"Assumptions!{cl}{ass['r_oci']}"
                cap_e = "0"
            _cell_set(ws, r_s_div, ci, f"=MAX(0,{cl}{r_s_ani})*{pay_e}", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r_s_cbv, ci, f"={cl}{r_s_obv}+{cl}{r_s_ani}-{cl}{r_s_div}+{oci_e}+{cap_e}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r_s_roe, ci, f"=IF({cl}{r_s_obv}>0,{cl}{r_s_ani}/{cl}{r_s_obv},0)", S["f_calc"], S["al_r"], S["FMT_PCT2"])

            dt = (0 if t == 0 else t) if base_is_trans else (t + 1)
            if dt > 0:
                _cell_set(ws, r_s_pvri, ci, f"=({cl}{r_s_ani}-$D${sum_r}*{cl}{r_s_obv})/((1+$D${sum_r})^{dt})", S["f_calc"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, r_s_pvdiv, ci, f"=({cl}{r_s_div}-{cap_e})/((1+$D${sum_r})^{dt})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, r_s_pvri, ci, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, r_s_pvdiv, ci, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])

        _cell_set(ws, r_s_pvri, sum_col_s, f"=SUM(C{r_s_pvri}:{last_l_s}{r_s_pvri})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_s_pvdiv, sum_col_s, f"=SUM(C{r_s_pvdiv}:{last_l_s}{r_s_pvdiv})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        for rr in (r_s_obv, r_s_ani, r_s_div, r_s_cbv, r_s_roe, r_s_pvri, r_s_pvdiv):
            style_row(ws, S, rr, sum_col_s, fill_key="fill_key" if rr in (r_s_pvri, r_s_pvdiv) else None)

        # 回填顶部情景汇总行：终值ROE / 退出P/B / 终年净利 / 终年BV / RI-PGM / ExitPB+DDM / 中枢 / 空间
        if ov.get("terminal_roe") is not None:
            _cell_set(ws, sum_r, 5, float(ov["terminal_roe"]), S["f_in"], S["al_r"], S["FMT_PCT2"])
        elif ass["has_explicit_term_roe"]:
            _cell_set(ws, sum_r, 5, f"=Assumptions!$B${ass['r_troe']}", S["f_link"], S["al_r"], S["FMT_PCT2"])
        else:
            _cell_set(ws, sum_r, 5, f"={last_l_s}{r_s_roe}", S["f_calc"], S["al_r"], S["FMT_PCT2"])

        if ov.get("exit_pb") is not None:
            _cell_set(ws, sum_r, 6, float(ov["exit_pb"]), S["f_in"], S["al_r"], S["FMT_MULT"])
        elif ass["has_explicit_exit_pb"]:
            _cell_set(ws, sum_r, 6, f"=Assumptions!$B${ass['r_epb']}", S["f_link"], S["al_r"], S["FMT_MULT"])
        else:
            _cell_set(ws, sum_r, 6, f"=(E{sum_r}-{tg_e})/(D{sum_r}-{tg_e})", S["f_calc"], S["al_r"], S["FMT_MULT"])

        bva_s = f"C{r_s_cbv}" if base_is_trans else f"Assumptions!$B${ass['r_obv']}"
        _cell_set(ws, sum_r, 7, f"={last_l_s}{r_s_ani}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, sum_r, 8, f"={last_l_s}{r_s_cbv}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(
            ws,
            sum_r,
            9,
            f"=({bva_s}+{sum_l_s}{r_s_pvri}+({last_l_s}{r_s_cbv}*(E{sum_r}-D{sum_r})/(D{sum_r}-{tg_e}))/((1+D{sum_r})^{n_disc}))/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}",
            S["f_calc_b"],
            S["al_r"],
            S["FMT_PX"],
        )
        _cell_set(
            ws,
            sum_r,
            10,
            f"=({sum_l_s}{r_s_pvdiv}+({last_l_s}{r_s_cbv}*F{sum_r})/((1+D{sum_r})^{n_disc}))/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}",
            S["f_calc_b"],
            S["al_r"],
            S["FMT_PX"],
        )
        _cell_set(ws, sum_r, 11, f"=AVERAGE(I{sum_r}:J{sum_r})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
        _cell_set(ws, sum_r, 12, f"=IF(Assumptions!$B${ass['r_px']}>0,K{sum_r}/Assumptions!$B${ass['r_px']}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
        style_row(ws, S, sum_r, 12, fill_key="fill_zebra" if si == 1 else None, height=24)

        calc_r = r_s_pvdiv + 2

    # 概率加权汇总行
    ws.cell(r_wavg, 1, "概率加权估值中枢").font = S["f_calc_b"]
    _cell_set(ws, r_wavg, 2, f"=SUM(B5:B{r_wavg - 1})", S["f_calc_b"], S["al_r"], S["FMT_PCT"])
    ws.cell(r_wavg, 3, "按各情景概率权重加权（SUMPRODUCT 活公式）").font = S["f_note"]
    for ci, col_l in ((9, "I"), (10, "J"), (11, "K")):
        _cell_set(ws, r_wavg, ci, f"=SUMPRODUCT($B$5:$B${r_wavg - 1},{col_l}5:{col_l}{r_wavg - 1})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
    _cell_set(ws, r_wavg, 12, f"=IF(Assumptions!$B${ass['r_px']}>0,K{r_wavg}/Assumptions!$B${ass['r_px']}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
    style_row(ws, S, r_wavg, 12, border_key="b_tot", fill_key="fill_key", height=24)

    set_widths(ws, [22, 10, 32, 11, 11, 10, 14, 14, 13, 14, 13, 13])
    return {"wavg_row": r_wavg, "wavg_pgm_cell": f"I{r_wavg}", "wavg_em_cell": f"J{r_wavg}", "wavg_mid_cell": f"K{r_wavg}"}


def build_residual_income_wb(M: Dict[str, Any], out_path: str, manifest_path: Optional[str] = None) -> None:
    """生成金融行业（银行完整支持 / 保险与券商有限覆盖）全原生 Excel 活公式工作簿（RI-PGM + 退出 P/B & DDM）。"""
    R = alt_valuations.run_residual_income(M)
    years = [int(y) for y in R["forecast_years"]]
    H = len(years)
    S = make_styles()
    has_cons = bool(M.get("consensus") or M.get("ytd_bridge"))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_guide = wb.create_sheet("导读")
    ws_drv = wb.create_sheet("金融核心驱动与ROE")
    ws_ass = wb.create_sheet("Assumptions")
    ws_eq = wb.create_sheet("权益与剩余收益")
    ws_val = wb.create_sheet("估值汇总")
    ws_sens = wb.create_sheet("Sensitivity")
    ws_scen = wb.create_sheet("Scenarios")
    ws_cons = wb.create_sheet("一致预期与校验") if has_cons else None
    ws_hist = wb.create_sheet("历史数据")
    ws_src = wb.create_sheet("Sources")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    ass = _ri_build_assumptions(ws_ass, M, S, years)
    drv = _ri_build_drivers_sheet(ws_drv, M, S, years, ass)
    eq = _ri_build_equity_sheet(ws_eq, ws_drv, ws_ass, M, S, years, ass, drv)
    val = _ri_build_valuation_sheet(ws_val, M, R, S, H, ass, eq)
    sens = _ri_build_sensitivity_sheet(ws_sens, M, R, S, H, ass, eq)
    scen = _ri_build_scenarios_sheet(ws_scen, M, S, years, ass)

    if ws_cons is not None:
        drv_q = qsh("金融核心驱动与ROE")
        eq_q = qsh("权益与剩余收益")
        rev_links = {y: f"{drv_q}!{col}{drv['r_rev']}" for y, col in drv["year_to_col"].items()}
        ni_links = {y: f"{eq_q}!{col}{eq['r_ani']}" for y, col in eq["year_to_col"].items()}
        gp_links = {y: f"{drv_q}!{col}{drv['r_ppop']}" for y, col in drv["year_to_col"].items()} if drv.get("r_ppop") else None
        cons_refs = _build_alt_consensus_sheet(
            ws_cons,
            M,
            S,
            rev_links,
            ni_links,
            gp_links,
            f"估值汇总!D{val['r_vps']}",
            f"Scenarios!{scen['wavg_mid_cell']}" if scen.get("wavg_mid_cell") else "",
            "金融核心驱动与ROE / 权益与剩余收益",
            R=R,
        )

    build_historical_and_sources(ws_hist, ws_src, M, S)

    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    wavg_ref = f"=Scenarios!{scen['wavg_mid_cell']}" if scen.get("wavg_mid_cell") else "—"
    wavg_dev = (
        f"=IF(Scenarios!{scen['wavg_mid_cell']}>0,(估值汇总!D{val['r_cur']}-Scenarios!{scen['wavg_mid_cell']})/Scenarios!{scen['wavg_mid_cell']},0)"
        if scen.get("wavg_mid_cell")
        else "—"
    )
    core_rows = [
        (f"每股理论价值 ({p_ccy})", f"=估值汇总!B{val['r_vps']}", f"=估值汇总!C{val['r_vps']}", f"=估值汇总!D{val['r_vps']}", wavg_ref, S["FMT_PX"], "RI-PGM / 退出P/B+DDM 与情景加权"),
        (f"当前收盘价 ({p_ccy})", f"=估值汇总!B{val['r_cur']}", f"=估值汇总!C{val['r_cur']}", f"=估值汇总!D{val['r_cur']}", f"=估值汇总!D{val['r_cur']}", S["FMT_PX"], f"{M.get('price_date', '最新收盘')} 收盘价"),
        ("现价偏离度 (%)", f"=估值汇总!B{val['r_dev']}", f"=估值汇总!C{val['r_dev']}", f"=估值汇总!D{val['r_dev']}", wavg_dev, S["FMT_DIFF"], "负值=低估，正值=高估"),
        ("股权资本成本 (re)", f"=Assumptions!B{ass['r_re']}", f"=Assumptions!B{ass['r_re']}", f"=Assumptions!B{ass['r_re']}", f"=Assumptions!B{ass['r_re']}", S["FMT_PCT2"], "金融专属股权折现率（不混用 WACC）"),
        ("理论 Warranted P/B", f"=估值汇总!B{val['r_wpb']}", f"=估值汇总!C{val['r_wpb']}", "—", "—", S["FMT_MULT"], "左=理论P/B，右=模型采用退出P/B"),
    ]
    ire_ok = (R.get("reverse_implied") or {}).get("implied_re") is not None
    rev_rows = [
        ("现价隐含市净率 (P/B)", f"=估值汇总!B{val['r_ipb']}", f"=估值汇总!C{val['r_ipb']}", f"=估值汇总!D{val['r_ipb']}", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "P/B", "现价 P/B vs 理论 Warranted P/B"),
        ("现价隐含终值 ROE", f"=估值汇总!B{val['r_itroe']}", f"=估值汇总!C{val['r_itroe']}", f"=估值汇总!D{val['r_itroe']}", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "%", "隐含 ROE 越低代表市场定价越保守"),
        ("现价隐含退出 P/B", f"=估值汇总!B{val['r_iepb']}", f"=估值汇总!C{val['r_iepb']}", f"=估值汇总!D{val['r_iepb']}", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "P/B", "DDM 口径现价隐含终期退出倍数"),
        ("现价隐含股权成本 re", f"=估值汇总!B{val['r_ire']}" if ire_ok else "N/A", f"=估值汇总!C{val['r_ire']}", f"=估值汇总!D{val['r_ire']}" if ire_ok else "N/A", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "%", "隐含 re > 模型 re 代表低估"),
    ]
    gate_reqs = {
        "R1": "bottom_up 驱动拆解 + ≥10字依据（必过）",
        "R2": "完整 BV 滚动 + 分红 + 终值 ROE/g（必过）",
        "R3": "同业 P/B-ROE 锚定或行业模型",
        "R4": "信用成本/拨备 + 资本充足约束",
        "R5": "一致预期偏差或 YTD 桥接",
        "R6": "业务驱动情景 + ≥4来源可追溯",
        "R7": "信源≥15/25且覆盖≥4/5类(含竞品/行业) + 深拆含竞品 + 前瞻判断≥2（v3.3必过）",
    }
    nav_desc = {
        "导读": "金融核心估值结论、Warranted P/B 对照、现价隐含预期与 L0 扎实度面板",
        "金融核心驱动与ROE": "生息资产/NIM/非息/成本收入比/信用成本/PPOP→归母普通股净利活公式推演",
        "Assumptions": "全模型唯一蓝色输入区：CAPM 股权成本 re、期初BV、终值参数与年度驱动",
        "权益与剩余收益": "Clean-Surplus 净资产滚动、ROE、超额收益 RI、现金分红与折现现值",
        "估值汇总": "RI-PGM 与 退出P/B+DDM 双方法桥接、Warranted P/B 校验与现价隐含预期",
        "Sensitivity": "全活公式二维敏感性网格（re × 终值ROE 与 re × 退出P/B）",
        "Scenarios": "NIM/信用成本/ROE 业务驱动多情景独立活公式推演与 SUMPRODUCT 概率加权",
        "一致预期与校验": "模型预测 vs 市场一致预期活公式偏差 + YTD 余期桥接",
        "历史数据": "历史财务原值与衍生指标",
        "Sources": "S0~Sn 同源事实与研报公告来源索引",
    }
    cov_alert = (
        f"sub_sector={ass['sub_sector']} 当前金融模型基于银行 IEA/NIM 骨架，保险（NBV/EV/CSM）与券商（ADT/两融/自营）尚未建专属子模型，严禁输出高置信度评级。"
        if ass["coverage_status"] == "limited"
        else ""
    )
    move_sources_last(wb)
    _build_alt_guide_sheet(
        ws_guide, M, R, S, wb.sheetnames,
        "金融行业剩余收益 (RI) 与 PB-ROE 活公式模型",
        "RI-PGM", "退出P/B+DDM",
        core_rows, rev_rows, val.get("dl_rows"), gate_reqs, nav_desc,
        coverage_alert=cov_alert,
    )

    # v3.2: 全工作簿 CJK 自适应列宽与动态行高精修
    auto_fit_workbook(wb)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)

    if manifest_path:
        last_l = eq["last_col_l"]
        checks: List[Dict[str, Any]] = [
            {"name": "股权成本 (re)", "sheet": "Assumptions", "cell": f"B{ass['r_re']}", "must_be_formula": True, "mirror_path": "wacc", "decimals": 6},
            {"name": "理论 Warranted P/B", "sheet": "估值汇总", "cell": f"B{val['r_wpb']}", "must_be_formula": True, "mirror_path": "financials.warranted_pb", "decimals": 4},
            {"name": "显式期剩余收益现值 PV(RI)", "sheet": "估值汇总", "cell": f"B{val['r_pvri']}", "must_be_formula": True, "mirror_path": "financials.pv_explicit_ri", "decimals": 2},
            {"name": "显式期股东净现金流现值 PV(Div)", "sheet": "估值汇总", "cell": f"C{val['r_pvdiv']}", "must_be_formula": True, "mirror_path": "financials.pv_explicit_div", "decimals": 2},
            {"name": "终年期末归母净资产 BV_N", "sheet": "估值汇总", "cell": f"B{val['r_cbvn']}", "must_be_formula": True, "mirror_path": "financials.closing_bv_last", "decimals": 2},
            {"name": "RI-PGM 每股价值", "sheet": "估值汇总", "cell": f"B{val['r_vps']}", "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4},
            {"name": "退出 P/B+DDM 每股价值", "sheet": "估值汇总", "cell": f"C{val['r_vps']}", "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4},
            {"name": "双方法均值每股价值", "sheet": "估值汇总", "cell": f"D{val['r_vps']}", "must_be_formula": True, "mirror_path": "valuation_range.base_mid", "decimals": 4},
            {"name": "首年营业收入", "sheet": "金融核心驱动与ROE", "cell": f"C{drv['r_rev']}", "must_be_formula": True, "mirror_path": "base.projections[0].revenue", "decimals": 2},
            {"name": "终年营业收入", "sheet": "金融核心驱动与ROE", "cell": f"{last_l}{drv['r_rev']}", "must_be_formula": True, "mirror_path": "base.projections[-1].revenue", "decimals": 2},
            {"name": "首年归母净利润", "sheet": "权益与剩余收益", "cell": f"C{eq['r_ani']}", "must_be_formula": True, "mirror_path": "base.projections[0].attributable_net_income", "decimals": 2},
            {"name": "终年归母净利润", "sheet": "权益与剩余收益", "cell": f"{last_l}{eq['r_ani']}", "must_be_formula": True, "mirror_path": "base.projections[-1].attributable_net_income", "decimals": 2},
        ]
        if ass["mode"] == "bottom_up":
            checks.append({"name": "终年隐含财务杠杆 (IEA/BV)", "sheet": "权益与剩余收益", "cell": f"{last_l}{eq['r_lev']}", "must_be_formula": True, "mirror_path": "financials.terminal_implied_leverage", "decimals": 2})
        if R.get("weighted") and R["weighted"].get("weighted_mid") is not None and scen.get("wavg_mid_cell"):
            checks.append({"name": "概率加权中枢", "sheet": "Scenarios", "cell": scen["wavg_mid_cell"], "must_be_formula": True, "mirror_path": "weighted.weighted_mid", "decimals": 4})
        if sens.get("pgm_base_cell"):
            checks.append({"name": "敏感性中心格 (RI-PGM)", "sheet": "Sensitivity", "cell": sens["pgm_base_cell"], "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4})
        if sens.get("em_base_cell"):
            checks.append({"name": "敏感性中心格 (退出P/B+DDM)", "sheet": "Sensitivity", "cell": sens["em_base_cell"], "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4})
        if (R.get("reverse_implied") or {}).get("implied_re") is not None:
            checks.append({"name": "现价隐含股权成本 re [外部反推快照]", "sheet": "估值汇总", "cell": f"B{val['r_ire']}", "must_be_formula": False, "mirror_path": "reverse_implied.implied_re", "decimals": 6, "optional": True})
        if ws_cons is not None:
            for c_idx, yr, cell_ref in (cons_refs or {}).get("ni_diff_cells") or []:
                checks.append({"name": f"一致预期净利偏差 ({yr}E)", "sheet": "一致预期与校验", "cell": cell_ref, "must_be_formula": True, "mirror_path": f"consensus_comparison[{c_idx}].ni_diff_pct", "mirror_scale": 0.01, "decimals": 4, "rel_tol_pct": 0.25, "abs_tol": 0.0005})
        _write_alt_manifest(manifest_path, "residual_income", checks)

    rigor = R["rigor_check"]
    m_note = f", manifest={manifest_path}" if manifest_path else ""
    print(
        f"[xlsx_alt_builders v3.1] OK (residual_income): {out_path} "
        f"({len(wb.sheetnames)} sheets, sub_sector={ass['sub_sector']}, coverage={ass['coverage_status']}, mode={ass['mode']}, {H}Y horizon, L0={rigor['score']}/{rigor['max_score']}{m_note})"
    )


# =============================================================================
# BUILDER 2: 创新药管线（Biotech / Pharma）逐管线风险调整净现值 (rNPV)
# =============================================================================

def _rnpv_build_assumptions(ws, M: Dict[str, Any], S: Dict[str, Any], years: List[int]) -> Dict[str, Any]:
    rm = M["rnpv_model"]
    cs = M.get("capital_structure") or {}
    dl = M.get("dual_listing") or {}
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    ccy = M.get("currency", "CNY")
    p_ccy = M.get("price_currency", ccy)
    H = len(years)
    wacc_ov = rm.get("wacc_override", M.get("wacc_override"))
    has_capm = all(M.get(k) is not None for k in ("rf", "erp", "beta"))
    use_dl_mc = bool(
        dl
        and dl.get("use_combined_mktcap_for_wacc", True)
        and dl.get("primary_shares") is not None
        and dl.get("secondary_price") is not None
    )

    banner(
        ws,
        S,
        max(19, H + 4),
        f"{name}（{code}）· 创新药管线核心参数、WACC 与净现金桥接（Assumptions）",
        f"预测期：{years[0]}E–{years[-1]}E（{H}年） ｜ 单位：{unit} ｜ 全模型唯一蓝色输入区",
    )

    refs: Dict[str, Any] = {
        "years": years,
        "year_to_col": {years[t]: get_column_letter(3 + t) for t in range(H)},
        "has_wacc_override": wacc_ov is not None,
        "has_ex_fcf": rm.get("existing_commercial_fcf") is not None,
        "has_ex_rev": rm.get("existing_commercial_revenue") is not None,
        "has_burn_ov": rm.get("annual_cash_burn") is not None,
        "has_corp_ms": bool(rm.get("milestones")),
        "has_acct_ni": rm.get("accounting_ni") is not None,
        "pipe_rows": [],
        "pipe_rd_rows": {},
        "pipe_rdp_rows": {},
        "pipe_opm_rows": {},
        "pipe_capex_rows": {},
        "pipe_nwc_rows": {},
        "pipe_ms_rows": {},
        "pipe_ramp_rows": {},
    }

    r = 4
    ws.cell(r, 1, "一、基础估值、折现率 WACC 与净现金/少数股东桥接参数").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["参数名称", "数值", "单位/口径", "说明与依据", "来源编号"])
    r += 1

    tr_src = M.get("wacc_tax_rate", rm.get("tax_rate", M.get("tax_rate", 0.15)))
    wacc_tr_val = float(tr_src[-1]) if isinstance(tr_src, list) and tr_src else _safe_float(tr_src, 0.15)
    shares_v = float(M["shares"])

    def _put_param(key: str, lbl: str, val: Any, u_s: str, desc: str, src_s: str, fmt: str, is_calc: bool = False, fill_k: Optional[str] = None) -> None:
        nonlocal r
        refs[key] = r
        ws.cell(r, 1, lbl).font = S["f_calc_b"] if is_calc else S["f_sub"]
        _cell_set(ws, r, 2, val, S["f_calc_b"] if is_calc else S["f_in"], S["al_r"], fmt)
        _cell_set(ws, r, 3, u_s, S["f_note"], S["al_c"])
        ws.cell(r, 4, desc).font = S["f_note"]
        _cell_set(ws, r, 5, src_s, S["f_note"], S["al_c"])
        style_row(ws, S, r, 5, fill_key=fill_k)
        r += 1

    _put_param("r_shares", "总股本 (Shares)", shares_v, f"与{unit}匹配", "完全稀释股本口径", "", S["FMT_NUM4"])
    _put_param("r_px", f"当前收盘价 ({p_ccy})", float(M["current_price"]), p_ccy, M.get("price_date", "最新收盘"), "", S["FMT_PX"])
    _put_param("r_fx", f"汇率 ({ccy}/{p_ccy})", float(M.get("fx_rate", 1.0)), f"{ccy}/{p_ccy}", "交易币种换算汇报币种", "", S["FMT_FX"])

    if dl and dl.get("secondary_price") is not None:
        p_sh = float(dl.get("primary_shares", shares_v))
        s_sh = float(dl["secondary_shares"]) if dl.get("secondary_shares") is not None else max(0.0, shares_v - p_sh)
        _put_param("r_p_sh", "主上市股本", p_sh, "股", "双重上市主股本", "", S["FMT_NUM4"])
        _put_param("r_s_sh", "第二上市股本", s_sh, "股", "双重上市次股本", "", S["FMT_NUM4"])
        _put_param("r_sec_px", f"第二上市现价 ({dl.get('secondary_currency', ccy)})", float(dl["secondary_price"]), dl.get("secondary_currency", ccy), dl.get("secondary_code", ""), "", S["FMT_PX"])
        _put_param("r_sec_fx", "第二上市汇率", float(dl.get("secondary_fx_rate", 1.0)), f"{ccy}/{dl.get('secondary_currency', ccy)}", "第二上市币种换算汇报币种", "", S["FMT_FX"])

    # 资产负债表桥接输入
    _put_param("r_cash", "现金及等价物", _safe_float(cs.get("cash", 0.0)), unit, "资产负债表账面现金", "", S["FMT_NUM"])
    _put_param("r_st_inv", "短期投资 / 交易性金融资产", _safe_float(cs.get("short_term_investments", 0.0)), unit, "高流动性理财/定存", "", S["FMT_NUM"])
    _put_param("r_tot_cash", "总现金 (Cash + ST Inv)", f"=B{refs['r_cash']}+B{refs['r_st_inv']}", unit, "用于净现金测算", "", S["FMT_NUM"], is_calc=True, fill_k="fill_zebra")
    unres_explicit = rm.get("unrestricted_cash", cs.get("unrestricted_cash"))
    if unres_explicit is not None:
        _put_param("r_unres_cash", "非受限可用现金 (Unrestricted Cash)", float(unres_explicit), unit, "逐年现金余额法跑道起始现金", "", S["FMT_NUM"])
    else:
        _put_param("r_unres_cash", "非受限可用现金 (Unrestricted Cash)", f"=B{refs['r_tot_cash']}", unit, "默认等于总现金（用于现金跑道）", "", S["FMT_NUM"], is_calc=True)
    _put_param("r_safety_floor", "安全现金底线 (Safety Cash Floor)", _safe_float(rm.get("safety_cash_floor", rm.get("min_cash_buffer", 0.0))), unit, "期末现金低于此线视为触发融资缺口", "", S["FMT_NUM"])

    _put_param("r_sd", "短期借款", _safe_float(cs.get("short_debt", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_param("r_cnd", "一年内到期非流动负债", _safe_float(cs.get("current_noncurrent_debt", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_param("r_ld", "长期借款", _safe_float(cs.get("long_debt", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_param("r_bp", "应付债券", _safe_float(cs.get("bonds_payable", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_param("r_ll", "租赁负债", _safe_float(cs.get("lease_liabilities", 0.0)), unit, "IFRS16 租赁负债", "", S["FMT_NUM"])
    _put_param("r_tot_debt", "总有息债务 (Total Debt)", f"=SUM(B{refs['r_sd']}:B{refs['r_ll']})", unit, "全部有息债务合计", "", S["FMT_NUM"], is_calc=True, fill_k="fill_zebra")
    _put_param("r_assoc", "联营/合营企业账面价值", _safe_float(cs.get("associates_book", 0.0)), unit, "非合并长期股权投资", "", S["FMT_NUM"])
    _put_param("r_nonop", "其他非经营性资产", _safe_float(cs.get("non_operating_assets", 0.0)), unit, "可独立变现非经营资产", "", S["FMT_NUM"])
    _put_param("r_nd", "净债务 (Net Debt = Debt−Cash−非经营)", f"=B{refs['r_tot_debt']}-B{refs['r_tot_cash']}-B{refs['r_assoc']}-B{refs['r_nonop']}", unit, "负值代表净现金（Biotech 常态）", "", S["FMT_NUM"], is_calc=True, fill_k="fill_key")
    _put_param("r_min", "少数股东权益 (Minority)", _safe_float(cs.get("minority", 0.0)), unit, str(cs.get("minority_valuation_basis", "book")), "", S["FMT_NUM"])

    # CAPM / WACC 计算
    if use_dl_mc:
        mc_expr = f"=B{refs['r_px']}*B{refs['r_fx']}*B{refs['r_p_sh']}+B{refs['r_sec_px']}*B{refs['r_sec_fx']}*B{refs['r_s_sh']}"
    else:
        mc_expr = f"=B{refs['r_px']}*B{refs['r_fx']}*B{refs['r_shares']}"
    _put_param("r_mc", f"合并权益市值 ({unit})", mc_expr, unit, "用于 WACC 资本结构权重", "", S["FMT_NUM"], is_calc=True)
    _put_param("r_we", "权益权重 (We)", f"=IF(B{refs['r_mc']}+B{refs['r_tot_debt']}>0,B{refs['r_mc']}/(B{refs['r_mc']}+B{refs['r_tot_debt']}),1)", "%", "E / (E + D)", "", S["FMT_PCT2"], is_calc=True)
    _put_param("r_wd", "债务权重 (Wd)", f"=1-B{refs['r_we']}", "%", "D / (E + D)", "", S["FMT_PCT2"], is_calc=True)

    _put_param("r_rf", "无风险利率 (Rf)", _safe_float(M.get("rf", 0.03)), "%", "CAPM 输入", "", S["FMT_PCT2"])
    _put_param("r_erp", "股权风险溢价 (ERP)", _safe_float(M.get("erp", 0.06)), "%", "CAPM 输入", "", S["FMT_PCT2"])
    _put_param("r_beta", "Beta 系数", _safe_float(M.get("beta", 1.1)), "倍", "Biotech 权益 Beta", "", S["FMT_NUM"])
    _put_param("r_size", "规模溢价 (Size Premium)", _safe_float(M.get("size_premium", 0.0)), "%", "可选小盘溢价", "", S["FMT_PCT2"])
    _put_param("r_spec", "特定风险溢价 (Specific)", _safe_float(M.get("specific_premium", 0.0)), "%", "可选临床/融资溢价", "", S["FMT_PCT2"])
    _put_param("r_rd_rate", "税前债务成本 (Rd)", _safe_float(M.get("rd", 0.04)), "%", "综合融资利率", "", S["FMT_PCT2"])
    _put_param("r_wacc_tr", "WACC 债务税盾税率", wacc_tr_val, "%", "税后债务成本 = Rd × (1 − Tax)", "", S["FMT_PCT2"])
    _put_param("r_re", "股权成本 (re)", f"=B{refs['r_rf']}+B{refs['r_beta']}*B{refs['r_erp']}+B{refs['r_size']}+B{refs['r_spec']}" if has_capm else 0.0, "%", "CAPM 股权成本", "", S["FMT_PCT2"], is_calc=has_capm)
    _put_param("r_capm_wacc", "CAPM 计算 WACC", f"=B{refs['r_we']}*B{refs['r_re']}+B{refs['r_wd']}*B{refs['r_rd_rate']}*(1-B{refs['r_wacc_tr']})" if has_capm else 0.0, "%", "市值加权 WACC", "", S["FMT_PCT2"], is_calc=has_capm)

    if wacc_ov is not None:
        _put_param("r_wacc_ov", "显式指定折现率 (wacc_override)", float(wacc_ov), "%", "创新药管线专属折现率覆写", "", S["FMT_PCT2"])
        _put_param("r_wacc", "生效折现率 (WACC)", f"=B{refs['r_wacc_ov']}", "%", "优先采用 wacc_override", "", S["FMT_PCT2"], is_calc=True, fill_k="fill_key")
    else:
        _put_param("r_wacc", "生效折现率 (WACC)", f"=B{refs['r_capm_wacc']}", "%", "采用 CAPM 市值加权 WACC", "", S["FMT_PCT2"], is_calc=True, fill_k="fill_key")

    _put_param("r_pmult", "方法2：风险调整峰值销售倍数", _safe_float(rm.get("peak_sales_multiple", 3.0), 3.0), "x", "行业可比 Peak Sales 倍数", "", S["FMT_MULT"])
    _put_param("r_ex_pv", f"既有商业化业务现值 (标量模式, {unit})", _safe_float(rm.get("existing_commercial_pv", 0.0)), unit, "若未传 FCF 序列则采用本现值", "", S["FMT_NUM"])
    _put_param("r_shield", "总部费用税盾开关 (1=税后 / 0=税前)", 1 if rm.get("corporate_overhead_tax_shield", True) else 0, "0/1", "总部费用 × (1 − 税率)", "", "0")
    if refs["has_burn_ov"]:
        _put_param("r_burn_ov", f"年化现金消耗 (显式覆写, {unit})", float(rm["annual_cash_burn"]), unit, "用于测算现金跑道", "", S["FMT_NUM"])
    _put_param("r_base_rev", f"基期营业收入 ({M['base_year']}A)", _safe_float(rm.get("base_revenue", 0.0)), unit, "用于计算首年营收同比", "", S["FMT_NUM"])

    # 二、公司级年度通用假设
    r += 1
    ws.cell(r, 1, f"二、公司级年度通用假设（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["年度通用科目", "单位"] + [f"{y}E" for y in years] + ["说明"])
    r += 1

    def _put_yr(key: str, lbl: str, u_s: str, cfg: Any, default_v: float, fmt: str, note: str) -> None:
        nonlocal r
        refs[key] = r
        ws.cell(r, 1, lbl).font = S["f_sub"]
        _cell_set(ws, r, 2, u_s, S["f_note"], S["al_c"])
        for t in range(H):
            _cell_set(ws, r, 3 + t, val_at(cfg, t, default_v), S["f_in"], S["al_r"], fmt)
        ws.cell(r, 3 + H, note).font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

    _put_yr("r_tax", "商业化有效税率 (Tax Rate)", "%", rm.get("tax_rate", M.get("tax_rate", 0.15)), 0.15, S["FMT_PCT2"], "用于管线商业化 NOPAT 与总部费用税盾")
    _put_yr("r_ovh", "总部未分配费用 (税前)", unit, rm.get("corporate_overhead", 0.0), 0.0, S["FMT_NUM"], "平台管理/SG&A未分配费用")
    if refs["has_ex_fcf"]:
        _put_yr("r_ex_fcf", "既有商业化业务 FCF", unit, rm["existing_commercial_fcf"], 0.0, S["FMT_NUM"], "按 WACC 折现叠加至 EV")
    if refs["has_ex_rev"]:
        _put_yr("r_ex_rev", "既有商业化业务营收", unit, rm["existing_commercial_revenue"], 0.0, S["FMT_NUM"], "叠加至公司总营收预测")

    # 到期债务年度安排（用于逐年现金余额法跑道测算）
    refs["r_debt_mat"] = r
    ws.cell(r, 1, "当年到期债务 (Debt Maturities)").font = S["f_sub"]
    _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
    debt_mat_cfg = rm.get("debt_maturities")
    for t in range(H):
        if debt_mat_cfg is not None:
            dm_v = max(0.0, alt_valuations._val_at_zero_pad(debt_mat_cfg, t, years[t], 0.0))
            _cell_set(ws, r, 3 + t, dm_v, S["f_in"], S["al_r"], S["FMT_NUM"])
        elif t == 0:
            _cell_set(ws, r, 3 + t, f"=B{refs['r_sd']}+B{refs['r_cnd']}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        else:
            _cell_set(ws, r, 3 + t, 0.0, S["f_in"], S["al_r"], S["FMT_NUM"])
    ws.cell(r, 3 + H, "未传 debt_maturities 时首年默认计入短债+一年内到期非流债").font = S["f_note"]
    style_row(ws, S, r, 3 + H)
    r += 1

    # 公司级里程碑收入（可选，按应税/免税分列，支持税率联动）
    if refs["has_corp_ms"]:
        c_tax_by_y: Dict[int, float] = {}
        c_ntax_by_y: Dict[int, float] = {}
        for ms in rm.get("milestones") or []:
            if isinstance(ms, dict) and ms.get("year") is not None:
                my = int(ms["year"])
                amt_p = float(ms.get("amount", 0.0)) * float(ms.get("prob", ms.get("probability", 1.0)))
                if bool(ms.get("taxable", True)):
                    c_tax_by_y[my] = c_tax_by_y.get(my, 0.0) + amt_p
                else:
                    c_ntax_by_y[my] = c_ntax_by_y.get(my, 0.0) + amt_p
        refs["r_corp_ms_tax"] = r
        ws.cell(r, 1, "公司级里程碑收入 (应税税前期望)").font = S["f_sub"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            _cell_set(ws, r, 3 + t, c_tax_by_y.get(years[t], 0.0), S["f_in"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "按 amount × prob 汇总，税后联动有效税率").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        refs["r_corp_ms_ntax"] = r
        ws.cell(r, 1, "公司级里程碑收入 (免税期望)").font = S["f_sub"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            _cell_set(ws, r, 3 + t, c_ntax_by_y.get(years[t], 0.0), S["f_in"], S["al_r"], S["FMT_NUM"])
        ws.cell(r, 3 + H, "免税里程碑现金流入").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

    # 显式会计归母净利润（可选，绝不以 risk_adjusted_cf 冒充 NI/EPS）
    if refs["has_acct_ni"]:
        refs["r_acct_ni"] = r
        ws.cell(r, 1, "显式会计归母净利润 (Accounting NI)").font = S["f_sub"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        acct_cfg = rm.get("accounting_ni")
        for t in range(H):
            av = alt_valuations._resolve_rnpv_accounting_ni(acct_cfg, t, years[t])
            if av is not None:
                _cell_set(ws, r, 3 + t, av, S["f_in"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, r, 3 + t, "—", S["f_note"], S["al_c"])
        ws.cell(r, 3 + H, "仅在显式提供 accounting_ni 时供一致预期表引用").font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

    # 三、管线静态参数输入总表
    r += 1
    ws.cell(r, 1, "三、核心研发管线流行病学与商业化静态参数总表（唯一蓝色输入区）").font = S["f_sec"]
    r += 1
    tbl_hdr(
        ws,
        S,
        r,
        [
            "管线名称", "适应症", "临床阶段", "成功概率 PoS", "目标患者数", "诊疗/渗透率",
            "峰值市占率", "年治疗费用", "换算系数", "Royalty 分成", "上市年份", "峰值年份",
            "LOE 年份", "LOE 衰减率", "商业化利润率", f"未调整峰值({unit})", f"风险调整峰值({unit})",
            "逻辑依据", "来源",
        ],
    )
    r += 1

    for idx, p in enumerate(rm["pipelines"]):
        pr = r
        refs["pipe_rows"].append(pr)
        ws.cell(pr, 1, p["name"]).font = S["f_sub"]
        ws.cell(pr, 2, str(p.get("indication", ""))).font = S["f_calc"]
        _cell_set(ws, pr, 3, str(p.get("stage", "")), S["f_note"], S["al_c"])
        _cell_set(ws, pr, 4, _safe_float(p.get("pos", 0.0)), S["f_in_b"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, pr, 5, _safe_float(p.get("target_patients", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, pr, 6, _safe_float(p.get("diagnosis_treat_rate", 1.0), 1.0), S["f_in"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, pr, 7, _safe_float(p.get("peak_share", 0.0)), S["f_in"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, pr, 8, _safe_float(p.get("annual_price", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM4"])
        _cell_set(ws, pr, 9, _safe_float(p.get("scale_factor", 1.0), 1.0), S["f_in"], S["al_r"], S["FMT_NUM4"])
        _cell_set(ws, pr, 10, _safe_float(p.get("royalty_rate", 0.0)), S["f_in"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, pr, 11, int(p["launch_year"]), S["f_in"], S["al_c"], "0")
        _cell_set(ws, pr, 12, int(p["peak_year"]), S["f_in"], S["al_c"], "0")
        _cell_set(ws, pr, 13, int(p["loe_year"]), S["f_in"], S["al_c"], "0")
        _cell_set(ws, pr, 14, _safe_float(p.get("loe_decay_rate", 0.30), 0.30), S["f_in"], S["al_r"], S["FMT_PCT"])
        opm_cfg = p.get("commercial_op_margin", 0.35)
        opm_scalar = float(opm_cfg[-1]) if isinstance(opm_cfg, list) and opm_cfg else _safe_float(opm_cfg, 0.35)
        _cell_set(ws, pr, 15, opm_scalar, S["f_in"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, pr, 16, f"=E{pr}*F{pr}*G{pr}*H{pr}*I{pr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, pr, 17, f"=P{pr}*D{pr}*(1-J{pr})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        ws.cell(pr, 18, fmt_rationale(p, 90)).font = S["f_note"]
        _cell_set(ws, pr, 19, fmt_source_ids(p), S["f_note"], S["al_c"])
        style_row(ws, S, pr, 19, height=22)
        r += 1

    # 四、逐管线年度研发投入 / 阶段概率 / 利润率 / 自定义爬坡曲线输入区
    r += 1
    ws.cell(r, 1, f"四、逐管线年度研发投入与可选序列参数（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["管线 / 年度序列参数", "属性"] + [f"{y}E" for y in years] + ["说明"])
    r += 1

    for idx, p in enumerate(rm["pipelines"]):
        pname = p["name"]
        # 研发投入（必写，超长自动补 0.0，禁止用 val_at 延展末尾非零研发费）
        refs["pipe_rd_rows"][idx] = r
        ws.cell(r, 1, f"{pname} · 剩余研发费用").font = S["f_sub"]
        _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
        for t in range(H):
            _cell_set(ws, r, 3 + t, alt_valuations._val_at_zero_pad(p.get("rd_costs", 0.0), t, years[t], 0.0), S["f_in"], S["al_r"], S["FMT_NUM"])
        rd_note = "按显式阶段概率 rd_stage_probs 折算" if p.get("rd_stage_probs") is not None else "全额计入（v3.1 严禁用最终 PoS 折减研发费）"
        ws.cell(r, 3 + H, rd_note).font = S["f_note"]
        style_row(ws, S, r, 3 + H)
        r += 1

        if p.get("rd_stage_probs") is not None:
            refs["pipe_rdp_rows"][idx] = r
            ws.cell(r, 1, f"  └ {pname} · 研发阶段发生概率").font = S["f_note"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                _cell_set(ws, r, 3 + t, val_at(p["rd_stage_probs"], t, 1.0), S["f_in"], S["al_r"], S["FMT_PCT"])
            ws.cell(r, 3 + H, "有效研发 = 研发费用 × 阶段到达概率").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        if isinstance(p.get("commercial_op_margin"), list):
            refs["pipe_opm_rows"][idx] = r
            ws.cell(r, 1, f"  └ {pname} · 年度商业化营业利润率").font = S["f_note"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                _cell_set(ws, r, 3 + t, val_at(p["commercial_op_margin"], t, 0.35), S["f_in"], S["al_r"], S["FMT_PCT"])
            ws.cell(r, 3 + H, "显式年度商业化利润率").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        capex_cfg = p.get("commercial_capex_pct", rm.get("commercial_capex_pct", 0.0))
        has_capex = isinstance(capex_cfg, list) or abs(_safe_float(capex_cfg, 0.0)) > 1e-12
        if has_capex:
            refs["pipe_capex_rows"][idx] = r
            ws.cell(r, 1, f"  └ {pname} · 商业化 CapEx / 营收比例").font = S["f_note"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                _cell_set(ws, r, 3 + t, val_at(capex_cfg, t, 0.0), S["f_in"], S["al_r"], S["FMT_PCT2"])
            ws.cell(r, 3 + H, "商业化 CapEx = 风险调整销售 × 比例").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        nwc_cfg = p.get("commercial_nwc_pct", rm.get("commercial_nwc_pct", 0.0))
        has_nwc = isinstance(nwc_cfg, list) or abs(_safe_float(nwc_cfg, 0.0)) > 1e-12
        if has_nwc:
            refs["pipe_nwc_rows"][idx] = r
            ws.cell(r, 1, f"  └ {pname} · 商业化 NWC / 营收比例").font = S["f_note"]
            _cell_set(ws, r, 2, "%", S["f_note"], S["al_c"])
            for t in range(H):
                _cell_set(ws, r, 3 + t, val_at(nwc_cfg, t, 0.0), S["f_in"], S["al_r"], S["FMT_PCT2"])
            ws.cell(r, 3 + H, "ΔNWC = 本年 NWC 余额 − 上年 NWC 余额").font = S["f_note"]
            style_row(ws, S, r, 3 + H)
            r += 1

        p_ms_list = p.get("milestones") or []
        if p_ms_list:
            ms_buckets: Dict[str, Dict[int, float]] = {
                "fix_tax": {}, "fix_ntax": {}, "pos_tax": {}, "pos_ntax": {},
            }
            for ms in p_ms_list:
                if not isinstance(ms, dict) or ms.get("year") is None:
                    continue
                my = int(ms["year"])
                amt = float(ms.get("amount", 0.0))
                use_pos = bool(ms.get("use_pipeline_pos", False))
                taxable = bool(ms.get("taxable", True))
                if use_pos:
                    bk = "pos_tax" if taxable else "pos_ntax"
                    ms_buckets[bk][my] = ms_buckets[bk].get(my, 0.0) + amt
                else:
                    bk = "fix_tax" if taxable else "fix_ntax"
                    prob = float(ms.get("prob", ms.get("probability", 1.0)))
                    ms_buckets[bk][my] = ms_buckets[bk].get(my, 0.0) + amt * prob
            ms_row_map: Dict[str, int] = {}
            ms_labels = {
                "fix_tax": ("里程碑 (独立概率·应税税前)", "amount × prob，联动税率"),
                "fix_ntax": ("里程碑 (独立概率·免税)", "amount × prob，免税"),
                "pos_tax": ("里程碑 (挂钩管线PoS·应税税前)", "原额，联动管线 PoS 与税率"),
                "pos_ntax": ("里程碑 (挂钩管线PoS·免税)", "原额，联动管线 PoS"),
            }
            for bk, ymap in ms_buckets.items():
                if not any(abs(v) > 1e-12 for v in ymap.values()):
                    continue
                ms_row_map[bk] = r
                mlbl, mnote = ms_labels[bk]
                ws.cell(r, 1, f"  └ {pname} · {mlbl}").font = S["f_note"]
                _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
                for t in range(H):
                    _cell_set(ws, r, 3 + t, ymap.get(years[t], 0.0), S["f_in"], S["al_r"], S["FMT_NUM"])
                ws.cell(r, 3 + H, mnote).font = S["f_note"]
                style_row(ws, S, r, 3 + H)
                r += 1
            if ms_row_map:
                refs["pipe_ms_rows"][idx] = ms_row_map

        rc = p.get("ramp_curve")
        if isinstance(rc, list) and rc:
            refs["pipe_ramp_rows"][idx] = (r, len(rc))
            ws.cell(r, 1, f"  └ {pname} · 自定义上市爬坡曲线 (Year1..{len(rc)})").font = S["f_note"]
            _cell_set(ws, r, 2, "系数", S["f_note"], S["al_c"])
            for j, v in enumerate(rc):
                _cell_set(ws, r, 3 + j, float(v), S["f_in"], S["al_r"], S["FMT_PCT"])
            ws.cell(r, max(3 + H, 3 + len(rc)), "上市第 1..k 年达峰比例").font = S["f_note"]
            style_row(ws, S, r, max(3 + H, 3 + len(rc)))
            r += 1

    set_widths(ws, [28, 14, 12, 12, 12, 12, 12, 12, 10, 11, 10, 10, 10, 11, 12, 15, 15, 32, 14])
    return refs


def _rnpv_build_pipeline_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    rm = M["rnpv_model"]
    pipes = rm["pipelines"]
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    H = len(years)
    sum_col = 3 + H
    sum_l = get_column_letter(sum_col)
    last_l = get_column_letter(2 + H)

    banner(
        ws,
        S,
        max(11, H + 4),
        f"{name}（{code}）· 研发管线全周期商业化与 rNPV 活公式明细",
        f"预测期：{years[0]}E–{years[-1]}E（{H}年） ｜ 单位：{unit} ｜ 逐管线爬坡/LOE 衰减/风险调整现金流全部原生活公式",
    )

    refs: Dict[str, Any] = {
        "year_to_col": {years[t]: get_column_letter(3 + t) for t in range(H)},
        "sum_col": sum_col,
        "sum_col_l": sum_l,
        "last_col_l": last_l,
        "pipe_detail_rows": [],
    }

    # 一、管线 rNPV 汇总表（先占行，待逐管线区块建完后回填单管线 rNPV 链接）
    r = 4
    ws.cell(r, 1, "一、研发管线风险调整净现值 (rNPV) 组合汇总表").font = S["f_sec"]
    r += 1
    tbl_hdr(
        ws,
        S,
        r,
        [
            "管线名称", "适应症", "阶段", "PoS", "上市/峰值/LOE",
            f"未调整峰值({unit})", f"风险调整峰值({unit})", f"单管线 rNPV({unit})",
            "占管线 rNPV%", f"每股贡献({p_ccy})", "逻辑依据 / 来源",
        ],
    )
    r += 1
    sum_start_r = r
    pipe_sum_rows: List[int] = []
    for idx, p in enumerate(pipes):
        sr = r
        pipe_sum_rows.append(sr)
        pr = ass["pipe_rows"][idx]
        ws.cell(sr, 1, f"=Assumptions!A{pr}").font = S["f_sub"]
        ws.cell(sr, 2, f"=Assumptions!B{pr}").font = S["f_calc"]
        _cell_set(ws, sr, 3, f"=Assumptions!C{pr}", S["f_note"], S["al_c"])
        _cell_set(ws, sr, 4, f"=Assumptions!D{pr}", S["f_link"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, sr, 5, f"{int(p['launch_year'])}/{int(p['peak_year'])}/{int(p['loe_year'])}", S["f_note"], S["al_c"])
        _cell_set(ws, sr, 6, f"=Assumptions!P{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, sr, 7, f"=Assumptions!Q{pr}", S["f_link_b"], S["al_r"], S["FMT_NUM"])
        # col 8 (rNPV) 稍后回填
        ws.cell(sr, 11, f"{fmt_rationale(p, 60)} [{fmt_source_ids(p)}]" if fmt_source_ids(p) else fmt_rationale(p, 70)).font = S["f_note"]
        style_row(ws, S, sr, 11, height=22)
        r += 1

    tot_r = r
    refs["tot_pipe_row"] = tot_r
    refs["tot_rap_cell"] = f"G{tot_r}"
    refs["tot_rnpv_cell"] = f"H{tot_r}"
    ws.cell(tot_r, 1, "管线组合合计 (Total Pipeline)").font = S["f_calc_b"]
    _cell_set(ws, tot_r, 6, f"=SUM(F{sum_start_r}:F{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, tot_r, 7, f"=SUM(G{sum_start_r}:G{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, tot_r, 8, f"=SUM(H{sum_start_r}:H{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, tot_r, 9, f"=SUM(I{sum_start_r}:I{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_PCT"])
    _cell_set(ws, tot_r, 10, f"=SUM(J{sum_start_r}:J{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
    ws.cell(tot_r, 11, "单管线 rNPV 与风险调整峰值销售合计").font = S["f_note"]
    style_row(ws, S, tot_r, 11, border_key="b_tot", fill_key="fill_key", height=24)

    # 二、公司级聚合年度现金流与总部费用折现表（先布局行号，折现因子固定在此供所有管线引用）
    r = tot_r + 2
    ws.cell(r, 1, f"二、公司级年度聚合现金流、折现因子与总部费用现值（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["聚合现金流科目", "单位"] + [f"{y}E" for y in years] + ["合计 / 现值", "说明"])
    r += 1

    r_dt = r
    r_df = r + 1
    r_tot_psales = r + 2
    r_ex_rev = r + 3
    r_tot_rev = r + 4
    r_tot_nopat = r + 5
    r_tot_capex = r + 6
    r_tot_dnwc = r + 7
    r_tot_ms = r + 8
    r_tot_rd = r + 9
    r_tot_pcf = r + 10
    r_ex_fcf = r + 11
    r_pv_ex = r + 12
    r_corp_ms = r + 13
    r_pv_corp_ms = r + 14
    r_ovh_at = r + 15
    r_pv_ovh = r + 16
    r_net_cf = r + 17
    r_pv_ncf = r + 18

    refs.update({
        "r_dt": r_dt, "r_df": r_df, "r_tot_psales": r_tot_psales, "r_ex_rev": r_ex_rev,
        "r_tot_rev": r_tot_rev, "r_tot_nopat": r_tot_nopat,
        "r_tot_capex": r_tot_capex, "r_tot_dnwc": r_tot_dnwc, "r_tot_ms": r_tot_ms,
        "r_tot_rd": r_tot_rd, "r_tot_pcf": r_tot_pcf, "r_ex_fcf": r_ex_fcf, "r_pv_ex": r_pv_ex,
        "r_corp_ms": r_corp_ms, "r_pv_corp_ms": r_pv_corp_ms,
        "r_ovh_at": r_ovh_at, "r_pv_ovh": r_pv_ovh, "r_net_cf": r_net_cf, "r_pv_ncf": r_pv_ncf,
    })

    agg_meta = [
        (r_dt, "折现期数 (t)", "年", "1..H 年末折现（动态延展不截断）", "f_note", None, "b_grid"),
        (r_df, "折现因子 (1 / (1+WACC)^t)", "系数", "所有管线共用折现因子", "f_calc", None, "b_grid"),
        (r_tot_psales, "管线风险调整营收合计", unit, "各管线风险调整销售加总", "f_calc_b", "fill_zebra", "b_grid"),
        (r_ex_rev, "既有商业化业务营收", unit, "引用 Assumptions（未配为 0）", "f_link", None, "b_grid"),
        (r_tot_rev, "公司总营业收入 (Total Rev)", unit, "公式：管线营收 + 既有商业化营收", "f_calc_b", "fill_key", "b_grid"),
        (r_tot_nopat, "管线商业化税后利润合计 (NOPAT)", unit, "各管线商业化 NOPAT 加总", "f_calc", None, "b_grid"),
        (r_tot_capex, "管线商业化 CapEx 合计", unit, "各管线商业化资本开支加总", "f_calc", None, "b_grid"),
        (r_tot_dnwc, "管线商业化 ΔNWC 合计", unit, "各管线营运资金增量加总", "f_calc", None, "b_grid"),
        (r_tot_ms, "管线里程碑税后现金流合计", unit, "各管线对外授权里程碑收入加总", "f_calc", None, "b_grid"),
        (r_tot_rd, "管线有效研发费用合计 (RD)", unit, "各管线有效研发费用加总（不用 PoS 折减）", "f_calc", None, "b_grid"),
        (r_tot_pcf, "管线组合年度净现金流", unit, "公式：NOPAT − CapEx − ΔNWC + 里程碑 − RD", "f_calc_b", None, "b_grid"),
        (r_ex_fcf, "既有商业化业务 FCF", unit, "引用 Assumptions（或采用标量 PV）", "f_link", None, "b_grid"),
        (r_pv_ex, "PV(既有商业化业务)", unit, "显式 FCF 折现或标量现值", "f_calc_b", None, "b_grid"),
        (r_corp_ms, "公司级里程碑税后现金流", unit, "引用 Assumptions（含税率联动）", "f_calc", None, "b_grid"),
        (r_pv_corp_ms, "PV(公司级里程碑收入)", unit, "公式：公司级里程碑 × 折现因子", "f_calc_b", None, "b_grid"),
        (r_ovh_at, "总部未分配费用 (税后)", unit, "公式：总部费用 × (1 − 税率×税盾开关)", "f_calc", None, "b_grid"),
        (r_pv_ovh, "PV(总部未分配费用)", unit, "公式：总部税后费用 × 折现因子", "f_calc_b", "fill_zebra", "b_grid"),
        (r_net_cf, "公司风险调整净现金流 (Risk-Adj CF)", unit, "管线净CF + 既有FCF + 公司里程碑 − 总部税后费用（非会计净利）", "f_calc_b", "fill_key", "b_tot"),
        (r_pv_ncf, "PV(公司风险调整净现金流)", unit, "公式：Risk-Adj CF × 折现因子", "f_calc_b", "fill_key", "b_tot"),
    ]
    for rr, lbl, u_s, desc, fk, fill_k, bdr_k in agg_meta:
        ws.cell(rr, 1, lbl).font = S[fk]
        _cell_set(ws, rr, 2, u_s, S["f_note"], S["al_c"])
        ws.cell(rr, sum_col + 1, desc).font = S["f_note"]
        style_row(ws, S, rr, sum_col + 1, border_key=bdr_k, fill_key=fill_k)

    # 填充折现期数、折现因子、既有业务、公司级里程碑与总部费用行
    for t in range(H):
        ci = 3 + t
        cl = get_column_letter(ci)
        _cell_set(ws, r_dt, ci, t + 1, S["f_note"], S["al_r"], "0")
        _cell_set(ws, r_df, ci, f"=1/((1+Assumptions!$B${ass['r_wacc']})^{cl}{r_dt})", S["f_calc"], S["al_r"], S["FMT_NUM4"])
        _cell_set(ws, r_ex_rev, ci, f"=Assumptions!{cl}{ass['r_ex_rev']}" if ass["has_ex_rev"] else "=0", S["f_link"] if ass["has_ex_rev"] else S["f_note"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_ex_fcf, ci, f"=Assumptions!{cl}{ass['r_ex_fcf']}" if ass["has_ex_fcf"] else "=0", S["f_link"] if ass["has_ex_fcf"] else S["f_note"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_pv_ex, ci, f"={cl}{r_ex_fcf}*{cl}{r_df}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        if ass["has_corp_ms"]:
            cms_e = f"=Assumptions!{cl}{ass['r_corp_ms_tax']}*(1-Assumptions!{cl}{ass['r_tax']})+Assumptions!{cl}{ass['r_corp_ms_ntax']}"
        else:
            cms_e = "=0"
        _cell_set(ws, r_corp_ms, ci, cms_e, S["f_calc"] if ass["has_corp_ms"] else S["f_note"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_pv_corp_ms, ci, f"={cl}{r_corp_ms}*{cl}{r_df}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_ovh_at, ci, f"=Assumptions!{cl}{ass['r_ovh']}*IF(Assumptions!$B${ass['r_shield']}=1,1-Assumptions!{cl}{ass['r_tax']},1)", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_pv_ovh, ci, f"={cl}{r_ovh_at}*{cl}{r_df}", S["f_calc"], S["al_r"], S["FMT_NUM"])

    _cell_set(ws, r_pv_ex, sum_col, f"=SUM(C{r_pv_ex}:{last_l}{r_pv_ex})" if ass["has_ex_fcf"] else f"=Assumptions!$B${ass['r_ex_pv']}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_corp_ms, sum_col, f"=SUM(C{r_corp_ms}:{last_l}{r_corp_ms})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_pv_corp_ms, sum_col, f"=SUM(C{r_pv_corp_ms}:{last_l}{r_pv_corp_ms})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_pv_ovh, sum_col, f"=SUM(C{r_pv_ovh}:{last_l}{r_pv_ovh})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    # 二B、逐年现金余额法现金跑道与资金缺口测算表（100% 活公式）
    r_cb_title = r_pv_ncf + 2
    ws.cell(r_cb_title, 1, f"二B、逐年现金余额法现金跑道与上市前资金缺口测算（{years[0]}E–{years[-1]}E）").font = S["f_sec"]
    tbl_hdr(ws, S, r_cb_title + 1, ["现金余额法科目", "单位"] + [f"{y}E" for y in years] + ["汇总 / 跑道", "公式说明"])
    r_cash_open = r_cb_title + 2
    r_cash_cf = r_cash_open + 1
    r_cash_debt = r_cash_open + 2
    r_cash_close = r_cash_open + 3
    r_cash_gap = r_cash_open + 4
    r_breach_t = r_cash_open + 5

    earliest_launch_y = min(int(p["launch_year"]) for p in pipes)
    pre_launch_cols = [get_column_letter(3 + t) for t in range(H) if years[t] < earliest_launch_y]
    pre_launch_end_col = pre_launch_cols[-1] if pre_launch_cols else last_l
    refs.update({
        "r_cash_open": r_cash_open, "r_cash_cf": r_cash_cf, "r_cash_debt": r_cash_debt,
        "r_cash_close": r_cash_close, "r_cash_gap": r_cash_gap, "r_breach_t": r_breach_t,
        "pre_launch_end_col": pre_launch_end_col, "earliest_launch_year": earliest_launch_y,
    })

    cb_meta = [
        (r_cash_open, "期初非受限现金余额", unit, "首年引非受限现金，次年起引上年末余额", "f_sub", None, "b_grid"),
        (r_cash_cf, "加：风险调整净现金流 (Risk-Adj CF)", unit, "引用上方公司风险调整净现金流", "f_calc", None, "b_grid"),
        (r_cash_debt, "减：当年到期债务 (Debt Maturity)", unit, "引用 Assumptions 到期债务安排", "f_link", None, "b_grid"),
        (r_cash_close, "期末现金余额 (Closing Cash)", unit, "公式：期初现金 + 净现金流 − 到期债务（汇总列=全周期最低余额）", "f_calc_b", "fill_zebra", "b_tot"),
        (r_cash_gap, "当年资金缺口 (vs 安全底线)", unit, "公式：MAX(0, 安全底线 − 期末现金)（汇总列=全周期峰值缺口）", "f_calc_b", None, "b_grid"),
        (r_breach_t, "现金跑道年数定位 (首次跌破安全线)", "年", "首次跌破安全底线的精确年数（999=当年未跌破；汇总列=跑道）", "f_calc_b", "fill_key", "b_tot"),
    ]
    for rr, lbl, u_s, desc, fk, fill_k, bdr_k in cb_meta:
        ws.cell(rr, 1, lbl).font = S[fk]
        _cell_set(ws, rr, 2, u_s, S["f_note"], S["al_c"])
        ws.cell(rr, sum_col + 1, desc).font = S["f_note"]
        style_row(ws, S, rr, sum_col + 1, border_key=bdr_k, fill_key=fill_k)

    sf_ref = f"Assumptions!$B${ass['r_safety_floor']}"
    for t in range(H):
        ci = 3 + t
        cl = get_column_letter(ci)
        pl = get_column_letter(ci - 1)
        _cell_set(ws, r_cash_open, ci, f"=Assumptions!$B${ass['r_unres_cash']}" if t == 0 else f"={pl}{r_cash_close}", S["f_link"] if t == 0 else S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_cash_cf, ci, f"={cl}{r_net_cf}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_cash_debt, ci, f"=Assumptions!{cl}{ass['r_debt_mat']}", S["f_link"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_cash_close, ci, f"={cl}{r_cash_open}+{cl}{r_cash_cf}-{cl}{r_cash_debt}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_cash_gap, ci, f"=MAX(0,{sf_ref}-{cl}{r_cash_close})", S["f_calc"], S["al_r"], S["FMT_NUM"])
        br_expr = (
            f"=IF({cl}{r_cash_close}<{sf_ref},"
            f"IF({cl}{r_cash_open}<={sf_ref},{t},"
            f"IF(({cl}{r_cash_cf}-{cl}{r_cash_debt})<0,{t}+({cl}{r_cash_open}-{sf_ref})/(-({cl}{r_cash_cf}-{cl}{r_cash_debt})),999)),999)"
        )
        _cell_set(ws, r_breach_t, ci, br_expr, S["f_note"], S["al_r"], S["FMT_NUM"])

    _cell_set(ws, r_cash_close, sum_col, f"=MIN(C{r_cash_close}:{last_l}{r_cash_close})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_cash_gap, sum_col, f"=MAX(C{r_cash_gap}:{last_l}{r_cash_gap})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, r_breach_t, sum_col, f'=IF(MIN(C{r_breach_t}:{last_l}{r_breach_t})>=999,"全周期充足",MIN(C{r_breach_t}:{last_l}{r_breach_t}))', S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    # 三、逐管线全周期活公式推演区块
    r = r_breach_t + 2
    ws.cell(r, 1, f"三、逐管线 {H} 年商业化爬坡、LOE 专利悬崖与 rNPV 活公式明细").font = S["f_sec"]
    r += 1

    sales_rows: List[int] = []
    nopat_rows: List[int] = []
    capex_rows: List[int] = []
    dnwc_rows: List[int] = []
    ms_rows: List[int] = []
    rd_rows: List[int] = []
    cf_rows: List[int] = []

    for idx, p in enumerate(pipes):
        pr = ass["pipe_rows"][idx]
        rd_r = ass["pipe_rd_rows"][idx]
        rdp_r = ass["pipe_rdp_rows"].get(idx)
        opm_r = ass["pipe_opm_rows"].get(idx)
        capex_r = ass["pipe_capex_rows"].get(idx)
        nwc_r = ass["pipe_nwc_rows"].get(idx)
        ms_map = ass["pipe_ms_rows"].get(idx) or {}
        ramp_info = ass["pipe_ramp_rows"].get(idx)

        ws.cell(
            r,
            1,
            f"【管线 #{idx + 1}】{p['name']}（{p.get('indication', '')} ｜ {p.get('stage', '')} ｜ 上市 {p['launch_year']} / 峰值 {p['peak_year']} / LOE {p['loe_year']}）",
        ).font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["管线推演科目", "单位"] + [f"{y}E" for y in years] + ["全周期合计 / rNPV", "公式说明"])
        r += 1

        r_fac = r
        r_sal = r + 1
        r_opm = r + 2
        r_nop = r + 3
        cur_r = r + 4
        r_capex = None
        if capex_r is not None:
            r_capex = cur_r
            cur_r += 1
        r_nwc_bal = None
        r_dnwc = None
        if nwc_r is not None:
            r_nwc_bal = cur_r
            r_dnwc = cur_r + 1
            cur_r += 2
        has_ms_fix = ("fix_tax" in ms_map) or ("fix_ntax" in ms_map)
        has_ms_pos = ("pos_tax" in ms_map) or ("pos_ntax" in ms_map)
        r_ms_fix = None
        r_ms_pos = None
        if has_ms_fix:
            r_ms_fix = cur_r
            cur_r += 1
        if has_ms_pos:
            r_ms_pos = cur_r
            cur_r += 1
        r_rd = cur_r
        r_cf = cur_r + 1
        r_pv = cur_r + 2

        sales_rows.append(r_sal)
        nopat_rows.append(r_nop)
        if r_capex is not None:
            capex_rows.append(r_capex)
        if r_dnwc is not None:
            dnwc_rows.append(r_dnwc)
        if r_ms_fix is not None:
            ms_rows.append(r_ms_fix)
        if r_ms_pos is not None:
            ms_rows.append(r_ms_pos)
        rd_rows.append(r_rd)
        cf_rows.append(r_cf)
        refs["pipe_detail_rows"].append({
            "idx": idx, "name": p["name"], "ass_row": pr,
            "r_fac": r_fac, "r_sal": r_sal, "r_opm": r_opm, "r_nop": r_nop,
            "r_capex": r_capex, "r_dnwc": r_dnwc, "r_ms_fix": r_ms_fix, "r_ms_pos": r_ms_pos,
            "r_rd": r_rd, "r_cf": r_cf, "r_pv": r_pv,
        })

        p_meta = [
            (r_fac, "爬坡 / LOE 曲线系数", "系数", "上市前0 / 爬坡期线性或自定义 / LOE后逐年衰减", "f_note", None, "b_grid"),
            (r_sal, "风险调整销售额 (Risk-Adj Sales)", unit, "公式：风险调整峰值销售 × 曲线系数", "f_calc_b", "fill_zebra", "b_grid"),
            (r_opm, "商业化营业利润率", "%", "引用 Assumptions", "f_link", None, "b_grid"),
            (r_nop, "商业化税后营业利润 (NOPAT)", unit, "公式：风险调整销售 × 营业利润率 × (1 − 税率)", "f_calc", None, "b_grid"),
        ]
        if r_capex is not None:
            p_meta.append((r_capex, "减：商业化 CapEx", unit, "公式：风险调整销售 × CapEx比例", "f_calc", None, "b_grid"))
        if r_nwc_bal is not None and r_dnwc is not None:
            p_meta.append((r_nwc_bal, "商业化 NWC 期末余额", unit, "公式：风险调整销售 × NWC比例", "f_note", None, "b_grid"))
            p_meta.append((r_dnwc, "减：商业化 ΔNWC", unit, "公式：本年 NWC 余额 − 上年 NWC 余额", "f_calc", None, "b_grid"))
        if r_ms_fix is not None:
            p_meta.append((r_ms_fix, "加：里程碑现金流 (独立概率·税后)", unit, "对外授权里程碑收入（独立概率）", "f_calc", None, "b_grid"))
        if r_ms_pos is not None:
            p_meta.append((r_ms_pos, "加：里程碑现金流 (挂钩管线PoS·税后)", unit, "对外授权里程碑收入（挂钩管线 PoS）", "f_calc", None, "b_grid"))
        p_meta.extend([
            (r_rd, "减：剩余研发投入 (有效 RD)", unit, "按 rd_stage_probs 折算或全额计入（严禁用 PoS 折减）", "f_calc", None, "b_grid"),
            (r_cf, "管线年度净现金流 (CF)", unit, "公式：NOPAT − CapEx − ΔNWC + 里程碑 − 有效研发", "f_calc_b", None, "b_grid"),
            (r_pv, "年度现金流现值 (PV -> 单管线 rNPV)", unit, "公式：管线 CF × 折现因子", "f_calc_b", "fill_key", "b_tot"),
        ])
        for rr, lbl, u_s, desc, fk, fill_k, bdr_k in p_meta:
            ws.cell(rr, 1, lbl).font = S[fk]
            _cell_set(ws, rr, 2, u_s, S["f_note"], S["al_c"])
            ws.cell(rr, sum_col + 1, desc).font = S["f_note"]
            style_row(ws, S, rr, sum_col + 1, border_key=bdr_k, fill_key=fill_k)

        for t in range(H):
            ci = 3 + t
            cl = get_column_letter(ci)
            pl = get_column_letter(ci - 1)
            yr = years[t]

            if ramp_info is not None:
                rc_row, rc_len = ramp_info
                rc_end = get_column_letter(2 + rc_len)
                ramp_e = f"INDEX(Assumptions!$C${rc_row}:${rc_end}${rc_row},1,MIN({rc_len},{yr}-Assumptions!$K${pr}+1))"
            else:
                ramp_e = f"({yr}-Assumptions!$K${pr}+1)/MAX(1,Assumptions!$L${pr}-Assumptions!$K${pr}+1)"

            fac_expr = (
                f"=IF({yr}<Assumptions!$K${pr},0,"
                f"IF({yr}>=Assumptions!$M${pr},(1-Assumptions!$N${pr})^({yr}-Assumptions!$M${pr}+1),"
                f"IF({yr}<=Assumptions!$L${pr},{ramp_e},1)))"
            )
            _cell_set(ws, r_fac, ci, fac_expr, S["f_calc"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, r_sal, ci, f"=Assumptions!$Q${pr}*{cl}{r_fac}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            opm_e = f"=Assumptions!{cl}{opm_r}" if opm_r is not None else f"=Assumptions!$O${pr}"
            _cell_set(ws, r_opm, ci, opm_e, S["f_link"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, r_nop, ci, f"={cl}{r_sal}*{cl}{r_opm}*(1-Assumptions!{cl}{ass['r_tax']})", S["f_calc"], S["al_r"], S["FMT_NUM"])

            cf_parts = [f"{cl}{r_nop}"]
            if r_capex is not None:
                _cell_set(ws, r_capex, ci, f"={cl}{r_sal}*Assumptions!{cl}{capex_r}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                cf_parts.append(f"-{cl}{r_capex}")
            if r_nwc_bal is not None and r_dnwc is not None:
                _cell_set(ws, r_nwc_bal, ci, f"={cl}{r_sal}*Assumptions!{cl}{nwc_r}", S["f_note"], S["al_r"], S["FMT_NUM"])
                dnwc_e = f"={cl}{r_nwc_bal}" if t == 0 else f"={cl}{r_nwc_bal}-{pl}{r_nwc_bal}"
                _cell_set(ws, r_dnwc, ci, dnwc_e, S["f_calc"], S["al_r"], S["FMT_NUM"])
                cf_parts.append(f"-{cl}{r_dnwc}")
            if r_ms_fix is not None:
                ft_parts = []
                if "fix_tax" in ms_map:
                    ft_parts.append(f"Assumptions!{cl}{ms_map['fix_tax']}*(1-Assumptions!{cl}{ass['r_tax']})")
                if "fix_ntax" in ms_map:
                    ft_parts.append(f"Assumptions!{cl}{ms_map['fix_ntax']}")
                _cell_set(ws, r_ms_fix, ci, f"={'+'.join(ft_parts)}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                cf_parts.append(f"+{cl}{r_ms_fix}")
            if r_ms_pos is not None:
                pt_parts = []
                if "pos_tax" in ms_map:
                    pt_parts.append(f"Assumptions!{cl}{ms_map['pos_tax']}*Assumptions!$D${pr}*(1-Assumptions!{cl}{ass['r_tax']})")
                if "pos_ntax" in ms_map:
                    pt_parts.append(f"Assumptions!{cl}{ms_map['pos_ntax']}*Assumptions!$D${pr}")
                _cell_set(ws, r_ms_pos, ci, f"={'+'.join(pt_parts)}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                cf_parts.append(f"+{cl}{r_ms_pos}")

            # 严禁用最终上市 PoS 折减研发投入：仅按显式 rd_stage_probs 折算，否则全额计入
            if rdp_r is not None:
                rd_e = f"=Assumptions!{cl}{rd_r}*Assumptions!{cl}{rdp_r}"
            else:
                rd_e = f"=Assumptions!{cl}{rd_r}"
            _cell_set(ws, r_rd, ci, rd_e, S["f_calc"], S["al_r"], S["FMT_NUM"])
            cf_parts.append(f"-{cl}{r_rd}")

            _cell_set(ws, r_cf, ci, f"={''.join(cf_parts)}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r_pv, ci, f"={cl}{r_cf}*{cl}${r_df}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

        sum_rows_p = [r_sal, r_nop, r_rd, r_cf, r_pv]
        for opt_r in (r_capex, r_dnwc, r_ms_fix, r_ms_pos):
            if opt_r is not None:
                sum_rows_p.append(opt_r)
        for rr in sum_rows_p:
            _cell_set(ws, rr, sum_col, f"=SUM(C{rr}:{last_l}{rr})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

        # 回填顶部管线汇总表（单管线 rNPV / 占比 / 每股贡献）
        sr = pipe_sum_rows[idx]
        _cell_set(ws, sr, 8, f"={sum_l}{r_pv}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, sr, 9, f"=IF($H${tot_r}<>0,H{sr}/$H${tot_r},0)", S["f_calc"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, sr, 10, f"=(H{sr}/Assumptions!$B${ass['r_shares']})/Assumptions!$B${ass['r_fx']}", S["f_calc_b"], S["al_r"], S["FMT_PX"])

        r = r_pv + 2

    # 回填 Section 2 聚合公式（严格引用下方各管线行）
    for t in range(H):
        ci = 3 + t
        cl = get_column_letter(ci)
        _cell_set(ws, r_tot_psales, ci, sum_cells_expr(cl, sales_rows), S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_rev, ci, f"={cl}{r_tot_psales}+{cl}{r_ex_rev}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_nopat, ci, sum_cells_expr(cl, nopat_rows), S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_capex, ci, sum_cells_expr(cl, capex_rows) if capex_rows else "=0", S["f_calc"] if capex_rows else S["f_note"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_dnwc, ci, sum_cells_expr(cl, dnwc_rows) if dnwc_rows else "=0", S["f_calc"] if dnwc_rows else S["f_note"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_ms, ci, sum_cells_expr(cl, ms_rows) if ms_rows else "=0", S["f_calc"] if ms_rows else S["f_note"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_rd, ci, sum_cells_expr(cl, rd_rows), S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_tot_pcf, ci, sum_cells_expr(cl, cf_rows), S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_net_cf, ci, f"={cl}{r_tot_pcf}+{cl}{r_ex_fcf}+{cl}{r_corp_ms}-{cl}{r_ovh_at}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_pv_ncf, ci, f"={cl}{r_net_cf}*{cl}{r_df}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    for rr in (r_tot_psales, r_tot_rev, r_tot_nopat, r_tot_capex, r_tot_dnwc, r_tot_ms, r_tot_rd, r_tot_pcf, r_net_cf, r_pv_ncf):
        _cell_set(ws, rr, sum_col, f"=SUM(C{rr}:{last_l}{rr})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

    set_widths(ws, [30, 12] + [13] * H + [16, 34])
    return refs


def _rnpv_build_valuation_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    ass: Dict[str, Any],
    pipe: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    ccy = M.get("currency", "CNY")
    p_ccy = M.get("price_currency", ccy)
    p_q = qsh("研发管线与rNPV")
    sum_l = pipe["sum_col_l"]

    banner(
        ws,
        S,
        5,
        f"{name}（{code}）· 创新药管线双方法估值汇总（管线 rNPV + 峰值销售倍数）",
        f"单位：{unit} ｜ 汇报币种：{ccy} / 交易币种：{p_ccy} ｜ 全原生活公式桥接",
    )

    refs: Dict[str, Any] = {}
    r = 4
    ws.cell(r, 1, "一、管线基准 rNPV 与风险调整峰值销售倍数双方法估值桥接").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["估值桥接科目", "方法1: 管线基准 rNPV", "方法2: 峰值销售倍数", "基准均值", "说明"])
    r += 1

    r_pipe_v = r
    r_ex_v = r + 1
    r_corp_ms_v = r + 2
    r_ovh_v = r + 3
    r_ev = r + 4
    r_nc = r + 5
    r_min = r + 6
    r_eqv = r + 7
    r_vrep = r + 8
    r_vps = r + 9
    r_cur = r + 10
    r_dev = r + 11
    refs.update({
        "r_pipe_v": r_pipe_v, "r_ex_v": r_ex_v, "r_corp_ms_v": r_corp_ms_v, "r_ovh_v": r_ovh_v, "r_ev": r_ev,
        "r_nc": r_nc, "r_min": r_min, "r_eqv": r_eqv, "r_vrep": r_vrep,
        "r_vps": r_vps, "r_cur": r_cur, "r_dev": r_dev,
    })

    rows_spec = [
        (r_pipe_v, f"核心管线组合价值 ({unit})", f"={p_q}!{pipe['tot_rnpv_cell']}", f"={p_q}!{pipe['tot_rap_cell']}*Assumptions!$B${ass['r_pmult']}", "—", S["FMT_NUM"], "左=Σ单管线rNPV ｜ 右=Σ风险调整峰值×倍数", None, "b_grid"),
        (r_ex_v, f"加：既有商业化业务现值 ({unit})", f"={p_q}!{sum_l}{pipe['r_pv_ex']}", f"={p_q}!{sum_l}{pipe['r_pv_ex']}", "—", S["FMT_NUM"], "成熟商业化品种现金流现值", None, "b_grid"),
        (r_corp_ms_v, f"加：公司级里程碑收入现值 ({unit})", f"={p_q}!{sum_l}{pipe['r_pv_corp_ms']}", f"={p_q}!{sum_l}{pipe['r_pv_corp_ms']}", "—", S["FMT_NUM"], "公司级对外授权里程碑现值", None, "b_grid"),
        (r_ovh_v, f"减：总部未分配费用现值 ({unit})", f"=-{p_q}!{sum_l}{pipe['r_pv_ovh']}", f"=-{p_q}!{sum_l}{pipe['r_pv_ovh']}", "—", S["FMT_NUM"], "平台 SG&A 与未分配费用现值", None, "b_grid"),
        (r_ev, f"企业价值 (EV, {unit})", f"=SUM(B{r_pipe_v}:B{r_ovh_v})", f"=SUM(C{r_pipe_v}:C{r_ovh_v})", f"=AVERAGE(B{r_ev}:C{r_ev})", S["FMT_NUM"], "管线 + 既有业务 + 公司里程碑 − 总部费用", "fill_zebra", "b_tot"),
        (r_nc, f"加：净现金 (-Net Debt, {unit})", f"=-Assumptions!$B${ass['r_nd']}", f"=-Assumptions!$B${ass['r_nd']}", f"=-Assumptions!$B${ass['r_nd']}", S["FMT_NUM"], "正值=净现金，负值=净负债", None, "b_grid"),
        (r_min, f"减：少数股东权益 ({unit})", f"=-Assumptions!$B${ass['r_min']}", f"=-Assumptions!$B${ass['r_min']}", f"=-Assumptions!$B${ass['r_min']}", S["FMT_NUM"], "扣除少数股东权益", None, "b_grid"),
        (r_eqv, f"归母股权价值 (Equity Value, {unit})", f"=B{r_ev}+B{r_nc}+B{r_min}", f"=C{r_ev}+C{r_nc}+C{r_min}", f"=AVERAGE(B{r_eqv}:C{r_eqv})", S["FMT_NUM"], "EV − Net Debt − Minority", "fill_zebra", "b_tot"),
        (r_vrep, f"每股价值 ({ccy})", f"=B{r_eqv}/Assumptions!$B${ass['r_shares']}", f"=C{r_eqv}/Assumptions!$B${ass['r_shares']}", f"=AVERAGE(B{r_vrep}:C{r_vrep})", S["FMT_PX"], "汇报币种每股内在价值", None, "b_grid"),
        (r_vps, f"每股理论价值 ({p_ccy})", f"=B{r_vrep}/Assumptions!$B${ass['r_fx']}", f"=C{r_vrep}/Assumptions!$B${ass['r_fx']}", f"=AVERAGE(B{r_vps}:C{r_vps})", S["FMT_PX"], "交易币种每股内在价值（核心估值锚）", "fill_key", "b_tot"),
        (r_cur, f"当前收盘价 ({p_ccy})", f"=Assumptions!$B${ass['r_px']}", f"=Assumptions!$B${ass['r_px']}", f"=Assumptions!$B${ass['r_px']}", S["FMT_PX"], M.get("price_date", "最新收盘"), None, "b_grid"),
        (r_dev, "现价偏离度 (%)", f"=IF(B{r_vps}>0,(B{r_cur}-B{r_vps})/B{r_vps},0)", f"=IF(C{r_vps}>0,(C{r_cur}-C{r_vps})/C{r_vps},0)", f"=IF(D{r_vps}>0,(D{r_cur}-D{r_vps})/D{r_vps},0)", S["FMT_DIFF"], "负值=低估，正值=高估", "fill_key", "b_tot"),
    ]
    for rr, lbl, fb, fc, fd, fmt, desc, fill_k, bdr_k in rows_spec:
        is_key = rr in (r_ev, r_eqv, r_vps, r_dev)
        ws.cell(rr, 1, lbl).font = S["f_calc_b"] if is_key else S["f_sub"]
        for ci, ex in ((2, fb), (3, fc), (4, fd)):
            if ex == "—":
                _cell_set(ws, rr, ci, "—", S["f_note"], S["al_c"])
            else:
                is_lnk = "!" in ex and not any(op in ex for op in ("+", "*", "/")) and not ex.startswith("=-")
                fnt = (S["f_link_b"] if is_key else S["f_link"]) if is_lnk else (S["f_calc_b"] if is_key else S["f_calc"])
                _cell_set(ws, rr, ci, ex, fnt, S["al_r"], fmt)
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, border_key=bdr_k, fill_key=fill_k, height=22 if is_key else 20)

    # 二、逐年现金余额法跑道与现价隐含预期校验
    r = r_dev + 2
    ws.cell(r, 1, "二、逐年现金余额法跑道安全边际与现价隐含预期校验（Reverse Implied）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["逆向与安全边际指标", "现价隐含 / 实测值", "模型基准值", "偏差 / 利差", "说明"])
    r += 1

    r_tc, r_burn, r_runway, r_pre_gap, r_peak_gap = r, r + 1, r + 2, r + 3, r + 4
    r_iev, r_ipev, r_ipm, r_iw, r_ipos = r + 5, r + 6, r + 7, r + 8, r + 9
    refs.update({
        "r_tc": r_tc, "r_burn": r_burn, "r_runway": r_runway,
        "r_pre_gap": r_pre_gap, "r_peak_gap": r_peak_gap,
        "r_iev": r_iev, "r_ipev": r_ipev, "r_ipm": r_ipm, "r_iw": r_iw, "r_ipos": r_ipos,
    })

    rev_imp = R.get("reverse_implied") or {}
    burn_e = f"=Assumptions!$B${ass['r_burn_ov']}" if ass["has_burn_ov"] else f"=MAX(0,-({p_q}!C{pipe['r_net_cf']}-{p_q}!C{pipe['r_cash_debt']}))"
    imp_w = rev_imp.get("implied_wacc")
    imp_pos = rev_imp.get("implied_pos_multiplier")

    chk_rows = [
        (r_tc, f"非受限可用现金 ({unit})", f"=Assumptions!$B${ass['r_unres_cash']}", f"=-Assumptions!$B${ass['r_nd']}", "—", S["FMT_NUM"], None, "左=非受限现金（跑道起点） ｜ 右=净现金"),
        (r_burn, f"首年净现金消耗 Cash Burn ({unit})", burn_e, "—", "—", S["FMT_NUM"], None, "首年净现金流出（含到期债务）或显式覆写"),
        (r_runway, "现金跑道 Cash Runway (逐年余额法, 年)", f"={p_q}!{sum_l}{pipe['r_breach_t']}", 2.0, "—", S["FMT_NUM"], None, "逐年余额法首次跌破安全底线年数（<2年警惕融资稀释）"),
        (r_pre_gap, f"上市前累计资金缺口 Pre-Launch Gap ({unit})", f"=MAX({p_q}!C{pipe['r_cash_gap']}:{pipe['pre_launch_end_col']}{pipe['r_cash_gap']})", 0.0, "—", S["FMT_NUM"], None, f"最早管线上市({pipe['earliest_launch_year']})前相对安全底线的最大资金缺口"),
        (r_peak_gap, f"全周期峰值资金缺口 Peak Gap ({unit})", f"={p_q}!{sum_l}{pipe['r_cash_gap']}", 0.0, "—", S["FMT_NUM"], None, "全预测期内相对安全底线的最大资金缺口"),
        (r_iev, f"现价隐含企业价值 EV ({unit})", f"=Assumptions!$B${ass['r_px']}*Assumptions!$B${ass['r_fx']}*Assumptions!$B${ass['r_shares']}+Assumptions!$B${ass['r_nd']}+Assumptions!$B${ass['r_min']}", f"=B{r_ev}", f"=IF(C{r_iev}<>0,B{r_iev}/C{r_iev}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "现价隐含 EV vs rNPV EV"),
        (r_ipev, f"现价隐含管线 EV ({unit})", f"=B{r_iev}-B{r_ex_v}-B{r_corp_ms_v}+{p_q}!{sum_l}{pipe['r_pv_ovh']}", f"=B{r_pipe_v}", f"=IF(C{r_ipev}<>0,B{r_ipev}/C{r_ipev}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "扣除既有业务、公司里程碑与总部后的隐含管线定价"),
        (r_ipm, "现价隐含峰值销售倍数 (x)", f"=IF({p_q}!{pipe['tot_rap_cell']}>0,B{r_ipev}/{p_q}!{pipe['tot_rap_cell']},0)", f"=Assumptions!$B${ass['r_pmult']}", f"=B{r_ipm}-C{r_ipm}", S["FMT_MULT"], '+0.0"x";-0.0"x";0.0"x"', "隐含管线 EV ÷ 风险调整峰值销售合计"),
        (r_iw, "现价隐含 WACC [外部反推快照]", imp_w if imp_w is not None else "N/A", f"=Assumptions!$B${ass['r_wacc']}", f"=B{r_iw}-C{r_iw}" if imp_w is not None else "N/A", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "Python 二分法求解 [外部反推快照]，隐含 WACC > 模型代表低估"),
        (r_ipos, "现价隐含 PoS 乘数 [外部反推快照]", imp_pos if imp_pos is not None else "N/A", 1.0, f"=B{r_ipos}-C{r_ipos}" if imp_pos is not None else "N/A", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "Python 二分法求解 [外部反推快照]，<1.0x 表示市场对 PoS 定价保守"),
    ]
    for rr, lbl, fb, fc, fd, fmt, dfmt, desc in chk_rows:
        ws.cell(rr, 1, lbl).font = S["f_sub"]
        if fb in ("N/A", "—"):
            _cell_set(ws, rr, 2, fb, S["f_note"], S["al_c"])
        elif isinstance(fb, (int, float)):
            _cell_set(ws, rr, 2, float(fb), S["f_in_b"], S["al_r"], fmt)
        else:
            _cell_set(ws, rr, 2, fb, S["f_calc_b"], S["al_r"], fmt)
        if fc in ("N/A", "—"):
            _cell_set(ws, rr, 3, fc, S["f_note"], S["al_c"])
        elif isinstance(fc, (int, float)):
            _cell_set(ws, rr, 3, float(fc), S["f_in"], S["al_r"], fmt)
        else:
            _cell_set(ws, rr, 3, fc, S["f_link"] if "!" in str(fc) else S["f_calc"], S["al_r"], fmt)
        if fd in ("N/A", "—"):
            _cell_set(ws, rr, 4, fd, S["f_note"], S["al_c"])
        else:
            _cell_set(ws, rr, 4, fd, S["f_calc_b"], S["al_r"], dfmt)
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, fill_key="fill_zebra" if rr in (r_runway, r_ipm) else None)

    next_r = r_ipos + 1
    if "r_sec_px" in ass:
        _, dl_rows = _write_dual_listing_on_summary(
            ws, M, S, next_r,
            f"B{r_vrep}", f"C{r_vrep}", f"D{r_vrep}",
            f"Assumptions!$B${ass['r_px']}", f"Assumptions!$B${ass['r_fx']}",
            f"Assumptions!$B${ass['r_sec_px']}", f"Assumptions!$B${ass['r_sec_fx']}",
            "管线rNPV", "峰值倍数",
        )
        refs["dl_rows"] = dl_rows
    else:
        refs["dl_rows"] = None

    set_widths(ws, [34, 18, 18, 16, 40])
    return refs


def _rnpv_build_sensitivity_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
    pipe: Dict[str, Any],
) -> Dict[str, Optional[str]]:
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    H = len(years)
    p_q = qsh("研发管线与rNPV")
    sens_refs: Dict[str, Optional[str]] = {"pgm_base_cell": None, "em_base_cell": None}

    s_pgm = R["sensitivity_pgm"]
    s_em = R["sensitivity_em"]
    wacc_axis = s_pgm["wacc_axis"]
    pos_axis = [row["axis_value"] for row in s_pgm["rows"]]
    peak_axis = [row["axis_value"] for row in s_em["rows"]]
    n_w = len(wacc_axis)
    base_wacc = float(R["wacc"])

    banner(
        ws,
        S,
        max(6, max(n_w + 1, H + 2)),
        f"{name}（{code}）· 创新药管线双维度全活公式敏感性分析（{p_ccy}/股）",
        "表1：WACC × PoS 乘数（单管线 PoS 严格封顶 100%） ｜ 表2：WACC × 峰值销售乘数 ｜ 100% 原生活公式",
    )

    sh_ref = f"Assumptions!$B${ass['r_shares']}"
    fx_ref = f"Assumptions!$B${ass['r_fx']}"
    nd_ref = f"Assumptions!$B${ass['r_nd']}"
    min_ref = f"Assumptions!$B${ass['r_min']}"
    ex_scalar = "0" if ass["has_ex_fcf"] else f"Assumptions!$B${ass['r_ex_pv']}"

    # 辅助区位置规划：表1(rows 6..6+len(pos)-1) -> 表2 -> 底部紧凑附表（PoS 乘数各年精确组合净现金流）
    r_g1_title = 4
    r_g1_hdr = 5
    r_g1_start = 6
    r_g2_title = r_g1_start + len(pos_axis) + 2
    r_g2_hdr = r_g2_title + 1
    r_g2_start = r_g2_hdr + 1
    r_aux_title = r_g2_start + len(peak_axis) + 2
    r_aux_hdr = r_aux_title + 1
    r_aux_start = r_aux_hdr + 1

    # 写入底部紧凑附表：各 PoS 乘数下年度精确组合净现金流（单管线 PoS 封顶 100%，研发不随 PoS 折减）
    ws.cell(r_aux_title, 1, "附表：各 PoS 乘数情景年度精确组合净现金流（供表 1 活公式引用，单管线 PoS 封顶 100%，RD 独立于 PoS）").font = S["f_sec"]
    tbl_hdr(ws, S, r_aux_hdr, ["PoS 乘数"] + [f"{y}E" for y in years])
    for i, pm in enumerate(pos_axis):
        ar = r_aux_start + i
        _cell_set(ws, ar, 1, pm, S["f_in_b"], S["al_c"], S["FMT_MULT"])
        for t in range(H):
            ci = 2 + t
            pcl = get_column_letter(3 + t)
            terms = []
            for pd in pipe["pipe_detail_rows"]:
                pr = pd["ass_row"]
                ratio_e = f"IF(Assumptions!$D${pr}>0,MIN(1,Assumptions!$D${pr}*$A{ar})/Assumptions!$D${pr},0)"
                pos_scaled = [f"{p_q}!{pcl}${pd['r_nop']}"]
                if pd.get("r_capex") is not None:
                    pos_scaled.append(f"-{p_q}!{pcl}${pd['r_capex']}")
                if pd.get("r_dnwc") is not None:
                    pos_scaled.append(f"-{p_q}!{pcl}${pd['r_dnwc']}")
                if pd.get("r_ms_pos") is not None:
                    pos_scaled.append(f"+{p_q}!{pcl}${pd['r_ms_pos']}")
                part_expr = f"(({''.join(pos_scaled)})*{ratio_e}"
                if pd.get("r_ms_fix") is not None:
                    part_expr += f"+{p_q}!{pcl}${pd['r_ms_fix']}"
                part_expr += f"-{p_q}!{pcl}${pd['r_rd']})"
                terms.append(part_expr)
            pipe_sum_e = "+".join(terms) if terms else "0"
            ex_e = f"+{p_q}!{pcl}${pipe['r_ex_fcf']}" if ass["has_ex_fcf"] else ""
            cms_e = f"+{p_q}!{pcl}${pipe['r_corp_ms']}" if ass["has_corp_ms"] else ""
            expr = f"={pipe_sum_e}{ex_e}{cms_e}-{p_q}!{pcl}${pipe['r_ovh_at']}"
            _cell_set(ws, ar, ci, expr, S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, ar, 1 + H)

    # 表 1: WACC × PoS 乘数
    ws.cell(r_g1_title, 1, f"一、管线基准 rNPV 敏感性：PoS 乘数（行） × WACC（列）（单位：{p_ccy}）").font = S["f_sec"]
    _cell_set(ws, r_g1_hdr, 1, "PoS乘数 \\ WACC", S["f_hdr"], S["al_c"]).fill = S["fill_navy"]
    ws.cell(r_g1_hdr, 1).border = S["b_grid"]
    for j, wv in enumerate(wacc_axis):
        c = _cell_set(ws, r_g1_hdr, 2 + j, wv, S["f_hdr"], S["al_c"], S["FMT_PCT2"])
        c.fill, c.border = S["fill_navy"], S["b_grid"]
    ws.row_dimensions[r_g1_hdr].height = 22

    for i, pm in enumerate(pos_axis):
        rr = r_g1_start + i
        ar = r_aux_start + i
        c_ax = _cell_set(ws, rr, 1, pm, S["f_in_b"], S["al_c"], S["FMT_MULT"])
        c_ax.fill, c_ax.border = S["fill_sub"], S["b_grid"]
        for j, wv in enumerate(wacc_axis):
            ci = 2 + j
            col_l = get_column_letter(ci)
            w_cell = f"{col_l}${r_g1_hdr}"
            pv_terms = [f"{get_column_letter(2 + t)}${ar}/((1+{w_cell})^{t + 1})" for t in range(H)]
            expr = f"=({'+'.join(pv_terms)}+{ex_scalar}-{nd_ref}-{min_ref})/{sh_ref}/{fx_ref}"
            is_center = abs(wv - base_wacc) < 1e-5 and abs(pm - 1.0) < 1e-4
            if is_center:
                sens_refs["pgm_base_cell"] = f"{col_l}{rr}"
            c = _cell_set(ws, rr, ci, expr, S["f_calc_b"] if is_center else S["f_calc"], S["al_r"], S["FMT_PX"])
            c.fill = S["fill_key"] if is_center else (S["fill_zebra"] if i % 2 == 1 else openpyxl.styles.PatternFill(fill_type=None))
            c.border = S["b_base"] if is_center else S["b_grid"]
        ws.row_dimensions[rr].height = 20

    # 表 2: WACC × 峰值销售乘数
    ws.cell(r_g2_title, 1, f"二、管线基准 rNPV 敏感性：峰值销售乘数（行） × WACC（列）（单位：{p_ccy}）").font = S["f_sec"]
    _cell_set(ws, r_g2_hdr, 1, "峰值乘数 \\ WACC", S["f_hdr"], S["al_c"]).fill = S["fill_navy"]
    ws.cell(r_g2_hdr, 1).border = S["b_grid"]
    for j, wv in enumerate(wacc_axis):
        c = _cell_set(ws, r_g2_hdr, 2 + j, wv, S["f_hdr"], S["al_c"], S["FMT_PCT2"])
        c.fill, c.border = S["fill_navy"], S["b_grid"]
    ws.row_dimensions[r_g2_hdr].height = 22

    for i, sm_v in enumerate(peak_axis):
        rr = r_g2_start + i
        c_ax = _cell_set(ws, rr, 1, sm_v, S["f_in_b"], S["al_c"], S["FMT_MULT"])
        c_ax.fill, c_ax.border = S["fill_sub"], S["b_grid"]
        for j, wv in enumerate(wacc_axis):
            ci = 2 + j
            col_l = get_column_letter(ci)
            w_cell = f"{col_l}${r_g2_hdr}"
            pv_terms = []
            for t in range(H):
                pcl = get_column_letter(3 + t)
                ex_e = f"+{p_q}!${pcl}${pipe['r_ex_fcf']}" if ass["has_ex_fcf"] else ""
                cms_e = f"+{p_q}!${pcl}${pipe['r_corp_ms']}" if ass["has_corp_ms"] else ""
                cf_e = (
                    f"(({p_q}!${pcl}${pipe['r_tot_nopat']}-{p_q}!${pcl}${pipe['r_tot_capex']}-{p_q}!${pcl}${pipe['r_tot_dnwc']})*$A{rr}"
                    f"+{p_q}!${pcl}${pipe['r_tot_ms']}-{p_q}!${pcl}${pipe['r_tot_rd']}{ex_e}{cms_e}-{p_q}!${pcl}${pipe['r_ovh_at']})"
                )
                pv_terms.append(f"{cf_e}/((1+{w_cell})^{t + 1})")
            expr = f"=({'+'.join(pv_terms)}+{ex_scalar}-{nd_ref}-{min_ref})/{sh_ref}/{fx_ref}"
            is_center = abs(wv - base_wacc) < 1e-5 and abs(sm_v - 1.0) < 1e-4
            if is_center:
                sens_refs["em_base_cell"] = f"{col_l}{rr}"
            c = _cell_set(ws, rr, ci, expr, S["f_calc_b"] if is_center else S["f_calc"], S["al_r"], S["FMT_PX"])
            c.fill = S["fill_key"] if is_center else (S["fill_zebra"] if i % 2 == 1 else openpyxl.styles.PatternFill(fill_type=None))
            c.border = S["b_base"] if is_center else S["b_grid"]
        ws.row_dimensions[rr].height = 20

    set_widths(ws, [18] + [12] * max(n_w, H))
    return sens_refs


def _rnpv_build_scenarios_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    rm = M["rnpv_model"]
    pipes = rm["pipelines"]
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    H = len(years)
    scens = M.get("scenarios") or []

    banner(
        ws,
        S,
        11,
        f"{name}（{code}）· 创新药管线临床多情景推演与概率加权估值（Scenarios）",
        "每情景独立按管线级 PoS/上市延迟/峰值/研发/WACC 全活公式推演 ｜ 汇总采用 SUMPRODUCT 加权",
    )

    tbl_hdr(
        ws,
        S,
        4,
        [
            "情景名称", "概率权重", "临床与商业化情景假设", "WACC", "峰值倍数",
            "管线 rNPV 合计", "风险调整峰值销售", f"管线 rNPV ({p_ccy})",
            f"峰值倍数 ({p_ccy})", f"情景中枢 ({p_ccy})", "较现价空间(%)",
        ],
    )

    if not scens:
        ws.cell(5, 1, "未配置 scenarios 情景数组，默认引用基准估值。").font = S["f_note"]
        set_widths(ws, [22, 10, 34, 10, 10, 15, 15, 13, 13, 13, 13])
        return {"wavg_row": None, "wavg_mid_cell": None}

    r_wavg = 5 + len(scens)
    calc_r = r_wavg + 2
    sum_col_s = 4 + H
    sum_l_s = get_column_letter(sum_col_s)
    last_l_s = get_column_letter(3 + H)

    for si, sc in enumerate(scens):
        sum_r = 5 + si
        ov = sc.get("overrides") or {}
        ws.cell(sum_r, 1, sc["name"]).font = S["f_sub"]
        _cell_set(ws, sum_r, 2, float(sc["weight"]), S["f_in"], S["al_r"], S["FMT_PCT"])
        ws.cell(sum_r, 3, str(sc.get("note", ""))[:90]).font = S["f_note"]

        # 情景 WACC 公式
        if ov.get("wacc") is not None:
            _cell_set(ws, sum_r, 4, float(ov["wacc"]), S["f_in"], S["al_r"], S["FMT_PCT2"])
        elif ov.get("wacc_add") is not None:
            _cell_set(ws, sum_r, 4, f"=Assumptions!$B${ass['r_wacc']}+({float(ov['wacc_add'])})", S["f_calc"], S["al_r"], S["FMT_PCT2"])
        elif any(k in ov and ov[k] is not None for k in ("beta", "rf", "erp", "size_premium", "specific_premium", "rd", "tax_rate")):
            rf_e = str(float(ov["rf"])) if ov.get("rf") is not None else f"Assumptions!$B${ass['r_rf']}"
            erp_e = str(float(ov["erp"])) if ov.get("erp") is not None else f"Assumptions!$B${ass['r_erp']}"
            b_e = str(float(ov["beta"])) if ov.get("beta") is not None else f"Assumptions!$B${ass['r_beta']}"
            sz_e = str(float(ov["size_premium"])) if ov.get("size_premium") is not None else f"Assumptions!$B${ass['r_size']}"
            sp_e = str(float(ov["specific_premium"])) if ov.get("specific_premium") is not None else f"Assumptions!$B${ass['r_spec']}"
            rd_e = str(float(ov["rd"])) if ov.get("rd") is not None else f"Assumptions!$B${ass['r_rd_rate']}"
            tr_o = ov.get("tax_rate")
            tr_e = str(float(tr_o[-1]) if isinstance(tr_o, list) and tr_o else float(tr_o)) if tr_o is not None else f"Assumptions!$B${ass['r_wacc_tr']}"
            _cell_set(ws, sum_r, 4, f"=Assumptions!$B${ass['r_we']}*({rf_e}+{b_e}*{erp_e}+{sz_e}+{sp_e})+Assumptions!$B${ass['r_wd']}*{rd_e}*(1-{tr_e})", S["f_calc"], S["al_r"], S["FMT_PCT2"])
        else:
            _cell_set(ws, sum_r, 4, f"=Assumptions!$B${ass['r_wacc']}", S["f_link"], S["al_r"], S["FMT_PCT2"])

        if ov.get("peak_sales_multiple") is not None:
            _cell_set(ws, sum_r, 5, float(ov["peak_sales_multiple"]), S["f_in"], S["al_r"], S["FMT_MULT"])
        else:
            _cell_set(ws, sum_r, 5, f"=Assumptions!$B${ass['r_pmult']}", S["f_link"], S["al_r"], S["FMT_MULT"])

        # 情景独立管线推演区块
        ws.cell(calc_r, 1, f"【情景推演 #{si + 1}】{sc['name']}（权重 {float(sc['weight'])*100:.0f}%）").font = S["f_sec"]
        calc_r += 1
        tbl_hdr(ws, S, calc_r, ["管线 / 汇总项", "生效 PoS", "风险调整峰值"] + [f"{y}E PV(CF)" for y in years] + ["单管线 rNPV"])
        calc_r += 1

        g_pos_sc = float(ov.get("pos_scale", 1.0))
        g_pk_sc = float(ov.get("peak_sales_scale", 1.0))
        g_delay = int(ov.get("launch_delay_years", 0))
        g_rd_sc = float(ov.get("rd_scale", 1.0))
        g_opm_add = float(ov.get("op_margin_add", 0.0))
        pipe_ovs = ov.get("pipeline_overrides") or {}
        tax_ov = ov.get("tax_rate")

        p_start_r = calc_r
        for idx, p in enumerate(pipes):
            rr = calc_r
            pr = ass["pipe_rows"][idx]
            rd_r = ass["pipe_rd_rows"][idx]
            rdp_r = ass["pipe_rdp_rows"].get(idx)
            opm_r = ass["pipe_opm_rows"].get(idx)
            pov = pipe_ovs.get(p["name"]) or pipe_ovs.get(str(idx)) or {}

            ws.cell(rr, 1, p["name"]).font = S["f_sub"]
            base_pos_e = str(float(pov["pos"])) if pov.get("pos") is not None else f"Assumptions!$D${pr}"
            pos_sc = float(pov.get("pos_scale", g_pos_sc))
            _cell_set(ws, rr, 2, f"=MAX(0,MIN(1,{base_pos_e}*{pos_sc}))", S["f_calc"], S["al_r"], S["FMT_PCT"])

            pk_sc = float(pov.get("peak_sales_scale", g_pk_sc))
            roy_e = str(float(pov["royalty_rate"])) if pov.get("royalty_rate") is not None else f"Assumptions!$J${pr}"
            if any(k in pov for k in ("target_patients", "diagnosis_treat_rate", "peak_share", "annual_price", "scale_factor")):
                pat_e = str(float(pov["target_patients"])) if pov.get("target_patients") is not None else f"Assumptions!$E${pr}"
                dia_e = str(float(pov["diagnosis_treat_rate"])) if pov.get("diagnosis_treat_rate") is not None else f"Assumptions!$F${pr}"
                sh_e = str(float(pov["peak_share"])) if pov.get("peak_share") is not None else f"Assumptions!$G${pr}"
                ap_e = str(float(pov["annual_price"])) if pov.get("annual_price") is not None else f"Assumptions!$H${pr}"
                sf_e = str(float(pov["scale_factor"])) if pov.get("scale_factor") is not None else f"Assumptions!$I${pr}"
                pk_unadj_e = f"({pat_e}*{dia_e}*{sh_e}*{ap_e}*{sf_e}*{pk_sc})"
            else:
                pk_unadj_e = f"(Assumptions!$P${pr}*{pk_sc})"
            _cell_set(ws, rr, 3, f"={pk_unadj_e}*B{rr}*(1-{roy_e})", S["f_calc"], S["al_r"], S["FMT_NUM"])

            delay = int(pov.get("launch_delay_years", g_delay))
            launch_y = int(pov.get("launch_year", p["launch_year"])) + delay
            if pov.get("peak_year") is not None:
                peak_y = int(pov["peak_year"])
            else:
                peak_y = int(p["peak_year"]) + delay
            loe_y = int(pov.get("loe_year", p["loe_year"]))
            loe_dec = float(pov.get("loe_decay_rate", p.get("loe_decay_rate", 0.30)))
            ramp_c = pov.get("ramp_curve", p.get("ramp_curve"))
            opm_add = float(pov.get("op_margin_add", g_opm_add))
            rd_sc = float(pov.get("rd_scale", g_rd_sc))
            rd_sp_ov = pov.get("rd_stage_probs")
            capex_cfg_s = pov.get("commercial_capex_pct", p.get("commercial_capex_pct", rm.get("commercial_capex_pct", 0.0)))
            nwc_cfg_s = pov.get("commercial_nwc_pct", p.get("commercial_nwc_pct", rm.get("commercial_nwc_pct", 0.0)))
            p_ms_cfg = pov.get("milestones", p.get("milestones")) or []
            p_ms_by_y: Dict[int, List[Dict[str, Any]]] = {}
            for ms in p_ms_cfg:
                if isinstance(ms, dict) and ms.get("year") is not None:
                    p_ms_by_y.setdefault(int(ms["year"]), []).append(ms)
            prev_nwc_fac = 0.0

            for t in range(H):
                ci = 4 + t
                acl = get_column_letter(3 + t)
                yr = years[t]
                if yr < launch_y:
                    cf_fac = 0.0
                elif yr >= loe_y:
                    cf_fac = (1.0 - loe_dec) ** (yr - loe_y + 1)
                elif yr <= peak_y:
                    if isinstance(ramp_c, list) and ramp_c:
                        age = yr - launch_y
                        cf_fac = float(ramp_c[age]) if age < len(ramp_c) else float(ramp_c[-1])
                    else:
                        cf_fac = (yr - launch_y + 1) / max(1, peak_y - launch_y + 1)
                else:
                    cf_fac = 1.0

                if pov.get("commercial_op_margin") is not None:
                    opm_e = f"({val_at(pov['commercial_op_margin'], t, 0.35)}+({opm_add}))"
                elif opm_r is not None:
                    opm_e = f"(Assumptions!{acl}{opm_r}+({opm_add}))"
                else:
                    opm_e = f"(Assumptions!$O${pr}+({opm_add}))"

                tr_e = str(val_at(tax_ov, t, 0.15)) if tax_ov is not None else f"Assumptions!{acl}{ass['r_tax']}"
                capex_pct_t = val_at(capex_cfg_s, t, 0.0)
                nwc_pct_t = val_at(nwc_cfg_s, t, 0.0)
                cur_nwc_fac = cf_fac * nwc_pct_t
                dnwc_fac = cur_nwc_fac - prev_nwc_fac
                prev_nwc_fac = cur_nwc_fac

                com_term = f"($C{rr}*{cf_fac:.10f}*{opm_e}*(1-{tr_e}))"
                if abs(capex_pct_t) > 1e-12:
                    com_term += f"-($C{rr}*{cf_fac * capex_pct_t:.10f})"
                if abs(dnwc_fac) > 1e-12:
                    com_term += f"-($C{rr}*({dnwc_fac:.10f}))"

                ms_terms = []
                for ms in p_ms_by_y.get(yr, []):
                    amt = float(ms.get("amount", 0.0))
                    if abs(amt) < 1e-12:
                        continue
                    prob_e = f"B{rr}" if bool(ms.get("use_pipeline_pos", False)) else str(float(ms.get("prob", ms.get("probability", 1.0))))
                    tax_e = f"(1-{tr_e})" if bool(ms.get("taxable", True)) else "1"
                    ms_terms.append(f"({amt}*{prob_e}*{tax_e})")
                ms_e = ("+" + "+".join(ms_terms)) if ms_terms else ""

                rd_base = str(alt_valuations._val_at_zero_pad(pov["rd_costs"], t, yr, 0.0)) if pov.get("rd_costs") is not None else f"Assumptions!{acl}{rd_r}"
                if rd_sp_ov is not None:
                    rd_eff_e = f"({rd_base}*{rd_sc}*{val_at(rd_sp_ov, t, 1.0)})"
                elif rdp_r is not None:
                    rd_eff_e = f"({rd_base}*{rd_sc}*Assumptions!{acl}{rdp_r})"
                else:
                    rd_eff_e = f"({rd_base}*{rd_sc})"

                pv_expr = f"=({com_term}{ms_e}-{rd_eff_e})/((1+$D${sum_r})^{t + 1})"
                _cell_set(ws, rr, ci, pv_expr, S["f_calc"], S["al_r"], S["FMT_NUM"])

            _cell_set(ws, rr, sum_col_s, f"=SUM(D{rr}:{last_l_s}{rr})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            style_row(ws, S, rr, sum_col_s)
            calc_r += 1

        # 情景管线合计、既有业务、公司级里程碑与总部费用行
        r_ptot = calc_r
        r_ex_s = calc_r + 1
        r_cms_s = calc_r + 2
        r_ovh_s = calc_r + 3
        ws.cell(r_ptot, 1, "管线组合合计").font = S["f_calc_b"]
        _cell_set(ws, r_ptot, 3, f"=SUM(C{p_start_r}:C{r_ptot - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_ptot, sum_col_s, f"=SUM({sum_l_s}{p_start_r}:{sum_l_s}{r_ptot - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_ptot, sum_col_s, fill_key="fill_key")

        ws.cell(r_ex_s, 1, "既有商业化业务 PV").font = S["f_note"]
        if ov.get("existing_commercial_fcf") is not None or ass["has_ex_fcf"]:
            for t in range(H):
                ci = 4 + t
                acl = get_column_letter(3 + t)
                ef_e = str(val_at(ov["existing_commercial_fcf"], t, 0.0)) if ov.get("existing_commercial_fcf") is not None else f"Assumptions!{acl}{ass['r_ex_fcf']}"
                _cell_set(ws, r_ex_s, ci, f"={ef_e}/((1+$D${sum_r})^{t + 1})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r_ex_s, sum_col_s, f"=SUM(D{r_ex_s}:{last_l_s}{r_ex_s})", S["f_calc"], S["al_r"], S["FMT_NUM"])
        else:
            ex_e = str(float(ov["existing_commercial_pv"])) if ov.get("existing_commercial_pv") is not None else f"Assumptions!$B${ass['r_ex_pv']}"
            _cell_set(ws, r_ex_s, sum_col_s, f"={ex_e}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_ex_s, sum_col_s)

        ws.cell(r_cms_s, 1, "公司级里程碑收入 PV").font = S["f_note"]
        c_ms_ov = ov.get("milestones")
        if c_ms_ov is not None:
            c_by_y: Dict[int, List[Dict[str, Any]]] = {}
            for ms in c_ms_ov:
                if isinstance(ms, dict) and ms.get("year") is not None:
                    c_by_y.setdefault(int(ms["year"]), []).append(ms)
            for t in range(H):
                ci = 4 + t
                acl = get_column_letter(3 + t)
                tr_e = str(val_at(tax_ov, t, 0.15)) if tax_ov is not None else f"Assumptions!{acl}{ass['r_tax']}"
                parts_c = []
                for ms in c_by_y.get(years[t], []):
                    amt_p = float(ms.get("amount", 0.0)) * float(ms.get("prob", ms.get("probability", 1.0)))
                    parts_c.append(f"({amt_p}*(1-{tr_e}))" if bool(ms.get("taxable", True)) else str(amt_p))
                expr_c = f"=({'+'.join(parts_c)})/((1+$D${sum_r})^{t + 1})" if parts_c else "=0"
                _cell_set(ws, r_cms_s, ci, expr_c, S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r_cms_s, sum_col_s, f"=SUM(D{r_cms_s}:{last_l_s}{r_cms_s})", S["f_calc"], S["al_r"], S["FMT_NUM"])
        elif ass["has_corp_ms"]:
            for t in range(H):
                ci = 4 + t
                acl = get_column_letter(3 + t)
                tr_e = str(val_at(tax_ov, t, 0.15)) if tax_ov is not None else f"Assumptions!{acl}{ass['r_tax']}"
                _cell_set(ws, r_cms_s, ci, f"=(Assumptions!{acl}{ass['r_corp_ms_tax']}*(1-{tr_e})+Assumptions!{acl}{ass['r_corp_ms_ntax']})/((1+$D${sum_r})^{t + 1})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, r_cms_s, sum_col_s, f"=SUM(D{r_cms_s}:{last_l_s}{r_cms_s})", S["f_calc"], S["al_r"], S["FMT_NUM"])
        else:
            _cell_set(ws, r_cms_s, sum_col_s, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_cms_s, sum_col_s)

        ws.cell(r_ovh_s, 1, "总部未分配费用 PV").font = S["f_note"]
        for t in range(H):
            ci = 4 + t
            acl = get_column_letter(3 + t)
            oh_e = str(val_at(ov["corporate_overhead"], t, 0.0)) if ov.get("corporate_overhead") is not None else f"Assumptions!{acl}{ass['r_ovh']}"
            tr_e = str(val_at(tax_ov, t, 0.15)) if tax_ov is not None else f"Assumptions!{acl}{ass['r_tax']}"
            _cell_set(ws, r_ovh_s, ci, f"=({oh_e}*IF(Assumptions!$B${ass['r_shield']}=1,1-{tr_e},1))/((1+$D${sum_r})^{t + 1})", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, r_ovh_s, sum_col_s, f"=SUM(D{r_ovh_s}:{last_l_s}{r_ovh_s})", S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_ovh_s, sum_col_s)

        # 回填顶部情景汇总行
        _cell_set(ws, sum_r, 6, f"={sum_l_s}{r_ptot}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, sum_r, 7, f"=C{r_ptot}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(
            ws,
            sum_r,
            8,
            f"=({sum_l_s}{r_ptot}+{sum_l_s}{r_ex_s}+{sum_l_s}{r_cms_s}-{sum_l_s}{r_ovh_s}-Assumptions!$B${ass['r_nd']}-Assumptions!$B${ass['r_min']})/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}",
            S["f_calc_b"],
            S["al_r"],
            S["FMT_PX"],
        )
        _cell_set(
            ws,
            sum_r,
            9,
            f"=(C{r_ptot}*E{sum_r}+{sum_l_s}{r_ex_s}+{sum_l_s}{r_cms_s}-{sum_l_s}{r_ovh_s}-Assumptions!$B${ass['r_nd']}-Assumptions!$B${ass['r_min']})/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}",
            S["f_calc_b"],
            S["al_r"],
            S["FMT_PX"],
        )
        _cell_set(ws, sum_r, 10, f"=AVERAGE(H{sum_r}:I{sum_r})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
        _cell_set(ws, sum_r, 11, f"=IF(Assumptions!$B${ass['r_px']}>0,J{sum_r}/Assumptions!$B${ass['r_px']}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
        style_row(ws, S, sum_r, 11, fill_key="fill_zebra" if si == 1 else None, height=24)

        calc_r = r_ovh_s + 2

    # 概率加权行
    ws.cell(r_wavg, 1, "概率加权估值中枢").font = S["f_calc_b"]
    _cell_set(ws, r_wavg, 2, f"=SUM(B5:B{r_wavg - 1})", S["f_calc_b"], S["al_r"], S["FMT_PCT"])
    ws.cell(r_wavg, 3, "按各临床情景概率权重加权（SUMPRODUCT 活公式）").font = S["f_note"]
    for ci, col_l in ((8, "H"), (9, "I"), (10, "J")):
        _cell_set(ws, r_wavg, ci, f"=SUMPRODUCT($B$5:$B${r_wavg - 1},{col_l}5:{col_l}{r_wavg - 1})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
    _cell_set(ws, r_wavg, 11, f"=IF(Assumptions!$B${ass['r_px']}>0,J{r_wavg}/Assumptions!$B${ass['r_px']}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
    style_row(ws, S, r_wavg, 11, border_key="b_tot", fill_key="fill_key", height=24)

    set_widths(ws, [24, 11, 30, 11, 11, 15, 15, 13, 13, 13, 13])
    return {"wavg_row": r_wavg, "wavg_pgm_cell": f"H{r_wavg}", "wavg_em_cell": f"I{r_wavg}", "wavg_mid_cell": f"J{r_wavg}"}


def build_rnpv_wb(M: Dict[str, Any], out_path: str, manifest_path: Optional[str] = None) -> None:
    """生成创新药管线（Biotech / Pharma）全原生 Excel 活公式工作簿（rNPV + 峰值销售倍数）。"""
    R = alt_valuations.run_rnpv(M)
    years = [int(y) for y in R["forecast_years"]]
    H = len(years)
    S = make_styles()
    has_cons = bool(M.get("consensus") or M.get("ytd_bridge"))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_guide = wb.create_sheet("导读")
    ws_pipe = wb.create_sheet("研发管线与rNPV")
    ws_ass = wb.create_sheet("Assumptions")
    ws_val = wb.create_sheet("估值汇总")
    ws_sens = wb.create_sheet("Sensitivity")
    ws_scen = wb.create_sheet("Scenarios")
    ws_cons = wb.create_sheet("一致预期与校验") if has_cons else None
    ws_hist = wb.create_sheet("历史数据")
    ws_src = wb.create_sheet("Sources")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    ass = _rnpv_build_assumptions(ws_ass, M, S, years)
    pipe = _rnpv_build_pipeline_sheet(ws_pipe, M, S, years, ass)
    val = _rnpv_build_valuation_sheet(ws_val, M, R, S, ass, pipe)
    sens = _rnpv_build_sensitivity_sheet(ws_sens, M, R, S, years, ass, pipe)
    scen = _rnpv_build_scenarios_sheet(ws_scen, M, S, years, ass)

    if ws_cons is not None:
        p_q = qsh("研发管线与rNPV")
        rev_links = {y: f"{p_q}!{col}{pipe['r_tot_rev']}" for y, col in pipe["year_to_col"].items()}
        # 严格不把 risk_adjusted_cf 冒充会计归母净利润：仅在显式提供 accounting_ni 时链接
        ni_links = (
            {y: f"Assumptions!{col}{ass['r_acct_ni']}" for y, col in ass["year_to_col"].items()}
            if ass.get("has_acct_ni")
            else {}
        )
        cons_refs = _build_alt_consensus_sheet(
            ws_cons,
            M,
            S,
            rev_links,
            ni_links,
            None,
            f"估值汇总!D{val['r_vps']}",
            f"Scenarios!{scen['wavg_mid_cell']}" if scen.get("wavg_mid_cell") else "",
            "研发管线与rNPV",
            R=R,
        )

    build_historical_and_sources(ws_hist, ws_src, M, S)

    # v3.2: Biotech 全管线资产清单与单管线深拆页
    existing_tab_names = set(wb.sheetnames)
    rm_cfg = M.get("rnpv_model") or {}
    if isinstance(rm_cfg.get("pipeline_catalog"), list) and rm_cfg.get("pipeline_catalog"):
        build_pipeline_catalog_sheet(wb, S, M, rm_cfg, existing_names=existing_tab_names)
    pipe_summaries = (R.get("rnpv") or {}).get("pipelines_summary") or []
    for pi_idx, p_cfg in enumerate(rm_cfg.get("pipelines") or []):
        if isinstance(p_cfg.get("deep_dive"), dict) and p_cfg.get("deep_dive"):
            p_res = pipe_summaries[pi_idx] if pi_idx < len(pipe_summaries) else {}
            build_pipeline_deep_dive_sheet(
                wb, S, p_cfg, p_res, years, M.get("unit", "亿元"),
                float(M["shares"]), float(M.get("fx_rate", 1.0)),
                existing_names=existing_tab_names,
            )

    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    unit = M.get("unit", "亿元")
    wavg_ref = f"=Scenarios!{scen['wavg_mid_cell']}" if scen.get("wavg_mid_cell") else "—"
    wavg_dev = (
        f"=IF(Scenarios!{scen['wavg_mid_cell']}>0,(估值汇总!D{val['r_cur']}-Scenarios!{scen['wavg_mid_cell']})/Scenarios!{scen['wavg_mid_cell']},0)"
        if scen.get("wavg_mid_cell")
        else "—"
    )
    core_rows = [
        (f"每股理论价值 ({p_ccy})", f"=估值汇总!B{val['r_vps']}", f"=估值汇总!C{val['r_vps']}", f"=估值汇总!D{val['r_vps']}", wavg_ref, S["FMT_PX"], "管线 rNPV / 峰值销售倍数与情景加权"),
        (f"当前收盘价 ({p_ccy})", f"=估值汇总!B{val['r_cur']}", f"=估值汇总!C{val['r_cur']}", f"=估值汇总!D{val['r_cur']}", f"=估值汇总!D{val['r_cur']}", S["FMT_PX"], f"{M.get('price_date', '最新收盘')} 收盘价"),
        ("现价偏离度 (%)", f"=估值汇总!B{val['r_dev']}", f"=估值汇总!C{val['r_dev']}", f"=估值汇总!D{val['r_dev']}", wavg_dev, S["FMT_DIFF"], "负值=低估，正值=高估"),
        ("折现率 (WACC)", f"=Assumptions!B{ass['r_wacc']}", f"=Assumptions!B{ass['r_wacc']}", f"=Assumptions!B{ass['r_wacc']}", f"=Assumptions!B{ass['r_wacc']}", S["FMT_PCT2"], "wacc_override 或 CAPM 市值加权"),
        (f"核心管线 rNPV 合计 ({unit})", f"=估值汇总!B{val['r_pipe_v']}", f"=估值汇总!C{val['r_pipe_v']}", "—", "—", S["FMT_NUM"], "左=Σ管线rNPV，右=风险调整峰值×倍数"),
    ]
    rev_imp = R.get("reverse_implied") or {}
    iw_ok = rev_imp.get("implied_wacc") is not None
    ipos_ok = rev_imp.get("implied_pos_multiplier") is not None
    rev_rows = [
        (f"现价隐含管线 EV ({unit})", f"=估值汇总!B{val['r_ipev']}", f"=估值汇总!C{val['r_ipev']}", f"=估值汇总!D{val['r_ipev']}", S["FMT_NUM"], S["FMT_DIFF"], unit, "现价扣除净现金/既有业务后的隐含管线定价"),
        ("现价隐含峰值销售倍数", f"=估值汇总!B{val['r_ipm']}", f"=估值汇总!C{val['r_ipm']}", f"=估值汇总!D{val['r_ipm']}", S["FMT_MULT"], '+0.0"x";-0.0"x";0.0"x"', "x", "隐含管线 EV ÷ 风险调整峰值销售合计"),
        ("现价隐含 WACC", f"=估值汇总!B{val['r_iw']}" if iw_ok else "N/A", f"=估值汇总!C{val['r_iw']}", f"=估值汇总!D{val['r_iw']}" if iw_ok else "N/A", S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "%", "隐含 WACC > 模型 WACC 代表低估"),
        ("现价隐含 PoS 乘数", f"=估值汇总!B{val['r_ipos']}" if ipos_ok else "N/A", f"=估值汇总!C{val['r_ipos']}", f"=估值汇总!D{val['r_ipos']}" if ipos_ok else "N/A", S["FMT_MULT"], '+0.00"x";-0.00"x";0.00"x"', "x", "<1.0x 表示市场对临床成功概率定价保守"),
    ]
    gate_reqs = {
        "R1": "流行病学完整 + ≥70% 管线含≥10字依据（必过）",
        "R2": "上市/峰值/LOE + 商业化利润率 + RD + 总部费用（必过）",
        "R3": "流行病学与竞品格局锚定",
        "R4": "账面现金/债务与现金跑道安全边际核验",
        "R5": "一致预期 / YTD / 同业峰值倍数对标",
        "R6": "管线级临床情景 + ≥4来源可追溯",
        "R7": "信源≥25且覆盖≥4/5类 + 全管线台账禁打包 + 核心≥70%深拆含头对头对比（v3.3必过）",
    }
    nav_desc = {
        "导读": "创新药核心估值结论、管线价值贡献、现价隐含预期与 L0 扎实度面板",
        "研发管线与rNPV": "管线组合汇总 + 公司级现金流折现 + 逐管线 10~15 年爬坡/LOE/rNPV 活公式推演",
        "Assumptions": "全模型唯一蓝色输入区：WACC、净现金桥接、管线流行病学与年度研发参数",
        "估值汇总": "管线 rNPV 与风险调整峰值销售倍数双方法桥接、现金跑道与现价隐含预期",
        "Sensitivity": "全活公式二维敏感性网格（WACC × PoS 乘数 与 WACC × 峰值销售乘数）",
        "Scenarios": "临床成功/延迟/失败管线级多情景独立活公式推演与 SUMPRODUCT 概率加权",
        "一致预期与校验": "模型营收/净现金流 vs 市场一致预期活公式偏差 + YTD 桥接",
        "历史数据": "历史财务原值与研发费用参考",
        "Sources": "S0~Sn 同源事实与临床公告/研报来源索引",
    }
    move_sources_last(wb)
    _build_alt_guide_sheet(
        ws_guide, M, R, S, wb.sheetnames,
        "创新药管线风险调整净现值 (rNPV) 活公式模型",
        "管线rNPV", "峰值销售倍数",
        core_rows, rev_rows, val.get("dl_rows"), gate_reqs, nav_desc,
    )

    # v3.2: 全工作簿 CJK 自适应列宽与动态行高精修
    auto_fit_workbook(wb)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)

    if manifest_path:
        last_l = pipe["last_col_l"]
        rnpv_d = R.get("rnpv") or {}
        checks: List[Dict[str, Any]] = [
            {"name": "折现率 (WACC)", "sheet": "Assumptions", "cell": f"B{ass['r_wacc']}", "must_be_formula": True, "mirror_path": "wacc", "decimals": 6},
            {"name": "管线 rNPV 合计", "sheet": "研发管线与rNPV", "cell": pipe["tot_rnpv_cell"], "must_be_formula": True, "mirror_path": "rnpv.total_pipeline_rnpv", "decimals": 2},
            {"name": "风险调整峰值销售合计", "sheet": "研发管线与rNPV", "cell": pipe["tot_rap_cell"], "must_be_formula": True, "mirror_path": "rnpv.total_risk_adj_peak_sales", "decimals": 2},
            {"name": "管线基准 rNPV 每股价值", "sheet": "估值汇总", "cell": f"B{val['r_vps']}", "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4},
            {"name": "峰值销售倍数每股价值", "sheet": "估值汇总", "cell": f"C{val['r_vps']}", "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4},
            {"name": "双方法均值每股价值", "sheet": "估值汇总", "cell": f"D{val['r_vps']}", "must_be_formula": True, "mirror_path": "valuation_range.base_mid", "decimals": 4},
            {"name": "首年营业收入", "sheet": "研发管线与rNPV", "cell": f"C{pipe['r_tot_rev']}", "must_be_formula": True, "mirror_path": "base.projections[0].revenue", "decimals": 2},
            {"name": "终年营业收入", "sheet": "研发管线与rNPV", "cell": f"{last_l}{pipe['r_tot_rev']}", "must_be_formula": True, "mirror_path": "base.projections[-1].revenue", "decimals": 2},
            {"name": "首年风险调整净现金流", "sheet": "研发管线与rNPV", "cell": f"C{pipe['r_net_cf']}", "must_be_formula": True, "mirror_path": "base.projections[0].risk_adjusted_cf", "decimals": 2},
            {"name": "终年风险调整净现金流", "sheet": "研发管线与rNPV", "cell": f"{last_l}{pipe['r_net_cf']}", "must_be_formula": True, "mirror_path": "base.projections[-1].risk_adjusted_cf", "decimals": 2},
            {"name": "上市前累计资金缺口", "sheet": "估值汇总", "cell": f"B{val['r_pre_gap']}", "must_be_formula": True, "mirror_path": "rnpv.pre_launch_funding_gap", "decimals": 2},
        ]
        if rnpv_d.get("cash_runway_years") is not None:
            checks.append({"name": "现金跑道 (逐年余额法, 年)", "sheet": "估值汇总", "cell": f"B{val['r_runway']}", "must_be_formula": True, "mirror_path": "rnpv.cash_runway_years", "decimals": 2, "optional": True})
        if R.get("weighted") and R["weighted"].get("weighted_mid") is not None and scen.get("wavg_mid_cell"):
            checks.append({"name": "概率加权中枢", "sheet": "Scenarios", "cell": scen["wavg_mid_cell"], "must_be_formula": True, "mirror_path": "weighted.weighted_mid", "decimals": 4})
        if sens.get("pgm_base_cell"):
            checks.append({"name": "敏感性中心格 (PoS×WACC)", "sheet": "Sensitivity", "cell": sens["pgm_base_cell"], "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4})
        if sens.get("em_base_cell"):
            checks.append({"name": "敏感性中心格 (峰值×WACC)", "sheet": "Sensitivity", "cell": sens["em_base_cell"], "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4})
        if (R.get("reverse_implied") or {}).get("implied_wacc") is not None:
            checks.append({"name": "现价隐含 WACC [外部反推快照]", "sheet": "估值汇总", "cell": f"B{val['r_iw']}", "must_be_formula": False, "mirror_path": "reverse_implied.implied_wacc", "decimals": 6, "optional": True})
        if (R.get("reverse_implied") or {}).get("implied_pos_multiplier") is not None:
            checks.append({"name": "现价隐含 PoS 乘数 [外部反推快照]", "sheet": "估值汇总", "cell": f"B{val['r_ipos']}", "must_be_formula": False, "mirror_path": "reverse_implied.implied_pos_multiplier", "decimals": 4, "optional": True})
        if ws_cons is not None:
            for c_idx, yr, cell_ref in (cons_refs or {}).get("ni_diff_cells") or []:
                checks.append({"name": f"一致预期净利偏差 ({yr}E)", "sheet": "一致预期与校验", "cell": cell_ref, "must_be_formula": True, "mirror_path": f"consensus_comparison[{c_idx}].ni_diff_pct", "mirror_scale": 0.01, "decimals": 4, "rel_tol_pct": 0.25, "abs_tol": 0.0005})
        _write_alt_manifest(manifest_path, "rnpv", checks)

    rigor = R["rigor_check"]
    m_note = f", manifest={manifest_path}" if manifest_path else ""
    print(
        f"[xlsx_alt_builders v3.1] OK (rnpv): {out_path} "
        f"({len(wb.sheetnames)} sheets, {len(M['rnpv_model']['pipelines'])} pipelines, {H}Y horizon, L0={rigor['score']}/{rigor['max_score']}{m_note})"
    )


# =============================================================================
# BUILDER 3: 综合集团 / 地产开发 分部加总与重估净资产 (SOTP / RNAV)
# =============================================================================

def _sotp_build_assumptions(ws, M: Dict[str, Any], S: Dict[str, Any]) -> Dict[str, Any]:
    sm = M["sotp_model"]
    cs = M.get("capital_structure") or {}
    dl = M.get("dual_listing") or {}
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    ccy = M.get("currency", "CNY")
    p_ccy = M.get("price_currency", ccy)
    m2_mode = str(sm.get("method2_mode", "stress_discount"))

    banner(
        ws,
        S,
        15,
        f"{name}（{code}）· SOTP / RNAV 核心参数、控股折价与分部输入（Assumptions）",
        f"方法2模式：{m2_mode} ｜ 单位：{unit} ｜ 全模型唯一蓝色输入区（支持 7 类分部独立估值法）",
    )

    refs: Dict[str, Any] = {
        "method2_mode": m2_mode,
        "apply_hd_listed": bool(sm.get("apply_holding_discount_to_listed", False)),
        "has_hq_override": sm.get("hq_pv_override") is not None,
        "has_gnd_explicit": sm.get("group_net_debt") is not None,
        "has_tmin_explicit": sm.get("top_level_minority") is not None,
        "has_shd_explicit": sm.get("stress_holding_discount") is not None,
        "part_rows": [],
        "part_value_bases": [],
        "part_fcf_rows": {},
        "part_devcf_rows": {},
        "proj_rows": {},
    }

    r = 4
    ws.cell(r, 1, "一、基础估值参数、控股折价、总部费用与集团层净负债桥接").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["参数名称", "数值", "单位/口径", "说明与依据", "来源编号"])
    r += 1

    def _put_p(key: str, lbl: str, val: Any, u_s: str, desc: str, src_s: str, fmt: str, is_calc: bool = False, fill_k: Optional[str] = None) -> None:
        nonlocal r
        refs[key] = r
        ws.cell(r, 1, lbl).font = S["f_calc_b"] if is_calc else S["f_sub"]
        _cell_set(ws, r, 2, val, S["f_calc_b"] if is_calc else S["f_in"], S["al_r"], fmt)
        _cell_set(ws, r, 3, u_s, S["f_note"], S["al_c"])
        ws.cell(r, 4, desc).font = S["f_note"]
        _cell_set(ws, r, 5, src_s, S["f_note"], S["al_c"])
        style_row(ws, S, r, 5, fill_key=fill_k)
        r += 1

    _put_p("r_shares", "总股本 (Shares)", float(M["shares"]), f"与{unit}匹配", "完全稀释股本口径", "", S["FMT_NUM4"])
    _put_p("r_px", f"当前收盘价 ({p_ccy})", float(M["current_price"]), p_ccy, M.get("price_date", "最新收盘"), "", S["FMT_PX"])
    _put_p("r_fx", f"汇率 ({ccy}/{p_ccy})", float(M.get("fx_rate", 1.0)), f"{ccy}/{p_ccy}", "交易币种换算汇报币种", "", S["FMT_FX"])

    if dl and dl.get("secondary_price") is not None:
        _put_p("r_sec_px", f"第二上市现价 ({dl.get('secondary_currency', ccy)})", float(dl["secondary_price"]), dl.get("secondary_currency", ccy), dl.get("secondary_code", ""), "", S["FMT_PX"])
        _put_p("r_sec_fx", "第二上市汇率", float(dl.get("secondary_fx_rate", 1.0)), f"{ccy}/{dl.get('secondary_currency', ccy)}", "第二上市币种换算汇报币种", "", S["FMT_FX"])

    # 控股折价参数
    _put_p("r_hd", "基准控股折价率 (Holding Discount)", _safe_float(sm.get("holding_discount", 0.15), 0.15), "%", "综合集团/地产基准折价率", fmt_source_ids(sm), S["FMT_PCT"], fill_k="fill_key")
    _put_p("r_hd_listed", "上市持仓套用控股折价开关 (1=套用 / 0=仅非上市)", 1 if refs["apply_hd_listed"] else 0, "0/1", "默认 0：上市 market_value 不二次打折，仅非上市净资产套用折价", "", "0")
    if refs["has_shd_explicit"]:
        _put_p("r_shd", "压力控股折价率 (Stress Discount)", float(sm["stress_holding_discount"]), "%", "方法2压力情景控股折价率", "", S["FMT_PCT"])
    else:
        _put_p("r_shd", "压力控股折价率 (Stress Discount)", f"=MIN(0.6,B{refs['r_hd']}+0.1)", "%", "默认 = MIN(60%, 基准折价 + 10%)", "", S["FMT_PCT"], is_calc=True)

    if m2_mode == "peer_multiple":
        _put_p("r_pmv", "方法2：可比估值基准指标", _safe_float(sm.get("peer_metric_value", 0.0)), unit, "合并层可比指标值（如盈利/净资产/EBITDA）", "", S["FMT_NUM"])
        _put_p("r_pmm", "方法2：市场可比倍数", _safe_float(sm.get("peer_multiple", 0.0)), "x", "行业可比估值倍数", "", S["FMT_MULT"])
        _put_p("r_pmnd", "方法2：可比法净负债扣减项", _safe_float(sm.get("peer_net_debt_adj", 0.0)), unit, "若为 EV 倍数则扣净负债；P/E 或 P/B 则填 0", "", S["FMT_NUM"])

    # 总部未分配费用现值
    if refs["has_hq_override"]:
        _put_p("r_hq_ov", f"总部费用现值覆写 (HQ PV Override, {unit})", float(sm["hq_pv_override"]), unit, "显式指定总部费用资本化现值", "", S["FMT_NUM"])
        _put_p("r_hq_pv", f"总部未分配费用现值 (HQ PV, {unit})", f"=B{refs['r_hq_ov']}", unit, "直接采用覆写值", "", S["FMT_NUM"], is_calc=True, fill_k="fill_zebra")
    else:
        _put_p("r_hqc", f"总部年度未分配费用 ({unit})", _safe_float(sm.get("hq_annual_cost", 0.0)), unit, "集团总部年度管理/职能开支", "", S["FMT_NUM"])
        _put_p("r_hqt", "总部费用税盾税率", _safe_float(sm.get("hq_tax_rate", 0.0)), "%", "适用企业所得税率（默认 0%）", "", S["FMT_PCT"])
        _put_p("r_hqm", "总部费用资本化倍数", _safe_float(sm.get("hq_multiple", 10.0), 10.0), "x", "永续/资本化倍数（如 1/WACC）", "", S["FMT_MULT"])
        _put_p("r_hq_pv", f"总部未分配费用现值 (HQ PV, {unit})", f"=B{refs['r_hqc']}*(1-B{refs['r_hqt']})*B{refs['r_hqm']}", unit, "公式：年费用 × (1 − 税率) × 资本化倍数", "", S["FMT_NUM"], is_calc=True, fill_k="fill_zebra")

    # 集团层资产负债表净负债与少数股东桥接
    _put_p("r_cash", "集团现金及等价物", _safe_float(cs.get("cash", 0.0)), unit, "合并口径或母公司现金", "", S["FMT_NUM"])
    _put_p("r_st_inv", "集团短期投资", _safe_float(cs.get("short_term_investments", 0.0)), unit, "高流动性金融资产", "", S["FMT_NUM"])
    _put_p("r_tot_cash", "集团总现金", f"=B{refs['r_cash']}+B{refs['r_st_inv']}", unit, "现金 + 短期投资", "", S["FMT_NUM"], is_calc=True)
    _put_p("r_sd", "短期借款", _safe_float(cs.get("short_debt", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_p("r_cnd", "一年内到期非流动负债", _safe_float(cs.get("current_noncurrent_debt", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_p("r_ld", "长期借款", _safe_float(cs.get("long_debt", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_p("r_bp", "应付债券", _safe_float(cs.get("bonds_payable", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_p("r_ll", "租赁负债", _safe_float(cs.get("lease_liabilities", 0.0)), unit, "有息债务分项", "", S["FMT_NUM"])
    _put_p("r_tot_debt", "集团总有息债务", f"=SUM(B{refs['r_sd']}:B{refs['r_ll']})", unit, "有息债务合计", "", S["FMT_NUM"], is_calc=True)
    _put_p("r_assoc", "未在分部单列的联营/合营", _safe_float(cs.get("associates_book", 0.0)), unit, "注意避免与分部持仓重复计算", "", S["FMT_NUM"])
    _put_p("r_nonop", "未在分部单列的非经营资产", _safe_float(cs.get("non_operating_assets", 0.0)), unit, "非经营性资产调整项", "", S["FMT_NUM"])
    _put_p("r_cap_nd", "资本结构计算净负债", f"=B{refs['r_tot_debt']}-B{refs['r_tot_cash']}-B{refs['r_assoc']}-B{refs['r_nonop']}", unit, "Debt − Cash − 联营 − 非经营", "", S["FMT_NUM"], is_calc=True)
    _put_p("r_cap_min", "资本结构少数股东权益", _safe_float(cs.get("minority", 0.0)), unit, str(cs.get("minority_valuation_basis", "book")), "", S["FMT_NUM"])

    if refs["has_gnd_explicit"]:
        _put_p("r_gnd", f"集团层净负债 (Group Net Debt, {unit})", float(sm["group_net_debt"]), unit, "sotp_model 显式集团层净负债（避免与分部重复扣除）", "", S["FMT_NUM"], fill_k="fill_key")
    else:
        _put_p("r_gnd", f"集团层净负债 (Group Net Debt, {unit})", f"=B{refs['r_cap_nd']}", unit, "引用资本结构计算净负债", "", S["FMT_NUM"], is_calc=True, fill_k="fill_key")

    if refs["has_tmin_explicit"]:
        _put_p("r_tmin", f"集团层少数股东权益 (Top Minority, {unit})", float(sm["top_level_minority"]), unit, "sotp_model 显式顶层少数股东", "", S["FMT_NUM"], fill_k="fill_key")
    else:
        _put_p("r_tmin", f"集团层少数股东权益 (Top Minority, {unit})", f"=B{refs['r_cap_min']}", unit, "引用资本结构少数股东", "", S["FMT_NUM"], is_calc=True, fill_k="fill_key")

    # 二、分部/资产估值参数输入总表
    r += 1
    ws.cell(r, 1, "二、各业务分部 / 地产项目 / 上市持仓独立估值参数表（唯一蓝色输入区）").font = S["f_sec"]
    r += 1
    tbl_hdr(
        ws,
        S,
        r,
        [
            "分部/资产名称", "类别", "估值方法", "估值口径(value_basis)", "权益比例", f"分部净负债({unit})", "指标名称",
            "基准值(指标/建面/市值/股数/DCF)", "乘数/均价/股价", "换算/汇率",
            "净利率/流动折扣", "折现率", "开发周期/终值g", f"未开发土储({unit})",
            "地价含于净利率(1/0)", f"账面土地(仅0生效)", "逻辑依据", "来源",
        ],
    )
    r += 1

    for idx, p in enumerate(sm["parts"]):
        pr = r
        refs["part_rows"].append(pr)
        meth = p["method"]
        vb = alt_valuations._resolve_sotp_value_basis(p, {}, meth)
        refs["part_value_bases"].append(vb)
        ws.cell(pr, 1, p["name"]).font = S["f_sub"]
        _cell_set(ws, pr, 2, str(p.get("category", "")), S["f_note"], S["al_c"])
        _cell_set(ws, pr, 3, meth, S["f_note"], S["al_c"])
        _cell_set(ws, pr, 4, vb, S["f_note"], S["al_c"])
        _cell_set(ws, pr, 5, _safe_float(p.get("equity_stake", 1.0), 1.0), S["f_in"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, pr, 6, _safe_float(p.get("part_net_debt", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])

        mname = str(p.get("metric_name", ""))
        if not mname:
            mname = {
                "ev_ebitda": "EBITDA", "pe": "净利润", "ps": "营业收入", "pb": "净资产",
                "dcf_explicit": "DCF现值", "property_rnav": "可售货值(RNAV)", "market_value": "上市持仓市值",
            }.get(meth, "")
        _cell_set(ws, pr, 7, mname, S["f_note"], S["al_c"])

        # 按估值方法填充列 H(8)..P(16)
        if meth in ("ev_ebitda", "pe", "ps", "pb"):
            _cell_set(ws, pr, 8, _safe_float(p.get("metric_value", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 9, _safe_float(p.get("multiple", 0.0)), S["f_in"], S["al_r"], S["FMT_MULT"])
            for ci in range(10, 15):
                _cell_set(ws, pr, ci, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 15, 1, S["f_note"], S["al_c"], "0")
            _cell_set(ws, pr, 16, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])
        elif meth == "dcf_explicit":
            if p.get("dcf_ev") is not None:
                _cell_set(ws, pr, 8, float(p["dcf_ev"]), S["f_in"], S["al_r"], S["FMT_NUM"])
            elif p.get("fcf_series") is not None:
                _cell_set(ws, pr, 8, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])  # FCF 序列见下表
            else:
                _cell_set(ws, pr, 8, _safe_float(p.get("metric_value", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 9, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 10, 1.0, S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 11, 0.0, S["f_note"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, pr, 12, _safe_float(p.get("discount_rate", 0.09), 0.09), S["f_in"], S["al_r"], S["FMT_PCT2"])
            _cell_set(ws, pr, 13, _safe_float(p.get("terminal_g", 0.025), 0.025), S["f_in"], S["al_r"], S["FMT_PCT2"])
            _cell_set(ws, pr, 14, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 15, 1, S["f_note"], S["al_c"], "0")
            _cell_set(ws, pr, 16, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])
        elif meth == "property_rnav":
            _cell_set(ws, pr, 8, _safe_float(p.get("saleable_gfa", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 9, _safe_float(p.get("asp", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM4"])
            _cell_set(ws, pr, 10, _safe_float(p.get("scale_factor", 1.0), 1.0), S["f_in"], S["al_r"], S["FMT_NUM4"])
            _cell_set(ws, pr, 11, _safe_float(p.get("net_margin", 0.0)), S["f_in"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, pr, 12, _safe_float(p.get("discount_rate", 0.08), 0.08), S["f_in"], S["al_r"], S["FMT_PCT2"])
            _cell_set(ws, pr, 13, _safe_float(p.get("avg_dev_years", 2.0), 2.0), S["f_in"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 14, _safe_float(p.get("undeveloped_land_value", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
            land_incl = bool(p.get("land_cost_included_in_margin", True))
            _cell_set(ws, pr, 15, 1 if land_incl else 0, S["f_in"], S["al_c"], "0")
            _cell_set(ws, pr, 16, _safe_float(p.get("book_land_value", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
        elif meth == "market_value":
            if p.get("market_cap") is not None:
                _cell_set(ws, pr, 8, float(p["market_cap"]), S["f_in"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, pr, 9, 1.0, S["f_note"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, pr, 10, 1.0, S["f_note"], S["al_r"], S["FMT_FX"])
            else:
                _cell_set(ws, pr, 8, _safe_float(p.get("shares_held", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM4"])
                _cell_set(ws, pr, 9, _safe_float(p.get("share_price", 0.0)), S["f_in"], S["al_r"], S["FMT_PX"])
                _cell_set(ws, pr, 10, _safe_float(p.get("fx_rate_part", 1.0), 1.0), S["f_in"], S["al_r"], S["FMT_FX"])
            _cell_set(ws, pr, 11, _safe_float(p.get("liquidity_discount", 0.0)), S["f_in"], S["al_r"], S["FMT_PCT"])
            for ci in range(12, 15):
                _cell_set(ws, pr, ci, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, pr, 15, 1, S["f_note"], S["al_c"], "0")
            _cell_set(ws, pr, 16, 0.0, S["f_note"], S["al_r"], S["FMT_NUM"])

        ws.cell(pr, 17, fmt_rationale(p, 90)).font = S["f_note"]
        _cell_set(ws, pr, 18, fmt_source_ids(p), S["f_note"], S["al_c"])
        style_row(ws, S, pr, 18, height=22)
        r += 1

    # 三、DCF 分部显式 FCF 序列输入表（仅当有分部使用 fcf_series 时）
    dcf_parts = [(idx, p) for idx, p in enumerate(sm["parts"]) if p["method"] == "dcf_explicit" and p.get("dcf_ev") is None and p.get("fcf_series")]
    if dcf_parts:
        max_len = max(len(p["fcf_series"]) for _, p in dcf_parts)
        r += 1
        ws.cell(r, 1, "三、DCF 独立分部显式自由现金流序列输入表 (fcf_series)").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["分部名称", "单位"] + [f"Y+{i + 1}" for i in range(max_len)] + ["说明"])
        r += 1
        for idx, p in dcf_parts:
            fcfs = p["fcf_series"]
            refs["part_fcf_rows"][idx] = (r, len(fcfs))
            ws.cell(r, 1, p["name"]).font = S["f_sub"]
            _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
            for j, fv in enumerate(fcfs):
                _cell_set(ws, r, 3 + j, float(fv), S["f_in"], S["al_r"], S["FMT_NUM"])
            ws.cell(r, 3 + max_len, "供 分部SOTP与RNAV 表活公式折现").font = S["f_note"]
            style_row(ws, S, r, 3 + max_len)
            r += 1

    # 三B、地产 RNAV 逐年开发净现金流序列输入表（仅当有分部提供 dev_cashflows 时）
    devcf_parts = [
        (idx, p) for idx, p in enumerate(sm["parts"])
        if p["method"] == "property_rnav" and isinstance(p.get("dev_cashflows"), list) and len(p["dev_cashflows"]) > 0
    ]
    if devcf_parts:
        max_len = max(len(p["dev_cashflows"]) for _, p in devcf_parts)
        r += 1
        ws.cell(r, 1, "三B、地产开发项目逐年预售净现金流序列输入表 (dev_cashflows)").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["地产分部名称", "单位"] + [f"Y+{i + 1}" for i in range(max_len)] + ["说明"])
        r += 1
        for idx, p in devcf_parts:
            dcfs = p["dev_cashflows"]
            refs["part_devcf_rows"][idx] = (r, len(dcfs))
            ws.cell(r, 1, p["name"]).font = S["f_sub"]
            _cell_set(ws, r, 2, unit, S["f_note"], S["al_c"])
            for j, fv in enumerate(dcfs):
                _cell_set(ws, r, 3 + j, float(fv), S["f_in"], S["al_r"], S["FMT_NUM"])
            ws.cell(r, 3 + max_len, "供 分部SOTP与RNAV 表逐年折现 + 未开发土储").font = S["f_note"]
            style_row(ws, S, r, 3 + max_len)
            r += 1

    # 四、集团合并财务摘要预测（可选，供 一致预期与校验 绿色引用）
    raw_projs = sm.get("projections")
    if isinstance(raw_projs, list) and raw_projs:
        r += 1
        ws.cell(r, 1, "四、集团合并财务摘要预测（供一致预期与 YTD 校验引用）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["预测年份", f"合并营业收入({unit})", f"归母净利润({unit})", "说明"])
        r += 1
        for row_p in raw_projs:
            yr = int(row_p["year"])
            refs["proj_rows"][yr] = r
            _cell_set(ws, r, 1, f"{yr}E", S["f_sub"], S["al_c"])
            _cell_set(ws, r, 2, _safe_float(row_p.get("revenue", 0.0)), S["f_in"], S["al_r"], S["FMT_NUM"])
            if row_p.get("attributable_net_income") is not None:
                _cell_set(ws, r, 3, float(row_p["attributable_net_income"]), S["f_in"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, r, 3, "—", S["f_note"], S["al_c"])
            ws.cell(r, 4, "sotp_model.projections 输入").font = S["f_note"]
            style_row(ws, S, r, 4)
            r += 1

    set_widths(ws, [26, 12, 14, 18, 11, 13, 14, 16, 13, 11, 12, 11, 12, 13, 13, 13, 30, 14])
    return refs


def _sotp_build_parts_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    sm = M["sotp_model"]
    parts = sm["parts"]
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))

    banner(
        ws,
        S,
        13,
        f"{name}（{code}）· 分部加总与重估净资产明细表（SOTP / RNAV）",
        f"单位：{unit} ｜ 覆盖 7 类独立估值方法 ｜ 按 value_basis（enterprise/equity/attributable_equity）差异化活公式，严防重复扣债与二次乘权益比例",
    )

    refs: Dict[str, Any] = {"part_sum_rows": [], "dcf_ev_cells": {}, "devcf_val_cells": {}}

    # 主表行数：Row 4 标题，Row 5 表头，Row 6..6+n_parts-1 分部，tot_r 总计，listed_r 上市小计，unlisted_r 非上市小计
    n_parts = len(parts)
    tot_r = 6 + n_parts
    listed_r = tot_r + 1
    unlisted_r = tot_r + 2
    sub_cursor = unlisted_r + 2

    dcf_parts = [(idx, p) for idx, p in enumerate(parts) if idx in ass["part_fcf_rows"]]
    if dcf_parts:
        ws.cell(sub_cursor, 1, "二、DCF 独立分部折现明细表（fcf_series 全活公式）").font = S["f_sec"]
        sub_cursor += 1
        max_len = max(ass["part_fcf_rows"][idx][1] for idx, _ in dcf_parts)
        tbl_hdr(ws, S, sub_cursor, ["分部名称", "折现率 r", "终值增速 g"] + [f"PV(Y+{i + 1})" for i in range(max_len)] + ["显式期 PV", "终值 PV", "分部 DCF EV"])
        sub_cursor += 1
        for idx, p in dcf_parts:
            rr = sub_cursor
            pr = ass["part_rows"][idx]
            fcf_r, fcf_n = ass["part_fcf_rows"][idx]
            ws.cell(rr, 1, p["name"]).font = S["f_sub"]
            _cell_set(ws, rr, 2, f"=Assumptions!L{pr}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            _cell_set(ws, rr, 3, f"=Assumptions!M{pr}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            for j in range(fcf_n):
                acl = get_column_letter(3 + j)
                _cell_set(ws, rr, 4 + j, f"=Assumptions!{acl}{fcf_r}/((1+$B{rr})^{j + 1})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            pv_end_l = get_column_letter(3 + fcf_n)
            c_pve = 4 + max_len
            c_tvp = 5 + max_len
            c_ev = 6 + max_len
            last_fcf_l = get_column_letter(2 + fcf_n)
            _cell_set(ws, rr, c_pve, f"=SUM(D{rr}:{pv_end_l}{rr})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, c_tvp, f"=(Assumptions!{last_fcf_l}{fcf_r}*(1+C{rr})/(B{rr}-C{rr}))/((1+B{rr})^{fcf_n})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, c_ev, f"={get_column_letter(c_pve)}{rr}+{get_column_letter(c_tvp)}{rr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            style_row(ws, S, rr, c_ev, fill_key="fill_zebra")
            refs["dcf_ev_cells"][idx] = f"{get_column_letter(c_ev)}{rr}"
            sub_cursor += 1
        sub_cursor += 1

    devcf_parts = [(idx, p) for idx, p in enumerate(parts) if idx in ass["part_devcf_rows"]]
    if devcf_parts:
        ws.cell(sub_cursor, 1, "二B、地产开发项目逐年预售净现金流折现明细表（dev_cashflows 全活公式）").font = S["f_sec"]
        sub_cursor += 1
        max_len = max(ass["part_devcf_rows"][idx][1] for idx, _ in devcf_parts)
        tbl_hdr(ws, S, sub_cursor, ["地产分部名称", "折现率 r"] + [f"PV(Y+{i + 1})" for i in range(max_len)] + ["开发现金流 PV", f"未开发土储({unit})", f"100% RNAV({unit})"])
        sub_cursor += 1
        for idx, p in devcf_parts:
            rr = sub_cursor
            pr = ass["part_rows"][idx]
            dcf_r, dcf_n = ass["part_devcf_rows"][idx]
            ws.cell(rr, 1, p["name"]).font = S["f_sub"]
            _cell_set(ws, rr, 2, f"=Assumptions!L{pr}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            for j in range(dcf_n):
                acl = get_column_letter(3 + j)
                _cell_set(ws, rr, 3 + j, f"=Assumptions!{acl}{dcf_r}/((1+$B{rr})^{j + 1})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            pv_end_l = get_column_letter(2 + dcf_n)
            c_pve = 3 + max_len
            c_und = 4 + max_len
            c_tot = 5 + max_len
            _cell_set(ws, rr, c_pve, f"=SUM(C{rr}:{pv_end_l}{rr})", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, c_und, f"=Assumptions!N{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, c_tot, f"={get_column_letter(c_pve)}{rr}+{get_column_letter(c_und)}{rr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            style_row(ws, S, rr, c_tot, fill_key="fill_zebra")
            refs["devcf_val_cells"][idx] = f"{get_column_letter(c_tot)}{rr}"
            sub_cursor += 1
        sub_cursor += 1

    # 一、核心分部 SOTP / RNAV 估值主表（Row 4 标题，Row 5 表头，Row 6..6+n_parts-1 分部，Row tot_r 总计）
    ws.cell(4, 1, "一、各业务分部 / 地产开发 / 投资持仓 SOTP 与 RNAV 估值主表").font = S["f_sec"]
    tbl_hdr(
        ws,
        S,
        5,
        [
            "分部/资产名称", "类别", "估值方法", "估值口径", f"估值基准({unit})", "倍数/净利率/系数",
            f"分部毛估值({unit})", f"实扣净负债({unit})", "适用权益比例",
            f"归母分部价值({unit})", "占总资产比(%)", f"每股贡献({p_ccy})", "逻辑依据 / 来源",
        ],
    )
    for idx, p in enumerate(parts):
        sr = 6 + idx
        pr = ass["part_rows"][idx]
        meth = p["method"]
        vb = ass["part_value_bases"][idx]
        refs["part_sum_rows"].append(sr)

        ws.cell(sr, 1, f"=Assumptions!A{pr}").font = S["f_sub"]
        _cell_set(ws, sr, 2, f"=Assumptions!B{pr}", S["f_note"], S["al_c"])
        _cell_set(ws, sr, 3, f"=Assumptions!C{pr}", S["f_note"], S["al_c"])
        _cell_set(ws, sr, 4, f"=Assumptions!D{pr}", S["f_note"], S["al_c"])

        if meth in ("ev_ebitda", "pe", "ps", "pb"):
            _cell_set(ws, sr, 5, f"=Assumptions!H{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, sr, 6, f"=Assumptions!I{pr}", S["f_link"], S["al_r"], S["FMT_MULT"])
            _cell_set(ws, sr, 7, f"=Assumptions!H{pr}*Assumptions!I{pr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        elif meth == "dcf_explicit":
            ev_expr = f"={refs['dcf_ev_cells'][idx]}" if idx in refs["dcf_ev_cells"] else f"=Assumptions!H{pr}"
            _cell_set(ws, sr, 5, f"=G{sr}", S["f_calc"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, sr, 6, "DCF", S["f_note"], S["al_c"])
            _cell_set(ws, sr, 7, ev_expr, S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        elif meth == "property_rnav":
            if idx in refs["devcf_val_cells"]:
                dcf_r, dcf_n = ass["part_devcf_rows"][idx]
                dcf_end_l = get_column_letter(2 + dcf_n)
                _cell_set(ws, sr, 5, f"=SUM(Assumptions!C{dcf_r}:{dcf_end_l}{dcf_r})", S["f_calc"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, sr, 6, f"=Assumptions!L{pr}", S["f_link"], S["al_r"], S["FMT_PCT2"])
                _cell_set(ws, sr, 7, f"={refs['devcf_val_cells'][idx]}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, sr, 5, f"=Assumptions!H{pr}*Assumptions!I{pr}*Assumptions!J{pr}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, sr, 6, f"=Assumptions!K{pr}", S["f_link"], S["al_r"], S["FMT_PCT"])
                _cell_set(
                    ws, sr, 7,
                    f"=(Assumptions!H{pr}*Assumptions!I{pr}*Assumptions!J{pr}*Assumptions!K{pr})/((1+Assumptions!L{pr})^Assumptions!M{pr})+Assumptions!N{pr}+IF(Assumptions!O{pr}=0,Assumptions!P{pr},0)",
                    S["f_calc_b"], S["al_r"], S["FMT_NUM"],
                )
        elif meth == "market_value":
            if p.get("market_cap") is not None:
                _cell_set(ws, sr, 5, f"=Assumptions!H{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, sr, 7, f"=Assumptions!H{pr}*(1-Assumptions!K{pr})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            else:
                _cell_set(ws, sr, 5, f"=Assumptions!H{pr}*Assumptions!I{pr}*Assumptions!J{pr}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, sr, 7, f"=Assumptions!H{pr}*Assumptions!I{pr}*Assumptions!J{pr}*(1-Assumptions!K{pr})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, sr, 6, f"=1-Assumptions!K{pr}", S["f_calc"], S["al_r"], S["FMT_PCT"])

        # 按 value_basis 差异化生成活公式：绝不对 equity/attributable_equity 扣债，绝不对 attributable_equity 二次乘权益比例
        if vb == "enterprise":
            _cell_set(ws, sr, 8, f"=Assumptions!F{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, sr, 9, f"=Assumptions!E{pr}", S["f_link"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, sr, 10, f"=(G{sr}-H{sr})*I{sr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        elif vb == "equity":
            _cell_set(ws, sr, 8, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, sr, 9, f"=Assumptions!E{pr}", S["f_link"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, sr, 10, f"=G{sr}*I{sr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        else:  # attributable_equity
            _cell_set(ws, sr, 8, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, sr, 9, "=1", S["f_note"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, sr, 10, f"=G{sr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])

        _cell_set(ws, sr, 11, f"=IF($J${tot_r}<>0,J{sr}/$J${tot_r},0)", S["f_calc"], S["al_r"], S["FMT_PCT"])
        _cell_set(ws, sr, 12, f"=(J{sr}/Assumptions!$B${ass['r_shares']})/Assumptions!$B${ass['r_fx']}", S["f_calc_b"], S["al_r"], S["FMT_PX"])
        note_s = f"{fmt_rationale(p, 55)} [{fmt_source_ids(p)}]" if fmt_source_ids(p) else fmt_rationale(p, 65)
        ws.cell(sr, 13, note_s).font = S["f_note"]
        style_row(ws, S, sr, 13, height=22)

    # 总计行与上市/非上市拆分小计行
    refs["tot_row"] = tot_r
    refs["listed_row"] = listed_r
    refs["unlisted_row"] = unlisted_r
    refs["gav_cell"] = f"J{tot_r}"
    refs["listed_gav_cell"] = f"J{listed_r}"
    refs["unlisted_gav_cell"] = f"J{unlisted_r}"

    ws.cell(tot_r, 1, "分部归母总资产价值 (Gross Asset Value, GAV)").font = S["f_calc_b"]
    _cell_set(ws, tot_r, 7, f"=SUM(G6:G{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, tot_r, 8, f"=SUM(H6:H{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, tot_r, 10, f"=SUM(J6:J{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, tot_r, 11, f"=SUM(K6:K{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_PCT"])
    _cell_set(ws, tot_r, 12, f"=SUM(L6:L{tot_r - 1})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
    ws.cell(tot_r, 13, "各分部归母估值之和（扣除总部费用与集团净负债前）").font = S["f_note"]
    style_row(ws, S, tot_r, 13, border_key="b_tot", fill_key="fill_key", height=24)

    ws.cell(listed_r, 1, "  ├ 其中：上市持仓归母价值 (Listed GAV)").font = S["f_sub"]
    _cell_set(ws, listed_r, 10, f'=SUMIF(C6:C{tot_r - 1},"market_value",J6:J{tot_r - 1})', S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, listed_r, 11, f"=IF($J${tot_r}<>0,J{listed_r}/$J${tot_r},0)", S["f_calc"], S["al_r"], S["FMT_PCT"])
    _cell_set(ws, listed_r, 12, f"=(J{listed_r}/Assumptions!$B${ass['r_shares']})/Assumptions!$B${ass['r_fx']}", S["f_calc"], S["al_r"], S["FMT_PX"])
    ws.cell(listed_r, 13, "默认不二次套用控股折价（受开关控制）").font = S["f_note"]
    style_row(ws, S, listed_r, 13, fill_key="fill_zebra")

    ws.cell(unlisted_r, 1, "  └ 其中：非上市资产归母价值 (Unlisted GAV)").font = S["f_sub"]
    _cell_set(ws, unlisted_r, 10, f"=J{tot_r}-J{listed_r}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
    _cell_set(ws, unlisted_r, 11, f"=IF($J${tot_r}<>0,J{unlisted_r}/$J${tot_r},0)", S["f_calc"], S["al_r"], S["FMT_PCT"])
    _cell_set(ws, unlisted_r, 12, f"=(J{unlisted_r}/Assumptions!$B${ass['r_shares']})/Assumptions!$B${ass['r_fx']}", S["f_calc"], S["al_r"], S["FMT_PX"])
    ws.cell(unlisted_r, 13, "扣除总部与净负债后套用控股折价").font = S["f_note"]
    style_row(ws, S, unlisted_r, 13)

    # 若存在静态地产 RNAV 分部，下方补充地产货值与未开发土储重估明细视图
    rnav_parts = [(idx, p) for idx, p in enumerate(parts) if p["method"] == "property_rnav" and idx not in ass["part_devcf_rows"]]
    if rnav_parts:
        ws.cell(sub_cursor, 1, "地产开发项目静态 RNAV 底层货值与未开发土储重估明细").font = S["f_sec"]
        sub_cursor += 1
        tbl_hdr(ws, S, sub_cursor, ["地产分部/区域", "可售建面", "均价 ASP", "换算系数", f"可售货值({unit})", "开发净利率", "折现率", "开发周期(年)", f"未开发土储({unit})", f"100% RNAV({unit})"])
        sub_cursor += 1
        for idx, p in rnav_parts:
            rr = sub_cursor
            pr = ass["part_rows"][idx]
            sr = refs["part_sum_rows"][idx]
            ws.cell(rr, 1, f"=Assumptions!A{pr}").font = S["f_sub"]
            _cell_set(ws, rr, 2, f"=Assumptions!H{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, 3, f"=Assumptions!I{pr}", S["f_link"], S["al_r"], S["FMT_NUM4"])
            _cell_set(ws, rr, 4, f"=Assumptions!J{pr}", S["f_link"], S["al_r"], S["FMT_NUM4"])
            _cell_set(ws, rr, 5, f"=B{rr}*C{rr}*D{rr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, 6, f"=Assumptions!K{pr}", S["f_link"], S["al_r"], S["FMT_PCT"])
            _cell_set(ws, rr, 7, f"=Assumptions!L{pr}", S["f_link"], S["al_r"], S["FMT_PCT2"])
            _cell_set(ws, rr, 8, f"=Assumptions!M{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, 9, f"=Assumptions!N{pr}", S["f_link"], S["al_r"], S["FMT_NUM"])
            _cell_set(ws, rr, 10, f"=G{sr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            style_row(ws, S, rr, 10)
            sub_cursor += 1

    set_widths(ws, [26, 12, 14, 18, 15, 14, 16, 14, 12, 16, 12, 13, 34])
    return refs


def _sotp_build_valuation_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    ass: Dict[str, Any],
    parts_ref: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    ccy = M.get("currency", "CNY")
    p_ccy = M.get("price_currency", ccy)
    m2_mode = ass["method2_mode"]
    is_peer = (m2_mode == "peer_multiple")
    p_q = qsh("分部SOTP与RNAV")
    cov_status = str(R.get("coverage_status", "full"))

    banner(
        ws,
        S,
        5,
        f"{name}（{code}）· SOTP / RNAV 双方法估值汇总与现价隐含折价校验",
        f"覆盖状态：{cov_status} ｜ 单位：{unit} ｜ 汇报币种：{ccy} / 交易币种：{p_ccy} ｜ 全原生活公式桥接",
    )

    refs: Dict[str, Any] = {}
    r = 4
    if cov_status == "limited":
        r = _write_coverage_alert_row(
            ws, S, r, 5, cov_status,
            "SOTP 包含未提供逐年预售净现金流 (dev_cashflows) 的地产静态 property_rnav 分部，置信度上限为 medium。",
        )
        r += 1
    ws.cell(r, 1, "一、折前 NAV 桥接与双方法股权估值汇总（支持上市持仓免二次折价开关）").font = S["f_sec"]
    r += 1
    m2_hdr = "方法2: 可比估值法 SOTP" if is_peer else "方法2: 压力折价 SOTP"
    tbl_hdr(ws, S, r, ["估值桥接科目", "方法1: 基准折价 SOTP", m2_hdr, "基准均值", "说明"])
    r += 1

    r_gav = r
    r_lgav = r + 1
    r_ugav = r + 2
    r_hq = r + 3
    r_gnd = r + 4
    r_tmin = r + 5
    r_prenav = r + 6
    r_nlnav = r + 7
    r_prenav_vps = r + 8
    r_disc = r + 9
    r_eqv = r + 10
    r_vrep = r + 11
    r_vps = r + 12
    r_cur = r + 13
    r_dev = r + 14
    refs.update({
        "r_gav": r_gav, "r_lgav": r_lgav, "r_ugav": r_ugav,
        "r_hq": r_hq, "r_gnd": r_gnd, "r_tmin": r_tmin,
        "r_prenav": r_prenav, "r_nlnav": r_nlnav, "r_prenav_vps": r_prenav_vps, "r_disc": r_disc,
        "r_eqv": r_eqv, "r_vrep": r_vrep, "r_vps": r_vps, "r_cur": r_cur, "r_dev": r_dev,
    })

    hd_sw = f"Assumptions!$B${ass['r_hd_listed']}"
    m1_eq_expr = f"=IF({hd_sw}=1,B{r_prenav}*(1-B{r_disc}),B{r_lgav}+IF(B{r_nlnav}>0,B{r_nlnav}*(1-B{r_disc}),B{r_nlnav}))"
    if is_peer:
        m2_eq_expr = f"=Assumptions!$B${ass['r_pmv']}*Assumptions!$B${ass['r_pmm']}-Assumptions!$B${ass['r_pmnd']}"
        m2_gav_e, m2_lg_e, m2_ug_e, m2_hq_e, m2_gnd_e, m2_tm_e, m2_pre_e, m2_nl_e, m2_pvps_e, m2_disc_e = ("—",) * 10
    else:
        m2_gav_e = f"={p_q}!{parts_ref['gav_cell']}"
        m2_lg_e = f"={p_q}!{parts_ref['listed_gav_cell']}"
        m2_ug_e = f"={p_q}!{parts_ref['unlisted_gav_cell']}"
        m2_hq_e = f"=-Assumptions!$B${ass['r_hq_pv']}"
        m2_gnd_e = f"=-Assumptions!$B${ass['r_gnd']}"
        m2_tm_e = f"=-Assumptions!$B${ass['r_tmin']}"
        m2_pre_e = f"=C{r_gav}+C{r_hq}+C{r_gnd}+C{r_tmin}"
        m2_nl_e = f"=C{r_ugav}+C{r_hq}+C{r_gnd}+C{r_tmin}"
        m2_pvps_e = f"=(C{r_prenav}/Assumptions!$B${ass['r_shares']})/Assumptions!$B${ass['r_fx']}"
        m2_disc_e = f"=Assumptions!$B${ass['r_shd']}"
        m2_eq_expr = f"=IF({hd_sw}=1,C{r_prenav}*(1-C{r_disc}),C{r_lgav}+IF(C{r_nlnav}>0,C{r_nlnav}*(1-C{r_disc}),C{r_nlnav}))"

    rows_spec = [
        (r_gav, f"分部归母总资产价值 (GAV, {unit})", f"={p_q}!{parts_ref['gav_cell']}", m2_gav_e, "—", S["FMT_NUM"], "各业务/地产/持仓归母价值之和", None, "b_grid"),
        (r_lgav, f"  ├ 其中：上市持仓归母价值 ({unit})", f"={p_q}!{parts_ref['listed_gav_cell']}", m2_lg_e, "—", S["FMT_NUM"], "market_value 上市持仓（默认不二次打折）", None, "b_grid"),
        (r_ugav, f"  └ 其中：非上市资产归母价值 ({unit})", f"={p_q}!{parts_ref['unlisted_gav_cell']}", m2_ug_e, "—", S["FMT_NUM"], "非上市经营资产与地产 RNAV", None, "b_grid"),
        (r_hq, f"减：总部未分配费用现值 ({unit})", f"=-Assumptions!$B${ass['r_hq_pv']}", m2_hq_e, "—", S["FMT_NUM"], "集团总部职能资本化现值", None, "b_grid"),
        (r_gnd, f"减：集团层净负债 ({unit})", f"=-Assumptions!$B${ass['r_gnd']}", m2_gnd_e, "—", S["FMT_NUM"], "集团层面净债务（负=净现金）", None, "b_grid"),
        (r_tmin, f"减：集团层少数股东权益 ({unit})", f"=-Assumptions!$B${ass['r_tmin']}", m2_tm_e, "—", S["FMT_NUM"], "合并层面未在分部扣除的少数股东", None, "b_grid"),
        (r_prenav, f"折前净资产价值 (Pre-Discount NAV, {unit})", f"=B{r_gav}+B{r_hq}+B{r_gnd}+B{r_tmin}", m2_pre_e, "—", S["FMT_NUM"], "GAV − 总部费用 − 净负债 − 少数股东", "fill_zebra", "b_tot"),
        (r_nlnav, f"非上市部分折前 NAV ({unit})", f"=B{r_ugav}+B{r_hq}+B{r_gnd}+B{r_tmin}", m2_nl_e, "—", S["FMT_NUM"], "非上市资产净值（默认套用控股折价基数）", None, "b_grid"),
        (r_prenav_vps, f"折前每股 NAV ({p_ccy})", f"=(B{r_prenav}/Assumptions!$B${ass['r_shares']})/Assumptions!$B${ass['r_fx']}", m2_pvps_e, "—", S["FMT_PX"], "零控股折价下的每股重估净资产", None, "b_grid"),
        (r_disc, "适用控股折价率 (Holding Discount)", f"=Assumptions!$B${ass['r_hd']}", m2_disc_e, "—", S["FMT_PCT"], "综合集团/控股架构治理折价", None, "b_grid"),
        (r_eqv, f"折后归母股权价值 (Equity Value, {unit})", m1_eq_expr, m2_eq_expr, f"=AVERAGE(B{r_eqv}:C{r_eqv})", S["FMT_NUM"], "按上市持仓折价开关活公式折后股权价值", "fill_zebra", "b_tot"),
        (r_vrep, f"每股价值 ({ccy})", f"=B{r_eqv}/Assumptions!$B${ass['r_shares']}", f"=C{r_eqv}/Assumptions!$B${ass['r_shares']}", f"=AVERAGE(B{r_vrep}:C{r_vrep})", S["FMT_PX"], "汇报币种每股内在价值", None, "b_grid"),
        (r_vps, f"每股理论价值 ({p_ccy})", f"=B{r_vrep}/Assumptions!$B${ass['r_fx']}", f"=C{r_vrep}/Assumptions!$B${ass['r_fx']}", f"=AVERAGE(B{r_vps}:C{r_vps})", S["FMT_PX"], "交易币种每股内在价值（核心估值锚）", "fill_key", "b_tot"),
        (r_cur, f"当前收盘价 ({p_ccy})", f"=Assumptions!$B${ass['r_px']}", f"=Assumptions!$B${ass['r_px']}", f"=Assumptions!$B${ass['r_px']}", S["FMT_PX"], M.get("price_date", "最新收盘"), None, "b_grid"),
        (r_dev, "现价偏离度 (%)", f"=IF(B{r_vps}>0,(B{r_cur}-B{r_vps})/B{r_vps},0)", f"=IF(C{r_vps}>0,(C{r_cur}-C{r_vps})/C{r_vps},0)", f"=IF(D{r_vps}>0,(D{r_cur}-D{r_vps})/D{r_vps},0)", S["FMT_DIFF"], "负值=低估，正值=高估", "fill_key", "b_tot"),
    ]
    for rr, lbl, fb, fc, fd, fmt, desc, fill_k, bdr_k in rows_spec:
        is_key = rr in (r_prenav, r_eqv, r_vps, r_dev)
        ws.cell(rr, 1, lbl).font = S["f_calc_b"] if is_key else S["f_sub"]
        for ci, ex in ((2, fb), (3, fc), (4, fd)):
            if ex == "—":
                _cell_set(ws, rr, ci, "—", S["f_note"], S["al_c"])
            else:
                is_lnk = "!" in ex and not any(op in ex for op in ("+", "*", "/")) and not ex.startswith("=-")
                fnt = (S["f_link_b"] if is_key else S["f_link"]) if is_lnk else (S["f_calc_b"] if is_key else S["f_calc"])
                _cell_set(ws, rr, ci, ex, fnt, S["al_r"], fmt)
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, border_key=bdr_k, fill_key=fill_k, height=22 if is_key else 20)

    # 二、现价隐含控股折价与重估资产校验
    r = r_dev + 2
    ws.cell(r, 1, "二、现价隐含控股折价与重估资产逆向校验（Reverse Implied）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["逆向校验指标", "现价隐含值", "模型基准值", "偏差 / 利差", "说明"])
    r += 1

    r_mc = r
    r_iev = r + 1
    r_ihd = r + 2
    r_inlhd = r + 3
    r_igav = r + 4
    r_igav_r = r + 5
    refs.update({"r_mc": r_mc, "r_iev": r_iev, "r_ihd": r_ihd, "r_inlhd": r_inlhd, "r_igav": r_igav, "r_igav_r": r_igav_r})

    igav_expr = (
        f"=IF(Assumptions!$B${ass['r_hd']}<0.999,"
        f"IF({hd_sw}=1,B{r_mc}/(1-Assumptions!$B${ass['r_hd']})+Assumptions!$B${ass['r_hq_pv']}+Assumptions!$B${ass['r_gnd']}+Assumptions!$B${ass['r_tmin']},"
        f"B{r_lgav}+(B{r_mc}-B{r_lgav})/(1-Assumptions!$B${ass['r_hd']})+Assumptions!$B${ass['r_hq_pv']}+Assumptions!$B${ass['r_gnd']}+Assumptions!$B${ass['r_tmin']}),0)"
    )
    inlhd_expr = f'=IF(AND({hd_sw}=0,B{r_nlnav}>0),1-(B{r_mc}-B{r_lgav})/B{r_nlnav},"N/A")'
    inlhd_diff = f'=IF(ISNUMBER(B{r_inlhd}),B{r_inlhd}-C{r_inlhd},"N/A")'

    chk_rows = [
        (r_mc, f"现价对应市值 ({unit})", f"=Assumptions!$B${ass['r_px']}*Assumptions!$B${ass['r_fx']}*Assumptions!$B${ass['r_shares']}", f"=B{r_eqv}", f"=IF(C{r_mc}>0,B{r_mc}/C{r_mc}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "现价市值 vs 基准 SOTP 股权价值"),
        (r_iev, f"现价隐含企业价值 EV ({unit})", f"=B{r_mc}+Assumptions!$B${ass['r_gnd']}+Assumptions!$B${ass['r_tmin']}", f"=B{r_eqv}+Assumptions!$B${ass['r_gnd']}+Assumptions!$B${ass['r_tmin']}", f"=IF(C{r_iev}<>0,B{r_iev}/C{r_iev}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "市值 + 集团净负债 + 顶层少数股东"),
        (r_ihd, "现价隐含综合控股折价率 (%)", f"=IF(B{r_prenav_vps}>0,1-Assumptions!$B${ass['r_px']}/B{r_prenav_vps},0)", f"=Assumptions!$B${ass['r_hd']}", f"=B{r_ihd}-C{r_ihd}", S["FMT_PCT"], "+0.0%;-0.0%;0.0%", "现价相对整体折前 NAV 的隐含折价"),
        (r_inlhd, "非上市部分隐含控股折价率 (%)", inlhd_expr, f"=Assumptions!$B${ass['r_hd']}", inlhd_diff, S["FMT_PCT"], "+0.0%;-0.0%;0.0%", "扣除上市持仓市值后对非上市净资产的隐含折价"),
        (r_igav, f"基准折价下隐含 GAV ({unit})", igav_expr, f"=B{r_gav}", f"=IF(C{r_igav}>0,B{r_igav}/C{r_igav}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "维持基准折价率反推的市场隐含总资产价值"),
        (r_igav_r, "隐含 GAV / 模型 GAV 比率", f"=IF(B{r_gav}>0,B{r_igav}/B{r_gav},0)", 1.0, f"=B{r_igav_r}-C{r_igav_r}", S["FMT_PCT"], "+0.0%;-0.0%;0.0%", "<100% 表示现价隐含资产重估低于模型测算"),
    ]
    for rr, lbl, fb, fc, fd, fmt, dfmt, desc in chk_rows:
        ws.cell(rr, 1, lbl).font = S["f_sub"]
        _cell_set(ws, rr, 2, fb, S["f_calc_b"], S["al_r"], fmt)
        if isinstance(fc, (int, float)):
            _cell_set(ws, rr, 3, float(fc), S["f_in"], S["al_r"], fmt)
        else:
            _cell_set(ws, rr, 3, fc, S["f_link"] if "!" in str(fc) else S["f_calc"], S["al_r"], fmt)
        _cell_set(ws, rr, 4, fd, S["f_calc_b"], S["al_r"], dfmt)
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, fill_key="fill_zebra" if rr in (r_ihd, r_inlhd) else None)

    next_r = r_igav_r + 1
    if "r_sec_px" in ass:
        _, dl_rows = _write_dual_listing_on_summary(
            ws, M, S, next_r,
            f"B{r_vrep}", f"C{r_vrep}", f"D{r_vrep}",
            f"Assumptions!$B${ass['r_px']}", f"Assumptions!$B${ass['r_fx']}",
            f"Assumptions!$B${ass['r_sec_px']}", f"Assumptions!$B${ass['r_sec_fx']}",
            "基准SOTP", "可比SOTP" if is_peer else "压力SOTP",
        )
        refs["dl_rows"] = dl_rows
    else:
        refs["dl_rows"] = None

    set_widths(ws, [34, 18, 18, 16, 40])
    return refs


def _sotp_build_sensitivity_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    ass: Dict[str, Any],
    val: Dict[str, Any],
) -> Dict[str, Optional[str]]:
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    is_peer = (ass["method2_mode"] == "peer_multiple")
    sens_refs: Dict[str, Optional[str]] = {"pgm_base_cell": None, "em_base_cell": None}

    s_pgm = R["sensitivity_pgm"]
    s_em = R["sensitivity_em"]
    hd_axis = s_pgm["wacc_axis"]
    sc_axis = [row["axis_value"] for row in s_pgm["rows"]]
    em_hd_axis = s_em["wacc_axis"]
    st_axis = [row["axis_value"] for row in s_em["rows"]]
    n_c = max(len(hd_axis), len(em_hd_axis))
    base_hd = float(R["sotp"]["holding_discount"])
    base_shd = float(R["sotp"]["stress_holding_discount"])

    banner(
        ws,
        S,
        max(6, n_c + 1),
        f"{name}（{code}）· SOTP / RNAV 双维度全活公式敏感性分析（{p_ccy}/股）",
        "表1：控股折价率 × 资产估值系数（基准 SOTP） ｜ 表2：压力折价/可比法敏感性 ｜ 100% 原生活公式（支持上市持仓免折价开关）",
    )

    gav_ref = f"估值汇总!$B${val['r_gav']}"
    lgav_ref = f"估值汇总!$B${val['r_lgav']}"
    ugav_ref = f"估值汇总!$B${val['r_ugav']}"
    hd_sw = f"Assumptions!$B${ass['r_hd_listed']}"
    hq_ref = f"Assumptions!$B${ass['r_hq_pv']}"
    gnd_ref = f"Assumptions!$B${ass['r_gnd']}"
    tmin_ref = f"Assumptions!$B${ass['r_tmin']}"
    sh_ref = f"Assumptions!$B${ass['r_shares']}"
    fx_ref = f"Assumptions!$B${ass['r_fx']}"

    # 表 1: holding_discount × valuation_scale
    r = 4
    ws.cell(r, 1, f"一、基准 SOTP 每股价值敏感性：资产估值系数（行） × 控股折价率（列）（单位：{p_ccy}）").font = S["f_sec"]
    r += 1
    hdr_r1 = r
    _cell_set(ws, hdr_r1, 1, "估值系数 \\ 控股折价", S["f_hdr"], S["al_c"]).fill = S["fill_navy"]
    ws.cell(hdr_r1, 1).border = S["b_grid"]
    for j, hdv in enumerate(hd_axis):
        c = _cell_set(ws, hdr_r1, 2 + j, hdv, S["f_hdr"], S["al_c"], S["FMT_PCT"])
        c.fill, c.border = S["fill_navy"], S["b_grid"]
    ws.row_dimensions[hdr_r1].height = 22
    r += 1

    for i, vs in enumerate(sc_axis):
        rr = r + i
        c_ax = _cell_set(ws, rr, 1, vs, S["f_in_b"], S["al_c"], S["FMT_MULT"])
        c_ax.fill, c_ax.border = S["fill_sub"], S["b_grid"]
        for j, hdv in enumerate(hd_axis):
            ci = 2 + j
            col_l = get_column_letter(ci)
            hd_c = f"{col_l}${hdr_r1}"
            nl_expr = f"({ugav_ref}*$A{rr}-{hq_ref}-{gnd_ref}-{tmin_ref})"
            expr = (
                f"=(IF({hd_sw}=1,({gav_ref}*$A{rr}-{hq_ref}-{gnd_ref}-{tmin_ref})*(1-{hd_c}),"
                f"{lgav_ref}*$A{rr}+IF({nl_expr}>0,{nl_expr}*(1-{hd_c}),{nl_expr})))/{sh_ref}/{fx_ref}"
            )
            is_center = abs(hdv - base_hd) < 1e-4 and abs(vs - 1.0) < 1e-4
            if is_center:
                sens_refs["pgm_base_cell"] = f"{col_l}{rr}"
            c = _cell_set(ws, rr, ci, expr, S["f_calc_b"] if is_center else S["f_calc"], S["al_r"], S["FMT_PX"])
            c.fill = S["fill_key"] if is_center else (S["fill_zebra"] if i % 2 == 1 else openpyxl.styles.PatternFill(fill_type=None))
            c.border = S["b_base"] if is_center else S["b_grid"]
        ws.row_dimensions[rr].height = 20

    # 表 2: 压力折价 / 可比估值法敏感性
    r = r + len(sc_axis) + 2
    t2_title = (
        f"二、可比估值法 SOTP 敏感性：可比指标系数（行） × 折价调整（列）（单位：{p_ccy}）"
        if is_peer
        else f"二、压力折价 SOTP 敏感性：压力估值系数（行） × 压力控股折价率（列）（单位：{p_ccy}）"
    )
    ws.cell(r, 1, t2_title).font = S["f_sec"]
    r += 1
    hdr_r2 = r
    _cell_set(ws, hdr_r2, 1, "压力系数 \\ 折价率", S["f_hdr"], S["al_c"]).fill = S["fill_navy"]
    ws.cell(hdr_r2, 1).border = S["b_grid"]
    for j, hdv in enumerate(em_hd_axis):
        c = _cell_set(ws, hdr_r2, 2 + j, hdv, S["f_hdr"], S["al_c"], S["FMT_PCT"])
        c.fill, c.border = S["fill_navy"], S["b_grid"]
    ws.row_dimensions[hdr_r2].height = 22
    r += 1

    center_col_val = base_hd if is_peer else base_shd
    for i, ss in enumerate(st_axis):
        rr = r + i
        c_ax = _cell_set(ws, rr, 1, ss, S["f_in_b"], S["al_c"], S["FMT_MULT"])
        c_ax.fill, c_ax.border = S["fill_sub"], S["b_grid"]
        for j, hdv in enumerate(em_hd_axis):
            ci = 2 + j
            col_l = get_column_letter(ci)
            hd_c = f"{col_l}${hdr_r2}"
            if is_peer:
                expr = (
                    f"=((Assumptions!$B${ass['r_pmv']}*$A{rr}*Assumptions!$B${ass['r_pmm']}-Assumptions!$B${ass['r_pmnd']})"
                    f"*(1-({hd_c}-Assumptions!$B${ass['r_hd']})))/{sh_ref}/{fx_ref}"
                )
            else:
                nl_expr = f"({ugav_ref}*$A{rr}-{hq_ref}-{gnd_ref}-{tmin_ref})"
                expr = (
                    f"=(IF({hd_sw}=1,({gav_ref}*$A{rr}-{hq_ref}-{gnd_ref}-{tmin_ref})*(1-{hd_c}),"
                    f"{lgav_ref}*$A{rr}+IF({nl_expr}>0,{nl_expr}*(1-{hd_c}),{nl_expr})))/{sh_ref}/{fx_ref}"
                )
            is_center = abs(hdv - center_col_val) < 1e-4 and abs(ss - 1.0) < 1e-4
            if is_center:
                sens_refs["em_base_cell"] = f"{col_l}{rr}"
            c = _cell_set(ws, rr, ci, expr, S["f_calc_b"] if is_center else S["f_calc"], S["al_r"], S["FMT_PX"])
            c.fill = S["fill_key"] if is_center else (S["fill_zebra"] if i % 2 == 1 else openpyxl.styles.PatternFill(fill_type=None))
            c.border = S["b_base"] if is_center else S["b_grid"]
        ws.row_dimensions[rr].height = 20

    set_widths(ws, [20] + [13] * n_c)
    return sens_refs


def _sotp_build_scenarios_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    sm = M["sotp_model"]
    parts = sm["parts"]
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    is_peer_base = (ass["method2_mode"] == "peer_multiple")
    scens = M.get("scenarios") or []

    banner(
        ws,
        S,
        11,
        f"{name}（{code}）· SOTP / RNAV 分部驱动多情景推演与概率加权估值（Scenarios）",
        "每情景独立按分部乘数/货值/折扣与控股折价全活公式重算 ｜ 汇总采用 SUMPRODUCT 加权",
    )

    tbl_hdr(
        ws,
        S,
        4,
        [
            "情景名称", "概率权重", "分部与控股折价假设", "基准折价", "压力折价",
            "分部归母 GAV", "折前 NAV", f"基准SOTP ({p_ccy})",
            f"{'可比' if is_peer_base else '压力'}SOTP ({p_ccy})", f"情景中枢 ({p_ccy})", "较现价空间(%)",
        ],
    )

    if not scens:
        ws.cell(5, 1, "未配置 scenarios 情景数组，默认引用基准估值。").font = S["f_note"]
        set_widths(ws, [22, 10, 32, 10, 10, 15, 15, 13, 13, 13, 13])
        return {"wavg_row": None, "wavg_mid_cell": None}

    r_wavg = 5 + len(scens)
    calc_r = r_wavg + 2

    for si, sc in enumerate(scens):
        sum_r = 5 + si
        ov = sc.get("overrides") or {}
        ws.cell(sum_r, 1, sc["name"]).font = S["f_sub"]
        _cell_set(ws, sum_r, 2, float(sc["weight"]), S["f_in"], S["al_r"], S["FMT_PCT"])
        ws.cell(sum_r, 3, str(sc.get("note", ""))[:90]).font = S["f_note"]

        # 情景基准折价与压力折价
        hd_base_e = str(float(ov["holding_discount"])) if ov.get("holding_discount") is not None else f"Assumptions!$B${ass['r_hd']}"
        hd_add = float(ov.get("holding_discount_add", 0.0))
        _cell_set(ws, sum_r, 4, f"=MAX(0,MIN(0.95,{hd_base_e}+({hd_add})))", S["f_calc"], S["al_r"], S["FMT_PCT"])

        shd_base_e = str(float(ov["stress_holding_discount"])) if ov.get("stress_holding_discount") is not None else f"Assumptions!$B${ass['r_shd']}"
        shd_add = float(ov.get("stress_holding_discount_add", 0.0))
        _cell_set(ws, sum_r, 5, f"=MAX(0,MIN(0.95,{shd_base_e}+({shd_add})))", S["f_calc"], S["al_r"], S["FMT_PCT"])

        # 情景独立分部估值区块
        ws.cell(calc_r, 1, f"【情景推演 #{si + 1}】{sc['name']}（权重 {float(sc['weight'])*100:.0f}%）").font = S["f_sec"]
        calc_r += 1
        tbl_hdr(ws, S, calc_r, ["分部/资产", "方法", "100% 估值", "分部净负债", "权益比例", "归母估值"])
        calc_r += 1

        part_ovs = ov.get("part_overrides") or {}
        p_start_r = calc_r

        for idx, p in enumerate(parts):
            rr = calc_r
            pr = ass["part_rows"][idx]
            pov = part_ovs.get(p["name"]) or part_ovs.get(str(idx)) or {}
            meth = str(pov.get("method", p["method"]))
            vb = alt_valuations._resolve_sotp_value_basis(p, pov, meth)
            p_sc = float(pov.get("part_scale", 1.0))

            ws.cell(rr, 1, p["name"]).font = S["f_sub"]
            _cell_set(ws, rr, 2, meth, S["f_note"], S["al_c"])

            if meth in ("ev_ebitda", "pe", "ps", "pb"):
                mv_e = str(float(pov["metric_value"])) if pov.get("metric_value") is not None else f"Assumptions!H{pr}"
                mv_sc = float(pov.get("metric_scale", 1.0))
                mu_e = str(float(pov["multiple"])) if pov.get("multiple") is not None else f"Assumptions!I{pr}"
                mu_add = float(pov.get("multiple_add", 0.0))
                gv_expr = f"=({mv_e})*{mv_sc}*(({mu_e})+({mu_add}))*{p_sc}"
            elif meth == "dcf_explicit":
                if pov.get("dcf_ev") is not None:
                    gv_expr = f"={float(pov['dcf_ev'])}*{p_sc}"
                elif pov.get("fcf_series") is not None or idx in ass["part_fcf_rows"]:
                    fcfs_cfg = pov.get("fcf_series", p.get("fcf_series", []))
                    f_sc = float(pov.get("fcf_scale", 1.0))
                    dr_e = f"(({float(pov['discount_rate']) if pov.get('discount_rate') is not None else f'Assumptions!L{pr}'})+({float(pov.get('discount_rate_add', 0.0))}))"
                    tg_e = str(float(pov["terminal_g"])) if pov.get("terminal_g") is not None else f"Assumptions!M{pr}"
                    n_f = len(fcfs_cfg)
                    terms = []
                    for j in range(n_f):
                        fj_e = str(float(fcfs_cfg[j])) if pov.get("fcf_series") is not None else f"Assumptions!{get_column_letter(3 + j)}{ass['part_fcf_rows'][idx][0]}"
                        terms.append(f"({fj_e}*{f_sc})/((1+{dr_e})^{j + 1})")
                    flast_e = str(float(fcfs_cfg[-1])) if pov.get("fcf_series") is not None else f"Assumptions!{get_column_letter(2 + n_f)}{ass['part_fcf_rows'][idx][0]}"
                    tv_e = f"(({flast_e}*{f_sc})*(1+{tg_e})/({dr_e}-{tg_e}))/((1+{dr_e})^{n_f})"
                    gv_expr = f"=({'+'.join(terms)}+{tv_e})*{p_sc}"
                elif p.get("dcf_ev") is not None:
                    gv_expr = f"=Assumptions!H{pr}*{p_sc}"
                else:
                    mv_e = str(float(pov["metric_value"])) if pov.get("metric_value") is not None else f"Assumptions!H{pr}"
                    gv_expr = f"={mv_e}*{p_sc}"
            elif meth == "property_rnav":
                dr_e = f"(({float(pov['discount_rate']) if pov.get('discount_rate') is not None else f'Assumptions!L{pr}'})+({float(pov.get('discount_rate_add', 0.0))}))"
                undev_e = str(float(pov["undeveloped_land_value"])) if pov.get("undeveloped_land_value") is not None else f"Assumptions!N{pr}"
                dev_cfs_ov = pov.get("dev_cashflows")
                if (isinstance(dev_cfs_ov, list) and len(dev_cfs_ov) > 0) or (dev_cfs_ov is None and idx in ass["part_devcf_rows"]):
                    dcfs_cfg = dev_cfs_ov if isinstance(dev_cfs_ov, list) else p.get("dev_cashflows", [])
                    cf_sc = float(pov.get("cf_scale", 1.0))
                    terms = []
                    for j in range(len(dcfs_cfg)):
                        dj_e = str(float(dcfs_cfg[j])) if isinstance(dev_cfs_ov, list) else f"Assumptions!{get_column_letter(3 + j)}{ass['part_devcf_rows'][idx][0]}"
                        terms.append(f"({dj_e}*{cf_sc})/((1+{dr_e})^{j + 1})")
                    gv_expr = f"=({'+'.join(terms)}+{undev_e})*{p_sc}"
                else:
                    gfa_e = str(float(pov["saleable_gfa"])) if pov.get("saleable_gfa") is not None else f"Assumptions!H{pr}"
                    asp_e = f"(({float(pov['asp']) if pov.get('asp') is not None else f'Assumptions!I{pr}'})*{float(pov.get('asp_scale', 1.0))})"
                    sf_e = str(float(pov["scale_factor"])) if pov.get("scale_factor") is not None else f"Assumptions!J{pr}"
                    nm_e = f"(({float(pov['net_margin']) if pov.get('net_margin') is not None else f'Assumptions!K{pr}'})+({float(pov.get('net_margin_add', 0.0))}))"
                    dy_e = str(float(pov["avg_dev_years"])) if pov.get("avg_dev_years") is not None else f"Assumptions!M{pr}"
                    land_incl = bool(pov.get("land_cost_included_in_margin", p.get("land_cost_included_in_margin", True)))
                    if land_incl:
                        gv_expr = f"=((({gfa_e}*{asp_e}*{sf_e}*{nm_e})/((1+{dr_e})^{dy_e}))+{undev_e})*{p_sc}"
                    else:
                        bl_e = str(float(pov["book_land_value"])) if pov.get("book_land_value") is not None else f"Assumptions!P{pr}"
                        gv_expr = f"=((({gfa_e}*{asp_e}*{sf_e}*{nm_e})/((1+{dr_e})^{dy_e}))+{bl_e}+{undev_e})*{p_sc}"
            elif meth == "market_value":
                ld_e = f"(({float(pov['liquidity_discount']) if pov.get('liquidity_discount') is not None else f'Assumptions!K{pr}'})+({float(pov.get('liquidity_discount_add', 0.0))}))"
                if pov.get("market_cap", p.get("market_cap")) is not None:
                    mc_e = str(float(pov["market_cap"])) if pov.get("market_cap") is not None else f"Assumptions!H{pr}"
                    mc_sc = float(pov.get("market_cap_scale", 1.0))
                    gv_expr = f"=({mc_e}*{mc_sc}*(1-{ld_e}))*{p_sc}"
                else:
                    sh_e = str(float(pov["shares_held"])) if pov.get("shares_held") is not None else f"Assumptions!H{pr}"
                    sp_e = f"(({float(pov['share_price']) if pov.get('share_price') is not None else f'Assumptions!I{pr}'})*{float(pov.get('share_price_scale', 1.0))})"
                    fx_e = str(float(pov["fx_rate_part"])) if pov.get("fx_rate_part") is not None else f"Assumptions!J{pr}"
                    gv_expr = f"=({sh_e}*{sp_e}*{fx_e}*(1-{ld_e}))*{p_sc}"
            else:
                gv_expr = "=0"

            _cell_set(ws, rr, 3, gv_expr, S["f_calc"], S["al_r"], S["FMT_NUM"])
            if vb == "enterprise":
                pnd_e = str(float(pov["part_net_debt"])) if pov.get("part_net_debt") is not None else f"Assumptions!F{pr}"
                stk_e = str(float(pov["equity_stake"])) if pov.get("equity_stake") is not None else f"Assumptions!E{pr}"
                _cell_set(ws, rr, 4, f"={pnd_e}", S["f_calc"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, rr, 5, f"={stk_e}", S["f_calc"], S["al_r"], S["FMT_PCT"])
                _cell_set(ws, rr, 6, f"=(C{rr}-D{rr})*E{rr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            elif vb == "equity":
                stk_e = str(float(pov["equity_stake"])) if pov.get("equity_stake") is not None else f"Assumptions!E{pr}"
                _cell_set(ws, rr, 4, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, rr, 5, f"={stk_e}", S["f_calc"], S["al_r"], S["FMT_PCT"])
                _cell_set(ws, rr, 6, f"=C{rr}*E{rr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            else:  # attributable_equity
                _cell_set(ws, rr, 4, "=0", S["f_note"], S["al_r"], S["FMT_NUM"])
                _cell_set(ws, rr, 5, "=1", S["f_note"], S["al_r"], S["FMT_PCT"])
                _cell_set(ws, rr, 6, f"=C{rr}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
            style_row(ws, S, rr, 6)
            calc_r += 1

        # 情景桥接行：GAV / 上市 GAV / 非上市 GAV / HQ PV / Group Net Debt / Top Minority / Pre-Discount NAV / Non-Listed NAV
        val_sc = float(ov.get("valuation_scale", 1.0))
        r_sgav = calc_r
        r_slgav = calc_r + 1
        r_sugav = calc_r + 2
        r_shq = calc_r + 3
        r_sgnd = calc_r + 4
        r_stm = calc_r + 5
        r_sprenav = calc_r + 6
        r_snlnav = calc_r + 7

        ws.cell(r_sgav, 1, "分部归母总资产价值 (GAV)").font = S["f_calc_b"]
        _cell_set(ws, r_sgav, 6, f"=SUM(F{p_start_r}:F{r_sgav - 1})*{val_sc}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_sgav, 6, fill_key="fill_zebra")

        ws.cell(r_slgav, 1, "  ├ 其中：上市持仓归母价值 (Listed GAV)").font = S["f_note"]
        _cell_set(ws, r_slgav, 6, f'=SUMIF(B{p_start_r}:B{r_sgav - 1},"market_value",F{p_start_r}:F{r_sgav - 1})*{val_sc}', S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_slgav, 6)

        ws.cell(r_sugav, 1, "  └ 其中：非上市资产归母价值 (Unlisted GAV)").font = S["f_note"]
        _cell_set(ws, r_sugav, 6, f"=F{r_sgav}-F{r_slgav}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_sugav, 6)

        hq_sc = float(ov.get("hq_pv_scale", 1.0))
        if ov.get("hq_pv_override") is not None:
            hq_e = f"={float(ov['hq_pv_override'])}*{hq_sc}"
        elif any(k in ov for k in ("hq_annual_cost", "hq_tax_rate", "hq_multiple")):
            hqc_e = str(float(ov["hq_annual_cost"])) if ov.get("hq_annual_cost") is not None else (str(float(sm.get("hq_annual_cost", 0.0))) if ass["has_hq_override"] else f"Assumptions!$B${ass['r_hqc']}")
            hqt_e = str(float(ov["hq_tax_rate"])) if ov.get("hq_tax_rate") is not None else (str(float(sm.get("hq_tax_rate", 0.0))) if ass["has_hq_override"] else f"Assumptions!$B${ass['r_hqt']}")
            hqm_e = str(float(ov["hq_multiple"])) if ov.get("hq_multiple") is not None else (str(float(sm.get("hq_multiple", 10.0))) if ass["has_hq_override"] else f"Assumptions!$B${ass['r_hqm']}")
            hq_e = f"={hqc_e}*(1-{hqt_e})*{hqm_e}*{hq_sc}"
        else:
            hq_e = f"=Assumptions!$B${ass['r_hq_pv']}*{hq_sc}"

        ws.cell(r_shq, 1, "总部未分配费用现值 (HQ PV)").font = S["f_note"]
        _cell_set(ws, r_shq, 6, hq_e, S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_shq, 6)

        gnd_e = f"={float(ov['group_net_debt'])}" if ov.get("group_net_debt") is not None else f"=Assumptions!$B${ass['r_gnd']}"
        tm_e = f"={float(ov['top_level_minority'])}" if ov.get("top_level_minority") is not None else f"=Assumptions!$B${ass['r_tmin']}"
        ws.cell(r_sgnd, 1, "集团层净负债").font = S["f_note"]
        _cell_set(ws, r_sgnd, 6, gnd_e, S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_sgnd, 6)
        ws.cell(r_stm, 1, "集团层少数股东权益").font = S["f_note"]
        _cell_set(ws, r_stm, 6, tm_e, S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_stm, 6)

        ws.cell(r_sprenav, 1, "折前净资产价值 (Pre-Discount NAV)").font = S["f_calc_b"]
        _cell_set(ws, r_sprenav, 6, f"=F{r_sgav}-F{r_shq}-F{r_sgnd}-F{r_stm}", S["f_calc_b"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_sprenav, 6, fill_key="fill_key")

        ws.cell(r_snlnav, 1, "非上市部分折前 NAV (Non-Listed NAV)").font = S["f_note"]
        _cell_set(ws, r_snlnav, 6, f"=F{r_sugav}-F{r_shq}-F{r_sgnd}-F{r_stm}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        style_row(ws, S, r_snlnav, 6)

        hd_sw_s = ("1" if bool(ov["apply_holding_discount_to_listed"]) else "0") if ov.get("apply_holding_discount_to_listed") is not None else f"Assumptions!$B${ass['r_hd_listed']}"

        # 回填顶部汇总行
        _cell_set(ws, sum_r, 6, f"=F{r_sgav}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(ws, sum_r, 7, f"=F{r_sprenav}", S["f_calc"], S["al_r"], S["FMT_NUM"])
        _cell_set(
            ws,
            sum_r,
            8,
            f"=(IF({hd_sw_s}=1,F{r_sprenav}*(1-D{sum_r}),F{r_slgav}+IF(F{r_snlnav}>0,F{r_snlnav}*(1-D{sum_r}),F{r_snlnav})))/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}",
            S["f_calc_b"],
            S["al_r"],
            S["FMT_PX"],
        )

        m2_m = str(ov.get("method2_mode", ass["method2_mode"]))
        st_sc = float(ov.get("stress_scale", 1.0))
        if m2_m == "peer_multiple":
            pmv_e = str(float(ov["peer_metric_value"])) if ov.get("peer_metric_value") is not None else (f"Assumptions!$B${ass['r_pmv']}" if is_peer_base else str(_safe_float(sm.get("peer_metric_value", 0.0))))
            pmm_e = str(float(ov["peer_multiple"])) if ov.get("peer_multiple") is not None else (f"Assumptions!$B${ass['r_pmm']}" if is_peer_base else str(_safe_float(sm.get("peer_multiple", 0.0))))
            pmnd_e = str(float(ov["peer_net_debt_adj"])) if ov.get("peer_net_debt_adj") is not None else (f"Assumptions!$B${ass['r_pmnd']}" if is_peer_base else str(_safe_float(sm.get("peer_net_debt_adj", 0.0))))
            pd_fac = f"*(1-{float(ov['peer_discount_override'])})" if ov.get("peer_discount_override") is not None else ""
            m2_vps_e = f"=((({pmv_e}*{st_sc}*{pmm_e})-{pmnd_e}){pd_fac})/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}"
        else:
            nl2 = f"(F{r_sugav}*{st_sc}-F{r_shq}-F{r_sgnd}-F{r_stm})"
            m2_vps_e = (
                f"=(IF({hd_sw_s}=1,(F{r_sgav}*{st_sc}-F{r_shq}-F{r_sgnd}-F{r_stm})*(1-E{sum_r}),"
                f"F{r_slgav}*{st_sc}+IF({nl2}>0,{nl2}*(1-E{sum_r}),{nl2})))/Assumptions!$B${ass['r_shares']}/Assumptions!$B${ass['r_fx']}"
            )

        _cell_set(ws, sum_r, 9, m2_vps_e, S["f_calc_b"], S["al_r"], S["FMT_PX"])
        _cell_set(ws, sum_r, 10, f"=AVERAGE(H{sum_r}:I{sum_r})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
        _cell_set(ws, sum_r, 11, f"=IF(Assumptions!$B${ass['r_px']}>0,J{sum_r}/Assumptions!$B${ass['r_px']}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
        style_row(ws, S, sum_r, 11, fill_key="fill_zebra" if si == 1 else None, height=24)

        calc_r = r_snlnav + 2

    # 概率加权行
    ws.cell(r_wavg, 1, "概率加权估值中枢").font = S["f_calc_b"]
    _cell_set(ws, r_wavg, 2, f"=SUM(B5:B{r_wavg - 1})", S["f_calc_b"], S["al_r"], S["FMT_PCT"])
    ws.cell(r_wavg, 3, "按各情景概率权重加权（SUMPRODUCT 活公式）").font = S["f_note"]
    for ci, col_l in ((8, "H"), (9, "I"), (10, "J")):
        _cell_set(ws, r_wavg, ci, f"=SUMPRODUCT($B$5:$B${r_wavg - 1},{col_l}5:{col_l}{r_wavg - 1})", S["f_calc_b"], S["al_r"], S["FMT_PX"])
    _cell_set(ws, r_wavg, 11, f"=IF(Assumptions!$B${ass['r_px']}>0,J{r_wavg}/Assumptions!$B${ass['r_px']}-1,0)", S["f_calc_b"], S["al_r"], S["FMT_DIFF"])
    style_row(ws, S, r_wavg, 11, border_key="b_tot", fill_key="fill_key", height=24)

    set_widths(ws, [24, 10, 30, 11, 11, 15, 15, 13, 13, 13, 13])
    return {"wavg_row": r_wavg, "wavg_pgm_cell": f"H{r_wavg}", "wavg_em_cell": f"I{r_wavg}", "wavg_mid_cell": f"J{r_wavg}"}


def build_sotp_wb(M: Dict[str, Any], out_path: str, manifest_path: Optional[str] = None) -> None:
    """生成综合集团 / 地产开发全原生 Excel 活公式工作簿（SOTP / RNAV）。"""
    R = alt_valuations.run_sotp(M)
    S = make_styles()
    has_cons = bool(M.get("consensus") or M.get("ytd_bridge"))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_guide = wb.create_sheet("导读")
    ws_parts = wb.create_sheet("分部SOTP与RNAV")
    ws_ass = wb.create_sheet("Assumptions")
    ws_val = wb.create_sheet("估值汇总")
    ws_sens = wb.create_sheet("Sensitivity")
    ws_scen = wb.create_sheet("Scenarios")
    ws_cons = wb.create_sheet("一致预期与校验") if has_cons else None
    ws_hist = wb.create_sheet("历史数据")
    ws_src = wb.create_sheet("Sources")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    ass = _sotp_build_assumptions(ws_ass, M, S)
    parts_ref = _sotp_build_parts_sheet(ws_parts, M, S, ass)
    val = _sotp_build_valuation_sheet(ws_val, M, R, S, ass, parts_ref)
    sens = _sotp_build_sensitivity_sheet(ws_sens, M, R, S, ass, val)
    scen = _sotp_build_scenarios_sheet(ws_scen, M, S, ass)

    if ws_cons is not None:
        rev_links = {yr: f"Assumptions!B{rr}" for yr, rr in ass["proj_rows"].items()}
        ni_links = {yr: f"Assumptions!C{rr}" for yr, rr in ass["proj_rows"].items()}
        cons_refs = _build_alt_consensus_sheet(
            ws_cons,
            M,
            S,
            rev_links,
            ni_links,
            None,
            f"估值汇总!D{val['r_vps']}",
            f"Scenarios!{scen['wavg_mid_cell']}" if scen.get("wavg_mid_cell") else "",
            "Assumptions（集团合并摘要预测）",
            R=R,
        )

    build_historical_and_sources(ws_hist, ws_src, M, S)

    # v3.2: SOTP 分部深拆页
    existing_tab_names = set(wb.sheetnames)
    for part_cfg in (M.get("sotp_model") or {}).get("parts") or []:
        if isinstance(part_cfg.get("deep_dive"), dict) and part_cfg.get("deep_dive"):
            build_segment_deep_dive_sheet(
                wb, S, part_cfg, {"driver_type": part_cfg.get("method", "sotp"), "revenues": []},
                years, M.get("unit", "亿元"),
                inc_sheet_name="分部SOTP与RNAV",
                inc_rev_row=None, inc_gp_row=None,
                existing_names=existing_tab_names,
            )

    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    unit = M.get("unit", "亿元")
    is_peer = (ass["method2_mode"] == "peer_multiple")
    m2_short = "可比SOTP" if is_peer else "压力SOTP"
    wavg_ref = f"=Scenarios!{scen['wavg_mid_cell']}" if scen.get("wavg_mid_cell") else "—"
    wavg_dev = (
        f"=IF(Scenarios!{scen['wavg_mid_cell']}>0,(估值汇总!D{val['r_cur']}-Scenarios!{scen['wavg_mid_cell']})/Scenarios!{scen['wavg_mid_cell']},0)"
        if scen.get("wavg_mid_cell")
        else "—"
    )
    core_rows = [
        (f"每股理论价值 ({p_ccy})", f"=估值汇总!B{val['r_vps']}", f"=估值汇总!C{val['r_vps']}", f"=估值汇总!D{val['r_vps']}", wavg_ref, S["FMT_PX"], f"基准 SOTP / {m2_short} 与情景加权"),
        (f"当前收盘价 ({p_ccy})", f"=估值汇总!B{val['r_cur']}", f"=估值汇总!C{val['r_cur']}", f"=估值汇总!D{val['r_cur']}", f"=估值汇总!D{val['r_cur']}", S["FMT_PX"], f"{M.get('price_date', '最新收盘')} 收盘价"),
        ("现价偏离度 (%)", f"=估值汇总!B{val['r_dev']}", f"=估值汇总!C{val['r_dev']}", f"=估值汇总!D{val['r_dev']}", wavg_dev, S["FMT_DIFF"], "负值=低估，正值=高估"),
        ("控股折价率 (Holding Discount)", f"=Assumptions!B{ass['r_hd']}", f"=Assumptions!B{ass['r_shd']}" if not is_peer else "—", "—", "—", S["FMT_PCT"], "左=基准折价，右=压力折价"),
        (f"折前每股 NAV ({p_ccy})", f"=估值汇总!B{val['r_prenav_vps']}", "—", "—", "—", S["FMT_PX"], "零控股折价下的重估净资产"),
    ]
    rev_rows = [
        ("现价隐含控股折价率", f"=估值汇总!B{val['r_ihd']}", f"=估值汇总!C{val['r_ihd']}", f"=估值汇总!D{val['r_ihd']}", S["FMT_PCT"], "+0.0%;-0.0%;0.0%", "%", "隐含折价高于模型折价代表折价低估"),
        (f"基准折价下隐含 GAV ({unit})", f"=估值汇总!B{val['r_igav']}", f"=估值汇总!C{val['r_igav']}", f"=估值汇总!D{val['r_igav']}", S["FMT_NUM"], S["FMT_DIFF"], unit, "维持基准折价率反推的总资产价值"),
        ("隐含 GAV / 模型 GAV 比率", f"=估值汇总!B{val['r_igav_r']}", f"=估值汇总!C{val['r_igav_r']}", f"=估值汇总!D{val['r_igav_r']}", S["FMT_PCT"], "+0.0%;-0.0%;0.0%", "%", "<100% 代表现价隐含资产重估折让"),
    ]
    gate_reqs = {
        "R1": "分部 ≥2 且 ≥70% 资产含≥10字依据（必过）",
        "R2": "显式控股折价 + 总部费用 + 净负债桥接（必过）",
        "R3": "行业或可比公司估值锚定",
        "R4": "底层资产/盈利拆解 + 显式权益比例 ≥70%",
        "R5": "一致预期偏差或 YTD 桥接",
        "R6": "分部级情景覆盖 + ≥4来源可追溯",
        "R7": "信源≥15/25且覆盖≥4/5类(含竞品/行业) + 核心≥70%深拆 + 前瞻判断≥2（v3.3必过）",
    }
    nav_desc = {
        "导读": "SOTP/RNAV 核心估值结论、控股折价对比、现价隐含折价与 L0 扎实度面板",
        "分部SOTP与RNAV": "各业务分部/地产货值 RNAV/上市持仓独立估值、权益比例、归母价值与占比活公式表",
        "Assumptions": "全模型唯一蓝色输入区：控股折价、总部费用、净负债桥接与各分部参数",
        "估值汇总": "GAV → 折前 NAV → 基准/压力(可比) SOTP 双方法桥接与现价隐含折价校验",
        "Sensitivity": "全活公式二维敏感性网格（控股折价 × 资产估值系数 & 压力/可比法敏感性）",
        "Scenarios": "分部级多情景独立活公式推演与 SUMPRODUCT 概率加权",
        "一致预期与校验": "集团合并摘要预测 vs 市场一致预期活公式偏差 + YTD 桥接",
        "历史数据": "历史财务原值与自由现金流衍生指标",
        "Sources": "S0~Sn 同源事实与研报公告来源索引",
    }
    cov_alert = (
        "SOTP 包含未提供逐年预售净现金流 (dev_cashflows) 的地产静态 property_rnav 分部，覆盖状态为 limited（置信度上限为 medium）。"
        if str(R.get("coverage_status", "full")) == "limited"
        else ""
    )
    move_sources_last(wb)
    _build_alt_guide_sheet(
        ws_guide, M, R, S, wb.sheetnames,
        "综合集团 / 地产开发 SOTP 与 RNAV 活公式模型",
        "基准SOTP", m2_short,
        core_rows, rev_rows, val.get("dl_rows"), gate_reqs, nav_desc,
        coverage_alert=cov_alert,
    )

    # v3.2: 全工作簿 CJK 自适应列宽与动态行高精修
    auto_fit_workbook(wb)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)

    if manifest_path:
        checks: List[Dict[str, Any]] = [
            {"name": "分部归母总资产价值 (GAV)", "sheet": "分部SOTP与RNAV", "cell": parts_ref["gav_cell"], "must_be_formula": True, "mirror_path": "sotp.gross_asset_value", "decimals": 2},
            {"name": "上市持仓归母价值 (Listed GAV)", "sheet": "分部SOTP与RNAV", "cell": parts_ref["listed_gav_cell"], "must_be_formula": True, "mirror_path": "sotp.listed_gross_asset_value", "decimals": 2},
            {"name": "非上市资产归母价值 (Unlisted GAV)", "sheet": "分部SOTP与RNAV", "cell": parts_ref["unlisted_gav_cell"], "must_be_formula": True, "mirror_path": "sotp.unlisted_gross_asset_value", "decimals": 2},
            {"name": "折前净资产价值 (Pre-Discount NAV)", "sheet": "估值汇总", "cell": f"B{val['r_prenav']}", "must_be_formula": True, "mirror_path": "sotp.pre_discount_nav", "decimals": 2},
            {"name": "非上市部分折前 NAV", "sheet": "估值汇总", "cell": f"B{val['r_nlnav']}", "must_be_formula": True, "mirror_path": "sotp.non_listed_pre_discount_nav", "decimals": 2},
            {"name": "折前每股 NAV", "sheet": "估值汇总", "cell": f"B{val['r_prenav_vps']}", "must_be_formula": True, "mirror_path": "sotp.pre_discount_nav_per_share", "decimals": 4},
            {"name": "适用控股折价率", "sheet": "估值汇总", "cell": f"B{val['r_disc']}", "must_be_formula": True, "mirror_path": "sotp.holding_discount", "decimals": 4},
            {"name": "基准折价 SOTP 每股价值", "sheet": "估值汇总", "cell": f"B{val['r_vps']}", "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4},
            {"name": "压力/可比 SOTP 每股价值", "sheet": "估值汇总", "cell": f"C{val['r_vps']}", "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4},
            {"name": "双方法均值每股价值", "sheet": "估值汇总", "cell": f"D{val['r_vps']}", "must_be_formula": True, "mirror_path": "valuation_range.base_mid", "decimals": 4},
            {"name": "现价隐含控股折价率", "sheet": "估值汇总", "cell": f"B{val['r_ihd']}", "must_be_formula": True, "mirror_path": "reverse_implied.implied_holding_discount", "decimals": 4, "optional": True},
            {"name": "基准折价下隐含 GAV", "sheet": "估值汇总", "cell": f"B{val['r_igav']}", "must_be_formula": True, "mirror_path": "reverse_implied.implied_gav_at_base_discount", "decimals": 2, "optional": True},
        ]
        if R.get("weighted") and R["weighted"].get("weighted_mid") is not None and scen.get("wavg_mid_cell"):
            checks.append({"name": "概率加权中枢", "sheet": "Scenarios", "cell": scen["wavg_mid_cell"], "must_be_formula": True, "mirror_path": "weighted.weighted_mid", "decimals": 4})
        if sens.get("pgm_base_cell"):
            checks.append({"name": "敏感性中心格 (基准SOTP)", "sheet": "Sensitivity", "cell": sens["pgm_base_cell"], "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4})
        if sens.get("em_base_cell"):
            checks.append({"name": "敏感性中心格 (方法2 SOTP)", "sheet": "Sensitivity", "cell": sens["em_base_cell"], "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4})
        if ws_cons is not None:
            for c_idx, yr, cell_ref in (cons_refs or {}).get("ni_diff_cells") or []:
                checks.append({"name": f"一致预期净利偏差 ({yr}E)", "sheet": "一致预期与校验", "cell": cell_ref, "must_be_formula": True, "mirror_path": f"consensus_comparison[{c_idx}].ni_diff_pct", "mirror_scale": 0.01, "decimals": 4, "rel_tol_pct": 0.25, "abs_tol": 0.0005})
        _write_alt_manifest(manifest_path, "sotp", checks)

    rigor = R["rigor_check"]
    m_note = f", manifest={manifest_path}" if manifest_path else ""
    print(
        f"[xlsx_alt_builders v3.1] OK (sotp): {out_path} "
        f"({len(wb.sheetnames)} sheets, {len(M['sotp_model']['parts'])} parts, mode2={ass['method2_mode']}, coverage={R.get('coverage_status', 'full')}, L0={rigor['score']}/{rigor['max_score']}{m_note})"
    )
