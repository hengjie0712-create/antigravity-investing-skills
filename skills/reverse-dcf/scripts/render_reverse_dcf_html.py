#!/usr/bin/env python3
"""
逆向 DCF 业务视角离线交互 HTML 渲染器 (render_reverse_dcf_html.py)

以“业务发展预期 + 资产底价与现金流排雷”为核心主叙事，
把专业金融参数（PGM/EM/FGV/MICAP/WACC 矩阵）收纳进底部可折叠附录，
并自动内联 echarts.min.js 输出单文件完全离线可浏览报告。
"""

import argparse
import html
import json
import os
import re
from typing import Any, Dict, List, Optional


def esc(val: Any) -> str:
    return html.escape(str(val), quote=True)


def fmt_pct(val: Optional[float], digits: int = 1, signed: bool = False) -> str:
    if val is None:
        return "N/A"
    s = f"{val * 100:.{digits}f}%"
    if signed and val > 0:
        s = "+" + s
    return s


def fmt_num(val: Optional[float], digits: int = 1) -> str:
    if val is None:
        return "N/A"
    return f"{val:,.{digits}f}"


def build_near3y_pnl_table(res: Dict[str, Any]) -> str:
    pnl = res.get("near3y_pnl_summary") or {}
    if not pnl or not pnl.get("years"):
        return ""
    yrs = pnl["years"]
    bl = pnl["baseline"]
    jt = pnl.get("joint_implied")
    pm = pnl.get("pure_margin_implied")
    tg_meta = res["meta"].get("terminal_growth_meta", {})
    tg_val = res["assumptions"]["terminal_growth"]
    pos_lbl = tg_meta.get("competitive_position_label", "")
    unit = esc(res["meta"]["unit"])

    def row_html(label: str, vals: List[str], bold: bool = False) -> str:
        tds = "".join(f"<td class='num'>{'<b>'+v+'</b>' if bold else v}</td>" for v in vals)
        return f"<tr><td>{'<b>'+label+'</b>' if bold else label}</td>{tds}</tr>"

    rows = []
    # 1. 基准/卖方预期
    rows.append(row_html(
        "基准/卖方预期 · 营收增速",
        [fmt_pct(bl["growth"][i], 1, True) for i in range(3)] + [fmt_pct(bl["outer_cagr"], 1, True), f"永续 {tg_val*100:.2f}%（{esc(pos_lbl)}）"],
    ))
    if bl.get("gross_margin"):
        rows.append(row_html(
            "基准/卖方预期 · 综合毛利率",
            [fmt_pct(bl["gross_margin"][i], 1) for i in range(3)] + [f"稳态 {fmt_pct(bl['steady_gross_margin'], 1)}", "—"],
        ))
    rows.append(row_html(
        "基准/卖方预期 · 营业利润率 (EBIT%)",
        [fmt_pct(bl["ebit_margin"][i], 1) for i in range(3)] + [f"稳态 {fmt_pct(bl['steady_ebit_margin'], 1)}", "—"],
    ))

    # 2. 现价隐含 · 量价联合竞争剧本（最贴近市场真实交易逻辑）
    if jt:
        rows.append(row_html(
            "现价隐含（量价联合剧本）· 营收增速",
            [fmt_pct(jt["y1_y3_growth"][i], 1, True) for i in range(3)] + [fmt_pct(jt["outer_cagr"], 1, True), f"永续 {tg_val*100:.2f}%"],
            bold=True,
        ))
        if jt.get("y1_y3_gross_margin"):
            rows.append(row_html(
                "现价隐含（量价联合剧本）· 综合毛利率",
                [fmt_pct(jt["y1_y3_gross_margin"][i], 1) for i in range(3)] + [f"稳态 {fmt_pct(jt['steady_gross_margin'], 1)}", f"较基准 {jt['margin_shift']*100:+.1f}pct"],
                bold=True,
            ))
        rows.append(row_html(
            "现价隐含（量价联合剧本）· 营业利润率",
            [fmt_pct(jt["y1_y3_ebit_margin"][i], 1) for i in range(3)] + [f"稳态 {fmt_pct(jt['steady_ebit_margin'], 1)}", f"对应 {yrs[2]}E 营业利润 {fmt_num(jt['y1_y3_ebit'][2],0)} {unit}"],
            bold=True,
        ))

    # 3. 现价隐含 · 纯价格战利润率底线（假设增速完全按基准实现）
    if pm:
        if pm.get("gross_margin"):
            rows.append(row_html(
                "现价隐含（若增速达标·纯价格战）· 毛利率底线",
                [fmt_pct(pm["gross_margin"][i], 1) for i in range(3)] + [f"稳态 {fmt_pct(pm['steady_gross_margin'], 1)}", "检验价格战承压极限"],
            ))
        rows.append(row_html(
            "现价隐含（若增速达标·纯价格战）· 营业利润率底线",
            [fmt_pct(pm["ebit_margin"][i], 1) for i in range(3)] + [f"稳态 {fmt_pct(pm['steady_ebit_margin'], 1)}", "检验盈利底线"],
        ))

    return (
        "<div style='padding:10px 12px;font-weight:700;border-bottom:1px solid var(--line);background:#FAFBFD'>"
        "表 1A · 公司整体近 3 年核心经营假设对照（收入增速 + 毛利率 + 营业利润率 + 5 年后永续）</div>"
        "<table><thead><tr>"
        f"<th>核心经营指标（基准 vs 现价隐含）</th>"
        f"<th class='num'>{yrs[0]}E</th><th class='num'>{yrs[1]}E</th><th class='num'>{yrs[2]}E</th>"
        f"<th class='num'>{esc(pnl.get('outer_label','第4-5年'))}</th><th class='num'>5年后永续 / 备注</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody></table>"
    )


def build_segment_cards_and_table(res: Dict[str, Any], nar: Dict[str, Any]) -> tuple[str, str]:
    sr = res.get("segment_reverse", {})
    jt = (res.get("near3y_pnl_summary") or {}).get("joint_implied")
    segs = (jt.get("segments") if (jt and jt.get("segments")) else None) or sr.get("segments", [])
    base_yr = int(res["meta"]["base_year"])
    unit = esc(res["meta"]["unit"])
    nar_segs = {s.get("name"): s for s in nar.get("segment_narratives", []) if isinstance(s, dict)}

    if not segs:
        cagr = res["reverse_solutions"]["implied_revenue_cagr"][res["meta"]["primary_tv_method"]]["value"]
        card = (
            "<div class='segCard'><div class='segHead'><span class='segName'>整体主营业务</span>"
            "<span class='segShare'>100%</span></div>"
            f"<div class='segBody'>未提供分部明细，现价隐含未来 5 年整体营收年化增速 {fmt_pct(cagr, 1)}。</div></div>"
        )
        return card, "<div style='padding:14px;color:#525A66'>未提供分部营收明细。</div>"

    cards = []
    rows = []
    for s in segs:
        name = s["name"]
        ns = nar_segs.get(name, {})
        ig = s["implied_growth_y1_y3"]
        bg = s["baseline_growth_y1_y3"]
        i_out = s["implied_outer_cagr"]
        b_out = s["baseline_outer_cagr"]
        gm_b = s.get("gross_margin_y1_y3")
        gm_j = s.get("joint_gross_margin_y1_y3")
        em_b = s.get("ebit_margin_y1_y3")
        em_j = s.get("joint_ebit_margin_y1_y3")

        def fmt_yr_cell(idx: int) -> str:
            g_line = f"<b>{fmt_pct(ig[idx], 1, True)}</b><span class='subval'>基准 {fmt_pct(bg[idx], 1, True)}</span>"
            m_parts = []
            if gm_j is not None:
                m_parts.append(f"毛利 {fmt_pct(gm_j[idx],1)}（基{fmt_pct(gm_b[idx],1)}）")
            elif gm_b is not None:
                m_parts.append(f"毛利 {fmt_pct(gm_b[idx],1)}")
            if em_j is not None:
                m_parts.append(f"OPM {fmt_pct(em_j[idx],1)}")
            elif em_b is not None:
                m_parts.append(f"OPM {fmt_pct(em_b[idx],1)}")
            m_line = f"<span class='subval' style='color:#1B4F72'>{' / '.join(m_parts)}</span>" if m_parts else ""
            return g_line + m_line

        pricing_view = ns.get("pricing_view") or (
            f"现价联合剧本下近3年增速 {fmt_pct(ig[0],1,True)} / {fmt_pct(ig[1],1,True)} / {fmt_pct(ig[2],1,True)}（基准 {fmt_pct(bg[0],1,True)} / {fmt_pct(bg[1],1,True)} / {fmt_pct(bg[2],1,True)}），"
            f"第4-5年年化约 {fmt_pct(i_out,1,True)}。"
        )
        margin_view = ns.get("margin_pricing_view") or (s.get("note") or "详见行业与利润率说明")

        cards.append(
            f"<div class='segCard'>"
            f"<div class='segHead'><span class='segName'>{esc(name)}</span>"
            f"<span class='segShare'>占营收 {s['base_share_pct']:.1f}%</span></div>"
            f"<div class='segBody'>{esc(pricing_view)}</div>"
            f"<div class='segMeta'><b>利润率与竞争状态：</b>{esc(margin_view)}</div>"
            f"</div>"
        )

        rows.append(
            f"<tr>"
            f"<td><b>{esc(name)}</b><span class='subval'>{base_yr}基期 {fmt_num(s['base_revenue'], 1)} {unit}（{s['base_share_pct']:.1f}%）</span></td>"
            f"<td class='num'>{fmt_yr_cell(0)}</td>"
            f"<td class='num'>{fmt_yr_cell(1)}</td>"
            f"<td class='num'>{fmt_yr_cell(2)}</td>"
            f"<td class='num'><b>{fmt_pct(i_out, 1, True)}</b><span class='subval'>基准 {fmt_pct(b_out, 1, True)}</span></td>"
            f"<td>{esc(margin_view)}</td>"
            f"</tr>"
        )

    table_html = (
        "<div style='padding:10px 12px;font-weight:700;border-bottom:1px solid var(--line);background:#FAFBFD'>"
        "表 1B · 分部业务近 3 年逐年拆解（增速 + 毛利率/营业利润率，现价量价联合剧本 vs 基准）</div>"
        f"<table><thead><tr>"
        f"<th>业务板块（基期规模）</th>"
        f"<th class='num'>{base_yr+1}E 隐含 / 毛利</th><th class='num'>{base_yr+2}E 隐含 / 毛利</th><th class='num'>{base_yr+3}E 隐含 / 毛利</th>"
        f"<th class='num'>第4-5年年化</th><th>竞争状态与价格战解读</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody></table>"
    )
    return "\n".join(cards), table_html


def build_cashflow_check_table(res: Dict[str, Any]) -> str:
    checks = res.get("asset_floor_and_cashflow", {}).get("checks", [])
    badge_map = {"ok": "b-ok", "warn": "b-warn", "danger": "b-danger"}
    rows = []
    for c in checks:
        bcls = badge_map.get(c.get("level", "warn"), "b-info")
        rows.append(
            f"<tr><td><b>{esc(c['metric'])}</b></td>"
            f"<td class='num'><b>{esc(c['value'])}</b></td>"
            f"<td><span class='badge {bcls}'>{esc(c['status'])}</span></td>"
            f"<td>{esc(c['detail'])}</td></tr>"
        )
    return (
        "<table><thead><tr>"
        "<th>现金流与防雷排雷维度</th><th class='num'>实测读数</th><th>风险灯</th><th>业务与偿债解读</th>"
        f"</tr></thead><tbody>{''.join(rows)}</tbody></table>"
    )


def build_liquidation_table(res: Dict[str, Any]) -> str:
    ac = res.get("asset_floor_and_cashflow", {})
    lb = ac.get("liquidation_breakdown")
    fl = ac.get("floors_per_share", {})
    unit = esc(res["meta"]["unit"])
    p_ccy = esc(res["meta"]["price_currency"])
    if not lb:
        return (
            f"<p class='note'>提示：当前输入仅含核心现金与有息负债（纯净现金底价 <b>{fmt_num(fl.get('pure_net_cash_ps'), 2)} {p_ccy}</b>）；"
            f"补充 <code>balance_sheet</code> 中的应收、存货、固定资产与全部总负债后，可自动生成“挤水分清算底价”明细表。</p>"
        )
    rows = [
        ("非受限现金及短期投资（按 100% 计）", lb["cash_100"]),
        ("应收票据及应收账款（打 7 折防坏账）", lb["receivables_70"]),
        ("存货（打 5 折防跌价滞销）", lb["inventory_50"]),
        ("固定资产与投资性物业（打 4 折变现）", lb["ppe_40"]),
        ("联营/合营长期股权投资（打 5 折流动性折价）", lb["associates_50"]),
        ("＝ 挤水分后可变现资产合计", lb["haircut_assets_total"]),
        ("− 全部总负债（含应付账款/合同负债/全部有息债，按 100% 刚性扣除）", -lb["total_liabilities_100"]),
        ("− 少数股东权益（按 100% 扣除）", -lb["minority_100"]),
        (f"＝ 实在清算净底价（折合每股 {fmt_num(fl.get('liquidation_floor_ps'), 2)} {p_ccy}，占现价 {fmt_num(fl.get('liquidation_pct_of_price'), 1)}%）", lb["liquidation_net_value"]),
    ]
    trs = "\n".join(
        f"<tr><td>{'<b>'+r[0]+'</b>' if r[0].startswith('＝') else r[0]}</td><td class='num'>{'<b>'+fmt_num(r[1], 2)+' '+unit+'</b>' if r[0].startswith('＝') else fmt_num(r[1], 2)+' '+unit}</td></tr>"
        for r in rows
    )
    return (
        "<div class='tblwrap'>"
        "<table><thead><tr><th>实在资产底价（挤水分清算测算）</th><th class='num'>金额</th></tr></thead>"
        f"<tbody>{trs}</tbody></table></div>"
    )


def build_reverse_4d_table(res: Dict[str, Any]) -> str:
    rs = res["reverse_solutions"]
    asmp = res["assumptions"]
    b = res["bridge"]
    micap = rs["implied_micap"]
    micap_str = f"{micap['years']:.1f} 年" if micap.get("years") is not None else esc(micap.get("note", "N/A"))
    rows = [
        ("隐含前 5 年收入 CAGR", fmt_pct(rs["implied_revenue_cagr"]["blend"]["value"], 2), fmt_pct(rs["implied_revenue_cagr"]["pgm"]["value"], 2), fmt_pct(rs["implied_revenue_cagr"]["em"]["value"], 2), f"基准 {fmt_pct(asmp['consensus_5y_cagr'], 2)}"),
        ("隐含稳态营业利润率", fmt_pct(rs["implied_target_ebit_margin"]["blend"]["value"], 2), fmt_pct(rs["implied_target_ebit_margin"]["pgm"]["value"], 2), fmt_pct(rs["implied_target_ebit_margin"]["em"]["value"], 2), f"基准 {fmt_pct(asmp['target_ebit_margin'], 2)}"),
        ("隐含年化股权回报 IRR", fmt_pct(rs["implied_irr"]["blend"]["equity_irr"], 2), fmt_pct(rs["implied_irr"]["pgm"]["equity_irr"], 2), fmt_pct(rs["implied_irr"]["em"]["equity_irr"], 2), f"CAPM rₑ {fmt_pct(b['re'], 2)}"),
        ("隐含竞争优势期 MICAP", micap_str, micap_str, "—", f"按基准增速 {fmt_pct(micap.get('g_high_used'), 1)}"),
    ]
    trs = "".join(f"<tr><td><b>{r[0]}</b></td><td class='num'><b>{r[1]}</b></td><td class='num'>{r[2]}</td><td class='num'>{r[3]}</td><td>{r[4]}</td></tr>" for r in rows)
    return "<table><thead><tr><th>金融反解指标</th><th class='num'>双方法均值</th><th class='num'>PGM 永续法</th><th class='num'>EM 退出倍数法</th><th>基准对照</th></tr></thead><tbody>" + trs + "</tbody></table>"


def build_sensitivity_grid(wacc_axis, col_axis, grid, col_fmt, base_wacc, base_col, cons_cagr) -> str:
    th_cols = "".join(f"<th class='num'>{col_fmt.format(c*100 if '%' in col_fmt else c)}</th>" for c in col_axis)
    body = []
    for ri, wv in enumerate(wacc_axis):
        tds = [f"<td><b>{wv*100:.2f}%</b></td>"]
        for ci, cv in enumerate(col_axis):
            val = grid[ri][ci]
            is_base = abs(wv - base_wacc) < 1e-4 and abs(cv - base_col) < 1e-3
            if val is None:
                cls, txt = "num", "N/A"
            else:
                diff = (val - cons_cagr) * 100.0
                cls = "num " + ("cell-easy" if diff <= -1.0 else ("cell-mid" if diff <= 3.0 else "cell-hard"))
                txt = f"{val*100:.1f}%"
            if is_base:
                cls += " cell-base"
            tds.append(f"<td class='{cls}'>{txt}</td>")
        body.append(f"<tr>{''.join(tds)}</tr>")
    return f"<table><thead><tr><th>WACC \\ 终值</th>{th_cols}</tr></thead><tbody>{''.join(body)}</tbody></table>"


def build_default_narrative(res: Dict[str, Any]) -> Dict[str, Any]:
    m = res["meta"]
    b = res["bridge"]
    pm = m["primary_tv_method"]
    rs = res["reverse_solutions"]
    sr = res["segment_reverse"]
    ac = res["asset_floor_and_cashflow"]
    asmp = res["assumptions"]
    hint = res["auto_feasibility_hint"]

    cagr = rs["implied_revenue_cagr"][pm]["value"]
    imp_m = rs["implied_target_ebit_margin"][pm]["value"]
    scale = sr.get("implied_growth_scale")
    mp = sr.get("margin_pressure_analysis") or {}
    fl = ac["floors_per_share"]

    # 自动拼装大白话业务结论
    net_cash_desc = (
        f"扣除账上净现金及联营投资（{-b['net_debt']:,.1f} {m['unit']}）后，市场给全部主业的真实出价仅 {b['market_ev']:,.1f} {m['unit']}"
        if b["net_debt"] < 0
        else f"加上净负债（{b['net_debt']:,.1f} {m['unit']}）后，市场给全部主业的真实出价为 {b['market_ev']:,.1f} {m['unit']}"
    )
    scale_desc = (
        f"相当于把各业务未来增长预期打了 {scale*10:.1f} 折（5 年复合增速 {fmt_pct(cagr, 1)} vs 基准 {fmt_pct(asmp['consensus_5y_cagr'], 1)}）"
        if (scale is not None and scale < 0.95)
        else (f"相当于要求各业务增长超基准 {scale*100:.0f}%（5 年复合增速 {fmt_pct(cagr, 1)}）" if (scale is not None and scale > 1.05) else f"基本按基准增速（{fmt_pct(cagr, 1)}）定价")
    )
    margin_desc = ""
    if imp_m is not None:
        diff_m = (imp_m - asmp["target_ebit_margin"]) * 100.0
        if diff_m < -1.0:
            margin_desc = f"；换从盈利视角看，若增长按指引实现，现价相当于把整体稳态营业利润率压低了 {abs(diff_m):.1f}pct（从 {asmp['target_ebit_margin']*100:.1f}% 压至 {imp_m*100:.1f}%），已明显计入价格战/利润率下滑预期。"
        elif diff_m > 1.0:
            margin_desc = f"；若增长按指引实现，现价要求稳态营业利润率再抬升 {diff_m:.1f}pct 至 {imp_m*100:.1f}%。"
        else:
            margin_desc = f"；盈利能力基本贴合基准稳态营业利润率 {asmp['target_ebit_margin']*100:.1f}%。"

    one_line = f"{net_cash_desc}。在这个价格下，市场{scale_desc}{margin_desc}"

    margin_note = ""
    if mp and mp.get("if_absorbed_by_largest_seg_pct") is not None:
        gap_all = mp["overall_ebit_margin_gap_pct"]
        gap_seg = mp["if_absorbed_by_largest_seg_pct"]
        if gap_all < 0:
            margin_note = (
                f"价格战压力换算：若各业务收入按基准/指引兑现，当前股价隐含的整体营业利润率折让为 {gap_all:+.1f}pct；"
                f"如果这部分盈利压力全部由第一大业务「{mp['segment_name']}」（占营收 {mp['revenue_share_pct']:.1f}%）承担，"
                f"相当于市场已经提前计入了该业务毛利率/利润率下滑约 {abs(gap_seg):.1f}pct 的悲观预期。"
            )
        else:
            margin_note = (
                f"利润率压力换算：若营收按基准兑现，现价要求整体营业利润率高出基准 {gap_all:+.1f}pct；"
                f"若全部由「{mp['segment_name']}」贡献，需该业务利润率额外提升约 {gap_seg:.1f}pct。"
            )

    sources = []
    for s in res.get("sources", []):
        if isinstance(s, dict):
            sources.append(f"[{s.get('id','')}] {s.get('name','')}（{s.get('date','')}）{s.get('tag','')}")
        else:
            sources.append(str(s))
    if not sources:
        sources = ["单源真值由 reverse_dcf_engine.py 计算输出。"]

    return {
        "verdict": hint["verdict"],
        "verdict_code": hint["code"],
        "one_line_business_conclusion": one_line,
        "margin_pressure_note": margin_note,
        "segment_narratives": [],
        "falsification_triggers": [
            "重点跟踪未来 2~4 季度核心大单品出货/销量及同比增速，验证是否跑赢上表中的「现价隐含增速」。",
            "重点核对主营第一大业务的季度毛利率与均价变化，判断价格战是否超出市场已计价的折让幅度。",
            "持续监测季度经营现金流（OCF）、应收/存货周转及资本开支节奏，确保不出现现金流恶化或短债承压。",
        ],
        "sources": sources,
    }


def render_html(res: Dict[str, Any], nar: Dict[str, Any], template_path: str, echarts_js_path: Optional[str]) -> str:
    with open(template_path, "r", encoding="utf-8") as f:
        tpl = f.read()

    if echarts_js_path and os.path.isfile(echarts_js_path):
        with open(echarts_js_path, "r", encoding="utf-8") as ef:
            echarts_code = ef.read().replace("</script>", "<\\/script>")
        echarts_tag = f"<script>\n{echarts_code}\n</script>"
    else:
        echarts_tag = '<script src="https://cdn.jsdelivr.net/npm/echarts@5.5.0/dist/echarts.min.js"></script>'

    m = res["meta"]
    b = res["bridge"]
    vd = res["value_decomposition"]
    asmp = res["assumptions"]
    rs = res["reverse_solutions"]
    sr = res["segment_reverse"]
    ac = res["asset_floor_and_cashflow"]
    fl = ac["floors_per_share"]
    pm = m["primary_tv_method"]

    cagr = rs["implied_revenue_cagr"][pm]["value"]
    imp_m = rs["implied_target_ebit_margin"][pm]["value"]
    irr = rs["implied_irr"][pm]["equity_irr"]
    verify_err = rs["implied_revenue_cagr"][pm]["verify_error_pct"]
    micap = rs["implied_micap"]
    cagr_gap = ((cagr - asmp["consensus_5y_cagr"]) * 100.0) if cagr is not None else None
    scale = sr.get("implied_growth_scale")
    imp_projs = res.get("implied_trajectory", [])

    # 4 张业务核心卡片文案
    if b["net_debt"] < 0:
        ev_note = f"总市值 {fmt_num(b['equity_mkt_cap_rep'], 1)} − 净现金及投资 {fmt_num(-b['net_debt'], 1)} {m['unit']}"
    else:
        ev_note = f"总市值 {fmt_num(b['equity_mkt_cap_rep'], 1)} ＋ 净负债 {fmt_num(b['net_debt'], 1)} {m['unit']}"

    if len(imp_projs) >= 3:
        jt = (res.get("near3y_pnl_summary") or {}).get("joint_implied")
        if jt:
            jg = jt["y1_y3_growth"]
            g_head = f"{fmt_pct(jg[0],1,True)} / {fmt_pct(jg[1],1,True)} / {fmt_pct(jg[2],1,True)}"
            g_sub = f"量价联合剧本近3年增速 ｜ 5年后永续 {asmp['terminal_growth']*100:.2f}%（基准5Y年化 {fmt_pct(asmp['consensus_5y_cagr'],1)}）"
        else:
            g_head = f"{fmt_pct(imp_projs[0]['growth'],0,True)} / {fmt_pct(imp_projs[1]['growth'],0,True)} / {fmt_pct(imp_projs[2]['growth'],0,True)}"
            g_sub = f"近3年隐含增速 ｜ 5年年化 {fmt_pct(cagr,1)}（基准 {fmt_pct(asmp['consensus_5y_cagr'],1)}）"
    else:
        g_head = fmt_pct(cagr, 1)
        g_sub = f"基准/一致预期 {fmt_pct(asmp['consensus_5y_cagr'],1)}"

    jt = (res.get("near3y_pnl_summary") or {}).get("joint_implied")
    m_diff = ((imp_m - asmp["target_ebit_margin"]) * 100.0) if imp_m is not None else None
    if jt and jt.get("y1_y3_gross_margin"):
        m_head = f"毛利 {fmt_pct(jt['steady_gross_margin'],1)} / OPM {fmt_pct(jt['steady_ebit_margin'],1)}"
        m_sub = f"联合剧本较基准压低 {abs(jt['margin_shift']*100):.1f}pct（若纯价格战底线 OPM {fmt_pct(imp_m,1)}）"
        m_cls = "down" if jt["margin_shift"] < -0.01 else ("up" if jt["margin_shift"] > 0.01 else "acc")
    else:
        m_head = f"隐含营业利润率 {fmt_pct(imp_m, 1)}"
        if m_diff is not None and m_diff < -1.0:
            m_sub = f"较基准（{fmt_pct(asmp['target_ebit_margin'],1)}）压低 {abs(m_diff):.1f}pct，已明显计入价格战/降利预期"
            m_cls = "down"
        elif m_diff is not None and m_diff > 1.0:
            m_sub = f"高于基准（{fmt_pct(asmp['target_ebit_margin'],1)}）{m_diff:.1f}pct，隐含利润率进一步扩张"
            m_cls = "up"
        else:
            m_sub = f"基本贴合基准稳态营业利润率（{fmt_pct(asmp['target_ebit_margin'],1)}）"
            m_cls = "acc"

    if fl.get("liquidation_floor_ps") is not None:
        floor_head = f"清算底价 {fmt_num(fl['liquidation_floor_ps'], 2)} {m['price_currency']}"
        floor_sub = f"占现价 {fmt_num(fl['liquidation_pct_of_price'],1)}% ｜ 纯净现金底价 {fmt_num(fl['pure_net_cash_ps'],2)} {m['price_currency']}"
    else:
        floor_head = f"净现金底价 {fmt_num(fl.get('pure_net_cash_ps'), 2)} {m['price_currency']}"
        floor_sub = f"纯净现金占现价 {fmt_num(fl.get('pure_net_cash_pct_of_price'),1)}% ｜ 现金短债比 {ac.get('cash_to_short_debt') or '无短债'}x"

    risk_lvl = ac["overall_risk_level"]
    risk_icon = {"ok": "🟢", "warn": "🟡", "danger": "🔴"}.get(risk_lvl, "🟡")
    floor_cls = "down" if risk_lvl == "ok" else ("warn" if risk_lvl == "warn" else "up")

    near3y_pnl_table_html = build_near3y_pnl_table(res)
    seg_cards_html, seg_table_html = build_segment_cards_and_table(res, nar)
    cf_table_html = build_cashflow_check_table(res)
    liq_table_html = build_liquidation_table(res)
    tg_meta = m.get("terminal_growth_meta", {})

    sg = res["sensitivity_grids"]
    pgm_grid = build_sensitivity_grid(sg["wacc_axis"], sg["pgm_terminal_growth_axis"], sg["pgm_implied_cagr"], "{:.2f}%", b["wacc"], asmp["terminal_growth"], asmp["consensus_5y_cagr"])
    em_grid = build_sensitivity_grid(sg["wacc_axis"], sg["em_exit_multiple_axis"], sg["em_implied_cagr"], "{:.1f}x", b["wacc"], asmp["exit_multiple"], asmp["consensus_5y_cagr"])

    falsif_html = "<ul>" + "".join(f"<li>{esc(x)}</li>" for x in nar.get("falsification_triggers", [])) + "</ul>"
    sources_html = "<ul>" + "".join(f"<li>{esc(x)}</li>" for x in nar.get("sources", [])) + "</ul>"
    embedded_json = json.dumps(res, ensure_ascii=False).replace("</script>", "<\\/script>")

    y5 = res.get("physical_scale", {}).get("year5", {})
    seg_chart_note = f"柱状为现价隐含的各业务营收推进（{y5.get('year','')}年合计 {fmt_num(y5.get('revenue'),1)} {m['unit']}），红色虚线为基准/卖方预期总营收。"

    replacements = {
        "{{PAGE_TITLE}}": esc(f"{m['name']}（{m['code']}）现价隐含业务预期拆解"),
        "{{ECHARTS_SCRIPT_TAG}}": echarts_tag,
        "{{COMPANY_NAME}}": esc(m["name"]),
        "{{TICKER}}": esc(m["code"]),
        "{{PRICE_DATE}}": esc(m.get("price_date") or "最新收盘"),
        "{{CURRENT_PRICE_STR}}": esc(f"{fmt_num(m['current_price'], 2)} {m['price_currency']}"),
        "{{PRICE_CURRENCY}}": esc(m["price_currency"]),
        "{{MKTCAP_STR}}": esc(fmt_num(b["equity_mkt_cap_rep"], 1)),
        "{{CURRENCY}}": esc(m["currency"]),
        "{{UNIT}}": esc(m["unit"]),
        "{{FX_NOTE}}": esc(f"1 {m['price_currency']} = {m['fx_rate']} {m['currency']}"),
        "{{HORIZON_SIMPLE_LABEL}}": esc("高成长 10 年两阶段淡出" if m["horizon_mode"] == "ufcf_10y_fade" else "成熟稳态 5 年期"),
        "{{VERDICT_CODE}}": esc(nar.get("verdict_code", res["auto_feasibility_hint"]["code"])),
        "{{VERDICT_LABEL}}": esc(nar.get("verdict", res["auto_feasibility_hint"]["verdict"])),
        "{{RISK_LEVEL}}": esc(risk_lvl),
        "{{RISK_ICON}}": risk_icon,
        "{{RISK_LABEL}}": esc(ac["overall_risk_label"]),
        "{{ONE_LINE_BUSINESS_CONCLUSION}}": esc(nar.get("one_line_business_conclusion", "")),
        "{{MAIN_BIZ_EV_STR}}": esc(f"{fmt_num(b['market_ev'], 1)} {m['unit']}"),
        "{{MAIN_BIZ_EV_NOTE}}": esc(ev_note),
        "{{IMPLIED_GROWTH_HEADLINE}}": esc(g_head),
        "{{IMPLIED_GROWTH_SUBNOTE}}": esc(g_sub),
        "{{GROWTH_COLOR_CLASS}}": "up" if (cagr_gap is not None and cagr_gap > 3) else ("down" if (cagr_gap is not None and cagr_gap < -2) else "acc"),
        "{{IMPLIED_MARGIN_HEADLINE}}": esc(m_head),
        "{{IMPLIED_MARGIN_SUBNOTE}}": esc(m_sub),
        "{{MARGIN_COLOR_CLASS}}": m_cls,
        "{{REAL_FLOOR_HEADLINE}}": esc(floor_head),
        "{{REAL_FLOOR_SUBNOTE}}": esc(floor_sub),
        "{{FLOOR_COLOR_CLASS}}": floor_cls,
        "{{SEGMENT_CARDS_HTML}}": seg_cards_html,
        "{{COMPETITIVE_POS_LABEL}}": esc(tg_meta.get("competitive_position_label", "未指定")),
        "{{TERMINAL_GROWTH_RULE_NOTE}}": esc(tg_meta.get("rule_note", f"永续增长率 {asmp['terminal_growth']*100:.2f}%")),
        "{{NEAR3Y_PNL_TABLE_HTML}}": near3y_pnl_table_html,
        "{{SEG_CHART_NOTE}}": esc(seg_chart_note),
        "{{SEGMENT_TABLE_HTML}}": seg_table_html,
        "{{MARGIN_PRESSURE_NOTE}}": esc(nar.get("margin_pressure_note", "")),
        "{{CASHFLOW_CHECK_TABLE_HTML}}": cf_table_html,
        "{{LIQUIDATION_TABLE_HTML}}": liq_table_html,
        "{{FALSIFICATION_HTML}}": falsif_html,
        "{{HORIZON_REASON_SUMMARY}}": esc("；".join(m.get("horizon_selection_reasons", []))),
        "{{WACC_STR}}": esc(fmt_pct(b["wacc"], 2)),
        "{{RE_STR}}": esc(fmt_pct(b["re"], 2)),
        "{{TG_STR}}": esc(fmt_pct(asmp["terminal_growth"], 2)),
        "{{EM_STR}}": esc(f"{asmp['exit_multiple']:.1f}x"),
        "{{SSV_STR}}": esc(f"{fmt_num(vd['ssv'], 1)} {m['unit']}"),
        "{{FGV_PCT_STR}}": esc(f"{vd['fgv_pct']:.1f}%" if vd.get("fgv_pct") is not None else "N/A"),
        "{{IRR_STR}}": esc(fmt_pct(irr, 1)),
        "{{MICAP_STR}}": esc(f"{micap['years']:.1f} 年" if micap.get("years") is not None else "见明细"),
        "{{VERIFY_ERR_STR}}": esc(f"{verify_err:.4f}%" if verify_err is not None else "N/A"),
        "{{REVERSE_4D_TABLE_HTML}}": build_reverse_4d_table(res),
        "{{PGM_GRID_HTML}}": pgm_grid,
        "{{EM_GRID_HTML}}": em_grid,
        "{{SOURCES_HTML}}": sources_html,
        "{{EMBEDDED_DATA_JSON}}": embedded_json,
    }

    out = tpl
    for k, v in replacements.items():
        out = out.replace(k, v)

    no_script = re.sub(r"<script[\s\S]*?</script>", "", out)
    leftover = re.findall(r"\{\{[A-Z0-9_]+\}\}", no_script)
    if leftover:
        raise ValueError(f"发现未替换占位符: {leftover}")
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="生成逆向 DCF 业务视角离线交互 HTML")
    parser.add_argument("--result", required=True, help="reverse_dcf_result.json 路径")
    parser.add_argument("--narrative", help="可选：reverse_dcf_narrative.json 路径")
    parser.add_argument("--no-inline-echarts", action="store_true", help="不内联 echarts.min.js")
    parser.add_argument("-o", "--output", required=True, help="输出 HTML 路径")
    args = parser.parse_args()

    with open(args.result, "r", encoding="utf-8") as f:
        res = json.load(f)
    if res.get("meta", {}).get("model_type") != "ufcf":
        raise SystemExit("当前 HTML 模板面向 UFCF 模式。")

    nar = build_default_narrative(res)
    if args.narrative and os.path.isfile(args.narrative):
        with open(args.narrative, "r", encoding="utf-8") as f:
            user_nar = json.load(f)
        nar.update({k: v for k, v in user_nar.items() if v is not None})

    skill_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    tpl_path = os.path.join(skill_dir, "resources", "reverse-dcf-template.html")
    echarts_path = None if args.no_inline_echarts else os.path.join(skill_dir, "resources", "echarts.min.js")

    html_text = render_html(res, nar, tpl_path, echarts_path)
    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(html_text)
    print(f"[render_reverse_dcf_html] OK: {args.output} ({os.path.getsize(args.output)/1024:.1f} KB)")


if __name__ == "__main__":
    main()
