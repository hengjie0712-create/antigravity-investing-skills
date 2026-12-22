#!/usr/bin/env python3
"""
三维股票评级体系 · 通用离线单页核心结论 HTML 渲染器 (render_core_html.py v4.1, schema_version="4.0")

纯 Python 3.9+ 标准库实现，零外部依赖。
输入：
  --model     model.json（必需）
  --dcf       dcf_result.json（必需）
  --rating    rating_result.json（推荐，自动补全三维评级、结构化四维共振、置信度、投研信号与作废红线）
  --position  旧版评级 JSON 兼容入口（可选，仅读取评级与共振字段，不渲染任何资金分配信息）
  --content   html_content.json（可选，承载定性叙事/四变量/共振/监控红线/催化风险/K线等）
  --kline     kline.json（可选，也可直接放在 html_content.json["kline"] 中）
  --no-inline-echarts  不内联本地 echarts.min.js，改为外链 + CDN 回退
  -o / --output        输出 .html 文件路径

特性：
  1. 默认自动内联 ../resources/echarts.min.js，产出真正单文件离线 HTML（无需散落 echarts.min.js）。
  2. 自动从 model.json & dcf_result.json 生成双方法二维敏感性热力表与 4 张 ECharts 交互图表。
  3. 100% 向下兼容 v1 与 v2，并全面适配 v4.1 四大估值引擎（DCF / 金融 RI / 创新药 rNPV / 集团地产 SOTP）：
     按 valuation_method 与 method_labels 动态适配标题、KPI、敏感性表、图表及专属明细表；
     自动展示 coverage_status=="limited" 覆盖提示、方法分歧 >25% 警示及创新药无 EPS 时隐藏假 PE。
  4. 结构化读取 resonance_score / resonance_dims（支持 3.5/4 等半档），杜绝正则错解析。
  5. 分部收入图自动检测负值（全正堆叠，含负分组），严格遵守视觉避坑守则。
  6. 渲染完毕自动自检：0 未替换占位符、0 残留 Markdown `**`、0 禁用词、评级与 rating_result.json 一致；
     有问题时以非 0 退出（--allow-incomplete 可放行「未填写」类问题，用于草稿预览）。
"""

import argparse
import html as html_lib
import json
import math
import os
import re
import sys
from typing import Any, Dict, List, Optional

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPT_DIR)
DEFAULT_TEMPLATE = os.path.join(SKILL_DIR, "resources", "core-conclusion-template.html")
DEFAULT_ECHARTS = os.path.join(SKILL_DIR, "resources", "echarts.min.js")

PALETTE = ["#1F4E79", "#2E86AB", "#5B8FB9", "#7FB3D5", "#E67E22", "#1E8449", "#8E44AD", "#95A5A6"]

BADGE_MAP = {
    "ok": "b-ok",
    "pass": "b-ok",
    "green": "b-ok",
    "warn": "b-warn",
    "neutral": "b-warn",
    "yellow": "b-warn",
    "no": "b-no",
    "fail": "b-no",
    "red": "b-no",
}

CONF_CN = {
    "high": "高",
    "medium": "中",
    "low": "低",
}

VALUATION_ROLE_LABELS = {
    "primary_pgm": "主估值（PGM 永续增长法）",
    "cross_check_em": "交叉校验（EM 退出倍数法）",
    "primary_ri_pgm": "主估值（RI-PGM 剩余收益法）",
    "cross_check_exit_pb_ddm": "交叉校验（退出 P/B + DDM 法）",
    "identity_check_only": "恒等校验（未提供独立退出 P/B）",
    "primary_rnpv": "主估值（全周期管线 rNPV）",
    "relative_peak_sales_check": "交叉校验（风险调整峰值销售倍数）",
    "primary_sotp": "主估值（基准折价 SOTP/RNAV）",
    "stress_or_peer_check": "交叉校验（压力/可比 SOTP）",
}

VALUE_BASIS_LABELS = {
    "enterprise": "企业价值口径",
    "equity": "股权价值口径",
    "attributable_equity": "归母股权口径",
}

RESONANCE_DIM_LABELS = {
    "valuation": "① 估值偏离",
    "sector": "② 景气赛道",
    "catalyst": "③ 边际变化",
    "momentum": "④ 资金动量",
}

DRIVER_LABELS = {
    "volume_price": "量 × 价",
    "index_index": "量指 × 价指",
    "capacity_util_price": "产能 × 利用率 × 单价",
    "tam_share": "TAM × 市占率",
    "driver_product": "多因子乘积",
    "factor_growth": "多因子复合增速",
    "store_rollforward": "开闭店滚动",
    "user_funnel": "用户漏斗/递延",
    "composite_streams": "复合双/多业务流",
    "growth": "单一增速",
}

_DD_KEY_MAP = {
    "thesis": "核心判断",
    "point": "要点",
    "evidence": "数据/证据",
    "impact": "估值/盈利影响",
    "confidence": "置信度",
    "source_ids": "来源编号",
    "source_id": "来源编号",
    "company": "公司/对手",
    "competitor": "竞品/对手",
    "drug": "药物",
    "target": "靶点",
    "metric": "核心指标",
    "value": "数值",
    "position": "定位/优势",
    "trial": "临床试验",
    "indication": "适应症",
    "efficacy": "核心疗效 (ORR/PFS/OS)",
    "safety": "安全性 / 不良反应",
    "status": "阶段/状态",
    "date": "日期",
    "speaker": "来源/管理层",
    "quote": "核心表述/指引",
    "summary": "摘要",
    "implication": "投资/模型含义",
    "risk": "风险/监管点",
    "mitigation": "缓释/跟踪锚",
    "step": "漏斗环节",
    "rate": "比率/渗透",
    "note": "说明",
    "pricing_note": "定价/疗效备注",
    "quarter": "季度",
    "revenue": "收入",
    "yoy": "YoY",
    "margin": "利润率",
}


def _render_dict_list_table(items: Any, title: str, key_map: Optional[Dict[str, str]] = None) -> str:
    """将 dict/str 列表渲染为清爽自适应 HTML 表格（内嵌 DCF 深拆页内容）。"""
    if not isinstance(items, list) or not items:
        return ""
    kmap = key_map or _DD_KEY_MAP
    if isinstance(items[0], str):
        lis = "".join(f"<li>{esc_plain(x)}</li>" for x in items if str(x).strip())
        if not lis:
            return ""
        return f'<div class="dd-sub"><h4>{esc_plain(title)}</h4><ul>{lis}</ul></div>'
    cols: List[str] = []
    for it in items:
        if isinstance(it, dict):
            for k in it.keys():
                if k not in cols:
                    cols.append(k)
    if not cols:
        return ""
    ths = "".join(f"<th>{esc_plain(kmap.get(k, k))}</th>" for k in cols)
    trs: List[str] = []
    for it in items:
        if not isinstance(it, dict):
            continue
        tds: List[str] = []
        for k in cols:
            v = it.get(k, "")
            if isinstance(v, list):
                if k in ("source_ids", "source_id"):
                    cell_html = " ".join(f"<code>{esc_plain(x)}</code>" for x in v) if v else "—"
                else:
                    cell_html = esc_plain("、".join(str(x) for x in v))
            elif v is None:
                cell_html = "—"
            elif k == "confidence":
                vs = str(v).strip()
                if not vs:
                    cell_html = "—"
                else:
                    bcls = "b-ok" if vs.lower() in ("高", "high") else ("b-warn" if vs.lower() in ("中", "medium") else "b-info")
                    vlbl = {"high": "高", "medium": "中", "low": "低"}.get(vs.lower(), vs)
                    cell_html = f'<span class="badge {bcls}">{esc_plain(vlbl)}</span>'
            elif k in ("source_ids", "source_id") and str(v).strip():
                cell_html = " ".join(f"<code>{esc_plain(p.strip())}</code>" for p in str(v).split(",") if p.strip())
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                try:
                    fv = float(v)
                except (TypeError, ValueError):
                    tds.append('<td class="num">—</td>')
                    continue
                if not math.isfinite(fv):
                    tds.append('<td class="num">—</td>')
                    continue
                elif isinstance(v, int):
                    is_yr = ("year" in k.lower() or "年" in str(kmap.get(k, "")))
                    tds.append(f'<td class="num">{v}</td>' if (is_yr and 1900 <= v <= 2100) else f'<td class="num">{v:,d}</td>')
                    continue
                else:
                    tds.append(f'<td class="num">{fv:,.2f}</td>' if abs(fv) < 10000 else f'<td class="num">{fv:,.0f}</td>')
                    continue
            else:
                cell_html = esc_plain(v) if str(v).strip() else "—"
            tds.append(f"<td>{cell_html}</td>")
        trs.append("<tr>" + "".join(tds) + "</tr>")
    if not trs:
        return ""
    return (
        f'<div class="dd-sub"><h4>{esc_plain(title)}</h4>'
        f'<div class="scroll-x"><table><thead><tr>{ths}</tr></thead>'
        f'<tbody>{"".join(trs)}</tbody></table></div></div>'
    )


def _render_industry_definitions_html(M: Dict[str, Any]) -> str:
    defs = (M.get("industry_model") or {}).get("definitions") or []
    if not isinstance(defs, list) or not defs:
        return ""
    rows: List[str] = []
    for i, d in enumerate(defs, 1):
        if isinstance(d, str):
            rows.append(f"<tr><td><b>口径 {i}</b></td><td>—</td><td>{esc_plain(d)}</td><td>适用</td><td>—</td></tr>")
            continue
        if not isinstance(d, dict):
            continue
        item = d.get("item") or d.get("line") or d.get("name") or f"口径 {i}"
        val = d.get("value", d.get("reading", "—"))
        defn = d.get("definition") or d.get("desc") or ""
        usable = d.get("usable_for_gap")
        u_html = '<span class="badge b-ok">是</span>' if usable is True else ('<span class="badge b-warn">否</span>' if usable is False else esc_plain(usable or "适用"))
        sids = d.get("source_ids") or ([d["source_id"]] if d.get("source_id") else [])
        s_html = " ".join(f"<code>{esc_plain(x)}</code>" for x in sids) if sids else esc_plain(d.get("source") or "—")
        rows.append(
            f"<tr><td><b>{esc_plain(item)}</b></td><td class=\"num\">{esc_plain(val)}</td>"
            f"<td>{esc_plain(defn)}</td><td>{u_html}</td><td>{s_html}</td></tr>"
        )
    if not rows:
        return ""
    return (
        '<div class="tblwrap" style="margin-top:14px">'
        '<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
        '行业口径裁定与消歧</div>'
        '<div class="scroll-x"><table><thead><tr>'
        '<th style="width:14%">指标/口径</th><th class="num" style="width:10%">数值</th>'
        '<th>口径定义与核算边界</th><th style="width:9%">适用</th><th style="width:14%">来源</th>'
        f'</tr></thead><tbody>{"".join(rows)}</tbody></table></div></div>'
    )


def _build_single_segment_deep_dive_html(
    M: Dict[str, Any],
    R: Dict[str, Any],
    seg_cfg: Dict[str, Any],
    sr: Dict[str, Any],
    unit: str,
) -> str:
    """构建单个业务分部的完整深拆 HTML 内容（用于嵌入单容器切换面板）。"""
    dd = seg_cfg.get("deep_dive")
    if not isinstance(dd, dict) or not dd:
        return ""
    f_years = R.get("forecast_years") or M.get("forecast_years") or []
    seg_name = str(seg_cfg.get("name") or "分部")
    dtype = str(sr.get("driver_type") or seg_cfg.get("driver_type") or "")
    d_lbl = DRIVER_LABELS.get(dtype, dtype)
    revs = sr.get("revenues") or []
    base_r = _sfloat(sr.get("base_revenue", seg_cfg.get("base_revenue")), 0.0) or 0.0
    r_first = _sfloat(revs[0]) if revs else None
    r_last = _sfloat(revs[-1]) if revs else None
    gms = sr.get("gross_margins") or []
    gm_last = _sfloat(gms[-1]) if gms else None
    rev_span = f"{r_first:,.1f} → {r_last:,.1f} {unit}" if (r_first is not None and r_last is not None) else "—"
    n_span = max(1, len(revs) - 1) if (f_years and int(f_years[0]) == int(M.get("base_year", 0))) else max(1, len(revs))
    ref_r = (r_first or 0.0) if (f_years and int(f_years[0]) == int(M.get("base_year", 0))) else base_r
    cagr_s = f"{((r_last / ref_r) ** (1.0 / n_span) - 1.0) * 100.0:+.1f}%" if (ref_r > 0 and r_last and r_last > 0) else "—"
    gm_s = f"{gm_last * 100.0:.1f}%" if gm_last is not None else "—"

    parts: List[str] = [
        f'<div class="dd-head"><h3>{esc_plain(seg_name)} <span class="badge b-info" style="font-weight:500">{esc_plain(d_lbl)}</span></h3>'
        f'<div class="dd-metrics"><span>基期 <b>{base_r:,.1f}</b></span>'
        f'<span>预测区间 <b>{esc_plain(rev_span)}</b></span>'
        f'<span>CAGR <b>{cagr_s}</b></span>'
        f'<span>终年毛利率 <b>{gm_s}</b></span></div></div>'
    ]
    essence = str(dd.get("business_essence") or seg_cfg.get("rationale") or "").strip()
    if essence:
        parts.append(f'<div class="dd-essence"><b>商业本质与盈利模型逻辑：</b>{esc_plain(essence)}</div>')

    hq_html = _render_dict_list_table(dd.get("historical_quarters"), "近期季度经营与财务跟踪")
    if hq_html:
        parts.append(hq_html)

    sub_dets = sr.get("substreams_detail") or []
    sub_cfgs = seg_cfg.get("substreams") or []
    if sub_dets and f_years:
        sh_ths = ["<th>子业务流 / 指标</th>", "<th>驱动</th>"] + [f'<th class="num">{y}E</th>' for y in f_years]
        sh_rows: List[str] = []
        sh_notes: List[str] = []
        for s_i, sd in enumerate(sub_dets):
            scfg = sub_cfgs[s_i] if s_i < len(sub_cfgs) else {}
            s_revs = sd.get("revenues") or []
            tds = [f"<td><b>{esc_plain(sd.get('name', ''))}</b></td>", f"<td><code>{esc_plain(sd.get('driver_type', ''))}</code></td>"]
            for ti in range(len(f_years)):
                v = _sfloat(s_revs[ti]) if ti < len(s_revs) else None
                tds.append(f'<td class="num">{v:,.1f}</td>' if v is not None else '<td class="num">—</td>')
            sh_rows.append("<tr>" + "".join(tds) + "</tr>")
            s_gms = sd.get("gross_margins") or []
            if s_gms:
                gtds = ['<td style="padding-left:16px;color:var(--ink2)">毛利率 (%)</td>', "<td>%</td>"]
                for ti in range(len(f_years)):
                    gv = _sfloat(s_gms[ti]) if ti < len(s_gms) else None
                    gtds.append(f'<td class="num" style="color:var(--ink2)">{gv * 100:.1f}%</td>' if gv is not None else '<td class="num">—</td>')
                sh_rows.append("<tr>" + "".join(gtds) + "</tr>")
            rat = str(scfg.get("rationale") or "").strip()
            if rat:
                sh_notes.append(f"<li><b>{esc_plain(sd.get('name', ''))}：</b>{esc_plain(rat)}</li>")
        note_ul = f'<ul class="note" style="margin:6px 0 0 18px">{"".join(sh_notes)}</ul>' if sh_notes else ""
        parts.append(
            '<div class="dd-sub"><h4>子业务流年度收入、毛利率与驱动依据</h4>'
            f'<div class="scroll-x"><table><thead><tr>{"".join(sh_ths)}</tr></thead><tbody>{"".join(sh_rows)}</tbody></table></div>{note_ul}</div>'
        )

    cj_html = _render_dict_list_table(dd.get("core_judgments"), "核心判断与前瞻推演")
    if cj_html:
        parts.append(cj_html)

    for itb in dd.get("industry_tables") or []:
        if not isinstance(itb, dict):
            continue
        hdrs = itb.get("headers") or []
        rws = itb.get("rows") or []
        if not (hdrs and rws):
            continue
        it_ths = "".join(f"<th>{esc_plain(h)}</th>" for h in hdrs)
        it_trs = []
        for rw in rws:
            tds = "".join(
                f'<td class="num">{v:,.2f}</td>' if (isinstance(v, (int, float)) and not isinstance(v, bool)) else f"<td>{esc_plain(v)}</td>"
                for v in rw
            )
            it_trs.append("<tr>" + tds + "</tr>")
        it_note = f'<p class="note" style="margin:4px 0 0">口径说明：{esc_plain(itb["note"])}</p>' if itb.get("note") else ""
        parts.append(
            f'<div class="dd-sub"><h4>{esc_plain(itb.get("title") or "行业支撑数据")}</h4>'
            f'<div class="scroll-x"><table><thead><tr>{it_ths}</tr></thead><tbody>{"".join(it_trs)}</tbody></table></div>{it_note}</div>'
        )

    comp_html = _render_dict_list_table(dd.get("competitor_benchmarks"), "竞争对手与同业格局对标")
    if comp_html:
        parts.append(comp_html)

    mg_html = _render_dict_list_table(dd.get("management_guidance"), "管理层指引与业绩会要点")
    rr_html = _render_dict_list_table(dd.get("regulatory_and_risks"), "监管政策、壁垒与关键风险")
    if mg_html and rr_html:
        parts.append(f'<div class="dd-mini-grid"><div>{mg_html}</div><div>{rr_html}</div></div>')
    elif mg_html:
        parts.append(mg_html)
    elif rr_html:
        parts.append(rr_html)
    return "".join(parts)


def _render_segment_deep_dives_html(M: Dict[str, Any], R: Dict[str, Any], unit: str) -> str:
    """兼容旧调用入口，按单分部渲染。"""
    segs = M.get("segments") or []
    seg_projs = (R.get("base") or {}).get("segment_projections") or []
    out = []
    for idx, seg_cfg in enumerate(segs):
        body = _build_single_segment_deep_dive_html(M, R, seg_cfg, seg_projs[idx] if idx < len(seg_projs) else {}, unit)
        if body:
            out.append(body)
    return "".join(out)


def _render_pipeline_deep_dives_html(M: Dict[str, Any], R: Dict[str, Any], unit: str) -> str:
    """为创新药 rNPV 渲染逐管线深拆交互卡片。"""
    m_pipes = (M.get("rnpv_model") or {}).get("pipelines") or []
    r_pipes = (R.get("rnpv") or {}).get("pipelines_summary") or []
    if not any(isinstance(p.get("deep_dive"), dict) and p.get("deep_dive") for p in m_pipes):
        return ""
    tabs = ['<button type="button" class="dd-tab active" onclick="__ddFilter(\'pipe\',\'all\',this)">全部展开</button>']
    cards: List[str] = []
    for idx, pcfg in enumerate(m_pipes):
        dd = pcfg.get("deep_dive")
        if not isinstance(dd, dict) or not dd:
            continue
        pr = r_pipes[idx] if idx < len(r_pipes) else {}
        pname = str(pcfg.get("name") or f"管线{idx + 1}")
        tab_lbl = str(dd.get("tab_name") or pname[:12])
        dd_id = f"pipe-{idx}"
        tabs.append(f'<button type="button" class="dd-tab" onclick="__ddFilter(\'pipe\',\'{dd_id}\',this)">{esc_plain(tab_lbl)}</button>')
        pos_v = _sfloat(pr.get("pos", pcfg.get("pos")), 0.0) or 0.0
        rnpv_v = _sfloat(pr.get("rnpv", pr.get("pipeline_rnpv")), 0.0) or 0.0
        parts = [
            f'<div class="dd-head"><h3>{esc_plain(pname)} <span class="badge b-info">{esc_plain(pr.get("stage", pcfg.get("stage", "")))}</span></h3>'
            f'<div class="dd-metrics"><span>适应症 <b>{esc_plain(pr.get("indication", pcfg.get("indication", "—")))}</b></span>'
            f'<span>PoS <b>{pos_v * 100:.0f}%</b></span><span>rNPV <b>{rnpv_v:,.1f} {esc_plain(unit)}</b></span></div></div>'
        ]
        essence = str(dd.get("business_essence") or pcfg.get("rationale") or "").strip()
        if essence:
            parts.append(f'<div class="dd-essence"><b>临床价值与商业本质：</b>{esc_plain(essence)}</div>')
        for field, ttl in (
            ("core_judgments", "核心判断与差异化优势"),
            ("epidemiology_steps", "流行病学目标患者漏斗拆解"),
            ("competitor_efficacy_table", "竞品头对头临床疗效与安全性对比"),
            ("management_guidance", "管理层指引与重要催化"),
            ("catalysts_and_risks", "关键催化日历与临床/监管风险"),
            ("regulatory_and_risks", "监管政策与临床风险"),
        ):
            h = _render_dict_list_table(dd.get(field), ttl)
            if h:
                parts.append(h)
        bd = dd.get("bd_deal_terms")
        if isinstance(bd, str) and bd.strip():
            parts.append(f'<div class="dd-sub"><h4>BD 合作授权与里程碑条款</h4><p class="note">{esc_plain(bd)}</p></div>')
        elif isinstance(bd, dict) and bd:
            parts.append(_render_dict_list_table([{"项目": k, "内容": v} for k, v in bd.items()], "BD 合作授权与里程碑条款"))
        cards.append(f'<div class="dd-card" data-dd-id="{dd_id}">' + "".join(parts) + "</div>")
    if not cards:
        return ""
    return (
        '<div class="dd-wrap" data-dd-group="pipe">'
        '<h3 style="margin:22px 0 4px">核心管线深度剖析（与 rNPV 工作簿 <code>管线_*</code> 同源）</h3>'
        f'<div class="dd-tabs">{"".join(tabs)}</div>{"".join(cards)}</div>'
    )


def _render_sotp_cross_check_html(M: Dict[str, Any], R: Dict[str, Any], unit: str, p_ccy: str) -> str:
    """将 DCF 工作簿 `SOTP交叉验证` Tab（含隐含核心业务倍数反推）渲染进 HTML。"""
    scc = R.get("sotp_cross_check")
    if not isinstance(scc, dict) or not scc.get("parts"):
        return ""
    cur_px = _sfloat(M.get("current_price"), 0.0) or 0.0
    shares = _sfloat(M.get("shares"), 0.0) or 0.0
    fx = _sfloat(M.get("fx_rate"), 1.0) or 1.0
    rows: List[str] = []
    target_part = None
    tot_low = tot_base = tot_high = 0.0
    for p in scc["parts"]:
        vl = _sfloat(p.get("value_low", p.get("value_base")), 0.0) or 0.0
        vb = _sfloat(p.get("value_base"), 0.0) or 0.0
        vh = _sfloat(p.get("value_high", p.get("value_base")), 0.0) or 0.0
        tot_low += vl
        tot_base += vb
        tot_high += vh
        mv = _sfloat(p.get("metric_value"))
        own = _sfloat(p.get("ownership"), 1.0) or 1.0
        ml = _sfloat(p.get("mult_low"))
        mb = _sfloat(p.get("mult_base"))
        mh = _sfloat(p.get("mult_high"))
        mult_s = f"{ml:.1f}x / {mb:.1f}x / {mh:.1f}x" if (ml is not None and mb is not None and mh is not None) else "—"
        rows.append(
            f"<tr><td><b>{esc_plain(p.get('name', ''))}</b></td>"
            f"<td>{esc_plain(p.get('method', ''))}</td>"
            f"<td>{esc_plain(p.get('metric_name', ''))}</td>"
            f"<td class=\"num\">{(f'{mv:,.1f}' if mv is not None else '—')}</td>"
            f"<td class=\"num\">{own * 100:.1f}%</td>"
            f"<td class=\"num\">{mult_s}</td>"
            f"<td class=\"num\">{vl:,.1f}</td>"
            f"<td class=\"num\"><b>{vb:,.1f}</b></td>"
            f"<td class=\"num\">{vh:,.1f}</td></tr>"
        )
        if p.get("is_implied_target"):
            target_part = p
    nc = _sfloat(scc.get("net_cash_adjustment"), 0.0) or 0.0
    mino = _sfloat(scc.get("minority_adjustment"), 0.0) or 0.0
    disc = _sfloat(scc.get("holding_discount"), 0.0) or 0.0
    vps_lo = _sfloat(scc.get("vps_low"), 0.0) or 0.0
    vps_bs = _sfloat(scc.get("vps_base"), 0.0) or 0.0
    vps_hi = _sfloat(scc.get("vps_high"), 0.0) or 0.0
    up_bs = (vps_bs / cur_px - 1.0) * 100.0 if cur_px > 0 else 0.0

    imp_html = ""
    if target_part is not None and shares > 0 and fx > 0:
        cur_mc = cur_px * shares * fx
        t_vb = _sfloat(target_part.get("value_base"), 0.0) or 0.0
        imp_ev = cur_mc / max(1e-6, 1.0 - disc) - nc + mino - (tot_base - t_vb)
        denom = (_sfloat(target_part.get("metric_value"), 0.0) or 0.0) * (_sfloat(target_part.get("ownership"), 1.0) or 1.0)
        imp_mult = imp_ev / denom if denom > 0 else 0.0
        imp_html = (
            '<div class="dd-sotp-imp">'
            f'<div><div class="lab">当前总市值（{esc_plain(unit)}）</div><div class="val">{cur_mc:,.1f}</div></div>'
            f'<div><div class="lab">扣除净现金及非核心后「{esc_plain(target_part.get("name", ""))}」隐含估值</div><div class="val">{imp_ev:,.1f}</div></div>'
            f'<div><div class="lab">现价隐含倍数（{esc_plain(target_part.get("metric_name", ""))}）</div>'
            f'<div class="val acc">{imp_mult:.2f}x <small style="font-weight:400;font-size:12px;color:var(--ink2)">vs 基准 {(_sfloat(target_part.get("mult_base"), 0.0) or 0.0):.1f}x</small></div></div>'
            '</div>'
        )
    dcf_pgm = _sfloat(((R.get("base") or {}).get("pgm") or {}).get("value_per_share"))
    note_s = str(scc.get("note") or "").strip()
    note_p = f'<p class="note" style="padding:8px 14px;margin:0;border-top:1px solid var(--line)">{esc_plain(note_s)}' + (
        f' ｜ <b>DCF 对照：</b>主 DCF（PGM）每股 {dcf_pgm:,.2f} {esc_plain(p_ccy)} vs SOTP 基准 {vps_bs:,.2f} {esc_plain(p_ccy)}（区间 {vps_lo:,.2f}–{vps_hi:,.2f}）。' if dcf_pgm is not None else ""
    ) + "</p>" if (note_s or dcf_pgm is not None) else ""
    return (
        '<div class="tblwrap" style="margin-top:18px">'
        f'<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
        f'{esc_plain(scc.get("title") or "SOTP 分部加总交叉验证")}（单位：{esc_plain(unit)}）</div>'
        '<div class="scroll-x"><table><thead><tr>'
        '<th>业务分部</th><th>估值方法</th><th>核心指标</th><th class="num">指标值</th>'
        '<th class="num">持股%</th><th class="num">低/基/高倍数</th>'
        '<th class="num">低估值</th><th class="num">基准估值</th><th class="num">高估值</th>'
        '</tr></thead><tbody>'
        + "".join(rows)
        + f'<tr style="background:#F7F9FC"><td colspan="6"><b>分部资产合计</b></td><td class="num"><b>{tot_low:,.1f}</b></td><td class="num"><b>{tot_base:,.1f}</b></td><td class="num"><b>{tot_high:,.1f}</b></td></tr>'
        + f'<tr><td colspan="6">加：净现金及投资性资产 ｜ 减：少数股东权益</td><td class="num">{nc - mino:,.1f}</td><td class="num">{nc - mino:,.1f}</td><td class="num">{nc - mino:,.1f}</td></tr>'
        + f'<tr style="background:#EDF3F9"><td colspan="6"><b>归母每股价值（{esc_plain(p_ccy)}，控股折价 {disc * 100:.1f}%）｜ 基准较现价 {up_bs:+.1f}%</b></td>'
        + f'<td class="num"><b>{vps_lo:,.2f}</b></td><td class="num"><b>{vps_bs:,.2f}</b></td><td class="num"><b>{vps_hi:,.2f}</b></td></tr>'
        + f'</tbody></table></div>{imp_html}{note_p}</div>'
    )


def _render_broker_forecasts_html(M: Dict[str, Any], p_ccy: str) -> str:
    brokers = (M.get("consensus") or {}).get("broker_forecasts") or []
    if not isinstance(brokers, list) or not brokers:
        return ""
    rows: List[str] = []
    for bk in brokers:
        if not isinstance(bk, dict):
            continue
        tp = _sfloat(bk.get("target_price"))
        tp_s = f"{tp:,.2f}" if tp is not None else "—"
        rows.append(
            f"<tr><td><b>{esc_plain(bk.get('broker', ''))}</b></td>"
            f"<td>{esc_plain(bk.get('date', ''))}</td>"
            f"<td><span class=\"badge b-info\">{esc_plain(bk.get('rating', ''))}</span></td>"
            f"<td class=\"num\">{tp_s}</td>"
            f"<td>{esc_plain(bk.get('forecast_summary', ''))}</td>"
            f"<td>{esc_plain(bk.get('thesis') or bk.get('note') or '')}</td></tr>"
        )
    if not rows:
        return ""
    return (
        '<div class="tblwrap" style="margin-top:16px">'
        '<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
        f'卖方券商最新观点与盈利预测明细（目标价单位：{esc_plain(p_ccy)}）</div>'
        '<div class="scroll-x"><table><thead><tr>'
        '<th>券商机构</th><th>日期</th><th>评级</th><th class="num">目标价</th>'
        '<th>关键预测摘要</th><th>核心观点</th>'
        f'</tr></thead><tbody>{"".join(rows)}</tbody></table></div></div>'
    )

ARCHETYPE_LABELS = {
    "supply_demand": "周期供需型",
    "consumer_retail": "消费连锁 / 品牌型",
    "internet_platform": "互联网平台 / 游戏 / SaaS 型",
    "hardtech_orders": "硬科技制造 / 订单型",
    "resource_mining": "资源矿产产能型",
    "financials": "金融行业（银行 / 保险 / 券商）",
    "biotech_pipeline": "创新药研发管线型",
    "sotp_rnav": "综合集团 / 地产开发型",
}

INDUSTRY_BOX_TITLES = {
    "supply_demand": "行业供需与价格锚定",
    "resource_mining": "行业供需与价格锚定",
    "consumer_retail": "行业盘子与门店渠道锚定",
    "internet_platform": "行业盘子与用户变现锚定",
    "hardtech_orders": "下游渗透与订单份额锚定",
}

SOTP_METHOD_LABELS = {
    "ev_ebitda": "EV/EBITDA",
    "pe": "P/E",
    "ps": "P/S",
    "pb": "P/B",
    "dcf_explicit": "独立 DCF",
    "property_rnav": "地产 RNAV",
    "market_value": "公开市值",
}

PNL_MODE_LABELS = {"bottom_up": "自下而上完整利润表", "legacy_ebit": "旧版顶层 EBIT 率"}
DA_MODE_LABELS = {"asset_roll": "资产滚动法", "revenue_pct": "收入比例法"}
NWC_MODE_LABELS = {"balance_pct": "余额占比法", "delta_rev_pct": "增量营收法"}


def _sfloat(val: Any, default: Optional[float] = None) -> Optional[float]:
    if val is None or val == "":
        return default
    try:
        return float(val)
    except (TypeError, ValueError):
        return default


def _fmt_axis(val: Any, fmt: str = "pct") -> str:
    fv = _sfloat(val)
    if fv is None:
        return "—"
    f = (fmt or "pct").lower()
    if f in ("pct", "percent", "%"):
        return f"{fv * 100:.2f}%"
    if f in ("mult", "x", "multiple", "pb", "scale"):
        if abs(fv) >= 2.5 and abs(fv * 10 - round(fv * 10)) < 1e-6:
            return f"{fv:.1f}x"
        return f"{fv:.2f}x"
    return f"{fv:,.2f}"


def get_method_meta(M: Dict[str, Any], R: Dict[str, Any]) -> Dict[str, Any]:
    """根据 dcf_result.json 的 valuation_method 与 method_labels 解析动态展示文案（100% 兼容 v1/v2）。"""
    vm = str(R.get("valuation_method") or M.get("valuation_method") or "dcf").lower()
    ml = R.get("method_labels") or {}
    exit_m = _sfloat(M.get("exit_multiple"), 0.0) or 0.0

    defaults: Dict[str, Dict[str, str]] = {
        "dcf": {
            "method_title": "DCF 估值",
            "mid_label": "DCF 中枢",
            "dev_label": "DCF 偏离度",
            "m1_name": "PGM 永续增长法",
            "m2_name": f"EM 退出倍数法 ({exit_m:.1f}x)",
            "m1_short": "PGM",
            "m2_short": "EM",
            "disc_rate_name": "WACC",
            "sens1_title": "PGM 敏感性（行 = 永续 g，列 = WACC）",
            "sens2_title": "EM 敏感性（行 = 退出倍数，列 = WACC）",
            "sens1_corner": "g / WACC",
            "sens2_corner": "Mult / WACC",
            "sens1_row_fmt": "pct",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "sec4_title": "四、收入拆分、业务驱动与自由现金流",
            "chart3_title": "分部收入预测与整体增速",
            "chart4_title": "UFCF 与折现现值",
            "chart4_s1": "无杠杆自由现金流 (UFCF)",
            "chart4_s2": "折现现值 PV(UFCF)",
            "sec5_title": "五、DCF 双方法结果与二维敏感性",
        },
        "residual_income": {
            "method_title": "金融剩余收益估值 (RI / PB-ROE)",
            "mid_label": "RI 估值中枢",
            "dev_label": "RI 偏离度",
            "m1_name": "RI-PGM 剩余收益法",
            "m2_name": "退出 P/B + DDM 法",
            "m1_short": "RI-PGM",
            "m2_short": "退出P/B+DDM",
            "disc_rate_name": "股权成本 re",
            "sens1_title": "RI-PGM 敏感性（行 = 永续 ROE，列 = 股权成本 re）",
            "sens2_title": "退出 P/B + DDM 敏感性（行 = 退出 P/B，列 = 股权成本 re）",
            "sens1_corner": "ROE / re",
            "sens2_corner": "P/B / re",
            "sens1_row_fmt": "pct",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "sec4_title": "四、金融核心驱动、ROE 与剩余收益",
            "chart3_title": "营收 / 归母净利与 ROE 预测",
            "chart4_title": "剩余收益 (RI) 与折现现值",
            "chart4_s1": "剩余收益 (RI)",
            "chart4_s2": "折现现值 PV(RI)",
            "sec5_title": "五、金融双方法结果与二维敏感性",
        },
        "rnpv": {
            "method_title": "创新药管线 rNPV 估值",
            "mid_label": "rNPV 估值中枢",
            "dev_label": "rNPV 偏离度",
            "m1_name": "管线基准 rNPV 法",
            "m2_name": "风险调整峰值销售倍数法",
            "m1_short": "管线rNPV",
            "m2_short": "峰值倍数",
            "disc_rate_name": "WACC",
            "sens1_title": "管线 rNPV 敏感性（行 = PoS 乘数，列 = WACC）",
            "sens2_title": "管线 rNPV 敏感性（行 = 峰值销售乘数，列 = WACC）",
            "sens1_corner": "PoS× / WACC",
            "sens2_corner": "Peak× / WACC",
            "sens1_row_fmt": "mult",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "sec4_title": "四、研发管线商业化预测与现金流",
            "chart3_title": "风险调整管线营收预测",
            "chart4_title": "管线组合净现金流与折现现值",
            "chart4_s1": "管线净现金流",
            "chart4_s2": "折现现值 PV",
            "sec5_title": "五、创新药双方法结果与二维敏感性",
        },
        "sotp": {
            "method_title": "分部加总 SOTP / RNAV 估值",
            "mid_label": "SOTP 估值中枢",
            "dev_label": "SOTP 偏离度",
            "m1_name": "基准折价 SOTP/RNAV",
            "m2_name": "压力折价 / 可比 SOTP",
            "m1_short": "基准SOTP",
            "m2_short": "压力/可比",
            "disc_rate_name": "控股折价",
            "sens1_title": "基准 SOTP 敏感性（行 = 分部估值乘数，列 = 控股折价）",
            "sens2_title": "压力/可比 SOTP 敏感性（行 = 压力估值乘数，列 = 控股折价）",
            "sens1_corner": "Scale / 折价",
            "sens2_corner": "Stress / 折价",
            "sens1_row_fmt": "mult",
            "sens2_row_fmt": "mult",
            "sens_col_fmt": "pct",
            "sec4_title": "四、分部 SOTP / RNAV 拆解与估值桥",
            "chart3_title": "各分部归母估值贡献",
            "chart4_title": "SOTP / RNAV 估值桥接",
            "chart4_s1": "估值桥接项",
            "chart4_s2": "归母权益价值",
            "sec5_title": "五、SOTP 双方法结果与二维敏感性",
        },
    }
    meta = dict(defaults.get(vm, defaults["dcf"]))
    meta["valuation_method"] = vm
    for k in (
        "method_title", "m1_name", "m2_name", "m1_short", "m2_short",
        "disc_rate_name", "sens1_corner", "sens2_corner",
        "sens1_row_fmt", "sens2_row_fmt", "sens_col_fmt",
        "chart4_title", "chart4_s1", "chart4_s2",
    ):
        if ml.get(k):
            meta[k] = str(ml[k])
    if ml.get("m1_short") and ml.get("sens1_corner") and vm != "dcf":
        meta["sens1_title"] = f"{meta['m1_short']} 敏感性（{meta['sens1_corner']}）"
    if ml.get("m2_short") and ml.get("sens2_corner") and vm != "dcf":
        meta["sens2_title"] = f"{meta['m2_short']} 敏感性（{meta['sens2_corner']}）"
    return meta


def esc(s: Any) -> str:
    return html_lib.escape("" if s is None else str(s), quote=True)


def esc_plain(s: Any) -> str:
    """转义纯文本并剥离 model.json 注释中偶发的 Markdown `**` 标记，防止触发自检误报。"""
    txt = "" if s is None else str(s)
    txt = re.sub(r"\*\*([^*\n]+)\*\*", r"\1", txt)
    return esc(txt)


def render_list_or_html(val: Any, fallback: str = "<p class=\"note\">待补充。</p>") -> str:
    if val is None or val == "" or (isinstance(val, list) and not val):
        return fallback
    if isinstance(val, str):
        return val
    if isinstance(val, list):
        items = []
        for item in val:
            if isinstance(item, dict):
                title = item.get("title", "")
                body = item.get("body", item.get("text", ""))
                if title:
                    items.append(f"<li><b>{title}</b>：{body}</li>")
                else:
                    items.append(f"<li>{body}</li>")
            else:
                items.append(f"<li>{item}</li>")
        return "<ul>\n" + "\n".join("  " + x for x in items) + "\n</ul>"
    return str(val)


def render_four_vars_rows(val: Any) -> str:
    if isinstance(val, str) and val.strip():
        return val
    if isinstance(val, list) and val:
        rows = []
        for item in val:
            if isinstance(item, str):
                rows.append(item)
                continue
            b_cls = BADGE_MAP.get(str(item.get("badge", "warn")).lower(), "b-warn")
            rows.append(
                f"<tr><td><b>{item.get('name', '')}</b></td>"
                f"<td><span class=\"badge {b_cls}\">{item.get('verdict', '')}</span></td>"
                f"<td>{item.get('evidence', '')}</td>"
                f"<td>{item.get('impact', '')}</td></tr>"
            )
        return "\n".join(rows)
    return (
        '<tr><td><b>空间（Space）</b></td><td><span class="badge b-warn">待补充</span></td><td>请在 html_content.json 中填入 four_vars</td><td>—</td></tr>'
    )


def _extract_resonance_score(rating: Optional[Dict[str, Any]]) -> Optional[float]:
    """优先直接读取结构化数值 resonance_score / resonance.score / resonance_dims，杜绝正则把 3.5/4 错解为 5/4。"""
    if not rating or not isinstance(rating, dict):
        return None
    raw_num = _sfloat(rating.get("resonance_score"))
    if raw_num is not None:
        return round(raw_num, 2)
    res_obj = rating.get("resonance")
    if isinstance(res_obj, dict):
        r_num = _sfloat(res_obj.get("score"))
        if r_num is not None:
            return round(r_num, 2)
    dims = rating.get("resonance_dims") or (res_obj.get("dims") if isinstance(res_obj, dict) else None)
    if isinstance(dims, dict) and dims:
        total = 0.0
        found = False
        for v in dims.values():
            fv = _sfloat(v.get("score")) if isinstance(v, dict) else _sfloat(v)
            if fv is not None:
                total += fv
                found = True
        if found:
            return round(total, 2)
    # 仅兼容旧版纯文本字段，且使用小数安全正则
    if isinstance(res_obj, str):
        m = re.search(r"(\d+(?:\.\d+)?)\s*/\s*4", res_obj)
        return round(float(m.group(1)), 2) if m else None
    return None


def _fmt_resonance_score(score: Optional[float]) -> str:
    if score is None:
        return "待核验"
    return f"{score:g} / 4 维"


def _resonance_action_from_rating(rating: Optional[Dict[str, Any]], score: Optional[float]) -> str:
    if rating and isinstance(rating, dict):
        if rating.get("resonance_action"):
            return str(rating["resonance_action"])
        res_obj = rating.get("resonance")
        if isinstance(res_obj, dict) and res_obj.get("summary"):
            return str(res_obj["summary"])
        if rating.get("resonance_gate_passed") is not None:
            return "共振达标（≥ 3/4 维）" if rating["resonance_gate_passed"] else "共振未达标（< 3/4 维），保持观察"
        if isinstance(res_obj, str) and res_obj.strip():
            return res_obj
    if score is not None:
        return "共振达标（≥ 3/4 维）" if score >= 3.0 - 1e-9 else "共振未达标（< 3/4 维），保持观察"
    return "待核验共振门槛"


def render_resonance_rows(val: Any, rating: Optional[Dict[str, Any]] = None) -> str:
    if isinstance(val, str) and val.strip():
        return val
    if isinstance(val, list) and val:
        rows = []
        for item in val:
            if isinstance(item, str):
                rows.append(item)
                continue
            b_cls = BADGE_MAP.get(str(item.get("badge", "warn")).lower(), "b-warn")
            bg = ' style="background:#FDF4E0"' if item.get("is_summary") else ""
            rows.append(
                f"<tr{bg}><td><b>{item.get('dim', '')}</b></td>"
                f"<td><span class=\"badge {b_cls}\">{item.get('verdict', '')}</span></td>"
                f"<td>{item.get('evidence', '')}</td></tr>"
            )
        return "\n".join(rows)
    res_obj = (rating or {}).get("resonance")
    dims = (res_obj.get("dims") if isinstance(res_obj, dict) else None) or (rating or {}).get("resonance_dims")
    if isinstance(dims, dict) and dims:
        rows = []
        for k in ("valuation", "sector", "catalyst", "momentum"):
            if k not in dims:
                continue
            raw_v = dims[k]
            if isinstance(raw_v, dict):
                sc = _sfloat(raw_v.get("score"), 0.0) or 0.0
                sym = raw_v.get("symbol")
                ev = raw_v.get("evidence") or raw_v.get("note") or f"结构化得分 {sc:g} / 1（源自 rating_result.json）"
            else:
                sc = _sfloat(raw_v, 0.0) or 0.0
                sym = None
                ev = f"结构化得分 {sc:g} / 1（源自 rating_result.json）"
            if sc >= 0.99:
                b_cls, v_lbl = "b-ok", f"{sym or '✓'} ({sc:g})"
            elif sc > 0.01:
                b_cls, v_lbl = "b-warn", f"{sym or '△'} ({sc:g})"
            else:
                b_cls, v_lbl = "b-no", f"{sym or '✗'} ({sc:g})"
            rows.append(
                f"<tr><td><b>{esc_plain(RESONANCE_DIM_LABELS.get(k, k))}</b></td>"
                f"<td><span class=\"badge {b_cls}\">{esc_plain(v_lbl)}</span></td>"
                f"<td>{esc_plain(ev)}</td></tr>"
            )
        sc_tot = _extract_resonance_score(rating)
        passed = (rating or {}).get("resonance_gate_passed")
        if passed is None and isinstance(res_obj, dict):
            passed = res_obj.get("gate_passed")
        if passed is None and sc_tot is not None:
            passed = sc_tot >= 3.0 - 1e-9
        s_cls = "b-ok" if passed else "b-warn"
        act_txt = _resonance_action_from_rating(rating, sc_tot)
        rows.append(
            f'<tr style="background:#FDF4E0"><td><b>决策闸门汇总</b></td>'
            f'<td><span class="badge {s_cls}">{esc_plain(_fmt_resonance_score(sc_tot))}</span></td>'
            f'<td>{esc_plain(act_txt)}</td></tr>'
        )
        return "\n".join(rows)
    res_txt = res_obj if isinstance(res_obj, str) and res_obj.strip() else "待补充四维共振判定"
    return (
        f'<tr style="background:#FDF4E0"><td><b>决策闸门汇总</b></td>'
        f'<td><span class="badge b-warn">待核验</span></td><td>{esc(res_txt)}</td></tr>'
    )


def build_sens_table(
    sens_obj: Optional[Dict[str, Any]],
    cur_px: float,
    is_pgm: bool = True,
    corner: Optional[str] = None,
    row_fmt: Optional[str] = None,
    col_fmt: str = "pct",
) -> str:
    if not sens_obj or not isinstance(sens_obj, dict):
        return "<p class=\"note\" style=\"padding:12px\">无敏感性数据</p>"
    w_axis = sens_obj.get("wacc_axis", [])
    rows = sens_obj.get("rows", [])
    if not w_axis or not rows:
        return "<p class=\"note\" style=\"padding:12px\">无敏感性数据</p>"

    base_w_idx = len(w_axis) // 2
    base_r_idx = len(rows) // 2

    # 列数 > 7 时以基准列为中心裁剪至 7 列，确保双栏排版不挤压
    if len(w_axis) > 7:
        c_start = max(0, base_w_idx - 3)
        c_end = min(len(w_axis), c_start + 7)
    else:
        c_start, c_end = 0, len(w_axis)

    # 行数 > 7 时以基准行为中心裁剪至 5 行
    if len(rows) > 7:
        r_indices = list(range(max(0, base_r_idx - 2), min(len(rows), base_r_idx + 3)))
    else:
        r_indices = list(range(len(rows)))

    w_sub = w_axis[c_start:c_end]
    th_cols = "".join(f'<th class="num">{_fmt_axis(w, col_fmt)}</th>' for w in w_sub)
    corner_txt = corner or ("g / WACC" if is_pgm else "Mult / WACC")
    r_fmt = row_fmt or ("pct" if is_pgm else "mult")
    parts = [f"<table><thead><tr><th>{esc_plain(corner_txt)}</th>{th_cols}</tr></thead><tbody>"]

    for r_i in r_indices:
        row = rows[r_i]
        ax_val = row.get("axis_value")
        ax_lbl = _fmt_axis(ax_val, r_fmt)
        tds = []
        vals = row.get("values") or []
        for orig_j in range(c_start, c_end):
            v = vals[orig_j] if orig_j < len(vals) else None
            fv = _sfloat(v)
            cls = ["num"]
            if fv is not None:
                cls.append("cell-hi" if fv >= cur_px else "cell-lo")
            if orig_j == base_w_idx and r_i == base_r_idx:
                cls.append("cell-base")
            v_str = f"{fv:.2f}" if fv is not None else "—"
            tds.append(f'<td class="{" ".join(cls)}">{v_str}</td>')
        parts.append(f"<tr><td><b>{ax_lbl}</b></td>{''.join(tds)}</tr>")

    parts.append("</tbody></table>")
    return "".join(parts)


def build_rating_detail_from_json(rating: Optional[Dict[str, Any]], R: Dict[str, Any]) -> str:
    """渲染纯粹的三维股票评级、置信度、信号与可争议点（严禁渲染任何资金比例或建仓批次）。"""
    if not rating:
        return "<p class=\"note\">未提供 rating_result.json 或 rating_detail_html。</p>"
    r_code = rating.get("rating") or rating.get("rating_code") or "待定"
    comp = rating.get("company") or rating.get("company_grade") or "—"
    size = rating.get("size") if rating.get("size") is not None else (rating.get("size_grade") or "—")
    strat = rating.get("strategy") or rating.get("final_strategy") or rating.get("strategy_grade") or "—"
    req_strat = rating.get("requested_strategy")
    sig = rating.get("action_signal") or rating.get("signal") or "待确认"
    conf_raw = str(rating.get("confidence") or "").lower()
    conf_lbl = CONF_CN.get(conf_raw, rating.get("confidence") or "—")
    cov = str(rating.get("coverage_status") or R.get("coverage_status") or "full").lower()
    sc_val = _extract_resonance_score(rating)
    sc_txt = _fmt_resonance_score(sc_val)
    gate_ok = rating.get("resonance_gate_passed")
    if gate_ok is None and sc_val is not None:
        gate_ok = sc_val >= 3.0 - 1e-9

    lines = [
        f"<p><b>三维评级核验（rating_engine.py 单源真值）：</b></p>",
        "<ul>",
        f"  <li>综合评级：<b>{esc_plain(r_code)}</b>（公司 <b>{esc_plain(comp)}</b> · 数字 <b>{esc_plain(size)}</b> · 策略 <b>{esc_plain(strat)}</b>）</li>",
        f"  <li>纯投研信号：<b>{esc_plain(sig)}</b> ｜ 评级置信度：<b>{esc_plain(conf_lbl)}</b> ｜ 模型覆盖：<b>{'完整覆盖 (full)' if cov != 'limited' else '有限覆盖 (limited)'}</b></li>",
        f"  <li>四维共振闸门：<b>{esc_plain(sc_txt)}</b>（{'共振达标' if gate_ok else '共振未达标'}）</li>",
    ]
    k_chk = rating.get("k_criteria_check") if isinstance(rating.get("k_criteria_check"), dict) else {}
    down_pct = _sfloat(k_chk.get("support_downside_pct", rating.get("support_downside_pct")))
    up_pct = _sfloat(k_chk.get("upside_pct", rating.get("upside_pct")))
    if down_pct is not None or up_pct is not None:
        d_s = f"悲观下行 {down_pct:.1f}%" if down_pct is not None else "—"
        u_s = f"中枢上行 {up_pct:+.1f}%" if up_pct is not None else "—"
        cat_ok = k_chk.get("catalyst_ok") if "catalyst_ok" in k_chk else rating.get("catalyst_ok")
        cat_s = "" if cat_ok is None else ("｜硬催化/上修 ✓" if cat_ok else "｜硬催化/上修 ✗")
        lines.append(f"  <li>赔率通道复核（固定内部模型锚）：{d_s} ｜ {u_s}{cat_s}</li>")

    if rating.get("action_summary"):
        lines.append(f"  <li>信号解读：{esc_plain(rating['action_summary'])}</li>")

    vetos = rating.get("veto_reasons") or rating.get("downgrade_reasons") or []
    if req_strat and str(req_strat).upper() != str(strat).upper():
        lines.append(f"  <li><b>策略自动降档：</b>原申请 <code>{esc_plain(req_strat)}</code> → 核定 <b>{esc_plain(strat)}</b></li>")
    if vetos:
        v_txt = "；".join(esc_plain(x) for x in vetos)
        lines.append(f"  <li><b>风控与否决说明：</b>{v_txt}</li>")
    conf_notes = rating.get("confidence_notes") or []
    if rating.get("confidence_capped_reason") and rating["confidence_capped_reason"] not in conf_notes:
        conf_notes = list(conf_notes) + [rating["confidence_capped_reason"]]
    if conf_notes:
        lines.append(f"  <li><b>置信度约束：</b>{'；'.join(esc_plain(x) for x in conf_notes)}</li>")
    lines.append("</ul>")

    disputed = rating.get("disputed_points") or []
    left_html = "\n".join(lines)
    if disputed:
        right_html = "<p><b>可争议口径与替代观点：</b></p>\n" + render_list_or_html(disputed)
        return f'<div class="rating-wide-grid"><div>{left_html}</div><div>{right_html}</div></div>'

    return left_html


def build_monitor_discipline_html(C: Dict[str, Any], rating: Optional[Dict[str, Any]]) -> str:
    val = C.get("monitor_discipline_html") or C.get("monitor_discipline") or C.get("invalidation_triggers")
    if val:
        return render_list_or_html(val)
    if rating and rating.get("invalidation_triggers"):
        return render_list_or_html(rating["invalidation_triggers"])
    return "<p class=\"note\">待补充核心监控指标与作废红线。</p>"


def build_coverage_banner_html(M: Dict[str, Any], R: Dict[str, Any], rating: Optional[Dict[str, Any]]) -> str:
    cov = str((rating or {}).get("coverage_status") or R.get("coverage_status") or "full").lower()
    if cov != "limited":
        return ""
    vm = str(R.get("valuation_method") or M.get("valuation_method") or "dcf").lower()
    sub_sec = str((M.get("financials_model") or {}).get("sub_sector") or (R.get("financials") or {}).get("sub_sector") or "").lower()
    reasons: List[str] = []
    if vm == "residual_income" and sub_sec in ("insurer", "insurance", "broker", "securities"):
        reasons.append(f"当前金融子行业为 <code>{esc_plain(sub_sec)}</code>，本引擎以银行生息资产/NIM 剩余收益框架为基础，保险（NBV/EV/CSM）与券商（ADT/两融/自营）尚未建专属子模型")
    elif vm == "sotp":
        reasons.append("当前 SOTP 包含静态地产 <code>property_rnav</code> 分部且未提供逐年开发预售现金流 <code>dev_cashflows</code>，时间折现精度受限")
    for src in (rating or {}, R):
        note = src.get("coverage_note") or src.get("confidence_capped_reason")
        if note and str(note) not in reasons:
            reasons.append(esc_plain(note))
    detail = "；".join(reasons) if reasons else "当前标的所属子行业/资产结构处于有限支持范围，估值假设存在额外模型边界风险"
    return (
        '<div class="alert-warn">'
        '<b>有限覆盖警示（coverage_status = limited）：</b>'
        f'{detail}。本报告评级置信度最高封顶为 <b>中（medium）</b>，请结合专属行业指标交叉核验。'
        '</div>'
    )


def build_divergence_banner_html(M: Dict[str, Any], R: Dict[str, Any], meta: Dict[str, Any]) -> str:
    div_pct = _sfloat(R.get("method_divergence_pct"))
    base = R.get("base") or {}
    m1_vps = _sfloat((base.get("pgm") or {}).get("value_per_share"))
    m2_vps = _sfloat((base.get("em") or {}).get("value_per_share"))
    if div_pct is None and m1_vps is not None and m2_vps is not None and min(abs(m1_vps), abs(m2_vps)) > 1e-9:
        div_pct = abs(m1_vps - m2_vps) / min(abs(m1_vps), abs(m2_vps)) * 100.0
    if div_pct is None or div_pct <= 25.0:
        return ""
    roles = R.get("valuation_roles") or {}
    r1 = VALUATION_ROLE_LABELS.get(str(roles.get("m1") or ""), f"主估值（{meta['m1_name']}）")
    r2 = VALUATION_ROLE_LABELS.get(str(roles.get("m2") or ""), f"交叉校验（{meta['m2_name']}）")
    return (
        '<div class="alert-warn">'
        f'<b>双方法估值分歧警示（分歧度 {div_pct:.1f}% &gt; 25%）：</b>'
        f'{esc_plain(r1)}与{esc_plain(r2)}结果差异显著。请以主估值方法为核心锚点、将方法二视为交叉校验，切勿在未解释终值/倍数/折价根源的情况下机械依赖简单均值。'
        '</div>'
    )


def build_sources_html(M: Dict[str, Any], gaps: Any = None) -> str:
    try:
        from dcf_engine import normalize_sources
        sources = normalize_sources(M)
    except Exception:
        sources = M.get("sources", [])
    if sources:
        items = []
        for idx, s in enumerate(sources):
            if isinstance(s, dict):
                sid = s.get("id", f"S{idx}")
                sname = s.get("name") or s.get("title") or ""
                sdate = f"（{s['date']}）" if s.get("date") else ""
                scat = s.get("category") or s.get("tag") or s.get("type") or ""
                stag = f" <code>{esc(scat)}</code>" if scat else ""
                surl = str(s.get("url") or "").strip()
                link_html = f' <a href="{esc(surl)}" target="_blank" rel="noopener">↗</a>' if surl.startswith(("http://", "https://")) else ""
                items.append(f"<b>[{esc(sid)}]</b> {esc(sname)}{esc(sdate)}{stag}{link_html}")
            else:
                items.append(f"<b>[S{idx}]</b> {esc(s)}")
        src_p = "<p><b>核心信息来源：</b>" + "；".join(items) + "。</p>"
    else:
        src_p = "<p><b>核心信息来源：</b>详见同目录 <code>数字底稿.md</code> 与 Excel <code>Sources</code> 页。</p>"
    if gaps:
        gap_html = f"<p><b>已确认未找到 / 无法量化的数据缺口：</b>{gaps}</p>" if isinstance(gaps, str) else (
            "<p><b>已确认未找到 / 无法量化的数据缺口：</b></p>" + render_list_or_html(gaps)
        )
        return src_p + "\n" + gap_html
    return src_p


def build_rigor_badge_html(R: Dict[str, Any]) -> str:
    rigor = R.get("rigor_check")
    if not rigor:
        return ""
    score = int(rigor.get("score", 0))
    max_s = int(rigor.get("max_score", 6))
    checks = rigor.get("checks") or []
    by_id = {c.get("id"): bool(c.get("pass", False)) for c in checks if isinstance(c, dict)}
    core_ok = by_id.get("R1", False) and by_id.get("R2", False) and by_id.get("R6", False)
    if max_s >= 8:
        is_inst = core_ok and by_id.get("R7", False) and by_id.get("R8", False) and score >= 7
    elif max_s == 7:
        is_inst = core_ok and by_id.get("R7", False) and score >= 6
    else:
        is_inst = core_ok and score >= 5
    pass_ratio = score / max_s if max_s > 0 else 0.0
    if is_inst:
        b_cls, short_g = "b-ok", "机构级"
    elif pass_ratio >= 0.55:
        b_cls, short_g = "b-warn", "进阶"
    else:
        b_cls, short_g = "b-no", "粗略版"
    tip_parts = [f"{c.get('id', '')}({'PASS' if c.get('pass') else 'WARN'}): {c.get('name', '')}" for c in checks]
    tip = " | ".join(tip_parts)
    return f' ｜ <span class="badge {b_cls}" title="{esc_plain(tip)}">L0 扎实度 {score}/{max_s} · {short_g}</span>'


def _render_ytd_note(ytd: Any) -> str:
    if not (ytd and isinstance(ytd, dict)):
        return ""
    ytd_parts = [f"<b>YTD 业绩桥接（{esc_plain(ytd.get('period', '年内累计'))}）</b>："]
    if ytd.get("actual_revenue") is not None:
        comp_r = f"（完成率 {float(ytd['ytd_revenue_completion_pct']):.1f}%）" if ytd.get("ytd_revenue_completion_pct") is not None else ""
        rem_r = f"，隐含余期 {float(ytd['implied_rem_revenue']):,.1f}" if ytd.get("implied_rem_revenue") is not None else ""
        ytd_parts.append(f"实际营收 {float(ytd['actual_revenue']):,.1f}{comp_r}{rem_r}")
    if ytd.get("actual_ni") is not None:
        comp_n = f"（完成率 {float(ytd['ytd_ni_completion_pct']):.1f}%）" if ytd.get("ytd_ni_completion_pct") is not None else ""
        rem_n = f"，隐含余期 {float(ytd['implied_rem_ni']):,.1f}" if ytd.get("implied_rem_ni") is not None else ""
        ytd_parts.append(f"；实际归母净利 {float(ytd['actual_ni']):,.1f}{comp_n}{rem_n}")
    if ytd.get("note"):
        ytd_parts.append(f"。{esc_plain(ytd['note'])}")
    return f'<p class="note" style="padding:8px 14px;margin:0;border-top:1px solid var(--line)">{"".join(ytd_parts)}</p>'


def _render_consensus_block(cons: Any, ytd: Any, unit: str) -> str:
    if not cons and not ytd:
        return ""
    has_adj = any(isinstance(c, dict) and c.get("model_adjusted_ni") is not None for c in (cons or []))
    has_mismatch = any(isinstance(c, dict) and c.get("basis_mismatch_warning") for c in (cons or []))
    rows: List[str] = []
    for c in (cons or []):
        yr = c.get("year", "—")
        m_rev = _sfloat(c.get("model_revenue"))
        c_rev = _sfloat(c.get("consensus_revenue"))
        r_diff = _sfloat(c.get("revenue_diff_pct"))
        m_ni = _sfloat(c.get("model_net_income"))
        m_adj_ni = _sfloat(c.get("model_adjusted_ni"))
        c_ni = _sfloat(c.get("consensus_net_income"))
        n_diff = _sfloat(c.get("ni_diff_pct"))
        diff_badge = ""
        if c.get("basis_mismatch_warning"):
            diff_badge = ' <span class="badge b-warn">跨口径</span>'
        elif m_adj_ni is not None:
            diff_badge = ' <span class="badge b-ok">同口径</span>'
        adj_td = f"<td class=\"num\">{(f'{m_adj_ni:,.1f}' if m_adj_ni is not None else '—')}</td>" if has_adj else ""
        rows.append(
            f"<tr><td><b>{esc_plain(yr)}E</b></td>"
            f"<td class=\"num\">{(f'{m_rev:,.1f}' if m_rev is not None else '—')}</td>"
            f"<td class=\"num\">{(f'{c_rev:,.1f}' if c_rev is not None else '—')}</td>"
            f"<td class=\"num\">{(f'{r_diff:+.1f}%' if r_diff is not None else '—')}</td>"
            f"<td class=\"num\">{(f'{m_ni:,.1f}' if m_ni is not None else '—')}</td>"
            f"{adj_td}"
            f"<td class=\"num\">{(f'{c_ni:,.1f}' if c_ni is not None else '—')}</td>"
            f"<td class=\"num\">{(f'{n_diff:+.1f}%' if n_diff is not None else '—')}{diff_badge}</td></tr>"
        )
    tbl = ""
    if rows:
        adj_th = '<th class="num">同口径调整净利</th>' if has_adj else ""
        tbl = (
            '<div class="scroll-x"><table><thead><tr>'
            '<th>年份</th><th class="num">模型营收</th><th class="num">一致预期营收</th><th class="num">营收偏差</th>'
            f'<th class="num">模型归母净利</th>{adj_th}<th class="num">一致预期净利</th><th class="num">净利偏差</th>'
            '</tr></thead><tbody>' + "".join(rows) + "</tbody></table></div>"
        )
    basis_note = ""
    if has_mismatch:
        basis_note = '<p class="note" style="padding:8px 14px;margin:0;color:var(--warn);border-top:1px solid var(--line)"><b>口径警示：</b>存在 IFRS vs Non-IFRS 跨口径直接对比，净利偏差可能包含 SBC 差异，请补充同口径调整值。</p>'
    elif has_adj:
        basis_note = '<p class="note" style="padding:8px 14px;margin:0;border-top:1px solid var(--line)"><b>口径说明：</b>DCF 现金流估值中严禁将 SBC 加回 UFCF；上表「同口径调整净利」仅用于与卖方 Non-IFRS 利润对齐计算真实预期差。</p>'
    return (
        '<div class="tblwrap" style="margin-top:18px">'
        f'<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
        f'外部一致预期与 YTD 业绩勾稽（单位：{esc_plain(unit)}）</div>'
        f'{tbl}{basis_note}{_render_ytd_note(ytd)}</div>'
    )


def build_business_drivers_html(M: Dict[str, Any], R: Dict[str, Any]) -> str:
    vm = str(R.get("valuation_method") or M.get("valuation_method") or "dcf").lower()
    base = R.get("base") or {}
    projs = base.get("projections") or []
    cons = R.get("consensus_comparison")
    ytd = R.get("ytd_bridge") or M.get("ytd_bridge")
    rep_ccy = M.get("currency", "CNY")
    unit = M.get("unit", f"百万{rep_ccy}")
    p_ccy = M.get("price_currency", rep_ccy)

    # ---- 分支 A：金融剩余收益（residual_income）—— E5 兼容键名 + E8 单容器深拆标签栏 ----
    if vm == "residual_income":
        fin = R.get("financials") or {}
        f_projs = fin.get("projections_detail") or projs
        overview_blocks: List[str] = []
        if f_projs:
            has_bu = any(
                p.get("ppop") is not None
                or p.get("nii") is not None
                or p.get("net_interest_income") is not None
                for p in f_projs
            )
            ths = ["<th>预测年份</th>"]
            if has_bu:
                ths.extend(['<th class="num">净利息收入</th>', '<th class="num">营业收入</th>', '<th class="num">PPOP</th>', '<th class="num">信用减值</th>'])
            else:
                ths.append('<th class="num">期初净资产 BV</th>')
            ths.extend(['<th class="num">归母净利润</th>', '<th class="num">ROE</th>', '<th class="num">分红</th>', '<th class="num">期末净资产 BV</th>', '<th class="num">剩余收益 RI</th>', '<th class="num">折现 PV(RI)</th>'])
            f_rows: List[str] = []
            for p in f_projs:
                yr = p.get("year", "")
                yr_lbl = f"{yr}E(t=0)" if p.get("disc_t") == 0 else f"{yr}E"
                tds = [f"<td><b>{esc_plain(yr_lbl)}</b></td>"]
                if has_bu:
                    for fk, alt_k in (("net_interest_income", "nii"), ("revenue", None), ("ppop", None), ("provision_expense", "provision")):
                        raw_fv = p.get(fk)
                        if raw_fv is None and alt_k:
                            raw_fv = p.get(alt_k)
                        fv = _sfloat(raw_fv)
                        tds.append(f'<td class="num">{(f"{fv:,.1f}" if fv is not None else "—")}</td>')
                else:
                    obv = _sfloat(p.get("opening_bv"))
                    tds.append(f'<td class="num">{(f"{obv:,.1f}" if obv is not None else "—")}</td>')
                ni_v = _sfloat(p.get("attributable_net_income"))
                roe_v = _sfloat(p.get("roe"))
                div_v = _sfloat(p.get("dividends", p.get("dividend")))
                cbv = _sfloat(p.get("closing_bv"))
                ri_v = _sfloat(p.get("ri", p.get("ufcf")))
                pv_ri = _sfloat(p.get("pv_ri", p.get("pv_ufcf")))
                tds.append(f'<td class="num"><b>{(f"{ni_v:,.1f}" if ni_v is not None else "—")}</b></td>')
                tds.append(f'<td class="num">{(f"{roe_v * 100:.2f}%" if roe_v is not None else "—")}</td>')
                tds.append(f'<td class="num">{(f"{div_v:,.1f}" if div_v is not None else "—")}</td>')
                tds.append(f'<td class="num">{(f"{cbv:,.1f}" if cbv is not None else "—")}</td>')
                tds.append(f'<td class="num">{(f"{ri_v:,.1f}" if ri_v is not None else "—")}</td>')
                tds.append(f'<td class="num">{(f"{pv_ri:,.1f}" if pv_ri is not None else "—")}</td>')
                f_rows.append("<tr>" + "".join(tds) + "</tr>")
            fm = M.get("financials_model") or {}
            rat_txt = fm.get("rationale") or ""
            rat_p = f'<p class="note" style="padding:8px 14px;margin:0;border-top:1px solid var(--line)"><b>核心假设依据：</b>{esc_plain(rat_txt)}</p>' if rat_txt else ""
            overview_blocks.append(
                '<div class="tblwrap">'
                f'<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
                f'金融核心驱动、权益滚动与剩余收益预测（单位：{esc_plain(unit)}）</div>'
                f'<div class="scroll-x"><table><thead><tr>{"".join(ths)}</tr></thead><tbody>'
                + "".join(f_rows) + f"</tbody></table></div>{rat_p}</div>"
            )
        cb = _render_consensus_block(cons, ytd, unit)
        if cb:
            overview_blocks.append(cb)

        tabs_ri: List[str] = ['<button type="button" class="dd-tab is-active" data-tab="ri-ov">业务总览</button>']
        panes_ri: List[str] = [f'<div class="dd-pane is-active" data-pane="ri-ov">{"".join(overview_blocks)}</div>']
        fm_cfg = M.get("financials_model") or {}
        if isinstance(fm_cfg.get("deep_dive"), dict) and fm_cfg.get("deep_dive"):
            dd_h = _build_single_segment_deep_dive_html(
                M, R,
                {"name": fm_cfg.get("sub_sector", "金融核心业务"), "deep_dive": fm_cfg["deep_dive"]},
                {}, unit,
            )
            tabs_ri.append('<button type="button" class="dd-tab" data-tab="ri-dd">行业/同业深拆</button>')
            panes_ri.append(f'<div class="dd-pane" data-pane="ri-dd">{dd_h}</div>')
        for idx_sec, sec in enumerate(fm_cfg.get("sectors") or []):
            if isinstance(sec, dict) and isinstance(sec.get("deep_dive"), dict) and sec.get("deep_dive"):
                s_nm = str(sec.get("name") or f"板块{idx_sec + 1}")
                dd_s = _build_single_segment_deep_dive_html(
                    M, R,
                    {"name": s_nm, "deep_dive": sec["deep_dive"]},
                    {}, unit,
                )
                tid = f"ri-sec-{idx_sec}"
                tabs_ri.append(f'<button type="button" class="dd-tab" data-tab="{tid}">{esc_plain(s_nm[:10])}</button>')
                panes_ri.append(f'<div class="dd-pane" data-pane="{tid}">{dd_s}</div>')
        bk_ri = _render_broker_forecasts_html(M, p_ccy)
        if bk_ri:
            tabs_ri.append('<button type="button" class="dd-tab" data-tab="ri-bk">卖方预期</button>')
            panes_ri.append(f'<div class="dd-pane" data-pane="ri-bk">{bk_ri}</div>')
        if len(tabs_ri) == 1:
            return "\n".join(overview_blocks)
        return (
            '<div class="biz-panel-wrap">'
            '<div class="biz-panel-head"><span class="biz-panel-title">金融驱动与业务深拆（点击标签切换）</span>'
            f'<div class="dd-tabs">{"".join(tabs_ri)}</div></div>'
            f'{"".join(panes_ri)}</div>'
        )

    # ---- 分支 B：创新药研发管线（rnpv）—— 紧凑单容器标签切换 ----
    if vm == "rnpv":
        rn = R.get("rnpv") or {}
        pipes = rn.get("pipelines_summary") or []
        m_pipes = (M.get("rnpv_model") or {}).get("pipelines") or []
        mp_map = {p.get("name"): p for p in m_pipes if isinstance(p, dict)}
        tabs_r = ['<button type="button" class="dd-tab active" data-dd-tab="overview" onclick="__ddFilter(\'pipe\',\'overview\',this)">管线概览</button>']
        panes_r: List[str] = []

        ov_parts_r: List[str] = []
        if pipes:
            p_rows: List[str] = []
            for idx, pp in enumerate(pipes):
                nm = pp.get("name", f"管线{idx + 1}")
                mp = mp_map.get(nm) or (m_pipes[idx] if idx < len(m_pipes) else {})
                has_dd = isinstance(mp.get("deep_dive"), dict) and bool(mp.get("deep_dive"))
                nm_cell = (
                    f'<button type="button" class="dd-link" onclick="__ddFilter(\'pipe\',\'pipe-{idx}\')">{esc_plain(nm)}</button>'
                    if has_dd else f"<b>{esc_plain(nm)}</b>"
                )
                pos_v = _sfloat(pp.get("pos", mp.get("pos")))
                pk_adj = _sfloat(pp.get("risk_adj_peak_sales"))
                rnpv_v = _sfloat(pp.get("pipeline_rnpv", pp.get("rnpv")))
                ly = pp.get("launch_year", mp.get("launch_year", "—"))
                py = pp.get("peak_year", mp.get("peak_year", "—"))
                loey = pp.get("loe_year", mp.get("loe_year", "—"))
                rat = mp.get("rationale") or pp.get("rationale") or "—"
                sids = mp.get("source_ids") or ([mp["source_id"]] if mp.get("source_id") else [])
                sid_html = " " + "".join(f"<code>{esc_plain(x)}</code> " for x in sids) if sids else ""
                p_rows.append(
                    f"<tr><td>{nm_cell}</td>"
                    f"<td>{esc_plain(pp.get('indication', mp.get('indication', '—')))}</td>"
                    f"<td><span class=\"badge b-info\">{esc_plain(pp.get('stage', mp.get('stage', '—')))}</span></td>"
                    f"<td class=\"num\">{(f'{pos_v * 100:.1f}%' if pos_v is not None else '—')}</td>"
                    f"<td class=\"num\">{esc_plain(ly)} / {esc_plain(py)} / {esc_plain(loey)}</td>"
                    f"<td class=\"num\">{(f'{pk_adj:,.1f}' if pk_adj is not None else '—')}</td>"
                    f"<td class=\"num\"><b>{(f'{rnpv_v:,.1f}' if rnpv_v is not None else '—')}</b></td>"
                    f"<td>{esc_plain(rat)}{sid_html}</td></tr>"
                )
            ov_parts_r.append(
                '<div class="scroll-x"><table><thead><tr>'
                '<th>管线名称</th><th>适应症</th><th>临床分期</th><th class="num">PoS</th>'
                '<th class="num">上市 / 峰值 / LOE</th><th class="num">风险调整峰值销售</th>'
                '<th class="num">管线 rNPV</th><th>逻辑依据与来源</th></tr></thead><tbody>'
                + "".join(p_rows) + "</tbody></table></div>"
            )
        tot_rnpv = _sfloat(rn.get("total_pipeline_rnpv"), 0.0) or 0.0
        pv_ex = _sfloat(rn.get("pv_existing"), 0.0) or 0.0
        pv_oh = _sfloat(rn.get("pv_overhead"), 0.0) or 0.0
        nd = _sfloat(R.get("net_debt"), 0.0) or 0.0
        mino = _sfloat(R.get("minority"), 0.0) or 0.0
        eq1 = _sfloat((base.get("pgm") or {}).get("equity_value"))
        vps1 = _sfloat((base.get("pgm") or {}).get("value_per_share"))
        ov_parts_r.append(
            '<div class="dd-sotp-imp">'
            f'<div><div class="lab">管线 rNPV 合计</div><div class="val">{tot_rnpv:,.1f}</div></div>'
            f'<div><div class="lab">既有商业化现值</div><div class="val">{pv_ex:,.1f}</div></div>'
            f'<div><div class="lab">总部费用与净负债/少数</div><div class="val">{-(pv_oh + nd + mino):,.1f}</div></div>'
            f'<div><div class="lab">基准归母每股 ({esc_plain(p_ccy)})</div><div class="val acc">{(f"{vps1:.2f}" if vps1 is not None else "—")}</div></div>'
            '</div>'
        )
        panes_r.append(f'<div class="dd-pane" data-dd-id="overview">{"".join(ov_parts_r)}</div>')

        for idx, pcfg in enumerate(m_pipes):
            dd = pcfg.get("deep_dive")
            if not isinstance(dd, dict) or not dd:
                continue
            pr = pipes[idx] if idx < len(pipes) else {}
            pname = str(pcfg.get("name") or f"管线{idx + 1}")
            tab_lbl = str(dd.get("tab_name") or pname[:12])
            dd_id = f"pipe-{idx}"
            tabs_r.append(f'<button type="button" class="dd-tab" data-dd-tab="{dd_id}" onclick="__ddFilter(\'pipe\',\'{dd_id}\',this)">{esc_plain(tab_lbl)}</button>')
            pos_v = _sfloat(pr.get("pos", pcfg.get("pos")), 0.0) or 0.0
            rnpv_v = _sfloat(pr.get("rnpv", pr.get("pipeline_rnpv")), 0.0) or 0.0
            pparts = [
                f'<div class="dd-head"><h3>{esc_plain(pname)} <span class="badge b-info">{esc_plain(pr.get("stage", pcfg.get("stage", "")))}</span></h3>'
                f'<div class="dd-metrics"><span>适应症 <b>{esc_plain(pr.get("indication", pcfg.get("indication", "—")))}</b></span>'
                f'<span>PoS <b>{pos_v * 100:.0f}%</b></span><span>rNPV <b>{rnpv_v:,.1f} {esc_plain(unit)}</b></span></div></div>'
            ]
            essence = str(dd.get("business_essence") or pcfg.get("rationale") or "").strip()
            if essence:
                pparts.append(f'<div class="dd-essence"><b>临床价值与商业本质：</b>{esc_plain(essence)}</div>')
            for field, ttl in (
                ("core_judgments", "核心判断与差异化优势"),
                ("epidemiology_steps", "流行病学目标患者漏斗拆解"),
                ("competitor_efficacy_table", "竞品头对头临床疗效与安全性对比"),
                ("management_guidance", "管理层指引与重要催化"),
                ("catalysts_and_risks", "关键催化日历与临床/监管风险"),
                ("regulatory_and_risks", "监管政策与临床风险"),
            ):
                h = _render_dict_list_table(dd.get(field), ttl)
                if h:
                    pparts.append(h)
            bd = dd.get("bd_deal_terms")
            if isinstance(bd, str) and bd.strip():
                pparts.append(f'<div class="dd-sub"><h4>BD 合作授权与里程碑条款</h4><p class="note">{esc_plain(bd)}</p></div>')
            elif isinstance(bd, dict) and bd:
                pparts.append(_render_dict_list_table([{"项目": k, "内容": v} for k, v in bd.items()], "BD 合作授权与里程碑条款"))
            panes_r.append(f'<div class="dd-pane dd-pane-pad dd-hidden" data-dd-id="{dd_id}">{"".join(pparts)}</div>')

        p_cat = rn.get("pipeline_catalog") or []
        if p_cat:
            tabs_r.append('<button type="button" class="dd-tab" data-dd-tab="catalog" onclick="__ddFilter(\'pipe\',\'catalog\',this)">全管线清单</button>')
            c_rows = []
            for it in p_cat[:30]:
                if not isinstance(it, dict):
                    continue
                c_rows.append(
                    f"<tr><td><b>{esc_plain(it.get('name', ''))}</b></td>"
                    f"<td>{esc_plain(it.get('target') or it.get('modality', ''))}</td>"
                    f"<td>{esc_plain(it.get('indication', ''))}</td>"
                    f"<td>{esc_plain(it.get('stage', ''))}</td>"
                    f"<td>{esc_plain(it.get('rights') or it.get('partner', ''))}</td>"
                    f"<td>{'是' if it.get('in_rnpv_model', True) else '跟踪'}</td></tr>"
                )
            panes_r.append(
                f'<div class="dd-pane dd-pane-pad dd-hidden" data-dd-id="catalog">'
                f'<h4 style="margin:0 0 8px">全管线资产清单（共 {len(p_cat)} 项）</h4>'
                '<div class="scroll-x"><table><thead><tr>'
                '<th>药物</th><th>靶点/平台</th><th>适应症</th><th>阶段</th><th>权益/合作</th><th>入模</th>'
                f'</tr></thead><tbody>{"".join(c_rows)}</tbody></table></div></div>'
            )

        bk_h = _render_broker_forecasts_html(M, p_ccy)
        if bk_h:
            tabs_r.append('<button type="button" class="dd-tab" data-dd-tab="brokers" onclick="__ddFilter(\'pipe\',\'brokers\',this)">卖方预期</button>')
            panes_r.append(f'<div class="dd-pane dd-pane-pad dd-hidden" data-dd-id="brokers">{bk_h}</div>')

        return (
            '<div class="tblwrap biz-panel-wrap" data-dd-group="pipe">'
            '<div class="biz-panel-head">'
            f'<div class="biz-panel-title">研发管线商业化拆解与核心假设依据（单位：{esc_plain(unit)}）</div>'
            f'<div class="dd-tabs">{"".join(tabs_r)}</div></div>'
            f'{"".join(panes_r)}</div>'
        )

    # ---- 分支 C：综合集团 / 地产开发（sotp） ----
    if vm == "sotp":
        so = R.get("sotp") or {}
        parts = so.get("parts_summary") or []
        blocks = []
        gav = _sfloat(so.get("gross_asset_value"), 0.0) or 0.0
        if parts:
            m_parts = (M.get("sotp_model") or {}).get("parts") or []
            mp_map = {p.get("name"): p for p in m_parts if isinstance(p, dict)}
            s_rows: List[str] = []
            for idx, pt in enumerate(parts):
                nm = pt.get("name", f"分部{idx + 1}")
                mp = mp_map.get(nm) or (m_parts[idx] if idx < len(m_parts) else {})
                mth = pt.get("method", mp.get("method", "—"))
                mth_lbl = SOTP_METHOD_LABELS.get(mth, mth)
                vb = str(pt.get("value_basis") or mp.get("value_basis") or "").lower()
                vb_lbl = VALUE_BASIS_LABELS.get(vb, "")
                vb_tag = f' <span class="badge b-warn" style="font-weight:500">{esc_plain(vb_lbl)}</span>' if vb_lbl else ""
                gv = _sfloat(pt.get("gross_val", pt.get("gross_value")))
                pnd = _sfloat(pt.get("part_net_debt"), 0.0) or 0.0
                pnd_s = f"{pnd:,.1f}" if (vb in ("", "enterprise")) else "—（不扣债）"
                stk = _sfloat(pt.get("equity_stake", mp.get("equity_stake")), 1.0) or 1.0
                stk_s = "直算归母" if vb == "attributable_equity" else f"{stk * 100:.1f}%"
                av = _sfloat(pt.get("attributable_val", pt.get("attributable_value")))
                wt_s = f"{(av / gav * 100.0):.1f}%" if (av is not None and abs(gav) > 1e-9) else "—"
                rat = mp.get("rationale") or pt.get("rationale") or "—"
                sids = mp.get("source_ids") or ([mp["source_id"]] if mp.get("source_id") else [])
                sid_html = " " + "".join(f"<code>{esc_plain(x)}</code> " for x in sids) if sids else ""
                s_rows.append(
                    f"<tr><td><b>{esc_plain(nm)}</b></td>"
                    f"<td><span class=\"badge b-info\">{esc_plain(mth_lbl)}</span>{vb_tag}</td>"
                    f"<td class=\"num\">{(f'{gv:,.1f}' if gv is not None else '—')}</td>"
                    f"<td class=\"num\">{pnd_s}</td>"
                    f"<td class=\"num\">{stk_s}</td>"
                    f"<td class=\"num\"><b>{(f'{av:,.1f}' if av is not None else '—')}</b></td>"
                    f"<td class=\"num\">{wt_s}</td>"
                    f"<td>{esc_plain(rat)}{sid_html}</td></tr>"
                )
            blocks.append(
                '<div class="tblwrap" style="margin-top:18px">'
                f'<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
                f'分部 SOTP / RNAV 拆解明细（单位：{esc_plain(unit)}）</div>'
                '<div class="scroll-x"><table><thead><tr>'
                '<th>业务 / 资产分部</th><th>估值方法</th><th class="num">分部毛估值</th>'
                '<th class="num">分部净负债</th><th class="num">权益比例</th>'
                '<th class="num">归母估值</th><th class="num">占比</th><th>逻辑依据与来源</th></tr></thead><tbody>'
                + "".join(s_rows) + "</tbody></table></div></div>"
            )
        hq_pv = _sfloat(so.get("hq_pv"), 0.0) or 0.0
        g_nd = _sfloat(so.get("group_net_debt"), 0.0) or 0.0
        t_min = _sfloat(so.get("top_level_minority"), 0.0) or 0.0
        pre_nav = _sfloat(so.get("pre_discount_nav"), 0.0) or 0.0
        h_disc = _sfloat(so.get("holding_discount"), 0.0) or 0.0
        eq1 = _sfloat((base.get("pgm") or {}).get("equity_value"))
        vps1 = _sfloat((base.get("pgm") or {}).get("value_per_share"))
        blocks.append(
            '<div class="tblwrap" style="margin-top:18px">'
            f'<div style="padding:10px 14px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line)">'
            f'集团 SOTP / RNAV 估值桥接（单位：{esc_plain(unit)}）</div>'
            '<div class="scroll-x"><table><thead><tr><th>桥接项</th><th class="num">金额</th><th>口径说明</th></tr></thead><tbody>'
            f'<tr><td><b>分部归母估值合计（GAV）</b></td><td class="num">{gav:,.1f}</td><td>{len(parts)} 个独立业务/资产分部归母价值加总</td></tr>'
            f'<tr><td>减：总部费用资本化现值</td><td class="num">{-hq_pv:,.1f}</td><td>集团总部未分配管理费现值</td></tr>'
            f'<tr><td>减：集团层面净负债</td><td class="num">{-g_nd:,.1f}</td><td>仅扣母公司/未分配净负债，防止与分部净负债重复扣除</td></tr>'
            f'<tr><td>减：顶层少数股东权益</td><td class="num">{-t_min:,.1f}</td><td>集团合并层少数股东权益调整</td></tr>'
            f'<tr style="background:#F7F8FA"><td><b>折前归母 NAV</b></td><td class="num"><b>{pre_nav:,.1f}</b></td><td>未计控股折价前归母净资产价值</td></tr>'
            f'<tr style="background:#EDF3F9"><td><b>基准折后归母股权价值（折价 {h_disc * 100:.1f}%）</b></td><td class="num"><b>{(f"{eq1:,.1f}" if eq1 is not None else "—")}</b></td>'
            f'<td><b>每股 {(f"{vps1:.2f} {esc_plain(p_ccy)}" if vps1 is not None else "—")}</b></td></tr>'
            '</tbody></table></div></div>'
        )
        cb = _render_consensus_block(cons, ytd, unit)
        if cb:
            blocks.append(cb)
        # E8: SOTP 单容器标签切换（资产总览 + 逐分部 deep_dive + 卖方预期）
        m_parts_all = (M.get("sotp_model") or {}).get("parts") or []
        tabs_s: List[str] = ['<button type="button" class="dd-tab is-active" data-tab="sotp-ov">资产总览与桥接</button>']
        panes_s: List[str] = [f'<div class="dd-pane is-active" data-pane="sotp-ov">{"".join(blocks)}</div>']
        for idx_p, mp in enumerate(m_parts_all):
            if isinstance(mp, dict) and isinstance(mp.get("deep_dive"), dict) and mp.get("deep_dive"):
                pnm = str(mp.get("name") or f"分部{idx_p + 1}")
                dd_p = _build_single_segment_deep_dive_html(
                    M, R,
                    {"name": pnm, "deep_dive": mp["deep_dive"]},
                    {}, unit,
                )
                tid = f"sotp-p-{idx_p}"
                tabs_s.append(f'<button type="button" class="dd-tab" data-tab="{tid}">{esc_plain(pnm[:10])}</button>')
                panes_s.append(f'<div class="dd-pane" data-pane="{tid}">{dd_p}</div>')
        bk_s = _render_broker_forecasts_html(M, p_ccy)
        if bk_s:
            tabs_s.append('<button type="button" class="dd-tab" data-tab="sotp-bk">卖方预期</button>')
            panes_s.append(f'<div class="dd-pane" data-pane="sotp-bk">{bk_s}</div>')
        if len(tabs_s) == 1:
            return "\n".join(blocks)
        return (
            '<div class="biz-panel-wrap">'
            '<div class="biz-panel-head"><span class="biz-panel-title">分部 SOTP/RNAV 拆解与深拆（点击标签切换）</span>'
            f'<div class="dd-tabs">{"".join(tabs_s)}</div></div>'
            f'{"".join(panes_s)}</div>'
        )

    # ---- 分支 D：标准 DCF —— 单容器紧凑标签切换（默认仅展开「业务概览」，移除冗余多年预测大表） ----
    seg_projs = base.get("segment_projections")
    sotp_cc_h = _render_sotp_cross_check_html(M, R, unit, p_ccy)
    def_h = _render_industry_definitions_html(M)
    bk_h = _render_broker_forecasts_html(M, p_ccy)
    ytd_note = _render_ytd_note(ytd)

    if not seg_projs and not sotp_cc_h and not def_h and not bk_h:
        return ""

    f_years = R.get("forecast_years") or [p["year"] for p in projs]
    y_first = f_years[0] if f_years else ""
    y_last = f_years[-1] if f_years else ""

    seg_attr = base.get("segment_value_attribution") or []
    attr_map = {str(sa.get("name", "")): _sfloat(sa.get("ev_share_pct")) for sa in seg_attr if isinstance(sa, dict)}

    tabs: List[str] = ['<button type="button" class="dd-tab active" data-dd-tab="overview" onclick="__ddFilter(\'biz\',\'overview\',this)">业务概览</button>']
    panes: List[str] = []

    m_segs = M.get("segments") or []
    m_by_name = {s.get("name"): s for s in m_segs if isinstance(s, dict)}
    ov_rows: List[str] = []
    seg_detail_panes: List[str] = []
    for idx, sp in enumerate(seg_projs or []):
        nm = sp.get("name", f"分部{idx + 1}")
        ms = m_by_name.get(nm) or (m_segs[idx] if idx < len(m_segs) else {})
        dd_body = _build_single_segment_deep_dive_html(M, R, ms, sp, unit)
        has_dd = bool(dd_body)
        if has_dd:
            tab_lbl = str((ms.get("deep_dive") or {}).get("tab_name") or nm)
            dd_id = f"seg-{idx}"
            tabs.append(f'<button type="button" class="dd-tab" data-dd-tab="{dd_id}" onclick="__ddFilter(\'biz\',\'{dd_id}\',this)">{esc_plain(tab_lbl)}</button>')
            seg_detail_panes.append(f'<div class="dd-pane dd-pane-pad dd-hidden" data-dd-id="{dd_id}">{dd_body}</div>')
            nm_html = f'<button type="button" class="dd-link" onclick="__ddFilter(\'biz\',\'{dd_id}\')">{esc_plain(nm)} ›</button>'
        else:
            nm_html = f"<b>{esc_plain(nm)}</b>"

        ev_pct = attr_map.get(str(nm))
        if ev_pct is not None:
            nm_html += f'<div class="dd-ev-sub">EV 贡献 {ev_pct:.1f}%</div>'

        dtype = sp.get("driver_type", ms.get("driver_type", "growth"))
        d_lbl = DRIVER_LABELS.get(dtype, dtype)
        d_cls = "b-info" if dtype != "growth" else "b-warn"
        base_r = float(sp.get("base_revenue", ms.get("base_revenue", 0.0)))
        revs = sp.get("revenues") or []
        r_first = float(revs[0]) if revs else 0.0
        r_last = float(revs[-1]) if revs else 0.0
        n_span = max(1, len(revs) - 1) if (f_years and int(f_years[0]) == int(M.get("base_year", 0))) else max(1, len(revs))
        ref_r = r_first if (f_years and int(f_years[0]) == int(M.get("base_year", 0))) else base_r
        cagr_str = f"{((r_last / ref_r) ** (1.0 / n_span) - 1.0) * 100.0:+.1f}%" if (ref_r > 0 and r_last > 0) else "—"
        gms = sp.get("gross_margins")
        gm_str = f"{gms[-1] * 100.0:.1f}%" if (gms and gms[-1] is not None) else "—"
        rat = ms.get("rationale") or ms.get("note") or ms.get("basis") or "—"
        sids = ms.get("source_ids") or ([ms["source_id"]] if ms.get("source_id") else [])
        sid_html = " " + "".join(f"<code>{esc_plain(x)}</code> " for x in sids) if sids else ""
        ov_rows.append(
            f"<tr><td>{nm_html}</td>"
            f"<td><span class=\"badge {d_cls}\">{esc_plain(d_lbl)}</span></td>"
            f"<td class=\"num\">{base_r:,.1f}</td>"
            f"<td class=\"num\">{r_first:,.1f} → {r_last:,.1f}</td>"
            f"<td class=\"num\">{cagr_str}</td>"
            f"<td class=\"num\">{gm_str}</td>"
            f"<td>{esc_plain(rat)}{sid_html}</td></tr>"
        )

    ov_hint = (
        '<p class="note" style="padding:8px 14px;margin:0;border-top:1px solid var(--line)">'
        '点击上方分部按钮或表格内分部名称可就地展开商业本质、季度跟踪、子业务流、行业定价与竞品对标；完整多年预测明细见配套 DCF Excel 工作簿。'
        '</p>'
        if seg_detail_panes else ""
    )
    ov_html = (
        '<div class="scroll-x"><table><thead><tr>'
        '<th style="width:16%">业务分部</th><th style="width:13%">驱动模式</th>'
        '<th class="num" style="width:10%">基期营收</th>'
        f'<th class="num" style="width:16%">{y_first}E → {y_last}E</th>'
        '<th class="num" style="width:8%">CAGR</th>'
        '<th class="num" style="width:8%">终年毛利率</th>'
        '<th>逻辑依据与来源</th></tr></thead><tbody>'
        + "".join(ov_rows)
        + f"</tbody></table></div>{ov_hint}"
    ) if ov_rows else '<div class="dd-pane-pad"><p class="note">暂无分部数据，请查看配套 DCF Excel 工作簿。</p></div>'
    panes.append(f'<div class="dd-pane" data-dd-id="overview">{ov_html}</div>')
    panes.extend(seg_detail_panes)

    if sotp_cc_h:
        tabs.append('<button type="button" class="dd-tab" data-dd-tab="sotp" onclick="__ddFilter(\'biz\',\'sotp\',this)">SOTP交叉验证</button>')
        panes.append(f'<div class="dd-pane dd-pane-pad dd-hidden" data-dd-id="sotp">{sotp_cc_h.replace("margin-top:18px", "margin-top:0")}</div>')

    cons_tab_h = _render_consensus_block(cons, ytd, unit)
    if def_h or cons_tab_h or bk_h or ytd_note:
        meta_inner = "".join(
            x for x in (
                def_h.replace("margin-top:14px", "margin-top:0") if def_h else "",
                cons_tab_h.replace("margin-top:18px", "margin-top:14px") if cons_tab_h else ytd_note,
                bk_h.replace("margin-top:16px", "margin-top:14px") if bk_h else "",
            ) if x
        )
        tabs.append('<button type="button" class="dd-tab" data-dd-tab="meta" onclick="__ddFilter(\'biz\',\'meta\',this)">口径与卖方预期</button>')
        panes.append(f'<div class="dd-pane dd-pane-pad dd-hidden" data-dd-id="meta">{meta_inner}</div>')

    return (
        '<div class="tblwrap biz-panel-wrap" data-dd-group="biz">'
        '<div class="biz-panel-head">'
        f'<div class="biz-panel-title">分部业务驱动拆解与核心假设依据（单位：{esc_plain(unit)}）</div>'
        f'<div class="dd-tabs">{"".join(tabs)}</div></div>'
        f'{"".join(panes)}</div>'
    )


def _level_badge_cls(lvl: Any) -> str:
    s = str(lvl or "").lower()
    if s in ("ok", "pass", "green"):
        return "b-ok"
    if s in ("danger", "no", "fail", "red"):
        return "b-no"
    return "b-warn"


def _build_reverse_dcf_card_html(
    M: Dict[str, Any],
    R: Dict[str, Any],
    C: Dict[str, Any],
    rev_dcf: Dict[str, Any],
    unit: str,
    p_ccy: str,
) -> str:
    """将 reverse_dcf_brief.json / reverse_dcf_result.json 渲染为业务视角简明卡片。"""
    if rev_dcf.get("skipped") or str(rev_dcf.get("model_type") or "").lower() == "skipped":
        return ""
    brief = rev_dcf.get("brief_summary") or {}
    bridge = rev_dcf.get("bridge") or {}
    ac = rev_dcf.get("asset_floor_and_cashflow") or {}
    floors = brief.get("floors_per_share") or ac.get("floors_per_share") or {}
    risk_lvl = brief.get("cashflow_risk_level") or ac.get("overall_risk_level") or "warn"
    risk_lbl = brief.get("cashflow_risk_label") or ac.get("overall_risk_label") or "待核验"
    risk_cls = _level_badge_cls(risk_lvl)

    m_ev = _sfloat(brief.get("market_ev", bridge.get("market_ev")))
    wacc_u = _sfloat(brief.get("wacc", bridge.get("wacc")))
    tg_u = _sfloat(brief.get("terminal_growth", (rev_dcf.get("meta") or {}).get("terminal_growth_meta", {}).get("terminal_growth")))
    imp_cagr_pct = _sfloat(brief.get("implied_5y_cagr_pct"))
    base_cagr_pct = _sfloat(brief.get("baseline_5y_cagr_pct"))
    mp = brief.get("margin_pressure") or (rev_dcf.get("segment_reverse") or {}).get("margin_pressure_analysis") or {}
    m_gap = _sfloat(mp.get("overall_ebit_margin_gap_pct")) if isinstance(mp, dict) else None
    seg_nm = mp.get("segment_name") if isinstance(mp, dict) else None
    seg_gap = _sfloat(mp.get("if_absorbed_by_largest_seg_pct")) if isinstance(mp, dict) else None

    pnc_ps = _sfloat(floors.get("pure_net_cash_ps"))
    pnc_pct = _sfloat(floors.get("pure_net_cash_pct_of_price"))
    liq_ps = _sfloat(floors.get("liquidation_floor_ps"))
    bvps = _sfloat(floors.get("bvps"))
    csd = brief.get("cash_to_short_debt", ac.get("cash_to_short_debt"))
    csd_s = f"现金短债比 {float(csd):.2f}x" if _sfloat(csd) is not None else "无短债压力"

    # 业务大白话结论条
    plain = str(
        C.get("reverse_dcf_summary")
        or (M.get("variant_perception") or {}).get("market_implied_summary")
        or brief.get("auto_plain_summary")
        or ""
    ).strip()
    lead_html = f'<div class="lead" style="margin:10px 0 0">{esc_plain(plain)}</div>' if plain else ""

    cagr_val_s = f"{imp_cagr_pct:+.1f}%" if imp_cagr_pct is not None else "超区间/极度悲观"
    cagr_sub_s = f"基准 {base_cagr_pct:+.1f}%" if base_cagr_pct is not None else ""
    if m_gap is not None:
        mp_val_s = f"{m_gap:+.1f}pct"
        mp_sub_s = f"主分部承担 {seg_gap:+.1f}pct" if (seg_gap is not None and seg_nm) else "整体稳态 EBIT 率差"
    else:
        mp_val_s = "—"
        mp_sub_s = "主业隐含近零或超求解域"

    floor_val_s = f"{pnc_ps:,.2f} {esc_plain(p_ccy)}" if pnc_ps is not None else "—"
    floor_subs: List[str] = []
    if pnc_pct is not None:
        floor_subs.append(f"占现价 {pnc_pct:.1f}%")
    if liq_ps is not None:
        floor_subs.append(f"清算底 {liq_ps:.2f}")
    if bvps is not None:
        floor_subs.append(f"BVPS {bvps:.2f}")
    floor_sub_s = "｜".join(floor_subs) if floor_subs else ""

    w_tg_sub = ""
    if wacc_u is not None and tg_u is not None:
        w_tg_sub = f"折现 {wacc_u*100:.1f}% / 永续 {tg_u*100:.1f}%"

    tiles = [
        f'<div class="strip-item"><div class="lab">现价隐含主业估值（{esc_plain(unit)}）</div><div class="val">{(f"{m_ev:,.1f}" if m_ev is not None else "—")}</div><div class="note">扣除净现金及少数股东后</div></div>',
        f'<div class="strip-item"><div class="lab">隐含 5Y 收入 CAGR</div><div class="val">{cagr_val_s}</div><div class="note">{esc_plain(cagr_sub_s)}{(" · " + esc_plain(w_tg_sub) if w_tg_sub else "")}</div></div>',
        f'<div class="strip-item"><div class="lab">价格战利润率压力</div><div class="val">{mp_val_s}</div><div class="note">{esc_plain(mp_sub_s)}</div></div>',
        f'<div class="strip-item"><div class="lab">纯净现金底价（三层底价）</div><div class="val">{floor_val_s}</div><div class="note">{esc_plain(floor_sub_s)}</div></div>',
        f'<div class="strip-item"><div class="lab">资金链排雷体检</div><div class="val" style="font-size:14px"><span class="badge {risk_cls}">{esc_plain(risk_lbl)}</span></div><div class="note">{esc_plain(csd_s)}</div></div>',
    ]

    # 左表：近 3 年分部预期对比 或 整体 P&L 对比
    n3 = rev_dcf.get("near3y_pnl_summary") or {}
    seg_rows_data = ((rev_dcf.get("segment_reverse") or {}).get("segments")) or []
    left_tbl = ""
    if seg_rows_data:
        s_trs: List[str] = []
        for s in seg_rows_data[:6]:
            sn = str(s.get("name") or "")
            shr = _sfloat(s.get("base_share_pct", s.get("base_revenue_share_pct", s.get("share_pct"))))
            b_g = _sfloat(s.get("baseline_5y_cagr", s.get("baseline_cagr")))
            i_g = _sfloat(s.get("implied_5y_cagr", s.get("implied_cagr")))
            if b_g is None and isinstance(s.get("baseline_growth_y1_y3"), list) and s["baseline_growth_y1_y3"]:
                b_rates = [float(x) for x in s["baseline_growth_y1_y3"][:3] if x is not None]
                b_out = _sfloat(s.get("baseline_outer_cagr"))
                if b_out is not None and len(b_rates) == 3:
                    prod = 1.0
                    for r_v in b_rates:
                        prod *= (1.0 + r_v)
                    prod *= (1.0 + b_out) ** 2
                    b_g = (prod ** (1.0 / 5.0) - 1.0) if prod > 0 else -1.0
                elif b_rates:
                    b_g = sum(b_rates) / len(b_rates)
            if i_g is None and isinstance(s.get("implied_growth_y1_y3"), list) and s["implied_growth_y1_y3"]:
                i_rates = [float(x) for x in s["implied_growth_y1_y3"][:3] if x is not None]
                i_out = _sfloat(s.get("implied_outer_cagr"), _sfloat(s.get("baseline_outer_cagr")))
                if i_out is not None and len(i_rates) == 3:
                    prod_i = 1.0
                    for r_v in i_rates:
                        prod_i *= (1.0 + r_v)
                    prod_i *= (1.0 + i_out) ** 2
                    i_g = (prod_i ** (1.0 / 5.0) - 1.0) if prod_i > 0 else -1.0
                elif i_rates:
                    prod_i = 1.0
                    for r_v in i_rates:
                        prod_i *= (1.0 + r_v)
                    i_g = (prod_i ** (1.0 / len(i_rates)) - 1.0) if prod_i > 0 else -1.0
            shr_s = f"{shr:.1f}%" if shr is not None else "—"
            bg_s = f"{b_g*100:+.1f}%" if b_g is not None else "—"
            ig_s = f"{i_g*100:+.1f}%" if i_g is not None else "超区间"
            s_trs.append(
                f"<tr><td><b>{esc_plain(sn)}</b></td><td class=\"num\">{shr_s}</td>"
                f"<td class=\"num\">{bg_s}</td><td class=\"num\"><b>{ig_s}</b></td></tr>"
            )
        left_tbl = (
            '<div class="tblwrap"><div style="padding:8px 12px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line);font-size:12px">'
            '分部增速预期对照（模型基准 vs 现价隐含）</div>'
            '<div class="scroll-x"><table style="font-size:12px"><thead><tr>'
            '<th>业务板块</th><th class="num">基期占比</th><th class="num">基准 5Y CAGR</th><th class="num">现价隐含</th>'
            f'</tr></thead><tbody>{"".join(s_trs)}</tbody></table></div></div>'
        )
    elif isinstance(n3, dict) and n3.get("years"):
        yrs = n3.get("years") or []
        bl = n3.get("baseline") or {}
        jt = n3.get("joint_implied") or {}
        pw = n3.get("pure_margin_implied") or {}
        def _fmt_arr(arr: Any) -> str:
            if not isinstance(arr, list) or not arr:
                return "—"
            return " / ".join(f"{float(x)*100:.1f}%" for x in arr[:3] if x is not None)
        lbl_yrs = " / ".join(str(y) for y in yrs[:3])
        left_tbl = (
            '<div class="tblwrap"><div style="padding:8px 12px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line);font-size:12px">'
            f'近 3 年整体经营假设对照（{esc_plain(lbl_yrs)}）</div>'
            '<div class="scroll-x"><table style="font-size:12px"><thead><tr>'
            '<th>剧本</th><th class="num">收入增速</th><th class="num">营业利润率</th>'
            '</tr></thead><tbody>'
            f'<tr><td><b>模型基准</b></td><td class="num">{_fmt_arr(bl.get("growth", bl.get("y1_y3_growth")))}</td><td class="num">{_fmt_arr(bl.get("ebit_margin", bl.get("y1_y3_ebit_margin")))}</td></tr>'
            f'<tr><td><b>量价联合隐含</b></td><td class="num">{_fmt_arr(jt.get("growth", jt.get("y1_y3_growth")))}</td><td class="num">{_fmt_arr(jt.get("ebit_margin", jt.get("y1_y3_ebit_margin")))}</td></tr>'
            f'<tr><td><b>纯价格战底线</b></td><td class="num">{_fmt_arr(bl.get("growth", bl.get("y1_y3_growth")))}</td><td class="num">{_fmt_arr(pw.get("ebit_margin", pw.get("y1_y3_ebit_margin")))}</td></tr>'
            '</tbody></table></div></div>'
        )

    # 右表：五维现金流与流动性排雷清单
    checks = ac.get("checks") or brief.get("cashflow_checks") or []
    right_tbl = ""
    if checks:
        c_trs: List[str] = []
        for ck in checks:
            c_cls = _level_badge_cls(ck.get("level"))
            c_trs.append(
                f"<tr><td>{esc_plain(ck.get('metric', ''))}</td>"
                f"<td class=\"num\">{esc_plain(ck.get('value', '—'))}</td>"
                f"<td><span class=\"badge {c_cls}\">{esc_plain(ck.get('status', ''))}</span></td></tr>"
            )
        right_tbl = (
            '<div class="tblwrap"><div style="padding:8px 12px;font-weight:600;background:#F7F8FA;border-bottom:1px solid var(--line);font-size:12px">'
            '五维现金流与流动性排雷体检</div>'
            '<div class="scroll-x"><table style="font-size:12px"><thead><tr>'
            '<th>排查维度</th><th class="num">读数</th><th>判定</th>'
            f'</tr></thead><tbody>{"".join(c_trs)}</tbody></table></div></div>'
        )

    mini_grid = f'<div class="dd-mini-grid">{left_tbl}{right_tbl}</div>' if (left_tbl or right_tbl) else ""

    # 折叠金融反推底层参数
    rev_imp = R.get("reverse_implied") or {}
    fin_fold = ""
    if isinstance(rev_imp, dict) and rev_imp:
        imp_ev = rev_imp.get("implied_ev")
        imp_tv_pv = rev_imp.get("implied_tv_pv")
        imp_wacc = rev_imp.get("implied_wacc")
        mod_wacc = rev_imp.get("model_wacc", R.get("wacc"))
        imp_em = rev_imp.get("implied_exit_multiple")
        mod_em = rev_imp.get("model_exit_multiple", M.get("exit_multiple"))
        imp_ufcf = rev_imp.get("implied_terminal_ufcf")
        mod_ufcf = rev_imp.get("model_terminal_ufcf")
        mod_em_s = f"{float(mod_em):.1f}x" if mod_em is not None else "—"
        mod_wacc_s = f"{float(mod_wacc) * 100:.2f}%" if mod_wacc is not None else "—"
        mod_ufcf_s = f"{float(mod_ufcf):,.1f}" if mod_ufcf is not None else "—"
        ftiles = [
            f'<div class="strip-item"><div class="lab">现价隐含 EV（{esc_plain(unit)}）</div><div class="val">{(f"{float(imp_ev):,.1f}" if imp_ev is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">隐含终值现值 PV(TV)</div><div class="val">{(f"{float(imp_tv_pv):,.1f}" if imp_tv_pv is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">现价隐含退出倍数（模型 {mod_em_s}）</div><div class="val">{(f"{float(imp_em):.1f}x" if imp_em is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">现价隐含 WACC（模型 {mod_wacc_s}）</div><div class="val">{(f"{float(imp_wacc) * 100:.2f}%" if imp_wacc is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">隐含终年 UFCF（模型 {mod_ufcf_s}）</div><div class="val">{(f"{float(imp_ufcf):,.1f}" if imp_ufcf is not None else "—")}</div></div>',
        ]
        fin_fold = (
            '<details class="fin-collapse">'
            '<summary>展开专业金融反推参数（与 DCF 模型对拍）</summary>'
            f'<div class="strip" style="margin-top:6px">{"".join(ftiles)}</div>'
            '</details>'
        )

    ss_chk = R.get("terminal_steady_state_check")
    ss_note = ""
    if isinstance(ss_chk, dict) and not ss_chk.get("pass", True) and ss_chk.get("notes"):
        ss_note = f'<p class="note" style="color:var(--warn)"><b>终值稳态核验提示：</b>{"；".join(esc_plain(x) for x in ss_chk["notes"])}</p>'

    return (
        '<div class="card" style="margin-top:18px">'
        '<div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between">'
        '<h3 style="margin:0">现价隐含市场预期拆解（Reverse DCF 简要版）</h3>'
        f'<span class="badge {risk_cls}">{esc_plain(risk_lbl)}</span>'
        '</div>'
        f'{lead_html}'
        f'<div class="strip">{"".join(tiles)}</div>'
        f'{mini_grid}{ss_note}{fin_fold}</div>'
    )


def _build_variant_perception_card_html(M: Dict[str, Any], R: Dict[str, Any]) -> str:
    vpc = R.get("variant_perception_check") or {}
    vp = M.get("variant_perception") or (vpc.get("data") if isinstance(vpc, dict) else None)
    triggered = bool(vpc.get("triggered")) if isinstance(vpc, dict) else False
    if not triggered and not (isinstance(vp, dict) and vp):
        return ""
    passed = bool(vpc.get("passed", vpc.get("pass", True))) if isinstance(vpc, dict) else True
    reasons = (vpc.get("trigger_reasons") or []) if isinstance(vpc, dict) else []
    missing = (vpc.get("missing_items") or []) if isinstance(vpc, dict) else []

    card_cls = "card vp-card" if passed else "card vp-card vp-warn"
    badge = (
        '<span class="badge b-ok">R8 PASS</span>'
        if passed
        else '<span class="badge b-warn">R8 待补齐</span>'
    )
    alert_h = ""
    if reasons:
        alert_h = (
            '<div class="alert-warn" style="margin-top:10px"><b>触发极端预期差检验：</b>'
            + "；".join(esc_plain(x) for x in reasons)
            + (f"<br><b>待补齐项：</b>{'；'.join(esc_plain(x) for x in missing)}" if missing else "")
            + "</div>"
        )

    hyp_h = ""
    if isinstance(vp, dict) and isinstance(vp.get("market_hypotheses"), list) and vp["market_hypotheses"]:
        pills = []
        for mh in vp["market_hypotheses"]:
            if not isinstance(mh, dict):
                continue
            mv = str(mh.get("my_view") or "")
            mv_lbl = {"agree": "认同", "partially_agree": "部分认同", "disagree": "不认同"}.get(mv, mv)
            b_c = "b-ok" if mv == "disagree" else ("b-warn" if mv == "partially_agree" else "b-info")
            pills.append(
                f'<span class="pill"><span class="badge {b_c}">{esc_plain(mv_lbl or "假设")}</span>'
                f'{esc_plain(mh.get("claim", ""))}</span>'
            )
        if pills:
            hyp_h = f'<div style="margin-top:10px"><div style="font-size:12px;font-weight:600;color:var(--ink2)">市场可能隐含的解释假设：</div><div class="pills">{"".join(pills)}</div></div>'

    dis_tbl = ""
    if isinstance(vp, dict) and isinstance(vp.get("key_disagreements"), list) and vp["key_disagreements"]:
        trs: List[str] = []
        for d in vp["key_disagreements"]:
            if not isinstance(d, dict):
                continue
            mine_s = d.get("mine", "")
            mkt_s = d.get("market_implied", "")
            pair_s = f"我方 {mine_s} vs 市场 {mkt_s}" if (mine_s != "" or mkt_s != "") else "—"
            sids = " ".join(f"<code>{esc_plain(x)}</code>" for x in (d.get("source_ids") or []))
            trs.append(
                f"<tr><td><b>{esc_plain(d.get('assumption', ''))}</b></td>"
                f"<td>{esc_plain(pair_s)}</td>"
                f"<td>{esc_plain(d.get('why_market_wrong', ''))} {sids}</td>"
                f"<td><div><b>证伪：</b>{esc_plain(d.get('falsifier', ''))}</div>"
                f"<div style=\"margin-top:3px;color:var(--ink2)\"><b>催化：</b>{esc_plain(d.get('catalyst', ''))} ({esc_plain(d.get('catalyst_date', ''))})</div></td></tr>"
            )
        if trs:
            dis_tbl = (
                '<div class="scroll-x" style="margin-top:12px"><table><thead><tr>'
                '<th style="width:20%">核心分歧假设</th><th style="width:16%">我方 vs 市场</th>'
                '<th>市场可能错在哪（含信源）</th><th style="width:28%">证伪红线与催化日期</th>'
                f'</tr></thead><tbody>{"".join(trs)}</tbody></table></div>'
            )

    return (
        f'<div class="{card_cls}" style="margin-top:18px">'
        '<div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;justify-content:space-between">'
        f'<h3 style="margin:0">核心预期差答辩（Variant Perception）</h3>{badge}</div>'
        f'{alert_h}{hyp_h}{dis_tbl}</div>'
    )


def build_dcf_v2_meta_html(
    M: Dict[str, Any],
    R: Dict[str, Any],
    C: Optional[Dict[str, Any]] = None,
    reverse_dcf: Optional[Dict[str, Any]] = None,
) -> str:
    vm = str(R.get("valuation_method") or M.get("valuation_method") or "dcf").lower()
    rev_imp = R.get("reverse_implied")
    rigor = R.get("rigor_check")
    fin = R.get("financials")
    rn = R.get("rnpv")
    so = R.get("sotp")
    if not rev_imp and not rigor and not fin and not rn and not so and not reverse_dcf:
        return ""

    rep_ccy = M.get("currency", "CNY")
    p_ccy = str(M.get("price_currency") or rep_ccy)
    unit = M.get("unit", f"百万{rep_ccy}")
    blocks: List[str] = []

    if vm == "residual_income" and isinstance(fin, dict):
        re_v = _sfloat(R.get("cost_of_equity_re", R.get("wacc")))
        wpb = _sfloat(fin.get("warranted_pb"))
        epb = _sfloat(fin.get("exit_pb"))
        pv_ri = _sfloat(fin.get("pv_explicit_ri"))
        pv_dv = _sfloat(fin.get("pv_explicit_div"))
        bvps = _sfloat(fin.get("bvps_current"))
        max_g = _sfloat(fin.get("max_sustainable_g"))
        prem_pb = _sfloat(fin.get("exit_pb_premium_vs_warranted_pct"))
        tiles = [
            f'<div class="strip-item"><div class="lab">股权成本 re</div><div class="val">{(f"{re_v * 100:.2f}%" if re_v is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">理论 Warranted P/B</div><div class="val">{(f"{wpb:.2f}x" if wpb is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">退出 P/B 假设</div><div class="val">{(f"{epb:.2f}x" if epb is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">显式期 PV(RI)（{esc_plain(unit)}）</div><div class="val">{(f"{pv_ri:,.1f}" if pv_ri is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">显式期 PV(Div)（{esc_plain(unit)}）</div><div class="val">{(f"{pv_dv:,.1f}" if pv_dv is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">期初 BVPS（{esc_plain(rep_ccy)}）</div><div class="val">{(f"{bvps:.2f}" if bvps is not None else "—")}</div></div>',
        ]
        if max_g is not None:
            g_ok = fin.get("sustainable_g_ok", True)
            g_cls = "" if g_ok else " up"
            tiles.append(f'<div class="strip-item"><div class="lab">可持续增长上限 g_max</div><div class="val{g_cls}">{max_g * 100:.2f}%</div></div>')
        if prem_pb is not None:
            tiles.append(f'<div class="strip-item"><div class="lab">退出 P/B 相对理论偏离</div><div class="val">{prem_pb:+.1f}%</div></div>')
        blocks.append(
            '<div class="card" style="margin-top:18px">'
            '<h3 style="margin-top:0">金融剩余收益核心校验（PB-ROE 与股权成本）</h3>'
            f'<div class="strip">{"".join(tiles)}</div></div>'
        )
    elif vm == "rnpv" and isinstance(rn, dict):
        w_v = _sfloat(R.get("wacc"))
        tot_rnpv = _sfloat(rn.get("total_pipeline_rnpv"))
        pk_s = _sfloat(rn.get("total_risk_adj_peak_sales"))
        pk_m = _sfloat(rn.get("peak_sales_multiple"))
        pv_oh = _sfloat(rn.get("pv_overhead"))
        rw = _sfloat(rn.get("cash_runway_years"))
        gap = _sfloat(rn.get("pre_launch_funding_gap"))
        h_yrs = rn.get("horizon_years")
        h_ext = rn.get("horizon_auto_extended")
        rw_s = f"{rw:.1f} 年" if rw is not None else "正向/充足"
        tiles = [
            f'<div class="strip-item"><div class="lab">折现率 WACC</div><div class="val">{(f"{w_v * 100:.2f}%" if w_v is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">管线 rNPV 合计（{esc_plain(unit)}）</div><div class="val">{(f"{tot_rnpv:,.1f}" if tot_rnpv is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">风险调整峰值销售</div><div class="val">{(f"{pk_s:,.1f}" if pk_s is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">峰值销售倍数（校验）</div><div class="val">{(f"{pk_m:.1f}x" if pk_m is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">总部费用现值</div><div class="val">{(f"{pv_oh:,.1f}" if pv_oh is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">逐年现金余额跑道</div><div class="val">{rw_s}</div></div>',
        ]
        if h_yrs is not None:
            tiles.append(f'<div class="strip-item"><div class="lab">全周期模拟年限</div><div class="val">{int(h_yrs)} 年{"（自动延展）" if h_ext else ""}</div></div>')
        if gap is not None and gap > 0:
            tiles.append(f'<div class="strip-item"><div class="lab">上市前资金缺口（{esc_plain(unit)}）</div><div class="val up">{gap:,.1f}</div></div>')
        blocks.append(
            '<div class="card" style="margin-top:18px">'
            '<h3 style="margin-top:0">创新药管线 rNPV 核心校验</h3>'
            f'<div class="strip">{"".join(tiles)}</div></div>'
        )
    elif vm == "sotp" and isinstance(so, dict):
        gav = _sfloat(so.get("gross_asset_value"))
        hq_pv = _sfloat(so.get("hq_pv"))
        pre_nav = _sfloat(so.get("pre_discount_nav"))
        hd = _sfloat(so.get("holding_discount"))
        shd = _sfloat(so.get("stress_holding_discount"))
        imp_hd = _sfloat(so.get("implied_holding_discount"))
        tiles = [
            f'<div class="strip-item"><div class="lab">分部归母总估值（{esc_plain(unit)}）</div><div class="val">{(f"{gav:,.1f}" if gav is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">总部费用现值</div><div class="val">{(f"{hq_pv:,.1f}" if hq_pv is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">折前归母 NAV</div><div class="val">{(f"{pre_nav:,.1f}" if pre_nav is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">基准控股折价</div><div class="val">{(f"{hd * 100:.1f}%" if hd is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">压力折价假设</div><div class="val">{(f"{shd * 100:.1f}%" if shd is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">现价隐含控股折价</div><div class="val">{(f"{imp_hd * 100:.1f}%" if imp_hd is not None else "—")}</div></div>',
        ]
        blocks.append(
            '<div class="card" style="margin-top:18px">'
            '<h3 style="margin-top:0">SOTP / RNAV 核心校验与现价隐含折价</h3>'
            f'<div class="strip">{"".join(tiles)}</div></div>'
        )
    elif reverse_dcf and isinstance(reverse_dcf, dict):
        blocks.append(_build_reverse_dcf_card_html(M, R, C or {}, reverse_dcf, unit, p_ccy))
    elif rev_imp and isinstance(rev_imp, dict):
        imp_ev = rev_imp.get("implied_ev")
        imp_tv_pv = rev_imp.get("implied_tv_pv")
        imp_wacc = rev_imp.get("implied_wacc")
        mod_wacc = rev_imp.get("model_wacc", R.get("wacc"))
        imp_em = rev_imp.get("implied_exit_multiple")
        mod_em = rev_imp.get("model_exit_multiple", M.get("exit_multiple"))
        imp_ufcf = rev_imp.get("implied_terminal_ufcf")
        mod_ufcf = rev_imp.get("model_terminal_ufcf")
        mod_em_s = f"{float(mod_em):.1f}x" if mod_em is not None else "—"
        mod_wacc_s = f"{float(mod_wacc) * 100:.2f}%" if mod_wacc is not None else "—"
        mod_ufcf_s = f"{float(mod_ufcf):,.1f}" if mod_ufcf is not None else "—"
        tiles = [
            f'<div class="strip-item"><div class="lab">现价隐含 EV（{esc_plain(unit)}）</div><div class="val">{(f"{float(imp_ev):,.1f}" if imp_ev is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">隐含终值现值 PV(TV)</div><div class="val">{(f"{float(imp_tv_pv):,.1f}" if imp_tv_pv is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">现价隐含退出倍数（模型 {mod_em_s}）</div><div class="val">{(f"{float(imp_em):.1f}x" if imp_em is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">现价隐含 WACC（模型 {mod_wacc_s}）</div><div class="val">{(f"{float(imp_wacc) * 100:.2f}%" if imp_wacc is not None else "—")}</div></div>',
            f'<div class="strip-item"><div class="lab">隐含终年 UFCF（模型 {mod_ufcf_s}）</div><div class="val">{(f"{float(imp_ufcf):,.1f}" if imp_ufcf is not None else "—")}</div></div>',
        ]
        ss_chk = R.get("terminal_steady_state_check")
        ss_note = ""
        if isinstance(ss_chk, dict) and not ss_chk.get("pass", True) and ss_chk.get("notes"):
            ss_note = f'<p class="note" style="color:var(--warn)"><b>终值稳态核验提示：</b>{"；".join(esc_plain(x) for x in ss_chk["notes"])}</p>'
        blocks.append(
            '<div class="card" style="margin-top:18px">'
            '<h3 style="margin-top:0">现价隐含预期校验（Reverse Implied）</h3>'
            f'<div class="strip">{"".join(tiles)}</div>{ss_note}'
            "</div>"
        )

    vp_card = _build_variant_perception_card_html(M, R)
    if vp_card:
        blocks.append(vp_card)

    # v3.5.2: L0 建模扎实度自检 & 研究信息源深度卡片已迁至页面最底部折叠按钮（build_diagnostics_drawer_html）
    # E7: 若第四节已渲染 SOTP 交叉验证 Tab（vm == "dcf" 且 sotp_cross_check 存在），不再在第五节重复渲染
    scc = R.get("sotp_cross_check")
    if vm != "dcf" and isinstance(scc, dict) and scc.get("parts"):
        p_ccy = str(M.get("price_currency") or M.get("currency") or "CNY")
        imp_c = scc.get("implied_core") or {}
        imp_html = ""
        if imp_c:
            imp_html = (
                f'<p class="sub" style="margin:6px 0 0">隐含核心倍数：现价扣除净现金与非核心分部后，<b>{esc_plain(imp_c.get("target_name", ""))}</b> '
                f'隐含 <b>{imp_c.get("implied_multiple", "—")}x</b>（{esc_plain(imp_c.get("metric_name", ""))}，基准 {imp_c.get("base_multiple", "—")}x）</p>'
            )
        up_b = scc.get("upside_base_pct")
        up_b_s = f"{float(up_b):+.1f}%" if up_b is not None else "—"
        blocks.append(
            '<div class="card" style="margin-top:18px">'
            f'<h3 style="margin-top:0">{esc_plain(scc.get("title", "SOTP 交叉验证"))}</h3>'
            '<div class="strip">'
            f'<div class="strip-item"><div class="lab">低估值 ({esc_plain(p_ccy)})</div><div class="val">{float(scc.get("vps_low", 0)):,.2f}</div></div>'
            f'<div class="strip-item"><div class="lab">基准估值 ({esc_plain(p_ccy)})</div><div class="val">{float(scc.get("vps_base", 0)):,.2f}</div></div>'
            f'<div class="strip-item"><div class="lab">高估值 ({esc_plain(p_ccy)})</div><div class="val">{float(scc.get("vps_high", 0)):,.2f}</div></div>'
            f'<div class="strip-item"><div class="lab">基准空间</div><div class="val">{up_b_s}</div></div>'
            f'</div>{imp_html}</div>'
        )

    return "\n".join(blocks)


def build_diagnostics_drawer_html(M: Dict[str, Any], R: Dict[str, Any]) -> str:
    """将 L0 建模扎实度自检与研究信息源深度下沉至页面最底部，通过按钮默认折叠隐藏。"""
    vm = str(R.get("valuation_method") or M.get("valuation_method") or "dcf").lower()
    rigor = R.get("rigor_check")
    rdep = R.get("research_depth")
    if not (isinstance(rigor, dict) or isinstance(rdep, dict)):
        return ""

    inner: List[str] = []
    tags: List[str] = []

    if isinstance(rigor, dict):
        base = R.get("base") or {}
        score = int(rigor.get("score", 0))
        max_s = int(rigor.get("max_score", 6))
        grade = rigor.get("grade", "")
        tags.append(f"L0 {score}/{max_s}")
        meta_parts: List[str] = []
        if vm == "dcf":
            cov = _sfloat(rigor.get("driver_coverage_pct"))
            rcov = _sfloat(rigor.get("rationale_coverage_pct"))
            if cov is not None:
                meta_parts.append(f"结构化驱动覆盖率 <b>{cov:.1f}%</b>")
            if rcov is not None:
                meta_parts.append(f"逻辑依据覆盖率 <b>{rcov:.1f}%</b>")
            if base.get("pnl_mode"):
                meta_parts.append(f"P&amp;L：<b>{PNL_MODE_LABELS.get(base['pnl_mode'], base['pnl_mode'])}</b>")
            if base.get("da_mode"):
                meta_parts.append(f"D&amp;A：<b>{DA_MODE_LABELS.get(base['da_mode'], base['da_mode'])}</b>")
            if base.get("nwc_mode"):
                meta_parts.append(f"NWC：<b>{NWC_MODE_LABELS.get(base['nwc_mode'], base['nwc_mode'])}</b>")
        else:
            ml = get_method_meta(M, R)
            meta_parts.append(f"估值引擎：<b>{esc_plain(ml['method_title'])}</b>")
            arch = R.get("archetype") or M.get("archetype") or ""
            if arch:
                meta_parts.append(f"行业原型：<b>{esc_plain(ARCHETYPE_LABELS.get(arch, arch))}</b>")
        mode_meta = " ｜ ".join(meta_parts)
        pills = []
        for ck in rigor.get("checks", []):
            ok = bool(ck.get("pass"))
            b_cls = "b-ok" if ok else "b-warn"
            tag = "PASS" if ok else "WARN"
            pills.append(
                f'<span class="pill" title="{esc_plain(ck.get("detail", ""))}">'
                f'<span class="badge {b_cls}">{esc_plain(ck.get("id", ""))} {tag}</span>'
                f'{esc_plain(ck.get("name", ""))}</span>'
            )
        sub_p = f'<p class="sub">{mode_meta}</p>' if mode_meta else ""
        inner.append(
            '<div class="card">'
            f'<h3 style="margin-top:0">L0 建模扎实度自检：{score}/{max_s}（{esc_plain(grade)}）</h3>'
            f'{sub_p}<div class="pills">{"".join(pills)}</div></div>'
        )

    if isinstance(rdep, dict):
        cov_cats = rdep.get("source_categories_covered") or []
        cat_counts = rdep.get("source_category_counts") or {}
        cat_pills = []
        for cat_name in ("公告/财报", "电话会/指引", "行业数据", "竞品/同业", "卖方/券商"):
            cnt = int(cat_counts.get(cat_name, 0))
            b_cls = "b-ok" if cnt > 0 else "b-warn"
            cat_pills.append(f'<span class="pill"><span class="badge {b_cls}">{cnt}</span>{esc_plain(cat_name)}</span>')
        uniq_cnt = rdep.get("unique_source_count", rdep.get("source_count", 0))
        tags.append(f"{uniq_cnt} 条信源")
        dgate = rdep.get("depth_gate") or {}
        gate_badge = ""
        if dgate:
            gp = bool(dgate.get("pass"))
            gate_badge = f' <span class="badge {"b-ok" if gp else "b-warn"}">R7 {"PASS" if gp else "WARN"}</span>'
        hyg_warns = list(rdep.get("source_hygiene_warnings") or []) + list(rdep.get("blob_warnings") or [])
        hyg_html = ""
        if hyg_warns:
            hyg_html = '<p class="note" style="color:var(--warn);margin-top:8px"><b>信源/管线卫生提示：</b>' + "；".join(esc_plain(w) for w in hyg_warns[:4]) + "</p>"
        inner.append(
            '<div class="card" style="margin-top:12px">'
            f'<h3 style="margin-top:0">研究信息源深度与深拆覆盖（去重 {uniq_cnt} / 总 {rdep.get("source_count", 0)} 条 ｜ 门槛 ≥{rdep.get("recommended_min_sources", 15)}）{gate_badge}</h3>'
            f'<p class="sub">5 类标准信源覆盖 {len(cov_cats)}/5 ｜ 分部/管线深拆页 {rdep.get("deep_dive_segments_count", 0)}/{rdep.get("total_segments_count", 0)}（{rdep.get("deep_dive_coverage_pct", 0):.1f}%）</p>'
            f'<div class="pills">{"".join(cat_pills)}</div>{hyg_html}</div>'
        )

    eq = R.get("earnings_quality")
    if isinstance(eq, dict) and eq.get("available") and eq.get("checks"):
        eq_pills = []
        for qc in eq["checks"]:
            q_cls = _level_badge_cls(qc.get("level"))
            eq_pills.append(
                f'<span class="pill"><span class="badge {q_cls}">{esc_plain(qc.get("id", ""))} {esc_plain(qc.get("value", ""))}</span>'
                f'{esc_plain(qc.get("metric", ""))}：{esc_plain(qc.get("status", ""))}</span>'
            )
        tags.append(f"盈利质量告警 {int(eq.get('flag_count', 0))} 项")
        inner.append(
            '<div class="card" style="margin-top:12px">'
            '<h3 style="margin-top:0">盈利质量与现金含金量体检</h3>'
            f'<div class="eq-pills">{"".join(eq_pills)}</div></div>'
        )

    suffix = f"（{' · '.join(tags)}）" if tags else ""
    label = f"模型质检与信息源覆盖自检{suffix}"
    return (
        '<div class="diag-wrap">'
        f'<button type="button" class="diag-btn" data-label="{esc_plain(label)}" onclick="__toggleDiag(this)">▸ 查看{esc_plain(label)}</button>'
        f'<div id="diag-body" class="diag-body dd-hidden">{"".join(inner)}</div>'
        '</div>'
    )


def rolling_ma(arr: List[Optional[float]], w: int) -> List[Optional[float]]:
    out: List[Optional[float]] = []
    for i in range(len(arr)):
        if i + 1 < w:
            out.append(None)
        else:
            window = [x for x in arr[i - w + 1 : i + 1] if x is not None]
            out.append(round(sum(window) / len(window), 2) if len(window) == w else None)
    return out


def _normalize_kline_input(raw: Any) -> Dict[str, Any]:
    """统一兼容 {dates, closes, ...} 字典与 [{date, close, volume}, ...] 列表两种 kline.json 格式。"""
    if isinstance(raw, dict):
        return raw if raw.get("dates") else {}
    if isinstance(raw, list):
        rows: List[Tuple[str, float, Optional[float]]] = []
        has_vol = False
        for row in raw:
            if not isinstance(row, dict) or row.get("close") is None:
                continue
            try:
                c_val = float(row["close"])
            except (TypeError, ValueError):
                continue
            if not math.isfinite(c_val) or c_val <= 0.0:
                continue
            v_val: Optional[float] = None
            v_raw = row.get("volume")
            if v_raw is not None:
                try:
                    vf = float(v_raw)
                    if math.isfinite(vf):
                        v_val = vf
                        has_vol = True
                except (TypeError, ValueError):
                    v_val = None
            rows.append((str(row.get("date") or ""), c_val, v_val))
        if not rows:
            return {}
        if all(bool(r[0]) for r in rows):
            rows.sort(key=lambda r: r[0])
        out: Dict[str, Any] = {
            "dates": [r[0] for r in rows],
            "closes": [r[1] for r in rows],
            "events": [],
        }
        if has_vol:
            out["volumes"] = [r[2] for r in rows]
        return out
    return {}


def build_chart_js(
    M: Dict[str, Any],
    R: Dict[str, Any],
    C: Dict[str, Any],
    kline_override: Optional[Dict[str, Any]],
) -> str:
    meta = get_method_meta(M, R)
    vm = meta["valuation_method"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    rep_ccy = M.get("currency", "CNY")
    unit = M.get("unit", f"百万{rep_ccy}")
    cur_px = float(M["current_price"])
    shares = float(M["shares"])
    fx_rate = float(M.get("fx_rate", 1.0))
    net_debt = _sfloat(R.get("net_debt"), 0.0) or 0.0
    net_cash_per_sh = (-net_debt / shares / fx_rate) if (vm != "residual_income" and net_debt < 0 and shares > 0 and fx_rate > 0) else None

    # 1. Scenarios Football Field data (方案 A：投行经典区间胶囊 + 哑铃中枢点)
    m1_lbl = meta["m1_name"]
    m2_lbl = meta["m2_name"]
    sc_list = list(R.get("scenarios") or [])
    weighted = R.get("weighted")
    fva_sc = R.get("fair_value_anchor") if isinstance(R.get("fair_value_anchor"), dict) else None
    raw_sv_sc = str(R.get("schema_version") or M.get("schema_version") or "1.0").strip().lstrip("vV")
    sv_major_sc = int(raw_sv_sc.split(".")[0]) if raw_sv_sc.split(".")[0].isdigit() else 1

    def _pct_vs_cur(v: Optional[float]) -> Optional[float]:
        if v is None or cur_px <= 0:
            return None
        return round((float(v) / cur_px - 1.0) * 100.0, 1)

    def _fmt_pct(p: Optional[float]) -> str:
        if p is None:
            return ""
        return f"{p:+.1f}%"

    def _sc_kind(nm: str) -> str:
        if "悲" in nm or "压力" in nm or "熊" in nm or "Bear" in nm or "bear" in nm:
            return "bear"
        if "乐" in nm or "牛" in nm or "Bull" in nm or "bull" in nm:
            return "bull"
        return "base"

    def _sc_order(item: Dict[str, Any]) -> int:
        k = _sc_kind(item.get("name", ""))
        return {"bull": 0, "base": 1, "bear": 2}.get(k, 1)

    sc_sorted = sorted(sc_list, key=_sc_order)
    football_rows: List[Dict[str, Any]] = []

    def _make_sc_row(lbl: str, kind: str, m1_v: float, m2_v: float, mid_v: float, extra_note: str = "") -> Dict[str, Any]:
        lo = round(min(m1_v, m2_v, mid_v), 2)
        hi = round(max(m1_v, m2_v, mid_v), 2)
        pct = _pct_vs_cur(mid_v)
        pct_s = _fmt_pct(pct)
        r_txt = f"{mid_v:.2f}  ({pct_s})" if pct_s else f"{mid_v:.2f}"
        tip_lines = [
            f"<b>{html_lib.escape(lbl)}</b>",
            f"{html_lib.escape(m1_lbl)}：<b>{m1_v:.2f}</b> {html_lib.escape(p_ccy)}",
            f"{html_lib.escape(m2_lbl)}：<b>{m2_v:.2f}</b> {html_lib.escape(p_ccy)}",
            f"主锚 / 中枢：<b>{mid_v:.2f}</b> {html_lib.escape(p_ccy)}" + (f"（相对现价 {pct_s}）" if pct_s else ""),
        ]
        if extra_note:
            tip_lines.append(f"<span style='color:#6B7280'>{html_lib.escape(extra_note)}</span>")
        return {
            "label": lbl,
            "kind": kind,
            "low": lo,
            "high": hi,
            "mid": round(mid_v, 2),
            "m1": round(m1_v, 2),
            "m2": round(m2_v, 2),
            "outer_low": None,
            "outer_high": None,
            "vs_cur_pct": pct,
            "right_text": r_txt,
            "tooltip_html": "<br/>".join(tip_lines),
        }

    # 第 1 行：★ 概率加权主锚（高亮）
    if weighted:
        w_m1 = float(weighted["weighted_pgm"])
        w_m2 = float(weighted["weighted_em"])
        if sv_major_sc >= 4 and fva_sc and fva_sc.get("value") is not None:
            w_mid = float(fva_sc["value"])
            w_note = f"切回主估值 M1（{fva_sc.get('anchor_source')}）" if fva_sc.get("switched") else "双方法分歧 ≤25%，取加权均值"
        else:
            w_mid = float(weighted["weighted_mid"])
            w_note = ""
        football_rows.append(_make_sc_row("★ 概率加权主锚", "anchor", w_m1, w_m2, w_mid, w_note))
    elif R.get("base"):
        b_m1 = float(R["base"]["pgm"]["value_per_share"])
        b_m2 = float(R["base"]["em"]["value_per_share"])
        b_mid = float(R["valuation_range"]["base_mid"])
        football_rows.append(_make_sc_row("★ 基准估值中枢", "anchor", b_m1, b_m2, b_mid))

    # 第 2–4 行：乐观 / 基准 / 悲观
    for sc in sc_sorted:
        nm = sc["name"]
        wt = int(round(float(sc["weight"]) * 100))
        kind = _sc_kind(nm)
        football_rows.append(
            _make_sc_row(f"{nm} ({wt}%)", kind, float(sc["pgm_vps"]), float(sc["em_vps"]), float(sc["mid_vps"]))
        )

    # 第 5 行：可比同行估值独立成行（底层浅条 P10–P90，核心矩形 P25–P75，中央圆点中位数）
    comps_band = R.get("comps_band") or {}
    has_comps_row = False
    if isinstance(comps_band, dict) and comps_band.get("implied_vps_p25") is not None and comps_band.get("implied_vps_p75") is not None:
        cp25 = round(float(comps_band["implied_vps_p25"]), 2)
        cp75 = round(float(comps_band["implied_vps_p75"]), 2)
        if cp75 > cp25 and cp75 > 0:
            cp10 = round(float(comps_band["implied_vps_p10"]), 2) if comps_band.get("implied_vps_p10") is not None else cp25
            cp90 = round(float(comps_band["implied_vps_p90"]), 2) if comps_band.get("implied_vps_p90") is not None else cp75
            cmed = round(float(comps_band["implied_vps_median"]), 2) if comps_band.get("implied_vps_median") is not None else round((cp25 + cp75) / 2.0, 2)
            cp_pct = _pct_vs_cur(cmed)
            cp_pct_s = _fmt_pct(cp_pct)
            peer_n = comps_band.get("peer_count") or ""
            raw_basis = str(comps_band.get("basis") or "pe_ntm").strip().lower()
            basis_lbl = {
                "pe_ntm": "前瞻 PE",
                "pe_ttm": "滚动 PE",
                "pb": "市净率 PB",
                "ps": "市销率 PS",
                "ev_ebitda": "EV/EBITDA",
            }.get(raw_basis, raw_basis.upper())
            peer_hdr = f"{html_lib.escape(str(peer_n))} 家 · {html_lib.escape(basis_lbl)}" if peer_n else html_lib.escape(basis_lbl)
            football_rows.append({
                "label": "可比同行估值",
                "kind": "comps",
                "low": max(0.0, cp25),
                "high": cp75,
                "mid": cmed,
                "m1": cp75,
                "m2": max(0.0, cp25),
                "outer_low": max(0.0, cp10),
                "outer_high": cp90,
                "vs_cur_pct": cp_pct,
                "right_text": f"中位 {cmed:.2f}" + (f"  ({cp_pct_s})" if cp_pct_s else ""),
                "tooltip_html": "<br/>".join([
                    f"<b>可比同行估值（{peer_hdr}）</b>",
                    f"核心合理区间：<b>{cp25:.2f} – {cp75:.2f}</b> {html_lib.escape(p_ccy)}（同业 P25–P75，剔除最高/最低 25% 极值）",
                    f"宽幅参考区间：{cp10:.2f} – {cp90:.2f} {html_lib.escape(p_ccy)}（P10–P90）",
                    f"行业中位数：<b>{cmed:.2f}</b> {html_lib.escape(p_ccy)}" + (f"（相对现价 {cp_pct_s}）" if cp_pct_s else ""),
                ]),
            })
            has_comps_row = True

    sc_labels = [rw["label"] for rw in football_rows]

    # Reference markLines
    anchors = [
        {
            "xAxis": round(cur_px, 2),
            "lineStyle": {"color": "#C0392B", "width": 1.8, "type": "dashed"},
            "label": {
                "formatter": f"现价 {cur_px:.2f} {p_ccy}",
                "position": "start",
                "distance": 8,
                "color": "#B03A2E",
                "fontSize": 11,
                "fontWeight": "bold",
                "backgroundColor": "#FDECEA",
                "borderColor": "#F5B7B1",
                "borderWidth": 1,
                "padding": [3, 7],
                "borderRadius": 10,
            },
        }
    ]
    if C.get("scenario_anchors"):
        for idx_a, anc in enumerate(C["scenario_anchors"]):
            anchors.append(
                {
                    "xAxis": round(float(anc["value"]), 2),
                    "lineStyle": {"color": anc.get("color", "#8A6100"), "width": 1.5, "type": "dotted"},
                    "label": {
                        "formatter": anc.get("label", f"{anc['value']}"),
                        "position": anc.get("position", "start"),
                        "distance": anc.get("distance", 24 + (idx_a % 2) * 16),
                        "color": anc.get("color", "#8A6100"),
                    },
                }
            )
    elif vm == "residual_income":
        bvps_rep = _sfloat((R.get("financials") or {}).get("bvps_current"))
        if bvps_rep is not None and fx_rate > 0:
            bvps_px = bvps_rep / fx_rate
            if bvps_px > 0:
                anchors.append(
                    {
                        "xAxis": round(bvps_px, 2),
                        "lineStyle": {"color": "#1E8449", "width": 1.5, "type": "dotted"},
                        "label": {"formatter": f"期初 BVPS {bvps_px:.2f}", "position": "start", "distance": 24, "color": "#1E8449"},
                    }
                )
    elif vm == "sotp":
        pre_nav = _sfloat((R.get("sotp") or {}).get("pre_discount_nav"))
        if pre_nav is not None and shares > 0 and fx_rate > 0:
            pre_nav_sh = pre_nav / shares / fx_rate
            if pre_nav_sh > 0:
                anchors.append(
                    {
                        "xAxis": round(pre_nav_sh, 2),
                        "lineStyle": {"color": "#1E8449", "width": 1.5, "type": "dotted"},
                        "label": {"formatter": f"折前 NAV {pre_nav_sh:.2f}", "position": "start", "distance": 24, "color": "#1E8449"},
                    }
                )
    elif net_cash_per_sh is not None and net_cash_per_sh > 0.05 * cur_px:
        anchors.append(
            {
                "xAxis": round(net_cash_per_sh, 2),
                "lineStyle": {"color": "#1E8449", "width": 1.5, "type": "dotted"},
                "label": {"formatter": f"每股净现金 {net_cash_per_sh:.2f}", "position": "start", "distance": 24, "color": "#1E8449"},
            }
        )

    all_sc_vals: List[float] = [float(a["xAxis"]) for a in anchors if a.get("xAxis") is not None]
    for rw in football_rows:
        for kk in ("low", "high", "mid", "outer_low", "outer_high"):
            vv = rw.get(kk)
            if vv is not None:
                all_sc_vals.append(float(vv))
    sc_min_raw = min(all_sc_vals) if all_sc_vals else 0.0
    sc_max_raw = max(all_sc_vals) if all_sc_vals else 100.0
    sc_xmin = int(math.floor(sc_min_raw * 1.15)) if sc_min_raw < 0 else 0
    sc_xmax = int(math.ceil(sc_max_raw * 1.12)) if sc_max_raw > 0 else 100

    # 2. K-line data
    kline = _normalize_kline_input(kline_override if kline_override is not None else C.get("kline"))
    k_dates = kline.get("dates", [])
    k_closes = [round(float(x), 2) if x is not None else None for x in kline.get("closes", [])]
    k_vols = [round(float(x), 2) if x is not None else 0 for x in kline.get("volumes", [])]
    k_ma20 = kline.get("ma20") or (rolling_ma(k_closes, 20) if k_closes else [])
    k_ma60 = kline.get("ma60") or (rolling_ma(k_closes, 60) if k_closes else [])
    k_events = kline.get("events", [])
    k_series_name = kline.get("series_name") or f"{M.get('code', '')} 收盘价"
    k_vol_unit = kline.get("volume_unit") or "成交量"

    # 3. Chart 3 & Chart 4 data (按 valuation_method 动态适配)
    projs = (R.get("base") or {}).get("projections") or []
    rev_line_name = "总营收同比增速(%)"
    rev_right_axis = "YoY %"
    rev_show_line = True
    rev_years: List[str] = []
    seg_series: List[Dict[str, Any]] = []
    rev_yoy: List[Optional[float]] = []
    has_negative_seg = False

    if vm == "residual_income":
        f_projs = (R.get("financials") or {}).get("projections_detail") or projs
        rev_years = [f"{p['year']}E(t=0)" if p.get("disc_t") == 0 else f"{p['year']}E" for p in f_projs]
        revs_v = [round(float(p.get("revenue") or 0.0), 1) for p in f_projs]
        nis_v = [round(float(p.get("attributable_net_income") or 0.0), 1) for p in f_projs]
        roes_v = [round(float(p["roe"]) * 100.0, 2) if p.get("roe") is not None else None for p in f_projs]
        if any(abs(x) > 1e-6 for x in revs_v):
            seg_series.append({"name": "营业收入", "values": revs_v, "color": PALETTE[0]})
        seg_series.append({"name": "归母净利润", "values": nis_v, "color": PALETTE[1]})
        has_negative_seg = True  # 分组展示，不堆叠
        rev_yoy = roes_v
        rev_line_name = "ROE (%)"
        rev_right_axis = "ROE %"
    elif vm == "rnpv":
        rev_years = [f"{p['year']}E" for p in projs]
        revs_v = [round(float(p.get("revenue") or 0.0), 1) for p in projs]
        seg_series.append({"name": "风险调整营收", "values": revs_v, "color": PALETTE[0]})
        has_negative_seg = any(v < 0 for v in revs_v)
        rev_yoy = [round(float(p["yoy_pct"]), 1) if p.get("yoy_pct") is not None else None for p in projs]
        rev_show_line = any(x is not None for x in rev_yoy)
    elif vm == "sotp":
        so = R.get("sotp") or {}
        parts = so.get("parts_summary") or []
        rev_years = [str(pt.get("name", f"分部{i+1}")) for i, pt in enumerate(parts)]
        p_vals = [round(float(pt.get("attributable_val", pt.get("attributable_value", 0.0)) or 0.0), 1) for pt in parts]
        seg_series.append({"name": "归母分部估值", "values": p_vals, "color": PALETTE[0]})
        has_negative_seg = True
        rev_show_line = False
        rev_yoy = []
    else:
        base_year = int(M["base_year"])
        forecast_years = R.get("forecast_years") or [int(p["year"]) for p in projs] or [
            base_year + t + 1 for t in range(len(M.get("ebit_margin", [])))
        ]
        horizon = len(forecast_years)
        prepend_base = bool(forecast_years) and (int(forecast_years[0]) > base_year)
        rev_years = ([f"{base_year}A"] if prepend_base else []) + [f"{int(y)}E" for y in forecast_years]

        v2_seg_projs = (R.get("base") or {}).get("segment_projections")
        if v2_seg_projs:
            for si, sp in enumerate(v2_seg_projs):
                vals = ([round(float(sp.get("base_revenue", 0.0)), 1)] if prepend_base else []) + [
                    round(float(v), 1) for v in (sp.get("revenues") or [])[:horizon]
                ]
                if any(v < 0 for v in vals):
                    has_negative_seg = True
                seg_series.append({"name": sp["name"], "values": vals, "color": PALETTE[si % len(PALETTE)]})
        else:
            for si, s in enumerate(M.get("segments") or []):
                cur = float(s["base_revenue"])
                vals = [round(cur, 1)] if prepend_base else []
                for g in s.get("growth", [])[:horizon]:
                    cur = cur * (1.0 + float(g))
                    vals.append(round(cur, 1))
                if any(v < 0 for v in vals):
                    has_negative_seg = True
                seg_series.append({"name": s["name"], "values": vals, "color": PALETTE[si % len(PALETTE)]})

        n_pts = len(rev_years)
        tot_revs = [round(sum(s["values"][i] for s in seg_series if i < len(s["values"])), 2) for i in range(n_pts)]
        base_yoy = None
        hist = M.get("historical", {})
        h_years = hist.get("years", [])
        h_revs = hist.get("revenue", [])
        if h_years and h_revs and len(h_years) == len(h_revs):
            try:
                idx_b = [int(y) for y in h_years].index(base_year)
                if idx_b > 0 and h_revs[idx_b - 1] and h_revs[idx_b]:
                    base_yoy = round((float(h_revs[idx_b]) / float(h_revs[idx_b - 1]) - 1.0) * 100.0, 1)
            except (ValueError, TypeError):
                base_yoy = None

        if projs and all("yoy_pct" in p for p in projs):
            proj_yoys: List[Optional[float]] = [
                round(float(p["yoy_pct"]), 1) if p.get("yoy_pct") is not None else None for p in projs[:horizon]
            ]
            rev_yoy = ([base_yoy] + proj_yoys) if prepend_base else proj_yoys
        else:
            rev_yoy = ([base_yoy] if prepend_base else [None]) + [
                round((tot_revs[i] / tot_revs[i - 1] - 1.0) * 100.0, 1) if tot_revs[i - 1] > 0 else None
                for i in range(1, n_pts)
            ]

    # 4. Chart 4 (UFCF / RI / rNPV CF / SOTP Bridge)
    u_is_bridge = False
    if vm == "sotp":
        so = R.get("sotp") or {}
        u_is_bridge = True
        gav = round(float(so.get("gross_asset_value") or 0.0), 1)
        hq_pv = round(-float(so.get("hq_pv") or 0.0), 1)
        g_nd = round(-float(so.get("group_net_debt") or 0.0), 1)
        t_min = round(-float(so.get("top_level_minority") or 0.0), 1)
        pre_nav = round(float(so.get("pre_discount_nav") or 0.0), 1)
        eq1 = round(float(((R.get("base") or {}).get("pgm") or {}).get("equity_value") or 0.0), 1)
        ufcf_years = ["分部GAV", "总部PV", "集团净负债", "顶层少数股东", "折前NAV", "折后股权价值"]
        ufcf_vals = [gav, hq_pv, g_nd, t_min, pre_nav, eq1]
        pv_ufcf_vals = []
    else:
        ufcf_years = [f"{p['year']}E(t=0)" if p.get("disc_t") == 0 else f"{p['year']}E" for p in projs]
        ufcf_vals = [round(float(p.get("ufcf") or 0.0), 1) for p in projs]
        wacc = _sfloat(R.get("wacc"), 0.1) or 0.1
        pv_ufcf_vals = [
            round(float(p["pv_ufcf"]), 1)
            if p.get("pv_ufcf") is not None
            else round(float(p.get("ufcf") or 0.0) / ((1.0 + wacc) ** (i + 1)), 1)
            for i, p in enumerate(projs)
        ]

    payload = {
        "pCcy": p_ccy,
        "unit": unit,
        "m1Label": m1_lbl,
        "m2Label": m2_lbl,
        "scenarios": {
            "labels": sc_labels,
            "rows": football_rows,
            "hasComps": has_comps_row,
            "anchors": anchors,
            "xmin": sc_xmin,
            "xmax": sc_xmax,
            "m1Short": meta["m1_short"],
            "m2Short": meta["m2_short"],
        },
        "kline": {
            "dates": k_dates,
            "closes": k_closes,
            "vols": k_vols,
            "ma20": k_ma20,
            "ma60": k_ma60,
            "events": k_events,
            "seriesName": k_series_name,
            "volUnit": k_vol_unit,
        },
        "rev": {
            "years": rev_years,
            "segments": seg_series,
            "yoy": rev_yoy,
            "stacked": not has_negative_seg,
            "showLine": rev_show_line,
            "lineName": rev_line_name,
            "rightAxisName": rev_right_axis,
        },
        "ufcf": {
            "years": ufcf_years,
            "ufcf": ufcf_vals,
            "pv": pv_ufcf_vals,
            "s1Name": meta["chart4_s1"],
            "s2Name": meta["chart4_s2"],
            "isBridge": u_is_bridge,
        },
    }
    payload_json = json.dumps(payload, ensure_ascii=False).replace("</script>", "<\\/script>")

    js_lines = [
        "<script>",
        "(function () {",
        "  if (!window.echarts) return;",
        f"  var D = {payload_json};",
        "",
        "  // 图例行数按容器宽度估算：图例换行时同步加大 grid.bottom（必要时加高容器），避免压住横轴刻度",
        "  var refits = [];",
        "  function legendRows(names, px, avail) {",
        "    var w = 0, rows = 1, cv = null;",
        "    try { cv = document.createElement('canvas').getContext('2d'); cv.font = px + 'px sans-serif'; } catch (e) { cv = null; }",
        "    for (var i = 0; i < names.length; i++) {",
        "      var iw = cv ? cv.measureText(names[i]).width + 42 : 150;",
        "      if (w > 0 && w + iw > avail) { rows++; w = 0; }",
        "      w += iw;",
        "    }",
        "    return rows;",
        "  }",
        "  function fitLegend(el, names, px, top, minPlot) {",
        "    var bottom = 26 + legendRows(names, px, Math.max(160, el.clientWidth - 28)) * (px + 9);",
        "    var need = top + minPlot + bottom;",
        "    if (el.clientHeight < need) { el.style.height = need + 'px'; }",
        "    return bottom;",
        "  }",
        "",
        "  // 1. #chart-scenarios (方案 A：投行经典足球场区间胶囊图 + 哑铃中枢点)",
        "  var elScen = document.getElementById('chart-scenarios');",
        "  if (elScen) {",
        "    var ffRows = D.scenarios.rows || [];",
        "    var scLegend = [D.m1Label, D.m2Label, '主锚 / 情景中枢'];",
        "    if (D.scenarios.hasComps) scLegend.push('可比同行核心区间');",
        "    var scPlotH = Math.max(170, ffRows.length * 42);",
        "    var scAnchN = (D.scenarios.anchors && D.scenarios.anchors.length) ? D.scenarios.anchors.length : 1;",
        "    var scTop = Math.max(42, 26 + Math.max(0, scAnchN - 1) * 18);",
        "    var scBottom = fitLegend(elScen, scLegend, 11, scTop, scPlotH);",
        "    elScen.style.height = Math.max(260, scTop + scPlotH + scBottom) + 'px';",
        "    var cScen = echarts.init(elScen);",
        "    var ffPal = {",
        "      anchor: { fillStart: '#153A5B', fillEnd: '#1F4E79', border: '#102C46', barH: 19, midFill: '#D4A017', midStroke: '#FFFFFF', text: '#102C46', m1Bar: '#38BDF8', m2Bar: '#E2E8F0', m2Stroke: '#102C46' },",
        "      bull:   { fillStart: '#D8EEF7', fillEnd: '#B8DEEE', border: '#2E86AB', barH: 16, midFill: '#1F4E79', midStroke: '#FFFFFF', text: '#1F4E79', m1Bar: '#0EA5E9', m2Bar: '#1F4E79' },",
        "      base:   { fillStart: '#CFE3F2', fillEnd: '#9EC5E2', border: '#1F4E79', barH: 16, midFill: '#1F4E79', midStroke: '#FFFFFF', text: '#1F4E79', m1Bar: '#0EA5E9', m2Bar: '#1F4E79' },",
        "      bear:   { fillStart: '#F7E1DF', fillEnd: '#ECC5C0', border: '#C0564B', barH: 16, midFill: '#C0392B', midStroke: '#FFFFFF', text: '#943126', m1Bar: '#C0392B', m2Bar: '#7B241C' },",
        "      comps:  { fillStart: '#DFF2EA', fillEnd: '#BDE4D5', border: '#1E8449', barH: 14, midFill: '#1E8449', midStroke: '#FFFFFF', text: '#145A32' }",
        "    };",
        "    var ffSeriesData = ffRows.map(function (rw, idx) {",
        "      return { value: [idx, rw.low, rw.high, rw.mid, rw.m1, rw.m2], row: rw };",
        "    });",
        "    function mkDiamond(cx, cy, r) {",
        "      return [[cx, cy - r], [cx + r, cy], [cx, cy + r], [cx - r, cy]];",
        "    }",
        "    var ffSeries = [{",
        "      name: '估值区间',",
        "      type: 'custom',",
        "      silent: false,",
        "      z: 3,",
        "      renderItem: function (params, api) {",
        "        var idx = api.value(0);",
        "        var rw = ffRows[idx];",
        "        if (!rw) return null;",
        "        var pal = ffPal[rw.kind] || ffPal.base;",
        "        var pLow = api.coord([rw.low, idx]);",
        "        var pHigh = api.coord([rw.high, idx]);",
        "        var pMid = api.coord([rw.mid, idx]);",
        "        var pM1 = api.coord([rw.m1, idx]);",
        "        var pM2 = api.coord([rw.m2, idx]);",
        "        var cy = pMid[1];",
        "        var x1 = Math.min(pLow[0], pHigh[0]);",
        "        var x2 = Math.max(pLow[0], pHigh[0]);",
        "        var rawW = x2 - x1;",
        "        var barW = Math.max(6, rawW);",
        "        if (rawW < 6) { var pad = (6 - rawW) / 2; x1 -= pad; x2 += pad; }",
        "        var barH = pal.barH;",
        "        var children = [];",
        "        if (rw.kind === 'comps' && rw.outer_low !== null && rw.outer_high !== null) {",
        "          var pOL = api.coord([rw.outer_low, idx]);",
        "          var pOH = api.coord([rw.outer_high, idx]);",
        "          children.push({ type: 'rect', shape: { x: pOL[0], y: cy - 3, width: Math.max(2, pOH[0] - pOL[0]), height: 6, r: 1.5 }, style: { fill: '#E5EBF0' } });",
        "        }",
        "        children.push({",
        "          type: 'rect',",
        "          shape: { x: x1, y: cy - barH / 2, width: barW, height: barH, r: 2 },",
        "          style: {",
        "            fill: new echarts.graphic.LinearGradient(0, 0, 1, 0, [{ offset: 0, color: pal.fillStart }, { offset: 1, color: pal.fillEnd }]),",
        "            stroke: pal.border,",
        "            lineWidth: rw.kind === 'anchor' ? 1.5 : 1.1,",
        "            shadowBlur: rw.kind === 'anchor' ? 6 : 0,",
        "            shadowColor: 'rgba(21,58,91,0.18)',",
        "            shadowOffsetY: 2",
        "          }",
        "        });",
        "        if (rw.kind === 'comps') {",
        "          children.push({ type: 'rect', shape: { x: pLow[0] - 1.25, y: cy - barH / 2 - 2, width: 2.5, height: barH + 4, r: 1 }, style: { fill: '#1E8449' } });",
        "          children.push({ type: 'rect', shape: { x: pHigh[0] - 1.25, y: cy - barH / 2 - 2, width: 2.5, height: barH + 4, r: 1 }, style: { fill: '#1E8449' } });",
        "          children.push({ type: 'circle', shape: { cx: pMid[0], cy: cy, r: 5.5 }, style: { fill: pal.midFill, stroke: '#FFFFFF', lineWidth: 2 } });",
        "          if (barW >= 54) {",
        "            children.push({ type: 'text', silent: true, style: { x: pLow[0], y: cy + barH / 2 + 3, text: rw.low.toFixed(2), fill: '#6B7280', font: '10px sans-serif', textAlign: 'center', textVerticalAlign: 'top' } });",
        "            children.push({ type: 'text', silent: true, style: { x: pHigh[0], y: cy + barH / 2 + 3, text: rw.high.toFixed(2), fill: '#6B7280', font: '10px sans-serif', textAlign: 'center', textVerticalAlign: 'top' } });",
        "          }",
        "        } else {",
        "          var m2Style = { fill: pal.m2Bar };",
        "          if (pal.m2Stroke) { m2Style.stroke = pal.m2Stroke; m2Style.lineWidth = 0.7; }",
        "          children.push({ type: 'rect', shape: { x: pM2[0] - 1.75, y: cy - barH / 2 - 2, width: 3.5, height: barH + 4, r: 1 }, style: m2Style });",
        "          children.push({ type: 'rect', shape: { x: pM1[0] - 1.75, y: cy - barH / 2 - 2, width: 3.5, height: barH + 4, r: 1 }, style: { fill: pal.m1Bar } });",
        "          var dR = rw.kind === 'anchor' ? 7.5 : 6;",
        "          children.push({ type: 'polygon', shape: { points: mkDiamond(pMid[0], cy, dR) }, style: { fill: pal.midFill, stroke: pal.midStroke, lineWidth: 1.8 } });",
        "          if (barW >= 56) {",
        "            var loVal = rw.m2 <= rw.m1 ? rw.m2 : rw.m1;",
        "            var hiVal = rw.m2 <= rw.m1 ? rw.m1 : rw.m2;",
        "            children.push({ type: 'text', silent: true, style: { x: x1, y: cy + barH / 2 + 3, text: loVal.toFixed(2), fill: '#6B7280', font: '10px sans-serif', textAlign: 'center', textVerticalAlign: 'top' } });",
        "            children.push({ type: 'text', silent: true, style: { x: x2, y: cy + barH / 2 + 3, text: hiVal.toFixed(2), fill: '#6B7280', font: '10px sans-serif', textAlign: 'center', textVerticalAlign: 'top' } });",
        "          }",
        "        }",
        "        var rightAnchorX = (rw.kind === 'comps' && rw.outer_high !== null) ? Math.max(x2, api.coord([rw.outer_high, idx])[0]) : x2;",
        "        var rColor = (rw.kind === 'comps') ? '#145A32' : ((rw.vs_cur_pct !== null && rw.vs_cur_pct < 0) ? '#B03A2E' : (rw.kind === 'anchor' ? '#102C46' : '#1F4E79'));",
        "        children.push({",
        "          type: 'text', silent: true,",
        "          style: { x: rightAnchorX + 10, y: cy, text: rw.right_text, fill: rColor, font: (rw.kind === 'anchor' ? 'bold 12px' : '600 11px') + ' sans-serif', textAlign: 'left', textVerticalAlign: 'middle' }",
        "        });",
        "        return { type: 'group', children: children };",
        "      },",
        "      data: ffSeriesData,",
        "      encode: { x: [1, 2], y: [0] },",
        "      markLine: { symbol: 'none', silent: true, z: 2, data: D.scenarios.anchors }",
        "    }];",
        "    // 图例代理系列（空数据，仅用于呈现清爽图例）",
        "    ffSeries.push({ name: D.m1Label, type: 'scatter', symbol: 'rect', symbolSize: [4, 13], itemStyle: { color: '#0EA5E9' }, data: [] });",
        "    ffSeries.push({ name: D.m2Label, type: 'scatter', symbol: 'rect', symbolSize: [4, 13], itemStyle: { color: '#1F4E79' }, data: [] });",
        "    ffSeries.push({ name: '主锚 / 情景中枢', type: 'scatter', symbol: 'diamond', symbolSize: 11, itemStyle: { color: '#D4A017', borderColor: '#153A5B', borderWidth: 1 }, data: [] });",
        "    if (D.scenarios.hasComps) {",
        "      ffSeries.push({ name: '可比同行核心区间', type: 'scatter', symbol: 'rect', symbolSize: [14, 8], itemStyle: { color: '#BDE4D5', borderColor: '#1E8449', borderWidth: 1 }, data: [] });",
        "    }",
        "    cScen.setOption({",
        "      tooltip: {",
        "        trigger: 'item',",
        "        backgroundColor: 'rgba(255,255,255,0.97)',",
        "        borderColor: '#D6DCE5',",
        "        borderWidth: 1,",
        "        textStyle: { color: '#1F2937', fontSize: 12 },",
        "        formatter: function (p) { return (p && p.data && p.data.row) ? p.data.row.tooltip_html : ''; }",
        "      },",
        "      legend: { bottom: 4, left: 'center', selectedMode: false, itemGap: 18, textStyle: { fontSize: 11, color: '#4B5563' }, data: scLegend },",
        "      grid: { left: 16, right: 148, top: scTop, bottom: scBottom, containLabel: true },",
        "      xAxis: { type: 'value', name: D.pCcy + ' / 股', nameLocation: 'end', nameGap: 10, min: D.scenarios.xmin, max: D.scenarios.xmax, axisLabel: { showMaxLabel: false, color: '#6B7280' }, splitLine: { lineStyle: { color: '#EEF1F5', type: 'dashed' } }, axisLine: { lineStyle: { color: '#D1D5DB' } } },",
        "      yAxis: { type: 'category', inverse: true, data: D.scenarios.labels, axisLine: { show: false }, axisTick: { show: false }, splitLine: { show: true, lineStyle: { color: '#F3F4F6' } }, axisLabel: { fontSize: 12, color: function (v) { return v.indexOf('★') === 0 ? '#102C46' : '#374151'; }, fontWeight: function (v) { return v.indexOf('★') === 0 ? 'bold' : 'normal'; } } },",
        "      series: ffSeries",
        "    });",
        "    refits.push(function () {",
        "      var nb = fitLegend(elScen, scLegend, 11, scTop, scPlotH);",
        "      elScen.style.height = Math.max(260, scTop + scPlotH + nb) + 'px';",
        "      cScen.setOption({ grid: { bottom: nb } });",
        "      cScen.resize();",
        "    });",
        "  }",
        "",
        "  // 2. #chart-kline",
        "  var elKline = document.getElementById('chart-kline');",
        "  if (elKline) {",
        "    if (D.kline.dates && D.kline.dates.length > 0) {",
        "      var validCloses = D.kline.closes.filter(function(x){ return x !== null && x !== undefined; });",
        "      var kMin = Math.floor(Math.min.apply(null, validCloses) * 0.85);",
        "      var kMax = Math.ceil(Math.max.apply(null, validCloses) * 1.12);",
        "      var hasVol = D.kline.vols && D.kline.vols.length === D.kline.dates.length && D.kline.vols.some(function(v){ return v > 0; });",
        "      var kLegend = [D.kline.seriesName, 'MA20', 'MA60'];",
        "      var kYAxis = [{ type: 'value', name: D.pCcy, min: Math.max(0, kMin), max: kMax, splitLine: { lineStyle: { color: '#ECEEF1' } } }];",
        "      var kSeries = [];",
        "      if (hasVol) {",
        "        kLegend.push(D.kline.volUnit);",
        "        var vMax = Math.max.apply(null, D.kline.vols) * 3.8;",
        "        kYAxis.push({ type: 'value', name: D.kline.volUnit, max: Math.ceil(vMax), splitLine: { show: false }, axisLabel: { fontSize: 10, formatter: function(v){ return v >= 1e8 ? (v/1e8).toFixed(1) + '亿' : (v >= 1e4 ? Math.round(v/1e4) + '万' : v); } } });",
        "        kSeries.push({ name: D.kline.volUnit, type: 'bar', yAxisIndex: 1, itemStyle: { color: 'rgba(31,78,121,0.16)' }, data: D.kline.vols });",
        "      }",
        "      // 事件标注：小圆点 + 白底文字、上下交替；日期自动落到不晚于该日的最近交易日，price 可省略",
        "      var mpData = [];",
        "      (D.kline.events || []).forEach(function(ev, i){",
        "        var di = -1;",
        "        for (var j = 0; j < D.kline.dates.length; j++) { if (D.kline.dates[j] <= ev.date) { di = j; } }",
        "        var k = di; while (k >= 0 && (D.kline.closes[k] === null || D.kline.closes[k] === undefined)) { k--; }",
        "        if (k < 0) { return; }",
        "        var price = (ev.price === undefined || ev.price === null) ? D.kline.closes[k] : ev.price;",
        "        var posEv = (k >= D.kline.dates.length * 0.82) ? 'left' : ((k <= D.kline.dates.length * 0.12) ? 'right' : (i % 2 === 0 ? 'top' : 'bottom'));",
        "        var distEv = (posEv === 'left' || posEv === 'right') ? 8 : 6;",
        "        mpData.push({ name: ev.name || ev.label, coord: [k, price], value: ev.label || ev.name, symbol: 'circle', symbolSize: 9,",
        "          itemStyle: { color: ev.color || '#C0392B' },",
        "          label: { show: true, position: posEv, distance: distEv, fontSize: 10, color: '#333', backgroundColor: '#fff', padding: [1, 3], borderRadius: 3 } });",
        "      });",
        "      kSeries.push({ name: D.kline.seriesName, type: 'line', smooth: false, showSymbol: false, lineStyle: { color: '#1F4E79', width: 2.2 }, data: D.kline.closes,",
        "        markPoint: mpData.length ? { animation: false, data: mpData } : undefined });",
        "      kSeries.push({ name: 'MA20', type: 'line', smooth: true, showSymbol: false, lineStyle: { color: '#E67E22', width: 1.4, type: 'dashed' }, data: D.kline.ma20 });",
        "      kSeries.push({ name: 'MA60', type: 'line', smooth: true, showSymbol: false, lineStyle: { color: '#1E8449', width: 1.4 }, data: D.kline.ma60 });",
        "      var kBottom = fitLegend(elKline, kLegend, 11, 44, 280);",
        "      var cKline = echarts.init(elKline);",
        "      cKline.setOption({",
        "        tooltip: { trigger: 'axis', axisPointer: { type: 'cross' } },",
        "        legend: { bottom: 4, left: 'center', data: kLegend },",
        "        grid: { left: 16, right: 16, top: 44, bottom: kBottom, containLabel: true },",
        "        xAxis: { type: 'category', data: D.kline.dates, axisLabel: { fontSize: 11 } },",
        "        yAxis: kYAxis,",
        "        series: kSeries",
        "      });",
        "      refits.push(function () { cKline.setOption({ grid: { bottom: fitLegend(elKline, kLegend, 11, 44, 280) } }); cKline.resize(); });",
        "    } else {",
        "      elKline.style.display = 'flex';",
        "      elKline.style.alignItems = 'center';",
        "      elKline.style.justifyContent = 'center';",
        "      elKline.style.color = '#8A9099';",
        "      elKline.style.height = '120px';",
        "      elKline.innerHTML = '未传入日线序列（可通过 --kline 或 html_content.json.kline 注入近一年行情与事件标注）';",
        "    }",
        "  }",
        "",
        "  // 3. #chart-rev (全正堆叠，含负分组；按估值方法自适应)",
        "  var elRev = document.getElementById('chart-rev');",
        "  if (elRev) {",
        "    var revLegend = D.rev.segments.map(function(s){ return s.name; });",
        "    var revSeries = D.rev.segments.map(function(s){",
        "      var item = { name: s.name, type: 'bar', itemStyle: { color: s.color }, data: s.values };",
        "      if (D.rev.stacked) item.stack = 'rev';",
        "      if (!D.rev.showLine) item.label = { show: true, position: 'top', fontSize: 10 };",
        "      return item;",
        "    });",
        "    var revYAxis = [{ type: 'value', name: D.unit, splitLine: { lineStyle: { color: '#ECEEF1' } } }];",
        "    if (D.rev.showLine) {",
        "      revLegend.push(D.rev.lineName);",
        "      revYAxis.push({ type: 'value', name: D.rev.rightAxisName, splitLine: { show: false }, axisLabel: { formatter: '{value}%' } });",
        "      revSeries.push({",
        "        name: D.rev.lineName, type: 'line', yAxisIndex: 1, symbolSize: 7,",
        "        lineStyle: { color: '#C0392B', width: 2.2 }, itemStyle: { color: '#C0392B' },",
        "        label: { show: true, position: 'top', distance: 4, formatter: function(p){ return (p.value === null || p.value === undefined) ? '' : p.value + '%'; }, fontSize: 10, color: '#C0392B', backgroundColor: '#fff', padding: [1, 3], borderRadius: 3 },",
        "        data: D.rev.yoy",
        "      });",
        "    }",
        "    var revBottom = fitLegend(elRev, revLegend, 11, 36, 250);",
        "    var cRev = echarts.init(elRev);",
        "    cRev.setOption({",
        "      tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' } },",
        "      legend: { bottom: 4, left: 'center', textStyle: { fontSize: 11 }, data: revLegend },",
        "      grid: { left: 16, right: 16, top: 36, bottom: revBottom, containLabel: true },",
        "      xAxis: { type: 'category', data: D.rev.years, axisLabel: { fontSize: 11 } },",
        "      yAxis: revYAxis,",
        "      series: revSeries",
        "    });",
        "    refits.push(function () { cRev.setOption({ grid: { bottom: fitLegend(elRev, revLegend, 11, 36, 250) } }); cRev.resize(); });",
        "  }",
        "",
        "  // 4. #chart-ufcf (分组柱状图 / SOTP 估值桥)",
        "  var elUfcf = document.getElementById('chart-ufcf');",
        "  if (elUfcf) {",
        "    var mapBarData = function(arr, color) {",
        "      return arr.map(function(v){",
        "        var c = D.ufcf.isBridge ? (v >= 0 ? '#1F4E79' : '#C0392B') : color;",
        "        return { value: v, itemStyle: { color: c, borderRadius: v >= 0 ? [3,3,0,0] : [0,0,3,3] }, label: { show: true, position: v >= 0 ? 'top' : 'bottom', fontSize: 10 } };",
        "      });",
        "    };",
        "    var uLegend = D.ufcf.isBridge ? [D.ufcf.s1Name] : [D.ufcf.s1Name, D.ufcf.s2Name];",
        "    var uSeries = [{ name: D.ufcf.s1Name, type: 'bar', barGap: '15%', itemStyle: { color: '#1F4E79' }, data: mapBarData(D.ufcf.ufcf, '#1F4E79') }];",
        "    if (!D.ufcf.isBridge) {",
        "      uSeries.push({ name: D.ufcf.s2Name, type: 'bar', itemStyle: { color: '#2E86AB' }, data: mapBarData(D.ufcf.pv, '#2E86AB') });",
        "    }",
        "    var uBottom = fitLegend(elUfcf, uLegend, 11, 36, 250);",
        "    var cUfcf = echarts.init(elUfcf);",
        "    cUfcf.setOption({",
        "      tooltip: { trigger: 'axis', axisPointer: { type: 'shadow' }, valueFormatter: function(v){ return Number(v).toFixed(1) + ' ' + D.unit; } },",
        "      legend: { bottom: 4, left: 'center', data: uLegend },",
        "      grid: { left: 16, right: 16, top: 36, bottom: uBottom, containLabel: true },",
        "      xAxis: { type: 'category', data: D.ufcf.years, axisLabel: { fontSize: 11 } },",
        "      yAxis: { type: 'value', name: D.unit, splitLine: { lineStyle: { color: '#ECEEF1' } } },",
        "      series: uSeries",
        "    });",
        "    refits.push(function () { cUfcf.setOption({ grid: { bottom: fitLegend(elUfcf, uLegend, 11, 36, 250) } }); cUfcf.resize(); });",
        "  }",
        "  window.__ratingRefit = function () { for (var i = 0; i < refits.length; i++) { refits[i](); } };",
        "})();",
        "</script>",
    ]
    return "\n".join(js_lines)


def render_html(
    M: Dict[str, Any],
    R: Dict[str, Any],
    rating: Optional[Dict[str, Any]],
    C: Dict[str, Any],
    kline_override: Optional[Dict[str, Any]],
    template_path: str,
    echarts_path: str,
    inline_echarts: bool,
    reverse_dcf: Optional[Dict[str, Any]] = None,
) -> str:
    with open(template_path, "r", encoding="utf-8") as f:
        tpl = f.read()

    if inline_echarts and os.path.exists(echarts_path):
        with open(echarts_path, "r", encoding="utf-8") as ef:
            echarts_code = ef.read().replace("</script>", "<\\/script>")
        echarts_tag = f"<script>\n{echarts_code}\n</script>"
    else:
        echarts_tag = (
            '<script src="echarts.min.js"></script>\n'
            "<script>if(!window.echarts){document.write('<script src=\"https://cdn.jsdelivr.net/npm/echarts@5.5.0/dist/echarts.min.js\"><'+'/script>');}</script>"
        )

    meta = get_method_meta(M, R)
    vm = meta["valuation_method"]
    cur_px = float(M["current_price"])
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    rep_ccy = M.get("currency", "CNY")
    unit = M.get("unit", f"百万{rep_ccy}")
    fx_rate = float(M.get("fx_rate", 1.0))
    shares = float(M["shares"])

    weighted = R.get("weighted")
    fva = R.get("fair_value_anchor") if isinstance(R.get("fair_value_anchor"), dict) else None
    raw_sv = str(R.get("schema_version") or M.get("schema_version") or "1.0").strip().lstrip("vV")
    sv_major = int(raw_sv.split(".")[0]) if raw_sv.split(".")[0].isdigit() else 1
    use_v4_anchor = bool(sv_major >= 4 and fva and fva.get("value") is not None)
    anchor_badge_note = ""
    if use_v4_anchor:
        dcf_mid = float(fva["value"])
        dcf_pgm = float(weighted["weighted_pgm"]) if weighted else float(R["base"]["pgm"]["value_per_share"])
        dcf_em = float(weighted["weighted_em"]) if weighted else float(R["base"]["em"]["value_per_share"])
        dev_obj = fva.get("deviation_vs_anchor") or {"deviation_pct": round((cur_px - dcf_mid) / dcf_mid * 100.0, 2) if dcf_mid > 0 else None, "signal": "主估值锚"}
        upside = fva.get("upside_vs_current_pct")
        if fva.get("switched"):
            anchor_badge_note = f"（已切回主估值 M1：{fva.get('anchor_source')}）"
    elif weighted:
        dcf_mid = float(weighted["weighted_mid"])
        dcf_pgm = float(weighted["weighted_pgm"])
        dcf_em = float(weighted["weighted_em"])
        dev_obj = weighted["deviation_vs_weighted"]
        upside = weighted.get("upside_vs_current_pct")
    else:
        dcf_mid = float(R["valuation_range"]["base_mid"])
        dcf_pgm = float(R["base"]["pgm"]["value_per_share"])
        dcf_em = float(R["base"]["em"]["value_per_share"])
        dev_val = round((cur_px - dcf_mid) / dcf_mid * 100.0, 2) if dcf_mid > 0 else None
        dev_obj = {"deviation_pct": dev_val, "signal": "基准区间"}
        upside = round((dcf_mid / cur_px - 1.0) * 100.0, 2) if cur_px > 0 else None

    dev_pct = dev_obj.get("deviation_pct")
    dev_str = f"{dev_pct:+.2f}%" if dev_pct is not None else "N/A"
    # 偏离度为负表示低估（绿/down 或 accent），为正表示高估（红/up）
    dev_cls = "down" if (dev_pct is not None and dev_pct <= -15.0) else ("up" if (dev_pct is not None and dev_pct >= 15.0) else "acc")

    mkt_cap_rep = cur_px * fx_rate * shares
    net_debt = _sfloat(R.get("net_debt"), 0.0) or 0.0
    net_cash = -net_debt

    # KPI 4 & KPI 5 按 valuation_method 动态适配（0 None 穿透）
    projs = (R.get("base") or {}).get("projections") or []
    kpi4_def_lbl = "远期 PE"
    fwd_pe_def = "—"
    pe_note_def = "请于 html_content.json 填入归母净利口径远期 PE"
    if vm == "residual_income":
        fin = R.get("financials") or {}
        bvps_rep = _sfloat(fin.get("bvps_current"))
        wpb = _sfloat(fin.get("warranted_pb"))
        epb = _sfloat(fin.get("exit_pb"))
        re_v = _sfloat(R.get("cost_of_equity_re", R.get("wacc")))
        cur_pb = (cur_px * fx_rate / bvps_rep) if (bvps_rep and bvps_rep > 0) else None
        kpi4_def_lbl = "现价 / 理论 P/B"
        fwd_pe_def = f"{cur_pb:.2f}x" if cur_pb is not None else "—"
        pe_note_def = (
            f"理论 Warranted P/B {(f'{wpb:.2f}x' if wpb is not None else '—')}｜退出 P/B {(f'{epb:.2f}x' if epb is not None else '—')}"
        )
        f_projs = fin.get("projections_detail") or projs
        r0 = _sfloat(f_projs[0].get("roe")) if f_projs else None
        rl = _sfloat(f_projs[-1].get("roe")) if f_projs else None
        kpi5_def_lbl = "BVPS & ROE"
        kpi5_def_val = f"{bvps_rep:.2f} {rep_ccy}" if bvps_rep is not None else "—"
        roe_s = f"ROE {r0 * 100:.1f}%→{rl * 100:.1f}%" if (r0 is not None and rl is not None) else "PB-ROE 权益滚动"
        re_s = f"｜re {re_v * 100:.2f}%" if re_v is not None else ""
        kpi5_def_note = f"{roe_s}{re_s}"
    elif vm == "rnpv":
        rn = R.get("rnpv") or {}
        pk_m = _sfloat(rn.get("peak_sales_multiple"))
        pk_s = _sfloat(rn.get("total_risk_adj_peak_sales"))
        tot_rnpv = _sfloat(rn.get("total_pipeline_rnpv"))
        rw = _sfloat(rn.get("cash_runway_years"))
        gap = _sfloat(rn.get("pre_launch_funding_gap"))
        # 创新药 eps is None 时绝不渲染假 PE，改展管线 rNPV 与现金跑道
        kpi4_def_lbl = "管线 rNPV 合计"
        fwd_pe_def = f"{tot_rnpv:,.1f}" if tot_rnpv is not None else "—"
        pk_m_txt = f"{pk_m:.1f}x" if pk_m is not None else "—"
        pe_note_def = f"{unit}｜风险调整峰值销售 {(f'{pk_s:,.1f}' if pk_s is not None else '—')}（校验倍数 {pk_m_txt}）"
        kpi5_def_lbl = "逐年现金跑道"
        kpi5_def_val = f"{rw:.1f} 年" if rw is not None else "正向/充足"
        gap_txt = f"｜上市前缺口 {gap:,.1f}" if (gap is not None and gap > 0) else ""
        kpi5_def_note = f"净现金 {net_cash:,.1f} {unit}{gap_txt}"
    elif vm == "sotp":
        so = R.get("sotp") or {}
        imp_hd = _sfloat(so.get("implied_holding_discount"))
        hd = _sfloat(so.get("holding_discount"))
        shd = _sfloat(so.get("stress_holding_discount"))
        pre_nav = _sfloat(so.get("pre_discount_nav"))
        gav = _sfloat(so.get("gross_asset_value"))
        n_parts = len(so.get("parts_summary") or [])
        kpi4_def_lbl = "现价隐含控股折价"
        fwd_pe_def = f"{imp_hd * 100:.1f}%" if imp_hd is not None else "—"
        pe_note_def = (
            f"模型基准折价 {(f'{hd * 100:.1f}%' if hd is not None else '—')}｜压力折价 {(f'{shd * 100:.1f}%' if shd is not None else '—')}"
        )
        pre_nav_sh = (pre_nav / shares / fx_rate) if (pre_nav is not None and shares > 0 and fx_rate > 0) else None
        kpi5_def_lbl = "折前归母 NAV / 股"
        kpi5_def_val = f"{pre_nav_sh:.2f} {p_ccy}" if pre_nav_sh is not None else "—"
        kpi5_def_note = f"分部总估值 {(f'{gav:,.1f}' if gav is not None else '—')} {unit}（{n_parts} 分部）"
    else:
        if net_cash > 0 and mkt_cap_rep > 0:
            kpi5_def_lbl = "净现金安全垫"
            kpi5_def_val = f"{net_cash / mkt_cap_rep * 100:.1f}%"
            kpi5_def_note = f"{net_cash:,.1f} {unit}（每股 {net_cash / shares / fx_rate:.2f} {p_ccy}）"
        else:
            kpi5_def_lbl = "净负债 / 市值"
            kpi5_def_val = f"{(net_debt / mkt_cap_rep * 100):.1f}%" if mkt_cap_rep > 0 else "—"
            kpi5_def_note = f"净负债 {net_debt:,.1f} {unit}"

        bu_pe_idx = next((i for i, p in enumerate(projs) if p.get("implied_pe") is not None), None)
        all_eps_none = bool(projs) and all(p.get("eps") is None for p in projs)
        has_loss = bool(projs) and any(
            p.get("attributable_net_income") is not None and float(p["attributable_net_income"]) <= 0
            for p in projs
        )
        if bu_pe_idx is not None:
            p0 = projs[bu_pe_idx]
            fwd_pe_def = f"{float(p0['implied_pe']):.1f}x"
            eps_txt = f"EPS {float(p0['eps']):.2f} {rep_ccy}" if p0.get("eps") is not None else "自下而上归母净利口径"
            pe_note_def = f"{p0['year']}E 归母净利口径（{eps_txt}）"
            if p0.get("disc_t") == 0 and bu_pe_idx + 1 < len(projs) and projs[bu_pe_idx + 1].get("implied_pe") is not None:
                p1 = projs[bu_pe_idx + 1]
                pe_note_def += f"｜{p1['year']}E {float(p1['implied_pe']):.1f}x"
        elif has_loss and not all_eps_none:
            kpi4_def_lbl = "远期 PE"
            fwd_pe_def = "不适用"
            pe_note_def = "预测期含亏损，暂不适用 PE 口径"
        elif projs and _sfloat(projs[0].get("nopat"), 0.0) and projs[0]["nopat"] > 0 and mkt_cap_rep > 0:
            fwd_pe_def = f"{mkt_cap_rep / projs[0]['nopat']:.1f}x"
            pe_note_def = f"{projs[0]['year']}E EV/NOPAT 近似参考（建议填入 GAAP PE）"

    # 纯三维股票评级字段（优先 content.json，其次 rating_result.json；严禁任何仓位字段）
    r_obj = rating or {}
    rating_code = C.get("rating_code") or (r_obj.get("rating") or r_obj.get("rating_code") or "待定")
    comp_grade = C.get("company_grade") or (r_obj.get("company") or r_obj.get("company_grade") or "—")
    size_val = r_obj.get("size") if r_obj.get("size") is not None else r_obj.get("size_grade")
    size_grade = C.get("size_grade") or (str(size_val) if size_val is not None else "—")
    strat_grade = C.get("strategy_grade") or (r_obj.get("strategy") or r_obj.get("final_strategy") or r_obj.get("strategy_grade") or "—")
    speed_grade = C.get("speed_grade") or (r_obj.get("speed_grade") or "—")
    conf_key = str(r_obj.get("confidence") or "").lower()
    conf_txt = C.get("confidence") or (CONF_CN.get(conf_key, r_obj.get("confidence") or "—") if r_obj else "—")
    action_signal = C.get("action_signal") or r_obj.get("action_signal") or r_obj.get("signal") or "待 rating_engine.py 核定"

    req_strat = r_obj.get("requested_strategy")
    veto_note_html = ""
    if req_strat and str(req_strat).upper() != str(strat_grade).upper():
        veto_note_html = f' ｜ <span class="badge b-warn">策略由 {esc_plain(req_strat)} 自动降档至 {esc_plain(strat_grade)}</span>'

    res_score_num = _extract_resonance_score(rating)
    res_score_txt = C.get("resonance_score") or _fmt_resonance_score(res_score_num)
    res_action_txt = C.get("resonance_action") or _resonance_action_from_rating(rating, res_score_num)
    cov_banner_html = build_coverage_banner_html(M, R, rating)
    div_banner_html = build_divergence_banner_html(M, R, meta)

    # 终值警示自动拼接到默认 scenario_note（按方法安全适配）
    tv_pgm_raw = _sfloat(((R.get("base") or {}).get("pgm") or {}).get("terminal_value_share_of_ev"))
    tv_em_raw = _sfloat(((R.get("base") or {}).get("em") or {}).get("terminal_value_share_of_ev"))
    tv_warn = ""
    if vm in ("dcf", "residual_income") and tv_pgm_raw is not None and tv_em_raw is not None and (tv_pgm_raw > 0 or tv_em_raw > 0):
        tv_pgm = tv_pgm_raw * 100.0
        tv_em = tv_em_raw * 100.0
        if tv_pgm > 75.0 or tv_em > 75.0:
            tv_warn = (
                f"<b>终值警示</b>：基准 {meta['m1_short']}/{meta['m2_short']} 终值占比分别达 "
                f"<b>{tv_pgm:.1f}% / {tv_em:.1f}%</b>（>75% 警戒线），对终值与 {meta['disc_rate_name']} 假设高度敏感。"
            )
        else:
            tv_warn = f"基准 {meta['m1_short']}/{meta['m2_short']} 终值占比为 {tv_pgm:.1f}% / {tv_em:.1f}%。"
    default_scen_note = (
        f"注：概率加权估值中枢 <b>{dcf_mid:.2f} {p_ccy}</b>（{meta['m1_short']} {dcf_pgm:.2f} / {meta['m2_short']} {dcf_em:.2f}），"
        f"相对现价 {cur_px:.2f} {p_ccy} 偏离 <b>{dev_str}</b>（{dev_obj.get('signal') or ''}）。{tv_warn}"
    )

    fx_note_def = f"1 {p_ccy} = {fx_rate} {rep_ccy}" if p_ccy != rep_ccy else f"同币种（{rep_ccy}，汇率 1.0）"
    gov_sum = R.get("governance_summary") if isinstance(R.get("governance_summary"), dict) else None
    if gov_sum:
        hc_pct = float(gov_sum.get("effective_cash_haircut_pct") or 0.0) * 100.0
        veto_note_html += f' ｜ <span class="badge b-info">治理 {gov_sum.get("total_score")}/16 · 净现金折价 {hc_pct:.0f}%</span>'
    fade_chk = R.get("terminal_fade_check") if isinstance(R.get("terminal_fade_check"), dict) else None
    if fade_chk and fade_chk.get("high_tv_tier") in ("elevated", "extreme"):
        veto_note_html += f' ｜ <span class="badge b-warn">衰减终值对照 {float(fade_chk.get("vps_fade") or 0):.2f} ({fade_chk.get("fade_years_used")}Y Fade)</span>'

    repl = {
        "{{ECHARTS_SCRIPT_TAG}}": echarts_tag,
        "{{COMPANY_NAME}}": C.get("company_name") or M.get("name") or "未命名公司",
        "{{TICKER}}": C.get("ticker") or M.get("code") or "",
        "{{RATING_CODE}}": rating_code,
        "{{PRICE_DATE}}": C.get("price_date") or M.get("price_date") or "最新收盘",
        "{{FIN_DATE}}": C.get("fin_date") or f"FY{M.get('base_year') or ''}",
        "{{VALUATION_CCY}}": C.get("valuation_ccy") or p_ccy,
        "{{FX_NOTE}}": C.get("fx_note") or fx_note_def,
        "{{CONFIDENCE}}": conf_txt,
        "{{RIGOR_BADGE_HTML}}": C.get("rigor_badge_html") if C.get("rigor_badge_html") is not None else build_rigor_badge_html(R),
        "{{COVERAGE_BANNER_HTML}}": cov_banner_html,
        "{{COMPANY_GRADE}}": comp_grade,
        "{{SIZE_GRADE}}": size_grade,
        "{{STRATEGY_GRADE}}": strat_grade,
        "{{ACTION_SIGNAL}}": esc_plain(action_signal),
        "{{SPEED_GRADE}}": speed_grade,
        "{{VETO_NOTE_HTML}}": veto_note_html,
        "{{RESONANCE_SCORE}}": res_score_txt,
        "{{RESONANCE_ACTION}}": res_action_txt,
        "{{DIVERGENCE_BANNER_HTML}}": div_banner_html,
        "{{PRICE_CCY}}": p_ccy,
        "{{CURRENT_PRICE}}": C.get("current_price") or f"{cur_px:.2f}",
        "{{PRICE_SUBNOTE}}": C.get("price_subnote") or f"{M.get('price_date') or ''} 收盘",
        "{{VAL_MID_LABEL}}": C.get("val_mid_label") or meta["mid_label"],
        "{{VAL_DEV_LABEL}}": C.get("val_dev_label") or meta["dev_label"],
        "{{KPI4_LABEL}}": C.get("kpi4_label") or kpi4_def_lbl,
        "{{DCF_MID}}": C.get("dcf_mid") or f"{dcf_mid:.2f}",
        "{{DCF_SUBNOTE}}": C.get("dcf_subnote") or f"{meta['m1_short']} {dcf_pgm:.2f} / {meta['m2_short']} {dcf_em:.2f}{anchor_badge_note}",
        "{{DEVIATION_CLASS}}": C.get("deviation_class") or dev_cls,
        "{{DEVIATION_PCT}}": C.get("deviation_pct") or dev_str,
        "{{DEVIATION_SUBNOTE}}": C.get("deviation_subnote") or (
            f"{dev_obj.get('signal') or ''}｜潜在空间 {upside:+.1f}%" if upside is not None else (dev_obj.get("signal") or "")
        ),
        "{{FORWARD_PE}}": C.get("forward_pe") or fwd_pe_def,
        "{{PE_SUBNOTE}}": C.get("pe_subnote") or pe_note_def,
        "{{KPI5_LABEL}}": C.get("kpi5_label") or kpi5_def_lbl,
        "{{KPI5_VAL}}": C.get("kpi5_val") or kpi5_def_val,
        "{{KPI5_SUBNOTE}}": C.get("kpi5_subnote") or kpi5_def_note,
        "{{ONE_LINE_THESIS}}": C.get("one_line_thesis") or "请在 html_content.json 中填入 one_line_thesis 一句话主逻辑。",
        "{{SCENARIO_NOTE}}": C.get("scenario_note") or default_scen_note,
        "{{KLINE_NOTE}}": C.get("kline_note") or "近一年日线收盘走势、均线与关键事件节点复盘。",
        "{{NARRATIVE_TITLE}}": C.get("narrative_title") or "当前市场主导叙事",
        "{{NARRATIVE_HTML}}": render_list_or_html(C.get("narrative_html") or C.get("narrative")),
        "{{NARRATIVE_MAPPING_HTML}}": render_list_or_html(C.get("narrative_mapping_html") or C.get("narrative_mapping")),
        "{{FOUR_VARS_ROWS}}": render_four_vars_rows(C.get("four_vars_rows") or C.get("four_vars")),
        "{{SEC4_TITLE}}": C.get("sec4_title") or meta["sec4_title"],
        "{{CHART3_TITLE}}": C.get("chart3_title") or meta["chart3_title"],
        "{{CHART4_TITLE}}": C.get("chart4_title") or meta["chart4_title"],
        "{{BUSINESS_DRIVERS_HTML}}": C.get("business_drivers_html") if C.get("business_drivers_html") is not None else build_business_drivers_html(M, R),
        "{{SEC5_TITLE}}": C.get("sec5_title") or meta["sec5_title"],
        "{{SENS1_TITLE}}": C.get("sens1_title") or meta["sens1_title"],
        "{{SENS2_TITLE}}": C.get("sens2_title") or meta["sens2_title"],
        "{{SENS_PGM_TABLE}}": build_sens_table(
            R.get("sensitivity_pgm"),
            cur_px,
            is_pgm=True,
            corner=meta["sens1_corner"],
            row_fmt=meta["sens1_row_fmt"],
            col_fmt=meta["sens_col_fmt"],
        ),
        "{{SENS_EM_TABLE}}": build_sens_table(
            R.get("sensitivity_em"),
            cur_px,
            is_pgm=False,
            corner=meta["sens2_corner"],
            row_fmt=meta["sens2_row_fmt"],
            col_fmt=meta["sens_col_fmt"],
        ),
        "{{DCF_V2_META_HTML}}": C.get("dcf_v2_meta_html") if C.get("dcf_v2_meta_html") is not None else (
            build_dcf_v2_meta_html(M, R, C=C, reverse_dcf=reverse_dcf)
        ),
        "{{RESONANCE_ROWS}}": render_resonance_rows(C.get("resonance_rows") or C.get("resonance"), rating),
        "{{RATING_DETAIL_HTML}}": C.get("rating_detail_html") or build_rating_detail_from_json(rating, R),
        "{{CATALYST_HTML}}": render_list_or_html(C.get("catalyst_html") or C.get("catalysts")),
        "{{RISK_HTML}}": render_list_or_html(C.get("risk_html") or C.get("risks")),
        "{{DIAGNOSTICS_DRAWER_HTML}}": build_diagnostics_drawer_html(M, R),
        "{{CHART_INIT_JS}}": build_chart_js(M, R, C, kline_override),
    }

    # 支持 content.json["overrides"] 直接覆写任意 {{KEY}}
    for k, v in (C.get("overrides") or {}).items():
        key = k if k.startswith("{{") else "{{" + k + "}}"
        repl[key] = "" if v is None else str(v)

    out = tpl
    for k, v in repl.items():
        out = out.replace(k, "" if v is None else str(v))
    return out


def dump_starter_content(path: str) -> None:
    """输出 html_content.json 骨架。

    骨架刻意不预填任何评级判断值：公司 / 数字 / 策略评级、结构化共振维度、置信度与作废红线一律取自
    rating_result.json；财务截止期与核心估值乘数取自 model.json / dcf_result.json。
    下划线开头的键（_help）只是填写说明，渲染器不读取。
    """
    skeleton = {
        "_help": {
            "用法": "只写定性内容；未填写的键会被自检判为「内容未填写」并以非 0 退出，临时预览可加 --allow-incomplete。",
            "必填": "one_line_thesis；fin_date（最新财报截止期与审计状态，如「FY2025 经审计 / 3Q26 未经审计」）；"
                    "下列列表字段、data_gaps 与 kline.dates 全部不能留空；DCF 标的建议填入归母净利口径 forward_pe。",
            "列表字段": "narrative / narrative_mapping / monitor_discipline / catalysts / risks 为 [{title, body}]；"
                      "four_vars 为 [{name, badge(ok|warn|no), verdict, evidence, impact}]；"
                      "resonance 为 [{dim, badge, verdict, evidence, is_summary}]（若已提供 rating_result.json 的 resonance_dims 可自动生成）；"
                      "data_gaps 为字符串或 [{title, body}]。",
            "可选覆写": "fin_date / forward_pe / pe_subnote / company_grade / size_grade / strategy_grade / "
                      "resonance_score / resonance_action / rating_code 默认不必填；填写时评级与共振分值"
                      "必须与 rating_result.json 一致，否则自检报错。",
            "scenario_anchors": "[{label, value, color?, position?}]：估值锚图上的额外参考线（如卖方目标均价）；留空则自动标注每股净现金/BVPS/折前NAV。",
            "kline": "dates / closes / volumes（与 dates 等长）/ events：[{name, date, price?}]；也可用 --kline 单独传 kline.json。",
        },
        "one_line_thesis": "",
        "narrative_title": "",
        "narrative": [],
        "narrative_mapping": [],
        "four_vars": [],
        "resonance": [],
        "monitor_discipline": [],
        "catalysts": [],
        "risks": [],
        "data_gaps": "",
        "scenario_anchors": [],
        "kline": {"dates": [], "closes": [], "volumes": [], "events": []},
    }
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(skeleton, f, ensure_ascii=False, indent=2)
    print(f"[render_core_html] 已生成内容模板：{path}")


# 渲染后自检用的标记：这些文字只会由渲染器的兜底逻辑产生，出现在成品里即说明内容未填写
HINT_MISSING = (">待核验<", ">待补充<", "请在 html_content.json", "未提供 rating_result.json")
HINT_PE = "请于 html_content.json"  # 远期 PE 未填入时的近似值提示，只告警
PLACEHOLDER_TEXTS = {"...", "…", "……", "待补充", "待定"}
FORBIDDEN_PATTERNS = (
    ("旧品牌词", re.compile("\u5eb7\u66fc\u5fb7|Com" + "mando", re.I)),
    ("禁用资金分配词", re.compile(
        "position_" + "size|\u6267\u884c\u4ed3\u4f4d|\u4e09\u6279\u5efa\u4ed3|"
        "\u516c\u5f0f\u4ed3\u4f4d\u4e0a\u9650|\u5355\u53ea\u6807\u7684\u7edd\u5bf9\u5c01\u9876|"
        "\u516c\u5f0f\u4e0a\u9650[^\n]{0,12}\u4ed3\u4f4d"
    )),
)
REQUIRED_LIST_KEYS = (
    "narrative",
    "narrative_mapping",
    "four_vars",
    "resonance",
    "monitor_discipline",
    "catalysts",
    "risks",
)


def _has_placeholder(obj: Any) -> bool:
    if isinstance(obj, str):
        return obj.strip() in PLACEHOLDER_TEXTS
    if isinstance(obj, list):
        return any(_has_placeholder(x) for x in obj)
    if isinstance(obj, dict):
        return any(_has_placeholder(v) for v in obj.values())
    return False


def _parse_resonance_float(val: Any) -> Optional[float]:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return float(val)
    m = re.search(r"(\d+(?:\.\d+)?)\s*/\s*4", str(val))
    return float(m.group(1)) if m else None


def _check_rating_consistency(C: Dict[str, Any], rating: Optional[Dict[str, Any]]) -> List[str]:
    """内容文件里若填写了评级字段，必须与 rating_result.json（单源真值）一致（数值比对，支持 3.5/4）。"""
    if not rating:
        return []
    errs: List[str] = []
    key_pairs = (
        ("rating_code", ("rating", "rating_code")),
        ("company_grade", ("company", "company_grade")),
        ("size_grade", ("size", "size_grade")),
        ("strategy_grade", ("strategy", "final_strategy", "strategy_grade")),
    )
    for c_key, r_keys in key_pairs:
        given = str(C.get(c_key) or "").strip().upper()
        truth_raw = next((rating.get(rk) for rk in r_keys if rating.get(rk) is not None and str(rating.get(rk)).strip() != ""), None)
        truth = str(truth_raw or "").strip().upper()
        if given and truth and not given.startswith(truth):
            errs.append(
                f"{c_key} 填的是「{str(C.get(c_key)).strip()}」，"
                f"与 rating_result.json 的 {r_keys[0]}={truth} 不一致"
            )
    given_rs = C.get("resonance_score")
    if given_rs is not None and str(given_rs).strip():
        truth_num = _extract_resonance_score(rating)
        given_num = _parse_resonance_float(given_rs)
        if truth_num is not None and (given_num is None or abs(given_num - truth_num) > 1e-6):
            errs.append(
                f"resonance_score 填的是「{given_rs}」，"
                f"与 rating_result.json 的结构化共振分值 {truth_num:g}/4 不一致"
            )
    return errs


def self_check(
    html_out: str,
    C: Dict[str, Any],
    rating: Optional[Dict[str, Any]],
    kline_override: Optional[Dict[str, Any]],
    allow_incomplete: bool = False,
):
    """渲染后自检，返回 (problems, warnings, 被放行的未填写项数)；problems 非空时应以非 0 退出。

    incomplete 类（内容未填写 / 占位符残留）在 allow_incomplete 时降级为告警；
    hard 类（模板占位符、残留 Markdown、禁用词、评级与 rating_result.json 不一致）不可放行。
    """
    hard: List[str] = []
    incomplete: List[str] = []
    warnings: List[str] = []

    body = re.sub(r"<script[\s\S]*?</script>|<style[\s\S]*?</style>", "", html_out, flags=re.I)
    leftovers = re.findall(r"\{\{[A-Z0-9_]+\}\}", body)
    if leftovers:
        hard.append(f"未替换占位符 {len(leftovers)} 处：{leftovers[:5]}")
    md_leaks = re.findall(r"\*\*[^*\n]+\*\*", body)
    if md_leaks:
        hard.append(f"残留 Markdown `**` {len(md_leaks)} 处：{md_leaks[:3]}")
    for lbl, pat in FORBIDDEN_PATTERNS:
        hits = pat.findall(body)
        if hits:
            hard.append(f"页面命中违禁词「{lbl}」{len(hits)} 处：{hits[:3]}")

    for h in HINT_MISSING:
        n = body.count(h)
        if n:
            incomplete.append(f"页面出现「{h}」{n} 处：对应的定性内容未填写")
    if body.count(HINT_PE):
        warnings.append("未填 forward_pe：页面上的远期 PE 是 EV/NOPAT 近似值，正式交付前请改为归母净利口径")

    missing = []
    if not str(C.get("one_line_thesis") or "").strip():
        missing.append("one_line_thesis")
    if not str(C.get("fin_date") or "").strip():
        missing.append("fin_date（财务截止期与审计状态）")
    for k in REQUIRED_LIST_KEYS:
        if k == "resonance" and rating and isinstance(rating.get("resonance_dims"), dict) and rating["resonance_dims"]:
            continue
        if k == "monitor_discipline":
            continue
        v = C.get(k) or C.get(f"{k}_html") or (C.get(f"{k}_rows") if k in ("four_vars", "resonance") else None)
        if not (isinstance(v, list) and v) and not (isinstance(v, str) and v.strip()):
            missing.append(k)
    kline_norm = _normalize_kline_input(kline_override if kline_override is not None else C.get("kline"))
    if not kline_norm.get("dates"):
        missing.append("kline.dates")
    if missing:
        incomplete.append("html_content.json 未填写：" + "、".join(missing))

    fv_list = C.get("four_vars")
    if isinstance(fv_list, list):
        for idx_fv, fv_item in enumerate(fv_list, 1):
            if not isinstance(fv_item, dict):
                continue
            fv_miss = [fk for fk in ("name", "verdict", "evidence", "impact") if not str(fv_item.get(fk) or "").strip()]
            if fv_miss:
                incomplete.append(f"four_vars 第 {idx_fv} 行缺少字段：{'、'.join(fv_miss)}")

    ph = [k for k in ("one_line_thesis",) + tuple(x for x in REQUIRED_LIST_KEYS if x != "monitor_discipline") if C.get(k) is not None and _has_placeholder(C.get(k))]
    if ph:
        incomplete.append("仍是占位符（... / 待补充）：" + "、".join(ph))

    hard.extend(_check_rating_consistency(C, rating))

    problems = hard + ([] if allow_incomplete else incomplete)
    return problems, warnings, (len(incomplete) if allow_incomplete else 0)


def main() -> int:
    parser = argparse.ArgumentParser(description="三维股票评级体系 · 通用离线核心结论 HTML 渲染器 v4.1")
    parser.add_argument("--model", help="model.json 路径")
    parser.add_argument("--dcf", help="dcf_result.json 路径")
    parser.add_argument("--rating", default=None, help="rating_result.json 路径（推荐，自动补全三维评级/结构化共振/置信度/作废红线）")
    parser.add_argument("--position", default=None, help="旧版评级 JSON 兼容入口（已弃用，优先用 --rating，仅读取评级字段）")
    parser.add_argument("--content", default=None, help="html_content.json 路径（正式交付必填：未填写的定性内容会被自检拦下）")
    parser.add_argument("--kline", default=None, help="独立 kline.json 路径（可选，优先于 content.kline）")
    parser.add_argument("--reverse-dcf", dest="reverse_dcf", default=None, help="可选：reverse_dcf_brief.json / reverse_dcf_result.json 路径（未传则自动探测 --dcf 同级目录）")
    parser.add_argument("--template", default=DEFAULT_TEMPLATE, help="HTML 模板路径")
    parser.add_argument("--echarts", default=DEFAULT_ECHARTS, help="本地 echarts.min.js 路径")
    parser.add_argument("--no-inline-echarts", action="store_true", help="不内联 echarts.min.js，改为外链")
    parser.add_argument("--init-content", default=None, help="仅输出一份 html_content.json 模板后退出")
    parser.add_argument("--allow-incomplete", action="store_true", help="草稿预览用：放行未填写的定性内容（只告警不报错）")
    parser.add_argument("-o", "--output", default=None, help="输出 HTML 路径")
    args = parser.parse_args()

    if args.init_content:
        dump_starter_content(args.init_content)
        return 0

    if not args.model or not args.dcf or not args.output:
        parser.error("必须提供 --model、--dcf 与 -o/--output（或使用 --init-content 生成模板）")

    with open(args.model, "r", encoding="utf-8") as f:
        M = json.load(f)
    with open(args.dcf, "r", encoding="utf-8") as f:
        R = json.load(f)
    rating = None
    rating_path = args.rating or args.position
    if rating_path:
        with open(rating_path, "r", encoding="utf-8") as f:
            rating = json.load(f)
    C: Dict[str, Any] = {}
    if args.content:
        with open(args.content, "r", encoding="utf-8") as f:
            C = json.load(f)
    kline_override = None
    if args.kline:
        with open(args.kline, "r", encoding="utf-8") as f:
            kline_override = json.load(f)

    reverse_dcf_obj = None
    rdcf_path = args.reverse_dcf
    if not rdcf_path and args.dcf:
        dcf_dir = os.path.dirname(os.path.abspath(args.dcf))
        for cand_name in ("reverse_dcf_brief.json", "reverse_dcf_result.json"):
            cand_p = os.path.join(dcf_dir, cand_name)
            if os.path.isfile(cand_p):
                rdcf_path = cand_p
                break
    if rdcf_path and os.path.isfile(rdcf_path):
        with open(rdcf_path, "r", encoding="utf-8") as f:
            reverse_dcf_obj = json.load(f)

    html_out = render_html(
        M=M,
        R=R,
        rating=rating,
        C=C,
        kline_override=kline_override,
        template_path=args.template,
        echarts_path=args.echarts,
        inline_echarts=not args.no_inline_echarts,
        reverse_dcf=reverse_dcf_obj,
    )

    os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(html_out)

    problems, warnings, incomplete_left = self_check(
        html_out, C, rating, kline_override, allow_incomplete=args.allow_incomplete
    )

    tag = "OK" if not problems else "FAIL"
    print(
        f"[render_core_html] {tag}: {args.output} "
        f"({len(html_out):,} bytes, inline_echarts={not args.no_inline_echarts})"
    )
    for w in warnings:
        print(f"  [提示] {w}")
    if problems:
        print(f"  自检未通过 {len(problems)} 项：")
        for p in problems:
            print(f"    - {p}")
        return 1
    if incomplete_left:
        print(f"  自检放行（--allow-incomplete）：仍有 {incomplete_left} 项内容未填写，正式交付前须补齐")
    else:
        print("  自检通过：0 未替换占位符、0 残留 Markdown、0 违禁词、0 未填写内容、评级字段与 rating_result.json 一致")
    return 0


if __name__ == "__main__":
    sys.exit(main())
