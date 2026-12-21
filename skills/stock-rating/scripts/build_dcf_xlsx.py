#!/usr/bin/env python3
"""
三维股票评级体系 · 机构级全行业活公式估值 Excel 自动生成器 v3.1 (build_dcf_xlsx.py)

用法：
  .venv/bin/python3 .agents/skills/stock-rating/scripts/build_dcf_xlsx.py \
    <公司名>/_data/model.json -o <公司名>/<公司名>_DCF模型.xlsx \
    [--manifest <公司名>/_data/audit_manifest.json]

特性：
  - 统一 CLI 入口覆盖 4 大估值方法与 8 大行业原型：
      * dcf（周期供需 / 资源矿产 / 消费连锁 / 互联网平台 / 硬科技制造）：内置本模块构建全活公式工作簿
      * residual_income（金融：银行/保险/券商）、rnpv（创新药管线）、sotp（综合集团/地产 RNAV）：
        自动委托同目录 xlsx_alt_builders.py 生成对应全活公式工作簿
  - 100% 向下兼容 v1 与 v2 model.json（旧版 v1 模型无缝生成 10-Sheet 并过六层审计）
  - 去周期化动态行业前置 Sheet（一表搞定，取消独立供需平衡工作簿）：
      * supply_demand / resource_mining -> 行业供需与价格（融合口径裁定/方法论/换算样本/供需爬坡/价格/周期对照/锚点校验）
      * consumer_retail                 -> 行业盘子与门店渠道（行业 TAM + 原生 store_rollforward 开闭店滚动活公式）
      * internet_platform               -> 行业盘子与用户变现（行业 TAM + 原生 user_funnel 用户漏斗与递延收入活公式）
      * hardtech_orders                 -> 下游渗透与订单份额（下游大盘/渗透率/市占率/ASP 年降活公式）
  - 支持全部 9 种分部驱动（新增 store_rollforward / user_funnel）与 3 种毛利模式
  - 严格遵守机构配色规范：蓝色=输入、黑色=同表公式、绿色=跨表引用、浅灰浅蓝=汇总；0 硬编码结果、0 循环引用
"""

import argparse
import json
import os
import re
import sys
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

import dcf_engine  # noqa: E402
from xlsx_layout_and_deepdive import (  # noqa: E402
    auto_fit_workbook,
    build_segment_deep_dive_sheet,
    build_sotp_cross_check_sheet,
    move_sources_last,
)


# =============================================================================
# 通用工具与统一样式
# =============================================================================

def frange(start: float, stop: float, step: float) -> List[float]:
    n = int(round((stop - start) / step))
    return [round(start + i * step, 10) for i in range(n + 1)]


def val_at(param: Any, idx: int, default: float = 0.0) -> float:
    return dcf_engine.val_at(param, idx, default)


def qsh(sheet_name: str) -> str:
    """为包含空格或特殊符号的工作表名添加单引号。"""
    if re.fullmatch(r"[A-Za-z0-9_\u4e00-\u9fff]+", sheet_name):
        return sheet_name
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


def fmt_source_ids(obj: Dict[str, Any]) -> str:
    sids = obj.get("source_ids")
    if isinstance(sids, list) and sids:
        return ", ".join(str(x) for x in sids)
    sid = obj.get("source_id")
    return str(sid) if sid else ""


def fmt_rationale(obj: Dict[str, Any], max_len: int = 800) -> str:
    txt = str(obj.get("rationale") or obj.get("note") or obj.get("basis") or "").strip()
    return txt[:max_len]


def make_styles() -> Dict[str, Any]:
    font_name = "PingFang SC"
    thin = Side(border_style="thin", color="D0D7DE")
    med_navy = Side(border_style="medium", color="1F4E79")
    dbl = Side(border_style="double", color="1F4E79")
    return {
        "f_title": Font(name=font_name, size=14, bold=True, color="FFFFFF"),
        "f_sec": Font(name=font_name, size=10.5, bold=True, color="1F4E79"),
        "f_hdr": Font(name=font_name, size=9.5, bold=True, color="FFFFFF"),
        "f_sub": Font(name=font_name, size=9.5, bold=True, color="16181D"),
        "f_in": Font(name=font_name, size=9.5, bold=False, color="0000CC"),
        "f_in_b": Font(name=font_name, size=9.5, bold=True, color="0000CC"),
        "f_calc": Font(name=font_name, size=9.5, bold=False, color="16181D"),
        "f_calc_b": Font(name=font_name, size=9.5, bold=True, color="16181D"),
        "f_link": Font(name=font_name, size=9.5, bold=False, color="006633"),
        "f_link_b": Font(name=font_name, size=9.5, bold=True, color="006633"),
        "f_note": Font(name=font_name, size=9, italic=True, color="5A6069"),
        "f_pass": Font(name=font_name, size=9.5, bold=True, color="1E6B3A"),
        "f_warn": Font(name=font_name, size=9.5, bold=True, color="9E2A2B"),
        "fill_navy": PatternFill("solid", fgColor="1F4E79"),
        "fill_sub": PatternFill("solid", fgColor="D9E2EC"),
        "fill_key": PatternFill("solid", fgColor="EDF3F9"),
        "fill_zebra": PatternFill("solid", fgColor="F7F9FC"),
        "fill_hi": PatternFill("solid", fgColor="EAF5EE"),
        "fill_lo": PatternFill("solid", fgColor="FBEEEC"),
        "b_grid": Border(left=thin, right=thin, top=thin, bottom=thin),
        "b_tot": Border(top=thin, bottom=dbl, left=thin, right=thin),
        "b_base": Border(left=med_navy, right=med_navy, top=med_navy, bottom=med_navy),
        "al_l": Alignment(horizontal="left", vertical="center", wrap_text=True),
        "al_r": Alignment(horizontal="right", vertical="center"),
        "al_c": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "FMT_NUM": "#,##0.00",
        "FMT_NUM4": "#,##0.0000",
        "FMT_PCT": "0.0%",
        "FMT_PCT2": "0.00%",
        "FMT_DIFF": "+0.0%;-0.0%;0.0%",
        "FMT_PX": "#,##0.00",
        "FMT_MULT": '0.0"x"',
        "FMT_FX": "0.0000",
        "FMT_INT": "#,##0",
    }


def banner(ws, S: Dict[str, Any], max_col: int, title: str, subtitle: str) -> None:
    mc = max(2, max_col)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=mc)
    c1 = ws.cell(1, 1, title)
    c1.font, c1.fill = S["f_title"], S["fill_navy"]
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=mc)
    c2 = ws.cell(2, 1, subtitle)
    c2.font, c2.fill = S["f_note"], S["fill_sub"]
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 16.5


def tbl_hdr(ws, S: Dict[str, Any], row: int, headers: List[str], start_col: int = 1) -> None:
    ws.row_dimensions[row].height = 22
    for i, h in enumerate(headers):
        c = ws.cell(row, start_col + i, h)
        c.font, c.fill, c.alignment, c.border = S["f_hdr"], S["fill_navy"], S["al_c"], S["b_grid"]


def set_widths(ws, widths: List[float]) -> None:
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def style_row(
    ws,
    S: Dict[str, Any],
    row: int,
    max_col: int,
    border_key: str = "b_grid",
    fill_key: Optional[str] = None,
    height: float = 17.5,
) -> None:
    ws.row_dimensions[row].height = height
    bdr = S[border_key]
    fl = S[fill_key] if fill_key else None
    for col in range(1, max_col + 1):
        cell = ws.cell(row, col)
        cell.border = bdr
        if fl is not None:
            cell.fill = fl


def sum_cells_expr(col_l: str, rows: List[int]) -> str:
    if not rows:
        return "=0"
    if len(rows) == 1:
        return f"={col_l}{rows[0]}"
    # 检查是否连续区间
    if rows == list(range(rows[0], rows[-1] + 1)):
        return f"=SUM({col_l}{rows[0]}:{col_l}{rows[-1]})"
    return "=" + "+".join(f"{col_l}{r}" for r in rows)


ARCHETYPE_SHEET_NAMES: Dict[str, str] = {
    "supply_demand": "行业供需与价格",
    "resource_mining": "行业供需与价格",
    "consumer_retail": "行业盘子与门店渠道",
    "internet_platform": "行业盘子与用户变现",
    "hardtech_orders": "下游渗透与订单份额",
}

_CN_NUMS = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十", "十一", "十二"]


def _sec_prefix(idx: int) -> str:
    if 1 <= idx <= len(_CN_NUMS):
        return f"{_CN_NUMS[idx - 1]}、"
    return f"{idx}."


def resolve_valuation_method(M: Dict[str, Any]) -> str:
    """按 v3.0 契约解析估值方法（dcf / residual_income / rnpv / sotp）。"""
    if hasattr(dcf_engine, "resolve_valuation_method"):
        return dcf_engine.resolve_valuation_method(M)
    vm = str(M.get("valuation_method") or "").strip().lower()
    if vm in ("dcf", "residual_income", "rnpv", "sotp"):
        return vm
    arch = str(M.get("archetype") or (M.get("industry_model") or {}).get("archetype") or "").strip().lower()
    if arch == "financials":
        return "residual_income"
    if arch == "biotech_pipeline":
        return "rnpv"
    if arch == "sotp_rnav":
        return "sotp"
    if M.get("financials_model"):
        return "residual_income"
    if M.get("rnpv_model"):
        return "rnpv"
    if M.get("sotp_model"):
        return "sotp"
    return "dcf"


def resolve_dcf_archetype(M: Dict[str, Any]) -> str:
    """解析 DCF 模型的行业原型（用于去周期化动态前置 Sheet 命名与布局）。"""
    ind = M.get("industry_model") or {}
    arch = str(ind.get("archetype") or M.get("archetype") or "").strip().lower()
    if arch in ARCHETYPE_SHEET_NAMES:
        return arch
    segs = M.get("segments") or []
    if any(s.get("driver_type") == "store_rollforward" for s in segs):
        return "consumer_retail"
    if any(s.get("driver_type") == "user_funnel" for s in segs):
        return "internet_platform"
    return "supply_demand"


def resolve_industry_sheet_name(M: Dict[str, Any]) -> str:
    return ARCHETYPE_SHEET_NAMES.get(resolve_dcf_archetype(M), "行业供需与价格")


# =============================================================================
# SHEET: 动态行业前置表（Phase 1：口径/方法论/行业大盘/周期供需/历史周期/锚点）
#   - supply_demand / resource_mining -> 行业供需与价格
#   - consumer_retail                 -> 行业盘子与门店渠道（零产能/供给/缺口词）
#   - internet_platform               -> 行业盘子与用户变现（零产能/供给/缺口词）
#   - hardtech_orders                 -> 下游渗透与订单份额
# =============================================================================

def build_industry_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    forecast_years: List[int],
) -> Dict[str, Any]:
    ind = M.get("industry_model") or {}
    name, code = M["name"], M["code"]
    ind_years = [int(y) for y in (ind.get("years") or forecast_years)]
    HI = len(ind_years)
    H = len(forecast_years)
    ind_unit = ind.get("unit", "")
    archetype = resolve_dcf_archetype(M)
    is_cyclical = archetype in ("supply_demand", "resource_mining")
    has_supply_blocks = bool(
        (is_cyclical or archetype == "hardtech_orders")
        and (ind.get("existing_capacity") or ind.get("expansion_projects") or ind.get("supply_base"))
    )
    use_supply_matrix = is_cyclical or has_supply_blocks
    max_col = max(7, max(HI, H) + 4)

    if is_cyclical:
        b_title = f"{name}（{code}）· 行业供需与价格驱动模型（{ind.get('title') or archetype}）"
        b_sub = f"行业原型：{archetype} ｜ 单位：{ind_unit or '—'} ｜ 蓝=输入、黑=同表活公式 ｜ 一体化内置供需/爬坡/价格/周期对照，联动 Income Forecast"
    elif archetype == "consumer_retail":
        b_title = f"{name}（{code}）· 行业盘子与门店渠道模型（{ind.get('title') or '消费连锁与渠道扩张'}）"
        b_sub = f"行业原型：consumer_retail ｜ 单位：{ind_unit or M.get('unit', '亿元')} ｜ 蓝=输入、黑=同表活公式、绿=跨表引用 ｜ 行业 TAM + 原生开闭店滚动单店模型"
    elif archetype == "internet_platform":
        b_title = f"{name}（{code}）· 行业盘子与用户变现模型（{ind.get('title') or '用户漏斗与流水递延'}）"
        b_sub = f"行业原型：internet_platform ｜ 单位：{ind_unit or M.get('unit', '亿元')} ｜ 蓝=输入、黑=同表活公式、绿=跨表引用 ｜ 行业 TAM + 原生用户漏斗与递延收入确认"
    else:
        b_title = f"{name}（{code}）· 下游渗透与订单份额模型（{ind.get('title') or '下游大盘、渗透率与 ASP 演进'}）"
        b_sub = f"行业原型：{archetype} ｜ 单位：{ind_unit or M.get('unit', '亿元')} ｜ 蓝=输入、黑=同表活公式、绿=跨表引用 ｜ 下游渗透/份额/ASP 联动 Income Forecast"

    banner(ws, S, max_col, b_title, b_sub)

    refs: Dict[str, Any] = {
        "sheet": ws.title,
        "archetype": archetype,
        "is_cyclical": is_cyclical,
        "years": ind_years,
        "year_to_col": {ind_years[t]: get_column_letter(4 + t) for t in range(HI)},
        "cat_demand_rows": {},
        "total_demand_row": None,
        "existing_cap_total_row": None,
        "add_s1_row": None,
        "add_s2_row": None,
        "add_s3_row": None,
        "add_chosen_row": None,
        "supply_low_row": None,
        "supply_mid_row": None,
        "supply_nom_row": None,
        "gap_rate_mid_row": None,
        "gap_rate_low_row": None,
        "px_idx_row": None,
        "imp_px_row": None,
        "driver_rev_rows": {},
        "driver_avg_store_rows": {},
        "driver_store_sales_rows": {},
        "driver_yr_cols": {forecast_years[t]: get_column_letter(4 + t) for t in range(H)},
        "next_row": 4,
        "sec_idx": 1,
    }

    r = 4
    sec_idx = 1

    conv_cfg = ind.get("conversion_factor") or {}
    conv_val = float(conv_cfg.get("value", 1.0))
    conv_div = float(conv_cfg.get("divisor", 1.0))
    pb = ind.get("price_bridge") or {}
    pb_mode = pb.get("mode", "explicit")

    # ---- 控制参数与单位换算（周期/供需型完整展示；非周期仅在显式配置 price_bridge 时展示价格参数）----
    if use_supply_matrix:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}行业控制参数、换算因子与价格传导参数").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["参数名称", "数值", "单位/口径", "说明与依据", "来源编号"])
        r += 1

        ctrl_items = [
            ("换算系数 (Conversion Value)", conv_val, conv_cfg.get("unit", "—"), fmt_rationale(conv_cfg) or conv_cfg.get("name", "物理换算分子"), fmt_source_ids(conv_cfg), S["FMT_NUM4"], "r_conv_val"),
            ("换算除数 (Conversion Divisor)", conv_div, "—", "物理换算分母（默认 1）", "", S["FMT_NUM"], "r_conv_div"),
            ("供给情景开关 (1=A+C / 2=A+B+C / 3=第三方)", int(ind.get("supply_scenario", 1)), "1/2/3", "通过 INDEX 动态切换供给侧扩产情景", "", "0", "r_scn_sw"),
            ("基准产品价格 (Base Price)", float(pb.get("base_price", 1.0)), pb.get("price_unit", "—"), fmt_rationale(pb) or f"价格传导模式={pb_mode}", fmt_source_ids(pb), S["FMT_NUM"], "r_base_px"),
        ]
        if pb_mode == "gap_elasticity":
            ctrl_items.extend([
                ("基准价格指数 (Base Index)", float(pb.get("base_index", 1.0)), "指数", "基期缺口对应价格指数", "", S["FMT_NUM4"], "r_px_base_idx"),
                ("缺口-价格弹性 (Elasticity)", float(pb.get("elasticity", 4.0)), "倍", "价格指数 = BaseIdx + (缺口率 − 参考基线) × 弹性", "", S["FMT_NUM"], "r_px_elast"),
                ("缺口参考基线 (Gap Base Ref)", pb.get("gap_base_ref"), "%", "缺口率平衡锚（留空则引用首年缺口率）", "", S["FMT_PCT2"], "r_gap_base_ref"),
                ("价格指数下限 (Floor)", float(pb.get("floor_index", 0.4)), "指数", "周期谷底价格保护下限", "", S["FMT_NUM4"], "r_px_floor"),
                ("价格指数上限 (Cap)", float(pb.get("cap_index", 2.5)), "指数", "周期高点价格封顶上限", "", S["FMT_NUM4"], "r_px_cap"),
            ])

        for lbl, val, unit_s, desc, src_s, num_fmt, key in ctrl_items:
            ws.cell(r, 1, lbl).font = S["f_sub"]
            c_val = ws.cell(r, 2, val if val is not None else 0.0)
            c_val.font = S["f_in_b"] if key == "r_scn_sw" else S["f_in"]
            c_val.alignment = S["al_r"]
            c_val.number_format = num_fmt
            ws.cell(r, 3, unit_s).alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
            ws.cell(r, 4, desc).font = S["f_note"]
            ws.cell(r, 5, src_s).alignment, ws.cell(r, 5).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, 5, fill_key="fill_key" if key == "r_scn_sw" else None)
            refs[key] = r
            r += 1
        r += 1

        # 物理换算系数交叉验证样本（吸收自原独立供需表 conversion_factor.samples / derivation）
        conv_samples = conv_cfg.get("samples") or conv_cfg.get("derivation") or []
        if conv_samples:
            ws.cell(r, 1, "  ▸ 物理换算系数交叉验证样本（conversion_factor 推导）").font = S["f_sub"]
            r += 1
            tbl_hdr(ws, S, r, ["交叉验证样本", "原始投入量", "对应产出量", "隐含换算系数(活公式)", "相对采用值偏差%", "样本口径说明", "来源"])
            r += 1
            s_start = r
            for smp in conv_samples:
                ws.cell(r, 1, str(smp.get("name") or smp.get("sample") or "")).font = S["f_sub"]
                raw_v = smp.get("raw_val")
                out_v = smp.get("output_val")
                ratio_v = smp.get("ratio")
                if raw_v is not None and out_v is not None:
                    c2 = ws.cell(r, 2, float(raw_v))
                    c2.font, c2.alignment, c2.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                    c3 = ws.cell(r, 3, float(out_v))
                    c3.font, c3.alignment, c3.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                    c4 = ws.cell(r, 4, f"=IF(B{r}<>0,C{r}/B{r},0)")
                    c4.font, c4.alignment, c4.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM4"]
                else:
                    ws.cell(r, 2, "—").alignment = S["al_c"]
                    ws.cell(r, 3, "—").alignment = S["al_c"]
                    c4 = ws.cell(r, 4, float(ratio_v) if ratio_v is not None else 0.0)
                    c4.font, c4.alignment, c4.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
                c5 = ws.cell(r, 5, f"=IF($B${refs['r_conv_val']}<>0,(D{r}-$B${refs['r_conv_val']})/$B${refs['r_conv_val']},0)")
                c5.font, c5.alignment, c5.number_format = S["f_calc"], S["al_r"], S["FMT_DIFF"]
                ws.cell(r, 6, str(smp.get("note") or "")).font = S["f_note"]
                ws.cell(r, 7, str(smp.get("source") or fmt_source_ids(smp) or "")).alignment = S["al_c"]
                ws.cell(r, 7).font = S["f_note"]
                style_row(ws, S, r, 7)
                r += 1
            s_end = r - 1
            ws.cell(r, 1, "样本统计 (最小 / 最大 / 均值)").font = S["f_calc_b"]
            c_mn = ws.cell(r, 2, f"=MIN(D{s_start}:D{s_end})")
            c_mn.font, c_mn.alignment, c_mn.number_format = S["f_calc"], S["al_r"], S["FMT_NUM4"]
            c_mx = ws.cell(r, 3, f"=MAX(D{s_start}:D{s_end})")
            c_mx.font, c_mx.alignment, c_mx.number_format = S["f_calc"], S["al_r"], S["FMT_NUM4"]
            c_av = ws.cell(r, 4, f"=AVERAGE(D{s_start}:D{s_end})")
            c_av.font, c_av.alignment, c_av.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM4"]
            c_dv = ws.cell(r, 5, f"=IF($B${refs['r_conv_val']}<>0,(D{r}-$B${refs['r_conv_val']})/$B${refs['r_conv_val']},0)")
            c_dv.font, c_dv.alignment, c_dv.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
            ws.cell(r, 6, "B=最小、C=最大、D=均值，验证采用换算系数合理性").font = S["f_note"]
            ws.cell(r, 7, "活公式").alignment, ws.cell(r, 7).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, 7, border_key="b_tot", fill_key="fill_key")
            r += 2
    elif pb:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}行业均价 / ASP 基准参数").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["参数名称", "数值", "单位/口径", "说明与依据", "来源编号"])
        r += 1
        ws.cell(r, 1, "基准均价 / ASP (Base Price)").font = S["f_sub"]
        c_bp = ws.cell(r, 2, float(pb.get("base_price", 1.0)))
        c_bp.font, c_bp.alignment, c_bp.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
        ws.cell(r, 3, pb.get("price_unit", "—")).alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
        ws.cell(r, 4, fmt_rationale(pb) or "价格指数 = 1.00 对应的基准均价/ASP").font = S["f_note"]
        ws.cell(r, 5, fmt_source_ids(pb)).alignment, ws.cell(r, 5).font = S["al_c"], S["f_note"]
        style_row(ws, S, r, 5)
        refs["r_base_px"] = r
        r += 2

    # ---- 口径裁定表 ----
    defs = ind.get("definitions") or []
    if defs:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}行业口径裁定与消歧").font = S["f_sec"]
        sec_idx += 1
        r += 1
        usable_hdr = "可用于供需缺口" if is_cyclical else "口径适用性"
        def_end = max(3, max_col - 3)
        c_u_col, c_v_col, c_t_col = def_end + 1, def_end + 2, def_end + 3
        hdr_def = ["指标/口径", "披露数值", "口径定义"] + [""] * (def_end - 3) + [usable_hdr, "裁定结论", "来源/标签"]
        tbl_hdr(ws, S, r, hdr_def)
        if def_end > 3:
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=def_end)
        r += 1
        for i_d, d in enumerate(defs):
            if isinstance(d, str):
                item_s, val_raw, def_s, usable, verd_s, tag_s = f"口径规则 {i_d+1}", "—", d, None, "规则约束", "[规则]"
            else:
                item_s = str(d.get("item") or d.get("line") or d.get("name") or f"口径{i_d+1}")
                val_raw = d.get("value", d.get("reading", ""))
                def_s = str(d.get("definition") or d.get("desc") or "")
                usable = d.get("usable_for_gap")
                verd_s = str(d.get("verdict") or d.get("ruling") or d.get("note") or "")
                src_raw = fmt_source_ids(d) or str(d.get("source") or "")
                tag_s = " / ".join(x for x in (src_raw, str(d.get("tag") or "")) if x)
            ws.cell(r, 1, item_s).font = S["f_sub"]
            c_v = ws.cell(r, 2, val_raw)
            c_v.font, c_v.alignment = S["f_in"], S["al_r"] if isinstance(val_raw, (int, float)) else S["al_c"]
            if isinstance(val_raw, (int, float)):
                c_v.number_format = S["FMT_NUM"]
            ws.cell(r, 3, def_s).font = S["f_calc"]
            if def_end > 3:
                ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=def_end)
            u_txt = "是" if usable is True else ("否" if usable is False else str(usable or "适用"))
            c_u = ws.cell(r, c_u_col, u_txt)
            c_u.alignment = S["al_c"]
            c_u.font = S["f_pass"] if usable is True else (S["f_warn"] if usable is False else S["f_note"])
            ws.cell(r, c_v_col, verd_s).font = S["f_calc"]
            ws.cell(r, c_t_col, tag_s).alignment, ws.cell(r, c_t_col).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, c_t_col, height=24)
            r += 1
        r += 1

    # ---- 核心方法论说明与口径红线（吸收自原独立供需表 methodology_notes）----
    m_notes = ind.get("methodology_notes") or []
    if m_notes:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}核心方法论说明与口径红线（methodology_notes）").font = S["f_sec"]
        sec_idx += 1
        r += 1
        mn_end = max(3, max_col - 3)
        c_sc_col, c_sr_col, c_tg_col = mn_end + 1, mn_end + 2, mn_end + 3
        hdr_mn = ["序号", "规则主题", "详细裁定与防呆逻辑"] + [""] * (mn_end - 3) + ["适用范围", "来源", "标签"]
        tbl_hdr(ws, S, r, hdr_mn)
        if mn_end > 3:
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=mn_end)
        r += 1
        for i_m, mn in enumerate(m_notes, 1):
            if isinstance(mn, str):
                idx_v, ttl_v, dtl_v, scp_v, src_v, tg_v = i_m, f"方法论要点 {i_m}", mn, "全模型", "", "[方法论]"
            else:
                idx_v = i_m
                ttl_v = str(mn.get("title") or mn.get("name") or f"要点 {i_m}")
                dtl_v = str(mn.get("detail") or mn.get("content") or mn.get("note") or "")
                scp_v = str(mn.get("scope") or "全模型")
                src_v = str(mn.get("source") or fmt_source_ids(mn) or "")
                tg_v = str(mn.get("tag") or "[方法论]")
            ws.cell(r, 1, idx_v).font = S["f_sub"]
            ws.cell(r, 1).alignment = S["al_c"]
            ws.cell(r, 2, ttl_v).font = S["f_sub"]
            ws.cell(r, 2).alignment = S["al_l"]
            ws.cell(r, 3, dtl_v).font = S["f_calc"]
            ws.cell(r, 3).alignment = S["al_l"]
            if mn_end > 3:
                ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=mn_end)
            ws.cell(r, c_sc_col, scp_v).font, ws.cell(r, c_sc_col).alignment = S["f_calc"], S["al_c"]
            ws.cell(r, c_sr_col, src_v).font, ws.cell(r, c_sr_col).alignment = S["f_calc"], S["al_c"]
            ws.cell(r, c_tg_col, tg_v).font, ws.cell(r, c_tg_col).alignment = S["f_calc"], S["al_c"]
            style_row(ws, S, r, c_tg_col, fill_key="fill_zebra" if i_m % 2 == 0 else None, height=26)
            r += 1
        r += 1

    # ---- 需求侧 / 行业大盘分环节自下而上测算 ----
    dem_segs = ind.get("demand_segments") or []
    if dem_segs:
        if is_cyclical:
            dem_sec_title = f"需求侧分环节自下而上测算（单位：{ind_unit or '—'}）"
            dem_col1_hdr = "需求环节"
            dem_tot_lbl = "行业总需求合计 (Total Demand)"
        elif archetype == "consumer_retail":
            dem_sec_title = f"行业市场规模（TAM）与细分品类测算（单位：{ind_unit or '—'}）"
            dem_col1_hdr = "细分品类/赛道"
            dem_tot_lbl = "行业市场规模合计 (Total TAM)"
        elif archetype == "internet_platform":
            dem_sec_title = f"行业盘子（TAM）与细分赛道测算（单位：{ind_unit or '—'}）"
            dem_col1_hdr = "细分赛道/业务盘子"
            dem_tot_lbl = "行业市场规模合计 (Total TAM)"
        else:
            dem_sec_title = f"下游大盘与细分渗透需求测算（单位：{ind_unit or '—'}）"
            dem_col1_hdr = "下游应用/细分领域"
            dem_tot_lbl = "下游行业总需求合计 (Total TAM)"

        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}{dem_sec_title}").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, [dem_col1_hdr, "品类/参数1", "方法/参数2"] + [str(y) for y in ind_years] + ["逻辑依据 / 来源"])
        r += 1

        cat_order: List[str] = []
        cat_rows: Dict[str, List[int]] = {}
        all_inc_rows: List[int] = []

        for item in dem_segs:
            method = item.get("method", "values")
            cat = item.get("category", "主赛道" if not is_cyclical else "主需求")
            inc = bool(item.get("include_in_total", True))
            if cat not in cat_rows:
                cat_order.append(cat)
                cat_rows[cat] = []
            note_txt = " ".join(x for x in (fmt_rationale(item, 80), f"[{fmt_source_ids(item)}]" if fmt_source_ids(item) else "") if x)

            if method == "values":
                raw = item.get("values", [])
                ws.cell(r, 1, item["name"]).font = S["f_sub"]
                ws.cell(r, 2, cat).alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
                ws.cell(r, 3, "values").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
                for t in range(HI):
                    c = ws.cell(r, 4 + t, val_at(raw, t, 0.0))
                    c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                ws.cell(r, 4 + HI, note_txt).font = S["f_note"]
                style_row(ws, S, r, 4 + HI)
                seg_row = r
                r += 1

            elif method == "base_cagr":
                bv = float(item.get("base_value", 0.0))
                cagr = float(item.get("cagr", 0.0))
                offset = 1 if item.get("base_is_prev_year", False) else 0
                ws.cell(r, 1, item["name"]).font = S["f_sub"]
                c_bv = ws.cell(r, 2, bv)
                c_bv.font, c_bv.alignment, c_bv.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                c_cg = ws.cell(r, 3, cagr)
                c_cg.font, c_cg.alignment, c_cg.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
                for t in range(HI):
                    c = ws.cell(r, 4 + t, f"=$B{r}*((1+$C{r})^{t + offset})")
                    c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                ws.cell(r, 4 + HI, f"[{cat}|base_cagr] {note_txt}").font = S["f_note"]
                style_row(ws, S, r, 4 + HI)
                seg_row = r
                r += 1

            elif method == "driver_product":
                has_base = item.get("base_series") is not None
                base_s = item.get("base_series", [])
                mult = float(item.get("multiplier", 1.0))
                divisor = float(item.get("divisor", 1.0))
                factors = item.get("factors", [])

                sub_mul_rows: List[Tuple[int, str]] = []
                if has_base:
                    ws.cell(r, 1, f"  └ {item['name']} · 基础序列").font = S["f_note"]
                    ws.cell(r, 2, cat).alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
                    ws.cell(r, 3, "base_series").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
                    for t in range(HI):
                        c = ws.cell(r, 4 + t, val_at(base_s, t, 0.0))
                        c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                    style_row(ws, S, r, 4 + HI)
                    sub_mul_rows.append((r, "mul"))
                    r += 1

                for fac in factors:
                    op = "div" if fac.get("op") == "div" else "mul"
                    ws.cell(r, 1, f"  └ {item['name']} · {fac.get('name', '因子')}").font = S["f_note"]
                    ws.cell(r, 2, "除数(÷)" if op == "div" else "乘数(×)").alignment = S["al_c"]
                    ws.cell(r, 2).font = S["f_note"]
                    ws.cell(r, 3, fac.get("unit", "—")).alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
                    f_src = fac["values"] if fac.get("values") is not None else fac.get("value", 1.0)
                    for t in range(HI):
                        c = ws.cell(r, 4 + t, val_at(f_src, t, 1.0))
                        c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
                    style_row(ws, S, r, 4 + HI)
                    sub_mul_rows.append((r, op))
                    r += 1

                ws.cell(r, 1, item["name"]).font = S["f_sub"]
                c_m = ws.cell(r, 2, mult)
                c_m.font, c_m.alignment, c_m.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
                c_d = ws.cell(r, 3, divisor)
                c_d.font, c_d.alignment, c_d.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
                for t in range(HI):
                    col_l = get_column_letter(4 + t)
                    expr = f"$B{r}"
                    for sr, op in sub_mul_rows:
                        expr = f"({expr}/{col_l}{sr})" if op == "div" else f"({expr}*{col_l}{sr})"
                    c = ws.cell(r, 4 + t, f"={expr}/$C{r}")
                    c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
                ws.cell(r, 4 + HI, f"[{cat}|乘积] {note_txt}").font = S["f_note"]
                style_row(ws, S, r, 4 + HI, fill_key="fill_zebra")
                seg_row = r
                r += 1

            elif method == "residual":
                anchor = float(item.get("anchor_value", 0.0))
                cagr = float(item.get("cagr", 0.0))
                offset = 1 if item.get("base_is_prev_year", False) else 0
                prev_same_cat = list(cat_rows[cat])
                ws.cell(r, 1, item["name"]).font = S["f_sub"]
                c_an = ws.cell(r, 2, anchor)
                c_an.font, c_an.alignment, c_an.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                c_cg = ws.cell(r, 3, cagr)
                c_cg.font, c_cg.alignment, c_cg.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
                col0 = get_column_letter(4)
                prev_sum = sum_cells_expr(col0, prev_same_cat).lstrip("=")
                for t in range(HI):
                    if t == 0:
                        expr = f"=($B{r}-({prev_sum}))*((1+$C{r})^{offset})"
                    else:
                        prev_c = get_column_letter(4 + t - 1)
                        expr = f"={prev_c}{r}*(1+$C{r})"
                    c = ws.cell(r, 4 + t, expr)
                    c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                ws.cell(r, 4 + HI, f"[{cat}|残差锚定] {note_txt}").font = S["f_note"]
                style_row(ws, S, r, 4 + HI)
                seg_row = r
                r += 1

            elif method == "linear_ramp":
                start_v = float(item.get("start_value", 0.0))
                target_v = float(item.get("target_value", 0.0))
                start_idx = int(item.get("start_index", 0))
                end_idx = int(item.get("end_index", max(1, HI - 1)))
                extrap = bool(item.get("extrapolate", False))
                span = max(1, end_idx - start_idx)
                ws.cell(r, 1, item["name"]).font = S["f_sub"]
                c_sv = ws.cell(r, 2, start_v)
                c_sv.font, c_sv.alignment, c_sv.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                c_tv = ws.cell(r, 3, target_v)
                c_tv.font, c_tv.alignment, c_tv.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                for t in range(HI):
                    if t <= start_idx:
                        expr = f"=$B{r}"
                    elif (not extrap) and t >= end_idx:
                        expr = f"=$C{r}"
                    else:
                        expr = f"=$B{r}+($C{r}-$B{r})*{t - start_idx}/{span}"
                    c = ws.cell(r, 4 + t, expr)
                    c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                ws.cell(r, 4 + HI, f"[{cat}|线性爬坡] {note_txt}").font = S["f_note"]
                style_row(ws, S, r, 4 + HI)
                seg_row = r
                r += 1
            else:
                raise ValueError(f"不支持的 demand_segment method: {method}")

            if inc:
                cat_rows[cat].append(seg_row)
                all_inc_rows.append(seg_row)

        # 品类小计行
        for cat in cat_order:
            ws.cell(r, 1, f"品类小计 · {cat}").font = S["f_calc_b"]
            ws.cell(r, 2, cat).alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
            ws.cell(r, 3, "SUM").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
            for t in range(HI):
                col_l = get_column_letter(4 + t)
                c = ws.cell(r, 4 + t, sum_cells_expr(col_l, cat_rows[cat]))
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r, 4 + HI, fill_key="fill_zebra")
            refs["cat_demand_rows"][cat] = r
            r += 1

        # 总需求/总大盘合计行
        ws.cell(r, 1, dem_tot_lbl).font = S["f_calc_b"]
        ws.cell(r, 2, "全部口径").alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
        ws.cell(r, 3, ind_unit or "—").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
        for t in range(HI):
            col_l = get_column_letter(4 + t)
            c = ws.cell(r, 4 + t, sum_cells_expr(col_l, all_inc_rows))
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        ws.cell(r, 4 + HI, "汇总所有 include_in_total=True 环节").font = S["f_note"]
        style_row(ws, S, r, 4 + HI, border_key="b_tot", fill_key="fill_key", height=22)
        refs["total_demand_row"] = r
        r += 2

    # ---- 供给侧 + 供需平衡矩阵（仅周期/矿产或显式提供供给块的模型展示；消费/互联网绝不展示）----
    if use_supply_matrix:
        exist_caps = ind.get("existing_capacity") or []
        exp_projs = ind.get("expansion_projects") or []
        sb = ind.get("supply_base") or {}

        if exist_caps:
            ws.cell(r, 1, f"{_sec_prefix(sec_idx)}全球/行业存量产能清点（单位：{ind_unit or '—'}）").font = S["f_sec"]
            sec_idx += 1
            r += 1
            tbl_hdr(ws, S, r, ["厂商", "区域", "原始产能", "换算系数", f"折算产出产能({ind_unit})", "状态", "备注 / 来源"])
            r += 1
            ec_start = r
            for row_d in exist_caps:
                ws.cell(r, 1, str(row_d.get("company", ""))).font = S["f_sub"]
                ws.cell(r, 2, str(row_d.get("region", ""))).alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
                if row_d.get("capacity_output") is not None:
                    ws.cell(r, 3, "—").alignment = S["al_c"]
                    ws.cell(r, 4, "—").alignment = S["al_c"]
                    co = ws.cell(r, 5, float(row_d["capacity_output"]))
                    co.font, co.alignment, co.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                elif row_d.get("raw_capacity") is not None:
                    cr = ws.cell(r, 3, float(row_d["raw_capacity"]))
                    cr.font, cr.alignment, cr.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                    if row_d.get("conv_override") is not None:
                        cc = ws.cell(r, 4, float(row_d["conv_override"]))
                        cc.font = S["f_in"]
                    else:
                        cc = ws.cell(r, 4, f"=$B${refs['r_conv_val']}")
                        cc.font = S["f_calc"]
                    cc.alignment, cc.number_format = S["al_r"], S["FMT_NUM4"]
                    co = ws.cell(r, 5, f"=C{r}*D{r}/$B${refs['r_conv_div']}")
                    co.font, co.alignment, co.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                else:
                    co = ws.cell(r, 5, 0.0)
                    co.font, co.alignment, co.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                ws.cell(r, 6, str(row_d.get("status", ""))).alignment, ws.cell(r, 6).font = S["al_c"], S["f_note"]
                n_txt = " ".join(x for x in (str(row_d.get("note", "")), f"[{fmt_source_ids(row_d)}]" if fmt_source_ids(row_d) else "") if x)
                ws.cell(r, 7, n_txt).font = S["f_note"]
                style_row(ws, S, r, 7)
                r += 1
            ec_end = r - 1
            ws.cell(r, 1, "存量产能合计").font = S["f_calc_b"]
            ctot = ws.cell(r, 5, f"=SUM(E{ec_start}:E{ec_end})")
            ctot.font, ctot.alignment, ctot.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r, 7, border_key="b_tot", fill_key="fill_key", height=22)
            refs["existing_cap_total_row"] = r
            r += 2

        if exp_projs or sb:
            ws.cell(r, 1, f"{_sec_prefix(sec_idx)}新增扩产项目爬坡与供给情景汇总（单位：{ind_unit or '—'}）").font = S["f_sec"]
            sec_idx += 1
            r += 1
            default_ramp = [float(x) for x in ind.get("ramp_curve", [0.3, 0.7, 1.0])]
            ws.cell(r, 1, "默认扩产爬坡曲线 (Y1/Y2/Y3...)").font = S["f_sub"]
            ws.cell(r, 2, "爬坡比例").alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
            ws.cell(r, 3, "按投产年递推").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
            r_ramp = r
            for ri_idx, rv in enumerate(default_ramp):
                cr = ws.cell(r_ramp, 4 + ri_idx, rv)
                cr.font, cr.alignment, cr.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
            style_row(ws, S, r_ramp, max(4 + len(default_ramp), 4 + HI))
            r += 1

            tbl_hdr(ws, S, r, ["扩产项目 (厂商/区域)", "类别 / 投产年", "满产折算新增"] + [str(y) for y in ind_years] + ["备注 / 来源"])
            r += 1
            s1_rows: List[int] = []
            s2_rows: List[int] = []
            for proj in exp_projs:
                cat = str(proj.get("category", "A-披露"))
                start_y = int(proj.get("start_year", ind_years[0]))
                is_dubious = ("B-" in cat) or ("存疑" in cat)
                has_custom_ramp = proj.get("ramp_curve") is not None
                rc = [float(x) for x in proj.get("ramp_curve", default_ramp)]

                label = f"{proj.get('project', '')} ({proj.get('company', '')})" if proj.get("company") else str(proj.get("project", ""))
                ws.cell(r, 1, label).font = S["f_calc"]
                ws.cell(r, 2, f"{cat} | {start_y}").alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]

                if proj.get("output_add") is not None:
                    c_fa = ws.cell(r, 3, float(proj["output_add"]))
                    c_fa.font = S["f_in"]
                elif proj.get("raw_add") is not None:
                    if proj.get("conv_override") is not None:
                        c_fa = ws.cell(r, 3, f"={float(proj['raw_add'])}*{float(proj['conv_override'])}/$B${refs['r_conv_div']}")
                    else:
                        c_fa = ws.cell(r, 3, f"={float(proj['raw_add'])}*$B${refs['r_conv_val']}/$B${refs['r_conv_div']}")
                    c_fa.font = S["f_calc"]
                else:
                    c_fa = ws.cell(r, 3, 0.0)
                    c_fa.font = S["f_in"]
                c_fa.alignment, c_fa.number_format = S["al_r"], S["FMT_NUM"]

                for t, y in enumerate(ind_years):
                    age = y - start_y
                    if age < 0:
                        expr = "=0"
                    elif not has_custom_ramp:
                        r_col = get_column_letter(4 + min(age, len(default_ramp) - 1))
                        expr = f"=$C{r}*${r_col}${r_ramp}"
                    else:
                        rr_val = rc[min(age, len(rc) - 1)]
                        expr = f"=$C{r}*{rr_val}"
                    c = ws.cell(r, 4 + t, expr)
                    c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]

                n_txt = " ".join(x for x in (str(proj.get("note", "")), f"[{fmt_source_ids(proj)}]" if fmt_source_ids(proj) else "") if x)
                ws.cell(r, 4 + HI, n_txt).font = S["f_note"]
                style_row(ws, S, r, 4 + HI)
                s2_rows.append(r)
                if not is_dubious:
                    s1_rows.append(r)
                r += 1

            r_add_s1 = r
            ws.cell(r_add_s1, 1, "情景1 扩产新增 (A+C 仅披露+海外)").font = S["f_sub"]
            ws.cell(r_add_s1, 2, "情景1").alignment, ws.cell(r_add_s1, 2).font = S["al_c"], S["f_note"]
            for t in range(HI):
                cl = get_column_letter(4 + t)
                c = ws.cell(r_add_s1, 4 + t, sum_cells_expr(cl, s1_rows))
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_add_s1, 4 + HI, fill_key="fill_zebra")
            refs["add_s1_row"] = r_add_s1

            r_add_s2 = r + 1
            ws.cell(r_add_s2, 1, "情景2 扩产新增 (A+B+C 含存疑)").font = S["f_sub"]
            ws.cell(r_add_s2, 2, "情景2").alignment, ws.cell(r_add_s2, 2).font = S["al_c"], S["f_note"]
            for t in range(HI):
                cl = get_column_letter(4 + t)
                c = ws.cell(r_add_s2, 4 + t, sum_cells_expr(cl, s2_rows))
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_add_s2, 4 + HI, fill_key="fill_zebra")
            refs["add_s2_row"] = r_add_s2

            r_add_s3 = r + 2
            ws.cell(r_add_s3, 1, "情景3 扩产新增 (第三方/外部情景)").font = S["f_sub"]
            ws.cell(r_add_s3, 2, "情景3").alignment, ws.cell(r_add_s3, 2).font = S["al_c"], S["f_note"]
            has_s3 = sb.get("scenario3_add") is not None
            for t in range(HI):
                cl = get_column_letter(4 + t)
                if has_s3:
                    c = ws.cell(r_add_s3, 4 + t, val_at(sb["scenario3_add"], t, 0.0))
                    c.font = S["f_in"]
                else:
                    c = ws.cell(r_add_s3, 4 + t, f"={cl}{r_add_s2}")
                    c.font = S["f_calc"]
                c.alignment, c.number_format = S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_add_s3, 4 + HI, fill_key="fill_zebra")
            refs["add_s3_row"] = r_add_s3

            r_add_ch = r + 3
            ws.cell(r_add_ch, 1, "当前选中情景扩产新增 (INDEX 开关)").font = S["f_calc_b"]
            ws.cell(r_add_ch, 2, f"=B{refs['r_scn_sw']}").alignment = S["al_c"]
            ws.cell(r_add_ch, 2).font = S["f_calc_b"]
            for t in range(HI):
                cl = get_column_letter(4 + t)
                c = ws.cell(r_add_ch, 4 + t, f"=INDEX({cl}${r_add_s1}:{cl}${r_add_s3},$B${refs['r_scn_sw']})")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            ws.cell(r_add_ch, 4 + HI, "修改顶部供给情景开关(1/2/3)全表联动重算").font = S["f_note"]
            style_row(ws, S, r_add_ch, 4 + HI, border_key="b_tot", fill_key="fill_key", height=22)
            refs["add_chosen_row"] = r_add_ch
            r = r_add_ch + 2

        # 供需平衡矩阵与价格指数传导
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}供需平衡矩阵与价格指数传导").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["供需平衡指标", "基期供给/基准", "口径"] + [str(y) for y in ind_years] + ["公式 / 说明"])
        r += 1

        add_from_y0 = bool(ind.get("supply_add_from_y0", False))
        r_add_ch = refs["add_chosen_row"]

        def _sup_row(label: str, base_val_expr: Any, is_formula_base: bool, desc: str) -> int:
            nonlocal r
            ws.cell(r, 1, label).font = S["f_sub"]
            cb = ws.cell(r, 2, base_val_expr)
            cb.font = S["f_calc"] if is_formula_base else S["f_in"]
            cb.alignment, cb.number_format = S["al_r"], S["FMT_NUM"]
            ws.cell(r, 3, ind_unit or "—").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
            for t in range(HI):
                cl = get_column_letter(4 + t)
                if r_add_ch is not None and (add_from_y0 or t > 0):
                    expr = f"=$B{r}+{cl}{r_add_ch}"
                else:
                    expr = f"=$B{r}"
                c = ws.cell(r, 4 + t, expr)
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            ws.cell(r, 4 + HI, desc).font = S["f_note"]
            style_row(ws, S, r, 4 + HI)
            out_r = r
            r += 1
            return out_r

        refs["supply_low_row"] = _sup_row("有效供给下沿 (Supply Low)", float(sb.get("low", 0.0)), False, "基期下沿 + 选中情景扩产")
        refs["supply_mid_row"] = _sup_row("有效供给中值 (Supply Mid)", float(sb.get("mid", 0.0)), False, "基期中值 + 选中情景扩产")
        if sb.get("nominal") is not None:
            refs["supply_nom_row"] = _sup_row("名义总供给 (Supply Nominal)", float(sb["nominal"]), False, "基期名义产能 + 扩产")
        elif refs["existing_cap_total_row"] is not None:
            refs["supply_nom_row"] = _sup_row("名义总供给 (Supply Nominal)", f"=E{refs['existing_cap_total_row']}", True, "引用存量产能合计 + 扩产")
        else:
            refs["supply_nom_row"] = _sup_row("名义总供给 (Supply Nominal)", 0.0, False, "名义供给基数")

        r_dem = refs["total_demand_row"]
        gap_specs = [
            ("供需缺口 (中值 = 需求 − 供给中值)", refs["supply_mid_row"], False, S["FMT_NUM"], "gap_mid_row"),
            ("供需缺口率 (中值 %)", None, True, S["FMT_PCT"], "gap_rate_mid_row"),
            ("供需缺口 (下沿 = 需求 − 供给下沿)", refs["supply_low_row"], False, S["FMT_NUM"], "gap_low_row"),
            ("供需缺口率 (下沿 %)", None, True, S["FMT_PCT"], "gap_rate_low_row"),
        ]
        last_gap_r = None
        for lbl, sup_r, is_rate, num_fmt, key in gap_specs:
            ws.cell(r, 1, lbl).font = S["f_calc_b"] if is_rate else S["f_calc"]
            ws.cell(r, 3, "%" if is_rate else (ind_unit or "—")).alignment = S["al_c"]
            ws.cell(r, 3).font = S["f_note"]
            for t in range(HI):
                cl = get_column_letter(4 + t)
                if not is_rate:
                    expr = f"={cl}{r_dem}-{cl}{sup_r}" if r_dem is not None else f"=-{cl}{sup_r}"
                else:
                    expr = f"=IF({cl}{r_dem}>0,{cl}{last_gap_r}/{cl}{r_dem},0)" if r_dem is not None else "=0"
                c = ws.cell(r, 4 + t, expr)
                c.font, c.alignment, c.number_format = (S["f_calc_b"] if is_rate else S["f_calc"]), S["al_r"], num_fmt
            ws.cell(r, 4 + HI, "正值=供不应求（紧缺），负值=过剩").font = S["f_note"]
            style_row(ws, S, r, 4 + HI, fill_key="fill_zebra" if is_rate else None)
            refs[key] = r
            if not is_rate:
                last_gap_r = r
            r += 1

        if pb_mode == "gap_elasticity" and pb.get("gap_base_ref") is None:
            ref_gr_row = refs["gap_rate_low_row"] if pb.get("gap_ref_series") == "low" else refs["gap_rate_mid_row"]
            col0 = get_column_letter(4)
            cg = ws.cell(refs["r_gap_base_ref"], 2, f"={col0}{ref_gr_row}")
            cg.font, cg.alignment, cg.number_format = S["f_calc"], S["al_r"], S["FMT_PCT2"]

        r_px_idx = r
        ws.cell(r_px_idx, 1, "行业价格指数 (Price Index)").font = S["f_calc_b"]
        ws.cell(r_px_idx, 2, pb_mode).alignment, ws.cell(r_px_idx, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_px_idx, 3, "指数").alignment, ws.cell(r_px_idx, 3).font = S["al_c"], S["f_note"]
        raw_pi = pb.get("price_index")
        for t in range(HI):
            cl = get_column_letter(4 + t)
            if pb_mode == "gap_elasticity":
                ref_gr_row = refs["gap_rate_low_row"] if pb.get("gap_ref_series") == "low" else refs["gap_rate_mid_row"]
                expr = (
                    f"=MAX($B${refs['r_px_floor']},MIN($B${refs['r_px_cap']},"
                    f"$B${refs['r_px_base_idx']}+({cl}{ref_gr_row}-$B${refs['r_gap_base_ref']})*$B${refs['r_px_elast']}))"
                )
                c = ws.cell(r_px_idx, 4 + t, expr)
                c.font = S["f_calc_b"]
            else:
                c = ws.cell(r_px_idx, 4 + t, val_at(raw_pi, t, 1.0) if raw_pi else 1.0)
                c.font = S["f_in_b"]
            c.alignment, c.number_format = S["al_r"], S["FMT_NUM4"]
        ws.cell(r_px_idx, 4 + HI, "供 Income Forecast 分部 index_index 绿色跨表引用").font = S["f_note"]
        style_row(ws, S, r_px_idx, 4 + HI, border_key="b_tot", fill_key="fill_key", height=22)
        refs["px_idx_row"] = r_px_idx
        r += 1

        r_imp_px = r
        ws.cell(r_imp_px, 1, "隐含产品价格 (Implied Price)").font = S["f_sub"]
        ws.cell(r_imp_px, 3, pb.get("price_unit", "—")).alignment, ws.cell(r_imp_px, 3).font = S["al_c"], S["f_note"]
        for t in range(HI):
            cl = get_column_letter(4 + t)
            c = ws.cell(r_imp_px, 4 + t, f"=$B${refs['r_base_px']}*{cl}{r_px_idx}")
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_imp_px, 4 + HI, "基准价格 × 价格指数").font = S["f_note"]
        style_row(ws, S, r_imp_px, 4 + HI)
        refs["imp_px_row"] = r_imp_px
        r += 2
    elif pb and pb.get("price_index") is not None:
        # 非周期行业显式价格/ASP 指数轨迹（无供给/缺口术语）
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}行业均价 / ASP 指数演进").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["均价/ASP 指标", "模式", "单位"] + [str(y) for y in ind_years] + ["说明"])
        r += 1
        r_px_idx = r
        ws.cell(r_px_idx, 1, "行业均价指数 (ASP Index)").font = S["f_calc_b"]
        ws.cell(r_px_idx, 2, "explicit").alignment, ws.cell(r_px_idx, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_px_idx, 3, "指数").alignment, ws.cell(r_px_idx, 3).font = S["al_c"], S["f_note"]
        raw_pi = pb.get("price_index")
        for t in range(HI):
            c = ws.cell(r_px_idx, 4 + t, val_at(raw_pi, t, 1.0))
            c.font, c.alignment, c.number_format = S["f_in_b"], S["al_r"], S["FMT_NUM4"]
        ws.cell(r_px_idx, 4 + HI, "供分部 index_index / 均价年降联动引用").font = S["f_note"]
        style_row(ws, S, r_px_idx, 4 + HI, border_key="b_tot", fill_key="fill_key", height=22)
        refs["px_idx_row"] = r_px_idx
        r += 1

        r_imp_px = r
        ws.cell(r_imp_px, 1, "隐含产品均价 (Implied ASP)").font = S["f_sub"]
        ws.cell(r_imp_px, 3, pb.get("price_unit", "—")).alignment, ws.cell(r_imp_px, 3).font = S["al_c"], S["f_note"]
        for t in range(HI):
            cl = get_column_letter(4 + t)
            c = ws.cell(r_imp_px, 4 + t, f"=$B${refs['r_base_px']}*{cl}{r_px_idx}")
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_imp_px, 4 + HI, "基准均价 × 均价指数").font = S["f_note"]
        style_row(ws, S, r_imp_px, 4 + HI)
        refs["imp_px_row"] = r_imp_px
        r += 2

    # ---- 历史周期对照（吸收自原独立供需表 cycle_comparison，仅配置时渲染）----
    cycles = ind.get("cycle_comparison") or []
    if cycles:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}历史周期复盘与本轮周期对照（cycle_comparison）").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["周期阶段 / 维度", "时间区间", "景气峰值读数", "谷底读数", "峰谷变动/回撤", "核心驱动", "与本轮异同/启示"])
        r += 1
        for i_c, item_c in enumerate(cycles):
            if isinstance(item_c, str):
                vals_c = [f"周期要点 {i_c+1}", "—", "—", "—", "—", item_c, ""]
            else:
                vals_c = [
                    item_c.get("phase") or item_c.get("name") or f"周期 {i_c+1}",
                    item_c.get("period") or "",
                    item_c.get("peak", "—"),
                    item_c.get("trough", "—"),
                    item_c.get("drawdown") or item_c.get("change") or "",
                    item_c.get("driver") or item_c.get("summary") or "",
                    item_c.get("implication") or item_c.get("note") or "",
                ]
            for j_c, v_c in enumerate(vals_c, 1):
                c_c = ws.cell(r, j_c, v_c)
                c_c.font = S["f_sub"] if j_c == 1 else S["f_calc"]
                c_c.alignment = S["al_c"] if j_c in (2, 3, 4, 5) else S["al_l"]
                if j_c in (3, 4) and isinstance(v_c, (int, float)):
                    c_c.number_format = S["FMT_NUM"]
                    c_c.alignment = S["al_r"]
            if (
                isinstance(item_c, dict)
                and isinstance(item_c.get("peak"), (int, float))
                and isinstance(item_c.get("trough"), (int, float))
                and not item_c.get("drawdown")
                and not item_c.get("change")
            ):
                cd = ws.cell(r, 5, f"=IF(C{r}<>0,(D{r}-C{r})/C{r},0)")
                cd.font, cd.alignment, cd.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
            style_row(ws, S, r, 7, fill_key="fill_zebra" if i_c % 2 == 1 else None, height=24)
            r += 1
        r += 1

    # ---- 外部参考锚点备忘（吸收自原独立供需表 demand_anchors，仅配置时渲染）----
    anchors = ind.get("demand_anchors") or []
    if anchors:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}外部参考锚点与口径差异备忘（demand_anchors）").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["锚点名称", "年份", "参考数值", "单位", "与主口径差异说明", "来源", "标签"])
        r += 1
        for i_a, ak in enumerate(anchors):
            vals_a = [
                ak.get("name") or ak.get("item") or "",
                ak.get("year") or "",
                ak.get("value", ""),
                ak.get("unit") or ind_unit or "—",
                ak.get("note") or ak.get("diff_note") or "",
                ak.get("source") or fmt_source_ids(ak) or "",
                ak.get("tag") or "[外部锚点]",
            ]
            for j_a, v_a in enumerate(vals_a, 1):
                c_a = ws.cell(r, j_a, v_a)
                c_a.font = S["f_sub"] if j_a == 1 else S["f_calc"]
                c_a.alignment = S["al_c"] if j_a in (2, 4, 6, 7) else (S["al_r"] if j_a == 3 and isinstance(v_a, (int, float)) else S["al_l"])
                if j_a == 3 and isinstance(v_a, (int, float)):
                    c_a.number_format = S["FMT_NUM"]
            style_row(ws, S, r, 7, fill_key="fill_zebra" if i_a % 2 == 1 else None, height=22)
            r += 1
        r += 1

    refs["next_row"] = r
    refs["sec_idx"] = sec_idx
    return refs


def append_industry_driver_and_checks(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
    refs: Dict[str, Any],
) -> None:
    """动态前置表 Phase 2：写入原生业务驱动活公式区块（store_rollforward / user_funnel / hardtech_orders）与外部残差校验。"""
    ind = M.get("industry_model") or {}
    ind_years = refs["years"]
    HI = len(ind_years)
    H = len(years)
    unit = M.get("unit", "亿元")
    base_year = int(M["base_year"])
    archetype = refs["archetype"]
    r = refs["next_row"]
    sec_idx = refs["sec_idx"]

    # 1. 原生 store_rollforward 开闭店滚动活公式区块（消费连锁）
    for si, sref in enumerate(ass["segments"]):
        if sref["driver_type"] != "store_rollforward":
            continue
        sname = sref["name"]
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}原生开闭店滚动与单店模型 · {sname}").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["门店与单店科目", "单位/口径", f"基期({base_year})/标量"] + [f"{y}E" for y in years] + ["公式说明"])
        r += 1

        r_open = r
        r_new = r + 1
        r_cls = r + 2
        r_close = r + 3
        r_net = r + 4
        r_avg = r + 5
        r_eff = r + 6
        r_ss = r + 7
        r_sssg = r + 8
        r_rev = r + 9

        # 期初门店数
        ws.cell(r_open, 1, "期初门店数 (Opening Stores)").font = S["f_calc"]
        ws.cell(r_open, 2, "家").alignment, ws.cell(r_open, 2).font = S["al_c"], S["f_note"]
        c_ob = ws.cell(r_open, 3, f"=Assumptions!$B${sref['closures_row']}")
        c_ob.font, c_ob.alignment, c_ob.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            pl = get_column_letter(4 + t - 1)
            expr = f"=Assumptions!$B${sref['closures_row']}" if t == 0 else f"={pl}{r_close}"
            c = ws.cell(r_open, 4 + t, expr)
            c.font, c.alignment, c.number_format = (S["f_link"] if t == 0 else S["f_calc"]), S["al_r"], S["FMT_NUM"]
        ws.cell(r_open, 4 + H, "首年引用 Assumptions 期初门店，次年起=上年期末门店").font = S["f_note"]
        style_row(ws, S, r_open, 4 + H)

        # + 新开门店数
        ws.cell(r_new, 1, "+ 新开门店数 (New Openings)").font = S["f_link"]
        ws.cell(r_new, 2, "家").alignment, ws.cell(r_new, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_new, 3, "—").alignment = S["al_c"]
        for t in range(H):
            ass_cl = get_column_letter(3 + t)
            c = ws.cell(r_new, 4 + t, f"=MAX(0,Assumptions!{ass_cl}{sref['new_open_row']})")
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_new, 4 + H, "绿色跨表引用 Assumptions 新开店排期").font = S["f_note"]
        style_row(ws, S, r_new, 4 + H)

        # - 闭店门店数
        ws.cell(r_cls, 1, "− 闭店门店数 (Closures)").font = S["f_link"]
        ws.cell(r_cls, 2, "家").alignment, ws.cell(r_cls, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_cls, 3, "—").alignment = S["al_c"]
        for t in range(H):
            ass_cl = get_column_letter(3 + t)
            c = ws.cell(r_cls, 4 + t, f"=MAX(0,Assumptions!{ass_cl}{sref['closures_row']})")
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_cls, 4 + H, "绿色跨表引用 Assumptions 闭店排期").font = S["f_note"]
        style_row(ws, S, r_cls, 4 + H)

        # 期末门店数
        ws.cell(r_close, 1, "期末门店数 (Closing Stores)").font = S["f_calc_b"]
        ws.cell(r_close, 2, "家").alignment, ws.cell(r_close, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_close, 3, f"=C{r_open}").alignment = S["al_r"]
        ws.cell(r_close, 3).font, ws.cell(r_close, 3).number_format = S["f_calc"], S["FMT_NUM"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            c = ws.cell(r_close, 4 + t, f"={cl}{r_open}+{cl}{r_new}-{cl}{r_cls}")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_close, 4 + H, "期初 + 新开 − 闭店（非法超额闭店已由引擎前置拦截）").font = S["f_note"]
        style_row(ws, S, r_close, 4 + H, fill_key="fill_zebra")

        # 净开门店数
        ws.cell(r_net, 1, "净开门店数 (Net Openings)").font = S["f_calc"]
        ws.cell(r_net, 2, "家").alignment, ws.cell(r_net, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_net, 3, "—").alignment = S["al_c"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            c = ws.cell(r_net, 4 + t, f"={cl}{r_new}-{cl}{r_cls}")
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_net, 4 + H, "新开门店 − 闭店门店").font = S["f_note"]
        style_row(ws, S, r_net, 4 + H)

        # 年均在营门店数
        ws.cell(r_avg, 1, "年均在营门店数 (Avg Stores)").font = S["f_calc"]
        ws.cell(r_avg, 2, "家").alignment, ws.cell(r_avg, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_avg, 3, "成熟度加权").alignment, ws.cell(r_avg, 3).font = S["al_c"], S["f_note"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            ass_cl = get_column_letter(3 + t)
            expr = f"={cl}{r_open}-(1-Assumptions!{ass_cl}{sref['cl_mat_row']})*{cl}{r_cls}+Assumptions!{ass_cl}{sref['mat_row']}*{cl}{r_new}"
            c = ws.cell(r_avg, 4 + t, expr)
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_avg, 4 + H, "期初 − (1−闭店成熟度)×闭店 + 新店成熟度×新开").font = S["f_note"]
        style_row(ws, S, r_avg, 4 + H)

        # 年均有效折算门店数（含新店首年店效系数 new_store_sales_ratio）
        ws.cell(r_eff, 1, "年均有效门店数 (Effective Stores)").font = S["f_calc_b"]
        ws.cell(r_eff, 2, "等效老店").alignment, ws.cell(r_eff, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_eff, 3, "新店店效折算").alignment, ws.cell(r_eff, 3).font = S["al_c"], S["f_note"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            ass_cl = get_column_letter(3 + t)
            expr = (
                f"=({cl}{r_open}-(1-Assumptions!{ass_cl}{sref['cl_mat_row']})*{cl}{r_cls})"
                f"+Assumptions!{ass_cl}{sref['mat_row']}*Assumptions!{ass_cl}{sref['new_ratio_row']}*{cl}{r_new}"
            )
            c = ws.cell(r_eff, 4 + t, expr)
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_eff, 4 + H, "存量等效门店 + 新店成熟度×新店首年店效比×新开（默认店效比=100%等于年均门店）").font = S["f_note"]
        style_row(ws, S, r_eff, 4 + H, fill_key="fill_zebra")

        # 单店年均销售额
        ws.cell(r_ss, 1, "单店年均销售额 (Store Sales)").font = S["f_sub"]
        ws.cell(r_ss, 2, "单店口径").alignment, ws.cell(r_ss, 2).font = S["al_c"], S["f_note"]
        if sref["ss_mode"] == "explicit":
            ws.cell(r_ss, 3, "显式输入").alignment, ws.cell(r_ss, 3).font = S["al_c"], S["f_note"]
            for t in range(H):
                ass_cl = get_column_letter(3 + t)
                c = ws.cell(r_ss, 4 + t, f"=Assumptions!{ass_cl}{sref['sales_row']}")
                c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            ss_desc = "绿色跨表引用 Assumptions 显式单店年销"
        else:
            c_bss = ws.cell(r_ss, 3, f"=Assumptions!$B${sref['sales_row']}")
            c_bss.font, c_bss.alignment, c_bss.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            for t in range(H):
                pl = get_column_letter(4 + t - 1)
                ass_cl = get_column_letter(3 + t)
                expr = f"={pl}{r_ss}*(1+Assumptions!{ass_cl}{sref['sales_row']})"
                c = ws.cell(r_ss, 4 + t, expr)
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            ss_desc = "基期单店年销按 (1 + SSSG) 逐年复利递推"
        ws.cell(r_ss, 4 + H, ss_desc).font = S["f_note"]
        style_row(ws, S, r_ss, 4 + H)

        # 同店增速校验 (Implied SSSG%)
        ws.cell(r_sssg, 1, "隐含同店增速 (SSSG %)").font = S["f_calc"]
        ws.cell(r_sssg, 2, "%").alignment, ws.cell(r_sssg, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_sssg, 3, "—").alignment = S["al_c"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            pl = get_column_letter(4 + t - 1)
            if sref["ss_mode"] == "explicit" and t == 0:
                c = ws.cell(r_sssg, 4 + t, "—")
                c.alignment, c.font = S["al_c"], S["f_note"]
            else:
                c = ws.cell(r_sssg, 4 + t, f"=IF(AND(ISNUMBER({pl}{r_ss}),{pl}{r_ss}>0),{cl}{r_ss}/{pl}{r_ss}-1,0)")
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_PCT"]
        ws.cell(r_sssg, 4 + H, "单店年销同比变动验证").font = S["f_note"]
        style_row(ws, S, r_sssg, 4 + H)

        # 分部营业收入
        ws.cell(r_rev, 1, f"分部营业收入 · {sname} ({unit})").font = S["f_calc_b"]
        ws.cell(r_rev, 2, unit).alignment, ws.cell(r_rev, 2).font = S["al_c"], S["f_note"]
        c_br = ws.cell(r_rev, 3, f"=Assumptions!$B${sref['base_rev_row']}")
        c_br.font, c_br.alignment, c_br.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            c = ws.cell(r_rev, 4 + t, f"={cl}{r_eff}*{cl}{r_ss}*Assumptions!$B${sref['mat_row']}")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_rev, 4 + H, "年均有效门店 × 单店年销 × scale_factor（供 Income Forecast 绿色引用）").font = S["f_note"]
        style_row(ws, S, r_rev, 4 + H, border_key="b_tot", fill_key="fill_key", height=22)

        refs["driver_rev_rows"][si] = r_rev
        refs["driver_avg_store_rows"][si] = r_eff
        refs["driver_store_sales_rows"][si] = r_ss
        r = r_rev + 2

    # 2. 原生 user_funnel 用户漏斗与流水递延确认活公式区块（互联网/游戏/SaaS）
    for si, sref in enumerate(ass["segments"]):
        if sref["driver_type"] != "user_funnel":
            continue
        sname = sref["name"]
        has_def = bool(sref.get("has_deferred"))
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}原生用户漏斗与流水递延确认模型 · {sname}").font = S["f_sec"]
        sec_idx += 1
        r += 1
        tbl_hdr(ws, S, r, ["用户变现与递延科目", "单位/口径", f"基期({base_year})/标量"] + [f"{y}E" for y in years] + ["公式说明"])
        r += 1

        r_mau = r
        r_pr = r + 1
        r_pu = r + 2
        r_arppu = r + 3
        r_book = r + 4

        ws.cell(r_mau, 1, "活跃用户数 (MAU)").font = S["f_link"]
        ws.cell(r_mau, 2, "用户口径").alignment, ws.cell(r_mau, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_mau, 3, "—").alignment = S["al_c"]
        for t in range(H):
            ass_cl = get_column_letter(3 + t)
            c = ws.cell(r_mau, 4 + t, f"=MAX(0,Assumptions!{ass_cl}{sref['mau_row']})")
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_mau, 4 + H, "绿色跨表引用 Assumptions MAU").font = S["f_note"]
        style_row(ws, S, r_mau, 4 + H)

        ws.cell(r_pr, 1, "付费率 (Pay Rate)").font = S["f_link"]
        ws.cell(r_pr, 2, "%").alignment, ws.cell(r_pr, 2).font = S["al_c"], S["f_note"]
        c_per = ws.cell(r_pr, 3, f"=Assumptions!$B${sref['pay_rate_row']}")
        c_per.font, c_per.alignment, c_per.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        for t in range(H):
            ass_cl = get_column_letter(3 + t)
            c = ws.cell(r_pr, 4 + t, f"=MAX(0,MIN(1,Assumptions!{ass_cl}{sref['pay_rate_row']}))")
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_PCT2"]
        ws.cell(r_pr, 4 + H, "左列=年化期数 periods_per_year（默认 12）").font = S["f_note"]
        style_row(ws, S, r_pr, 4 + H)

        ws.cell(r_pu, 1, "付费用户数 (Paying Users)").font = S["f_calc_b"]
        ws.cell(r_pu, 2, "用户口径").alignment, ws.cell(r_pu, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_pu, 3, "MAU×付费率").alignment, ws.cell(r_pu, 3).font = S["al_c"], S["f_note"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            c = ws.cell(r_pu, 4 + t, f"={cl}{r_mau}*{cl}{r_pr}")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_pu, 4 + H, "MAU × 付费率").font = S["f_note"]
        style_row(ws, S, r_pu, 4 + H, fill_key="fill_zebra")

        ws.cell(r_arppu, 1, "单付费用户贡献 (ARPPU)").font = S["f_link"]
        ws.cell(r_arppu, 2, "元/期").alignment, ws.cell(r_arppu, 2).font = S["al_c"], S["f_note"]
        c_sc = ws.cell(r_arppu, 3, f"=Assumptions!$B${sref['arppu_row']}")
        c_sc.font, c_sc.alignment, c_sc.number_format = S["f_link"], S["al_r"], S["FMT_NUM4"]
        for t in range(H):
            ass_cl = get_column_letter(3 + t)
            c = ws.cell(r_arppu, 4 + t, f"=MAX(0,Assumptions!{ass_cl}{sref['arppu_row']})")
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_arppu, 4 + H, "左列=换算系数 scale_factor").font = S["f_note"]
        style_row(ws, S, r_arppu, 4 + H)

        div_ref = f"Assumptions!{sref['div_cell']}" if sref.get("div_cell") else "1"
        ws.cell(r_book, 1, f"当期总流水 (Gross Bookings, {unit})").font = S["f_calc_b"]
        ws.cell(r_book, 2, unit).alignment, ws.cell(r_book, 2).font = S["al_c"], S["f_note"]
        ws.cell(r_book, 3, "年化流水").alignment, ws.cell(r_book, 3).font = S["al_c"], S["f_note"]
        for t in range(H):
            cl = get_column_letter(4 + t)
            expr = f"={cl}{r_pu}*{cl}{r_arppu}*$C${r_pr}*$C${r_arppu}/{div_ref}"
            c = ws.cell(r_book, 4 + t, expr)
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        ws.cell(r_book, 4 + H, "付费用户 × ARPPU × 年化期数 × scale ÷ divisor").font = S["f_note"]
        style_row(ws, S, r_book, 4 + H, fill_key="fill_zebra" if has_def else "fill_key", border_key="b_grid" if has_def else "b_tot")

        if has_def:
            r_do = r + 5
            r_rev = r + 6
            r_dc = r + 7
            r_ddef = r + 8

            ws.cell(r_do, 1, f"期初递延收入余额 (Deferred Open, {unit})").font = S["f_calc"]
            ws.cell(r_do, 2, unit).alignment, ws.cell(r_do, 2).font = S["al_c"], S["f_note"]
            c_bd = ws.cell(r_do, 3, f"=Assumptions!$B${sref['open_recog_row']}")
            c_bd.font, c_bd.alignment, c_bd.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            for t in range(H):
                pl = get_column_letter(4 + t - 1)
                expr = f"=Assumptions!$B${sref['open_recog_row']}" if t == 0 else f"={pl}{r_dc}"
                c = ws.cell(r_do, 4 + t, expr)
                c.font, c.alignment, c.number_format = (S["f_link"] if t == 0 else S["f_calc"]), S["al_r"], S["FMT_NUM"]
            ws.cell(r_do, 4 + H, "首年引用基期递延余额，次年起=上年期末递延").font = S["f_note"]
            style_row(ws, S, r_do, 4 + H)

            ws.cell(r_rev, 1, f"当期确认营业收入 · {sname} ({unit})").font = S["f_calc_b"]
            ws.cell(r_rev, 2, unit).alignment, ws.cell(r_rev, 2).font = S["al_c"], S["f_note"]
            c_br = ws.cell(r_rev, 3, f"=Assumptions!$B${sref['base_rev_row']}")
            c_br.font, c_br.alignment, c_br.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            for t in range(H):
                cl = get_column_letter(4 + t)
                ass_cl = get_column_letter(3 + t)
                orr_e = f"MAX(0,Assumptions!{ass_cl}{sref['open_recog_row']})"
                crr_e = f"MAX(0,Assumptions!{ass_cl}{sref['curr_recog_row']})"
                c = ws.cell(r_rev, 4 + t, f"={cl}{r_do}*{orr_e}+{cl}{r_book}*{crr_e}")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            ws.cell(r_rev, 4 + H, "期初递延×期初确认率 + 当期流水×当期确认率（供 Income Forecast 绿色引用）").font = S["f_note"]
            style_row(ws, S, r_rev, 4 + H, border_key="b_tot", fill_key="fill_key", height=22)

            ws.cell(r_dc, 1, f"期末递延收入余额 (Deferred Close, {unit})").font = S["f_calc"]
            ws.cell(r_dc, 2, unit).alignment, ws.cell(r_dc, 2).font = S["al_c"], S["f_note"]
            ws.cell(r_dc, 3, f"=C{r_do}").alignment = S["al_r"]
            ws.cell(r_dc, 3).font, ws.cell(r_dc, 3).number_format = S["f_calc"], S["FMT_NUM"]
            for t in range(H):
                cl = get_column_letter(4 + t)
                c = ws.cell(r_dc, 4 + t, f"={cl}{r_do}+{cl}{r_book}-{cl}{r_rev}")
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            ws.cell(r_dc, 4 + H, "期初递延 + 当期流水 − 当期确认收入（结转下期期初）").font = S["f_note"]
            style_row(ws, S, r_dc, 4 + H)

            ws.cell(r_ddef, 1, f"递延收入净变动 (ΔDeferred Revenue, {unit})").font = S["f_calc"]
            ws.cell(r_ddef, 2, unit).alignment, ws.cell(r_ddef, 2).font = S["al_c"], S["f_note"]
            ws.cell(r_ddef, 3, "—").alignment = S["al_c"]
            for t in range(H):
                cl = get_column_letter(4 + t)
                c = ws.cell(r_ddef, 4 + t, f"={cl}{r_dc}-{cl}{r_do}")
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            ws.cell(r_ddef, 4 + H, "期末递延 − 期初递延（=流水−确认收入；正值代表预收现金流入，注意勿与正NWC重复计入）").font = S["f_note"]
            style_row(ws, S, r_ddef, 4 + H, fill_key="fill_zebra")

            refs["driver_rev_rows"][si] = r_rev
            r = r_ddef + 2
        else:
            r_rev = r + 5
            ws.cell(r_rev, 1, f"当期确认营业收入 · {sname} ({unit})").font = S["f_calc_b"]
            ws.cell(r_rev, 2, unit).alignment, ws.cell(r_rev, 2).font = S["al_c"], S["f_note"]
            c_br = ws.cell(r_rev, 3, f"=Assumptions!$B${sref['base_rev_row']}")
            c_br.font, c_br.alignment, c_br.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            for t in range(H):
                cl = get_column_letter(4 + t)
                c = ws.cell(r_rev, 4 + t, f"={cl}{r_book}")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            ws.cell(r_rev, 4 + H, "未启用递延模块：当期流水即当期确认收入（供 Income Forecast 绿色引用）").font = S["f_note"]
            style_row(ws, S, r_rev, 4 + H, border_key="b_tot", fill_key="fill_key", height=22)
            refs["driver_rev_rows"][si] = r_rev
            r = r_rev + 2

    # 3. 硬科技订单份额与 ASP 年降汇总视图（hardtech_orders 专属深化）
    if archetype == "hardtech_orders":
        ht_segs = [
            (si, sr) for si, sr in enumerate(ass["segments"])
            if sr["driver_type"] in ("tam_share", "volume_price", "capacity_util_price")
        ]
        if ht_segs:
            ws.cell(r, 1, f"{_sec_prefix(sec_idx)}公司订单份额、出货量与 ASP 年降推演汇总（联动 Assumptions）").font = S["f_sec"]
            sec_idx += 1
            r += 1
            tbl_hdr(ws, S, r, ["分部订单与 ASP 指标", "驱动类型", "单位/口径"] + [f"{y}E" for y in years] + ["公式说明"])
            r += 1
            for si, sr in ht_segs:
                dt = sr["driver_type"]
                sn = sr["name"]
                if dt == "tam_share":
                    # 市占率行 + 可选 ASP/TakeRate 行 + ASP YoY% 行
                    ws.cell(r, 1, f"{sn} · 市占率 (Share%)").font = S["f_sub"]
                    ws.cell(r, 2, "tam_share").alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
                    ws.cell(r, 3, "%").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
                    for t in range(H):
                        ass_cl = get_column_letter(3 + t)
                        c = ws.cell(r, 4 + t, f"=MAX(0,MIN(1,Assumptions!{ass_cl}{sr['share_row']}))")
                        c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_PCT2"]
                    ws.cell(r, 4 + H, "绿色引用 Assumptions 市占率").font = S["f_note"]
                    style_row(ws, S, r, 4 + H)
                    r += 1
                    if sr.get("ptr_row"):
                        r_asp = r
                        ws.cell(r_asp, 1, f"  └ {sn} · 单车价值量 / ASP").font = S["f_calc"]
                        ws.cell(r_asp, 2, "ASP").alignment, ws.cell(r_asp, 2).font = S["al_c"], S["f_note"]
                        ws.cell(r_asp, 3, "单价").alignment, ws.cell(r_asp, 3).font = S["al_c"], S["f_note"]
                        for t in range(H):
                            ass_cl = get_column_letter(3 + t)
                            c = ws.cell(r_asp, 4 + t, f"=Assumptions!{ass_cl}{sr['ptr_row']}")
                            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
                        ws.cell(r_asp, 4 + H, "绿色引用 Assumptions 单价/TakeRate").font = S["f_note"]
                        style_row(ws, S, r_asp, 4 + H)
                        r += 1
                        ws.cell(r, 1, f"  └ {sn} · ASP 同比年降/变动 (%)").font = S["f_note"]
                        ws.cell(r, 2, "YoY%").alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
                        ws.cell(r, 3, "%").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
                        for t in range(H):
                            if t == 0:
                                c = ws.cell(r, 4 + t, "—")
                                c.alignment, c.font = S["al_c"], S["f_note"]
                            else:
                                cl, pl = get_column_letter(4 + t), get_column_letter(4 + t - 1)
                                c = ws.cell(r, 4 + t, f"=IF({pl}{r_asp}>0,{cl}{r_asp}/{pl}{r_asp}-1,0)")
                                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_DIFF"]
                        ws.cell(r, 4 + H, "检验下游客户年降压力是否充分体现").font = S["f_note"]
                        style_row(ws, S, r, 4 + H, fill_key="fill_zebra")
                        r += 1
                elif dt in ("volume_price", "capacity_util_price"):
                    r_asp = r
                    ws.cell(r_asp, 1, f"{sn} · 出货均价 / ASP").font = S["f_sub"]
                    ws.cell(r_asp, 2, dt).alignment, ws.cell(r_asp, 2).font = S["al_c"], S["f_note"]
                    ws.cell(r_asp, 3, "单价").alignment, ws.cell(r_asp, 3).font = S["al_c"], S["f_note"]
                    for t in range(H):
                        ass_cl = get_column_letter(3 + t)
                        c = ws.cell(r_asp, 4 + t, f"=Assumptions!{ass_cl}{sr['px_row']}")
                        c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
                    ws.cell(r_asp, 4 + H, "绿色引用 Assumptions 产品均价").font = S["f_note"]
                    style_row(ws, S, r_asp, 4 + H)
                    r += 1
                    ws.cell(r, 1, f"  └ {sn} · ASP 同比年降/变动 (%)").font = S["f_note"]
                    ws.cell(r, 2, "YoY%").alignment, ws.cell(r, 2).font = S["al_c"], S["f_note"]
                    ws.cell(r, 3, "%").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
                    for t in range(H):
                        if t == 0:
                            c = ws.cell(r, 4 + t, "—")
                            c.alignment, c.font = S["al_c"], S["f_note"]
                        else:
                            cl, pl = get_column_letter(4 + t), get_column_letter(4 + t - 1)
                            c = ws.cell(r, 4 + t, f"=IF({pl}{r_asp}>0,{cl}{r_asp}/{pl}{r_asp}-1,0)")
                            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_DIFF"]
                    ws.cell(r, 4 + H, "检验下游客户年降压力是否充分体现").font = S["f_note"]
                    style_row(ws, S, r, 4 + H, fill_key="fill_zebra")
                    r += 1
            r += 1

    # 4. 外部第三方锚点残差校验（Cross Checks）
    ccks = ind.get("cross_checks") or []
    if ccks:
        ws.cell(r, 1, f"{_sec_prefix(sec_idx)}外部第三方锚点残差校验（Cross Checks）").font = S["f_sec"]
        sec_idx += 1
        r += 1
        cc_end = max(6, max(HI, H) + 3)
        c_src_col = cc_end + 1
        hdr_cc = ["校验项", "校验年份", "模型值 (活公式)", "外部锚点 (输入)", "残差偏差 (%)", "口径规则说明"] + [""] * (cc_end - 6) + ["来源编号"]
        tbl_hdr(ws, S, r, hdr_cc)
        if cc_end > 6:
            ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=cc_end)
        r += 1
        y2idx = {y: i for i, y in enumerate(ind_years)}
        for ck in ccks:
            if ck.get("year") is not None and int(ck["year"]) in y2idx:
                yi = y2idx[int(ck["year"])]
            else:
                yi = max(0, min(HI - 1, int(ck.get("year_index", 0))))
            ycol = get_column_letter(4 + yi)
            metric = ck.get("metric", "total_demand")
            is_pct_metric = False
            if metric == "total_demand" and refs["total_demand_row"]:
                m_expr = f"={ycol}{refs['total_demand_row']}"
            elif metric.startswith("category:"):
                cname = metric.split(":", 1)[1]
                cr_row = refs["cat_demand_rows"].get(cname)
                m_expr = f"={ycol}{cr_row}" if cr_row else "=0"
            elif metric == "existing_capacity" and refs["existing_cap_total_row"]:
                m_expr = f"=E{refs['existing_cap_total_row']}"
            elif metric == "supply_mid" and refs["supply_mid_row"]:
                m_expr = f"={ycol}{refs['supply_mid_row']}"
            elif metric == "supply_low" and refs["supply_low_row"]:
                m_expr = f"={ycol}{refs['supply_low_row']}"
            elif metric == "gap_rate_mid" and refs["gap_rate_mid_row"]:
                m_expr = f"={ycol}{refs['gap_rate_mid_row']}"
                is_pct_metric = True
            elif metric == "gap_rate_low" and refs["gap_rate_low_row"]:
                m_expr = f"={ycol}{refs['gap_rate_low_row']}"
                is_pct_metric = True
            elif metric == "price_index" and refs["px_idx_row"]:
                m_expr = f"={ycol}{refs['px_idx_row']}"
            else:
                m_expr = f"={ycol}{refs['total_demand_row']}" if refs["total_demand_row"] else "=0"

            ws.cell(r, 1, str(ck.get("item", ""))).font = S["f_sub"]
            ws.cell(r, 2, ind_years[yi]).alignment, ws.cell(r, 2).font = S["al_c"], S["f_calc"]
            cm = ws.cell(r, 3, m_expr)
            cm.font, cm.alignment = S["f_calc_b"], S["al_r"]
            cm.number_format = S["FMT_PCT2"] if is_pct_metric else S["FMT_NUM"]
            ce = ws.cell(r, 4, float(ck.get("external_anchor_val", 0.0)))
            ce.font, ce.alignment = S["f_in"], S["al_r"]
            ce.number_format = S["FMT_PCT2"] if is_pct_metric else S["FMT_NUM"]
            cd = ws.cell(r, 5, f"=IF(D{r}<>0,(C{r}-D{r})/D{r},0)")
            cd.font, cd.alignment, cd.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
            ws.cell(r, 6, str(ck.get("rule_note", ""))).font = S["f_note"]
            if cc_end > 6:
                ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=cc_end)
            ws.cell(r, c_src_col, fmt_source_ids(ck)).alignment, ws.cell(r, c_src_col).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, c_src_col)
            r += 1

    set_widths(ws, [28, 11, 11] + [13.0] * max(HI, H) + [34])


# =============================================================================
# SHEET: Assumptions（全模型唯一蓝色输入区）
# =============================================================================

def build_assumptions_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ind_refs: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    ccy = M.get("currency", "CNY")
    unit = M.get("unit", "亿元")
    p_ccy = M.get("price_currency", ccy)
    fx_rate = float(M.get("fx_rate", 1.0))
    base_year = int(M["base_year"])
    price_date = M.get("price_date", "最新收盘")
    H = len(years)
    segs = M["segments"]
    cs = M["capital_structure"]
    dl = M.get("dual_listing") or {}
    has_dl = bool(dl and dl.get("secondary_price") is not None)
    bottom_up = dcf_engine.is_bottom_up_pnl(M)
    has_below = bottom_up or bool(M.get("below_ebit"))
    use_asset_roll = M.get("opening_ppe_intangibles") is not None
    use_nwc_bal = M.get("base_nwc") is not None
    base_is_trans = bool(M.get("base_is_transition", False))
    stub_frac = float(M.get("stub_fraction", 0.0) or 0.0)
    tax_is_list = isinstance(M["tax_rate"], list)
    wacc_tax = dcf_engine._wacc_tax_rate(M)

    max_col = max(8, H + 4)
    banner(
        ws,
        S,
        max_col,
        f"{name}（{code}）· 核心模型假设（Assumptions）",
        f"全模型唯一硬编码蓝色输入区 ｜ 财报口径：{ccy}（{unit}）｜ 定价币种：{p_ccy}（1 {p_ccy} = {fx_rate} {ccy}）｜ 基准日：{price_date}",
    )

    refs: Dict[str, Any] = {
        "price": "B6",
        "fx": "B7",
        "shares": "B8",
        "wacc_tax": "B9",
        "term_g": "B10",
        "exit_mult": "B11",
        "base_year": "B12",
        "cash": "F5",
        "st_inv": "F6",
        "short_debt": "F7",
        "curr_noncurr": "F8",
        "long_debt": "F9",
        "bonds": "F10",
        "leases": "F11",
        "associates": "F12",
        "non_op_assets": "F13",
        "minority": "F14",
        "rf": "F15",
        "erp": "F16",
        "beta": "F17",
        "size": "F18",
        "specific": "F19",
        "rd": "F20",
        "has_dl": has_dl,
        "dl_use_combined": bool(
            has_dl
            and dl.get("use_combined_mktcap_for_wacc", True)
            and dl.get("primary_shares") is not None
        ),
        "segments": [],
        "opex": {},
        "below_ebit": {},
    }

    # ---- 一、基本参数（对标阿里上下堆叠单表：说明列跨 D:max_col，彻底消灭窄列换行空行） ----
    hdr_top = ["基本与估值参数", "数值", "单位", "说明"] + [""] * max(0, max_col - 4)
    tbl_hdr(ws, S, 4, hdr_top)
    if max_col > 4:
        ws.merge_cells(start_row=4, start_column=4, end_row=4, end_column=max_col)
    left_p: List[Tuple[str, Any, str, str, str]] = [
        ("标的代码", code, "—", "主估值标的", "@"),
        ("当前收盘价", float(M["current_price"]), p_ccy, str(M.get("price_note", f"{price_date} 收盘价"))[:56], S["FMT_PX"]),
        ("汇率 (FX)", fx_rate, f"{ccy}/{p_ccy}", f"1 {p_ccy} = {fx_rate} {ccy}", S["FMT_FX"]),
        ("最新总股本 (Shares)", float(M["shares"]), "与金额同级", str(M.get("shares_note", "总股本/稀释股本"))[:56], S["FMT_NUM4"]),
        ("有效所得税率 (WACC口径)", wacc_tax, "%", str(M.get("tax_note", "WACC 税盾及默认有效税率"))[:56], S["FMT_PCT2"]),
        ("永续增长率 (Terminal g)", float(M["terminal_growth"]), "%", "PGM 永续增长率", S["FMT_PCT2"]),
        ("退出倍数 (EV/EBITDA)", float(M["exit_multiple"]), "x", str(M.get("exit_multiple_note", "EM 终值退出倍数"))[:56], S["FMT_MULT"]),
        ("基准年 (Base Year)", base_year, "年", "显式预测基期年份", "0"),
        (
            ("年中过渡折现比例 (Stub)", stub_frac, "年比例", f"首年按 {stub_frac:.2f}×UFCF 折现 {stub_frac:.2f} 期，次年起 t={stub_frac:.2f}+k", "0.0000")
            if stub_frac > 0.0
            else ("基期过渡年模式", "是 (首年t=0)" if base_is_trans else "否 (首年t=1)", "标志", "首年不折现，后续 t=1..N-1", "@")
        ),
    ]
    refs["stub_cell"] = "B13" if stub_frac > 0.0 else None
    if has_dl:
        p_sh = float(dl.get("primary_shares", M["shares"]))
        s_sh_val = float(dl["secondary_shares"]) if dl.get("secondary_shares") is not None else None
        left_p.extend([
            ("— 双重上市参数 (Dual Listing) —", "", "", "", "@"),
            ("第二上市代码", str(dl.get("secondary_code", "")), "—", "如 A 股 / 港股 / 美股第二上市", "@"),
            ("主上市股本 (Primary Shares)", p_sh, "与金额同级", "主上市地股本数量", S["FMT_NUM4"]),
            ("第二上市股本 (Secondary Shares)", s_sh_val if s_sh_val is not None else "=B8-B16", "与金额同级", "第二上市地股本数量", S["FMT_NUM4"]),
            ("第二上市收盘价", float(dl["secondary_price"]), str(dl.get("secondary_currency", ccy)), "第二上市地最新收盘价", S["FMT_PX"]),
            ("第二上市汇率 (Sec FX)", float(dl.get("secondary_fx_rate", 1.0)), f"{ccy}/次币种", "1 第二上市币种折算财报币种", S["FMT_FX"]),
            ("WACC 用合并市值", 1 if refs["dl_use_combined"] else 0, "1=是/0=否", "1=A+H合并市值加权，0=主上市口径", "0"),
        ])
        refs.update({
            "dl_sec_code": "B15",
            "dl_p_shares": "B16",
            "dl_s_shares": "B17",
            "dl_s_price": "B18",
            "dl_s_fx": "B19",
            "dl_comb_flag": "B20",
        })

    right_p: List[Tuple[str, float, str, str, str]] = [
        ("现金及等价物 (Cash)", float(cs.get("cash", 0.0)), unit, str(cs.get("cash_note", "非受限货币资金"))[:56], S["FMT_NUM"]),
        ("短期投资 / 理财 (ST Inv)", float(cs.get("short_term_investments", 0.0)), unit, "交易性金融资产/定期存款", S["FMT_NUM"]),
        ("短期借款 (Short Debt)", float(cs.get("short_debt", 0.0)), unit, "短期有息借款", S["FMT_NUM"]),
        ("一年内到期非流动负债", float(cs.get("current_noncurrent_debt", 0.0)), unit, "一年内到期长债/租赁", S["FMT_NUM"]),
        ("长期借款 (Long Debt)", float(cs.get("long_debt", 0.0)), unit, "长期有息借款", S["FMT_NUM"]),
        ("应付债券 (Bonds)", float(cs.get("bonds_payable", 0.0)), unit, "公司债/可转债/中期票据", S["FMT_NUM"]),
        ("租赁负债 (Leases)", float(cs.get("lease_liabilities", 0.0)), unit, "IFRS 16 / CAS 21 租赁负债", S["FMT_NUM"]),
        ("联营/合营投资 (Associates)", float(cs.get("associates_book", 0.0)), unit, "不并表联营权益扣减净负债", S["FMT_NUM"]),
        ("非经营性资产 (Non-Op Assets)", float(cs.get("non_operating_assets", 0.0)), unit, "金融股权/投资性房产等扣减项", S["FMT_NUM"]),
        ("少数股东权益 (Minority)", float(cs.get("minority", 0.0)), unit, f"口径={cs.get('minority_valuation_basis', 'book')}", S["FMT_NUM"]),
        ("无风险利率 (Rf)", float(M["rf"]), "%", "10 年期国债收益率", S["FMT_PCT2"]),
        ("股权风险溢价 (ERP)", float(M["erp"]), "%", "市场股权风险溢价", S["FMT_PCT2"]),
        ("股权 Beta (β)", float(M["beta"]), "—", "股权贝塔系数", "0.00"),
        ("规模溢价 (Size)", float(M.get("size_premium", 0.0)), "%", "小盘股规模溢价", S["FMT_PCT2"]),
        ("特定风险溢价 (Specific)", float(M.get("specific_premium", 0.0)), "%", "地缘/治理/特定风险溢价", S["FMT_PCT2"]),
        ("税前债务成本 (Rd)", float(M["rd"]), "%", "综合有息债务利率", S["FMT_PCT2"]),
    ]

    # 写左表 left_p（B5..B13 及双上市 B15..B20 坐标 100% 保持原位不变）
    for i, (lk, lv, lu, ln, lfmt) in enumerate(left_p):
        r = 5 + i
        ws.row_dimensions[r].height = 17.5
        if lk.startswith("—"):
            ws.cell(r, 1, lk).font = S["f_sec"]
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
            for col in range(1, max_col + 1):
                ws.cell(r, col).fill = S["fill_key"]
                ws.cell(r, col).border = S["b_grid"]
        else:
            ws.cell(r, 1, lk).font = S["f_sub"]
            clv = ws.cell(r, 2, lv)
            if isinstance(lv, str) and lv.startswith("="):
                clv.font = S["f_calc"]
            elif i in (1, 3, 5, 6):
                clv.font = S["f_in_b"]
            else:
                clv.font = S["f_in"]
            clv.alignment = S["al_c"] if (isinstance(lv, str) and not lv.startswith("=")) else S["al_r"]
            if lfmt != "@":
                clv.number_format = lfmt
            ws.cell(r, 3, lu).alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
            ws.cell(r, 4, ln).font = S["f_note"]
            if max_col > 4:
                ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=max_col)
            for col in range(1, max_col + 1):
                ws.cell(r, col).border = S["b_grid"]

    r = 5 + len(left_p) + 1

    # ---- 二、资本结构与 CAPM 参数（堆叠在基本参数下方，说明跨 D:max_col） ----
    ws.cell(r, 1, "二、资本结构与 CAPM 参数").font = S["f_sec"]
    r += 1
    hdr_cap = ["资本结构与 CAPM 参数", "数值", "单位", "说明"] + [""] * max(0, max_col - 4)
    tbl_hdr(ws, S, r, hdr_cap)
    if max_col > 4:
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=max_col)
    r += 1

    rp_keys = [
        "cash", "st_inv", "short_debt", "curr_noncurr", "long_debt", "bonds", "leases",
        "associates", "non_op_assets", "minority", "rf", "erp", "beta", "size", "specific", "rd",
    ]
    for i, (rk, rv, ru, rn, rfmt) in enumerate(right_p):
        ws.row_dimensions[r].height = 17.5
        ws.cell(r, 1, rk).font = S["f_sub"]
        crv = ws.cell(r, 2, rv)
        crv.font, crv.alignment, crv.number_format = S["f_in"], S["al_r"], rfmt
        ws.cell(r, 3, ru).alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
        ws.cell(r, 4, rn).font = S["f_note"]
        if max_col > 4:
            ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=max_col)
        for col in range(1, max_col + 1):
            ws.cell(r, col).border = S["b_grid"]
        refs[rp_keys[i]] = f"B{r}"
        r += 1

    r += 1

    # ---- 三、分部业务驱动假设与毛利假设 ----
    ws.cell(r, 1, f"三、分部业务驱动与毛利假设（共 {len(segs)} 个分部，支持全 9 种结构化驱动）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["分部 / 驱动参数", f"基期({base_year})/标量"] + [f"{y}E" for y in years] + ["逻辑依据 (Rationale)", "来源编号"])
    r += 1

    ind_sh_q = qsh(ind_refs["sheet"]) if ind_refs else None

    for si, s in enumerate(segs):
        sname = s["name"]
        dtype = s.get("driver_type", "growth")
        base_rev = float(s.get("base_revenue", 0.0))
        scale_f = float(s.get("scale_factor", 1.0))
        rat = fmt_rationale(s, 110)
        sids = fmt_source_ids(s)
        sref: Dict[str, Any] = {
            "name": sname,
            "driver_type": dtype,
            "base_rev_row": None,
            "gm_mode": "none",
        }

        def _put_ts_row(
            lbl: str,
            col_b_val: Any,
            col_b_fmt: str,
            ts_vals: List[Any],
            ts_fmt: str,
            note_s: str = "",
            src_s: str = "",
            is_link_ts: bool = False,
            col_b_is_str: bool = False,
        ) -> int:
            nonlocal r
            ws.cell(r, 1, lbl).font = S["f_sub"] if note_s else S["f_calc"]
            cb = ws.cell(r, 2, col_b_val)
            cb.font = S["f_note"] if col_b_is_str else S["f_in"]
            cb.alignment = S["al_c"] if col_b_is_str else S["al_r"]
            if not col_b_is_str and col_b_fmt:
                cb.number_format = col_b_fmt
            for t in range(H):
                v = ts_vals[t]
                c = ws.cell(r, 3 + t, v)
                is_f = isinstance(v, str) and v.startswith("=")
                c.font = S["f_link"] if (is_link_ts and is_f) else (S["f_calc"] if is_f else S["f_in"])
                c.alignment = S["al_r"]
                c.number_format = ts_fmt
            if note_s:
                ws.cell(r, 3 + H, note_s).font = S["f_note"]
            if src_s:
                ws.cell(r, 4 + H, src_s).alignment, ws.cell(r, 4 + H).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, 4 + H)
            out_r = r
            r += 1
            return out_r

        if dtype == "growth":
            gr_row = _put_ts_row(
                f"{sname} · 增速 (growth)",
                base_rev,
                S["FMT_NUM"],
                [val_at(s.get("growth", []), t) for t in range(H)],
                S["FMT_PCT"],
                rat,
                sids,
            )
            sref["base_rev_row"] = gr_row
            sref["growth_row"] = gr_row

        elif dtype == "volume_price":
            v_row = _put_ts_row(
                f"{sname} · 销量 (Volume)",
                base_rev,
                S["FMT_NUM"],
                [val_at(s["volume"], t) for t in range(H)],
                S["FMT_NUM"],
                rat,
                sids,
            )
            p_row = _put_ts_row(
                f"  └ {sname} · 单价 (Price / scale_factor)",
                scale_f,
                S["FMT_NUM4"],
                [val_at(s["price"], t) for t in range(H)],
                S["FMT_NUM"],
                f"scale_factor={scale_f}",
            )
            sref["base_rev_row"] = v_row
            sref["vol_row"] = v_row
            sref["px_row"] = p_row
            sref["scale_row"] = p_row

        elif dtype == "index_index":
            vi_row = _put_ts_row(
                f"{sname} · 量指数 (Volume Index)",
                base_rev,
                S["FMT_NUM"],
                [val_at(s["volume_index"], t, 1.0) for t in range(H)],
                S["FMT_NUM4"],
                rat,
                sids,
            )
            link_ind_px = bool(s.get("link_industry_price_index")) and ind_refs is not None and ind_refs["px_idx_row"] is not None
            pi_vals: List[Any] = []
            for t, y in enumerate(years):
                if link_ind_px and y in ind_refs["year_to_col"]:
                    pi_vals.append(f"={ind_sh_q}!{ind_refs['year_to_col'][y]}{ind_refs['px_idx_row']}")
                elif link_ind_px and t < len(ind_refs["years"]):
                    icol = get_column_letter(4 + t)
                    pi_vals.append(f"={ind_sh_q}!{icol}{ind_refs['px_idx_row']}")
                else:
                    pi_vals.append(val_at(s.get("price_index", 1.0), t, 1.0))
            pi_row = _put_ts_row(
                f"  └ {sname} · 价指数 (Price Index)",
                "直连行业表" if link_ind_px else "手工输入",
                "",
                pi_vals,
                S["FMT_NUM4"],
                "跨表引用行业价格指数" if link_ind_px else "分部独立价格指数",
                is_link_ts=link_ind_px,
                col_b_is_str=True,
            )
            sref["base_rev_row"] = vi_row
            sref["vi_row"] = vi_row
            sref["pi_row"] = pi_row
            sref["link_ind_px"] = link_ind_px

        elif dtype == "capacity_util_price":
            cap_row = _put_ts_row(
                f"{sname} · 产能 (Capacity)",
                base_rev,
                S["FMT_NUM"],
                [val_at(s["capacity"], t) for t in range(H)],
                S["FMT_NUM"],
                rat,
                sids,
            )
            max_u = float(s.get("max_utilization", 1.2))
            util_row = _put_ts_row(
                f"  └ {sname} · 利用率 (Util% / 上限)",
                max_u,
                S["FMT_PCT"],
                [val_at(s["utilization"], t) for t in range(H)],
                S["FMT_PCT"],
                f"利用率上限={max_u*100:.0f}%",
            )
            p_row = _put_ts_row(
                f"  └ {sname} · 单价 (Price / scale_factor)",
                scale_f,
                S["FMT_NUM4"],
                [val_at(s["price"], t) for t in range(H)],
                S["FMT_NUM"],
                f"scale_factor={scale_f}",
            )
            sref["base_rev_row"] = cap_row
            sref["cap_row"] = cap_row
            sref["util_row"] = util_row
            sref["max_u_row"] = util_row
            sref["px_row"] = p_row
            sref["scale_row"] = p_row

        elif dtype == "tam_share":
            link_dem = s.get("link_industry_demand")
            ind_dem_row = None
            if link_dem and ind_refs is not None:
                if isinstance(link_dem, str) and link_dem.startswith("category:"):
                    ind_dem_row = ind_refs["cat_demand_rows"].get(link_dem.split(":", 1)[1])
                else:
                    ind_dem_row = ind_refs["total_demand_row"]
            tam_vals: List[Any] = []
            for t, y in enumerate(years):
                if ind_dem_row is not None and y in ind_refs["year_to_col"]:
                    tam_vals.append(f"={ind_sh_q}!{ind_refs['year_to_col'][y]}{ind_dem_row}")
                elif ind_dem_row is not None and t < len(ind_refs["years"]):
                    tam_vals.append(f"={ind_sh_q}!{get_column_letter(4 + t)}{ind_dem_row}")
                else:
                    tam_vals.append(val_at(s.get("tam", 0.0), t))
            tam_row = _put_ts_row(
                f"{sname} · 行业TAM/需求",
                base_rev,
                S["FMT_NUM"],
                tam_vals,
                S["FMT_NUM"],
                rat,
                sids,
                is_link_ts=(ind_dem_row is not None),
            )
            sh_row = _put_ts_row(
                f"  └ {sname} · 市占率 (Share% / scale_factor)",
                scale_f,
                S["FMT_NUM4"],
                [val_at(s["share"], t) for t in range(H)],
                S["FMT_PCT2"],
                f"scale_factor={scale_f}",
            )
            ptr_row = None
            if s.get("price_or_take_rate") is not None:
                ptr_row = _put_ts_row(
                    f"  └ {sname} · 单价/货币化率 (TakeRate)",
                    "乘数",
                    "",
                    [val_at(s["price_or_take_rate"], t, 1.0) for t in range(H)],
                    S["FMT_NUM4"],
                    "可选单价/TakeRate",
                    col_b_is_str=True,
                )
            sref["base_rev_row"] = tam_row
            sref["tam_row"] = tam_row
            sref["share_row"] = sh_row
            sref["scale_row"] = sh_row
            sref["ptr_row"] = ptr_row
            sref["ind_dem_row"] = ind_dem_row

        elif dtype == "driver_product":
            divisor = float(s.get("divisor", 1.0))
            # 基期收入与换算参数行（不污染年份列）
            ws.cell(r, 1, f"{sname} · 多因子乘积 (driver_product)").font = S["f_sub"]
            cb = ws.cell(r, 2, base_rev)
            cb.font, cb.alignment, cb.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
            ws.cell(r, 3, "scale/div:").alignment, ws.cell(r, 3).font = S["al_r"], S["f_note"]
            csc = ws.cell(r, 4, scale_f)
            csc.font, csc.alignment, csc.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
            cdv = ws.cell(r, 5, divisor)
            cdv.font, cdv.alignment, cdv.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
            ws.cell(r, 3 + H, rat).font = S["f_note"]
            ws.cell(r, 4 + H, sids).alignment, ws.cell(r, 4 + H).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, 4 + H, fill_key="fill_zebra")
            sref["base_rev_row"] = r
            sref["scale_cell"] = f"$D${r}"
            sref["div_cell"] = f"$E${r}"
            r += 1

            fac_refs = []
            price_fac_row = None
            for fac in s.get("factors", []):
                fname = fac.get("name", "因子")
                op = "div" if fac.get("op") == "div" else "mul"
                f_src = fac["values"] if fac.get("values") is not None else fac.get("value", 1.0)
                f_row = _put_ts_row(
                    f"  └ {sname} · {fname}" + (" (÷)" if op == "div" else ""),
                    fac.get("unit", "因子"),
                    "",
                    [val_at(f_src, t, 1.0) for t in range(H)],
                    S["FMT_NUM4"],
                    f"role={fac.get('role')}" if fac.get("role") else "",
                    col_b_is_str=True,
                )
                fac_refs.append({"name": fname, "row": f_row, "op": op, "role": fac.get("role")})
                if fac.get("role") == "price":
                    price_fac_row = f_row
            sref["factors"] = fac_refs
            sref["price_fac_row"] = price_fac_row

        elif dtype == "factor_growth":
            ws.cell(r, 1, f"{sname} · 多因子复合增速 (factor_growth)").font = S["f_sub"]
            cb = ws.cell(r, 2, base_rev)
            cb.font, cb.alignment, cb.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
            ws.cell(r, 3 + H, rat).font = S["f_note"]
            ws.cell(r, 4 + H, sids).alignment, ws.cell(r, 4 + H).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, 4 + H, fill_key="fill_zebra")
            sref["base_rev_row"] = r
            r += 1
            fg_rows = []
            for fac in s.get("factors", []):
                f_row = _put_ts_row(
                    f"  └ {sname} · {fac.get('name', '因子')}增速",
                    "增速%",
                    "",
                    [val_at(fac.get("growth", []), t) for t in range(H)],
                    S["FMT_PCT"],
                    col_b_is_str=True,
                )
                fg_rows.append(f_row)
            sref["fg_rows"] = fg_rows

        elif dtype == "store_rollforward":
            no_row = _put_ts_row(
                f"{sname} · 新开门店数 (store_rollforward)",
                base_rev,
                S["FMT_NUM"],
                [val_at(s.get("new_openings", 0.0), t, 0.0) for t in range(H)],
                S["FMT_NUM"],
                rat,
                sids,
            )
            cl_row = _put_ts_row(
                f"  └ {sname} · 闭店门店数 (左列=期初门店数)",
                float(s.get("opening_stores", 0.0)),
                S["FMT_NUM"],
                [val_at(s.get("closures", 0.0), t, 0.0) for t in range(H)],
                S["FMT_NUM"],
                "左列为首年期初门店数 (opening_stores)",
            )
            mat_row = _put_ts_row(
                f"  └ {sname} · 新店首年成熟度 (左列=换算系数scale)",
                scale_f,
                S["FMT_NUM4"],
                [val_at(s.get("new_store_maturity", 0.5), t, 0.5) for t in range(H)],
                S["FMT_PCT"],
                f"默认0.5恒等于(期初+期末)/2；scale_factor={scale_f}",
            )
            cl_mat_row = _put_ts_row(
                f"  └ {sname} · 闭店当年成熟度 (closure_maturity)",
                "闭店成熟度",
                "",
                [val_at(s.get("closure_maturity", 0.5), t, 0.5) for t in range(H)],
                S["FMT_PCT"],
                "闭店当年经营占比（默认 0.5；存量扣除 (1−closure_maturity)×闭店）",
                col_b_is_str=True,
            )
            new_ratio_row = _put_ts_row(
                f"  └ {sname} · 新店首年店效比 (new_store_sales_ratio)",
                "新店店效比",
                "",
                [val_at(s.get("new_store_sales_ratio", 1.0), t, 1.0) for t in range(H)],
                S["FMT_PCT"],
                "新店首年店效占老店比例（默认 100%，<100% 体现爬坡折价）",
                col_b_is_str=True,
            )
            if s.get("store_sales") is not None:
                ss_row = _put_ts_row(
                    f"  └ {sname} · 单店年均销售额 (显式序列)",
                    float(s.get("base_store_sales", 0.0)),
                    S["FMT_NUM"],
                    [val_at(s["store_sales"], t, 0.0) for t in range(H)],
                    S["FMT_NUM"],
                    "显式输入逐年单店年销",
                )
                ss_mode = "explicit"
            else:
                ss_row = _put_ts_row(
                    f"  └ {sname} · 同店增速 SSSG (左列=基期单店年销)",
                    float(s.get("base_store_sales", 0.0)),
                    S["FMT_NUM"],
                    [val_at(s.get("sssg", 0.0), t, 0.0) for t in range(H)],
                    S["FMT_PCT"],
                    "左列=基期单店年销，逐年按(1+SSSG)复利递推",
                )
                ss_mode = "sssg"
            sref["base_rev_row"] = no_row
            sref["new_open_row"] = no_row
            sref["closures_row"] = cl_row
            sref["mat_row"] = mat_row
            sref["cl_mat_row"] = cl_mat_row
            sref["new_ratio_row"] = new_ratio_row
            sref["scale_row"] = mat_row
            sref["sales_row"] = ss_row
            sref["ss_mode"] = ss_mode

        elif dtype == "user_funnel":
            periods = float(s.get("periods_per_year", 12.0))
            divisor = float(s.get("divisor", 1.0))
            deferred_keys = (
                "base_deferred_revenue",
                "base_deferred_months_remaining",
                "opening_recog_rate",
                "recog_rate_current",
                "deferred_months",
            )
            has_def = any(s.get(dk) is not None for dk in deferred_keys)

            mau_row = _put_ts_row(
                f"{sname} · 活跃用户数 MAU (user_funnel)",
                base_rev,
                S["FMT_NUM"],
                [val_at(s.get("mau", 0.0), t, 0.0) for t in range(H)],
                S["FMT_NUM"],
                rat,
                sids,
            )
            pr_row = _put_ts_row(
                f"  └ {sname} · 付费率 Pay Rate (左列=年化期数)",
                periods,
                S["FMT_NUM"],
                [val_at(s.get("pay_rate", 0.0), t, 0.0) for t in range(H)],
                S["FMT_PCT2"],
                f"年化期数 periods_per_year={periods}",
            )
            arppu_row = _put_ts_row(
                f"  └ {sname} · 单付费用户贡献 ARPPU (左列=换算系数scale)",
                scale_f,
                S["FMT_NUM4"],
                [val_at(s.get("arppu", 0.0), t, 0.0) for t in range(H)],
                S["FMT_NUM"],
                f"scale_factor={scale_f}",
            )
            sref["base_rev_row"] = mau_row
            sref["mau_row"] = mau_row
            sref["pay_rate_row"] = pr_row
            sref["arppu_row"] = arppu_row
            sref["scale_row"] = arppu_row
            sref["has_deferred"] = has_def

            if has_def:
                base_def = float(s.get("base_deferred_revenue", 0.0) or 0.0)
                if s.get("opening_recog_rate") is not None:
                    open_rr_vals = [val_at(s["opening_recog_rate"], t, 1.0) for t in range(H)]
                    open_rr_note = "左列=基期递延收入余额 (base_deferred_revenue)"
                elif s.get("base_deferred_months_remaining") is not None:
                    rem_m = float(s["base_deferred_months_remaining"])
                    orr0 = min(1.0, 12.0 / rem_m) if rem_m > 0.0 else 1.0
                    open_rr_vals = [orr0] + [1.0] * (H - 1)
                    open_rr_note = f"左列=基期递延余额；首年由剩余递延月数({rem_m:g}月)推导 min(1, 12/{rem_m:g})"
                else:
                    open_rr_vals = [1.0] * H
                    open_rr_note = "左列=基期递延收入余额 (base_deferred_revenue)"

                if s.get("recog_rate_current") is not None:
                    curr_rr_vals = [val_at(s["recog_rate_current"], t, 1.0) for t in range(H)]
                    curr_rr_note = f"当期流水确认率；左列除数 divisor={divisor}"
                elif s.get("deferred_months") is not None:
                    curr_rr_vals = [max(0.0, 1.0 - val_at(s["deferred_months"], t, 0.0) / 24.0) for t in range(H)]
                    curr_rr_note = f"由递延月数折算 1-D/24；左列除数 divisor={divisor}"
                else:
                    curr_rr_vals = [1.0] * H
                    curr_rr_note = f"默认全额确认；左列除数 divisor={divisor}"

                or_row = _put_ts_row(
                    f"  └ {sname} · 期初递延确认率 (左列=基期递延余额)",
                    base_def,
                    S["FMT_NUM"],
                    open_rr_vals,
                    S["FMT_PCT"],
                    open_rr_note,
                )
                cr_row = _put_ts_row(
                    f"  └ {sname} · 当期流水确认率 (左列=换算除数divisor)",
                    divisor,
                    S["FMT_NUM4"],
                    curr_rr_vals,
                    S["FMT_PCT"],
                    curr_rr_note,
                )
                sref["open_recog_row"] = or_row
                sref["curr_recog_row"] = cr_row
                sref["div_cell"] = f"$B${cr_row}"
            elif abs(divisor - 1.0) > 1e-12:
                ws.cell(r, 1, f"  └ {sname} · 单位除数 (Divisor)").font = S["f_calc"]
                cd_u = ws.cell(r, 2, divisor)
                cd_u.font, cd_u.alignment, cd_u.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
                ws.cell(r, 3 + H, "流水单位换算除数").font = S["f_note"]
                style_row(ws, S, r, 4 + H)
                sref["div_cell"] = f"$B${r}"
                r += 1
            else:
                sref["div_cell"] = None

        elif dtype == "composite_streams":
            # 父分部基期营收锚定行（供 Income Forecast B 列引用完整分部基期收入）
            parent_row = _put_ts_row(
                f"{sname} · 复合业务流汇总 (composite_streams)",
                base_rev,
                S["FMT_NUM"],
                [0.0] * H,
                S["FMT_NUM"],
                rat or "各子业务流于下方独立拆解并在 Income Forecast 求和",
                sids,
            )
            for t in range(H):
                ws.cell(parent_row, 3 + t, "—").alignment = S["al_c"]
                ws.cell(parent_row, 3 + t).font = S["f_note"]
            # 计算各子业务流精确基准轨迹，写入 Assumptions 蓝字输入并在 Income Forecast 活公式 SUM
            _ind_tmp = dcf_engine.compute_industry_model(M) if M.get("industry_model") else None
            _sub_res_list, _sub_tot_r, _sub_tot_gp = dcf_engine._resolve_segment_revenues_and_gm(
                {"segments": s.get("substreams") or []}, years, _ind_tmp, {}
            )
            sub_rows_info: List[Dict[str, Any]] = []
            for s_idx, sub_cfg in enumerate(s.get("substreams") or []):
                sr = _sub_res_list[s_idx]
                sub_name = sub_cfg.get("name", f"子流{s_idx+1}")
                sub_dt = sub_cfg.get("driver_type", "")
                sub_base_r = float(sub_cfg.get("base_revenue", 0.0))
                rev_row_sub = _put_ts_row(
                    f"  └ {sname} · {sub_name} ({sub_dt})",
                    sub_base_r,
                    S["FMT_NUM"],
                    [float(x) for x in sr["revenues"]],
                    S["FMT_NUM"],
                    fmt_rationale(sub_cfg) or f"{sub_dt} 子业务流",
                    fmt_source_ids(sub_cfg),
                )
                gp_row_sub = None
                if sr.get("gross_profits") is not None:
                    gp_row_sub = _put_ts_row(
                        f"    └ {sub_name} · 毛利 (GP)",
                        0.0,
                        S["FMT_NUM"],
                        [float(x) for x in sr["gross_profits"]],
                        S["FMT_NUM"],
                        "子业务流毛利（可独立配置毛利率/单位成本）",
                    )
                sub_rows_info.append({
                    "name": sub_name,
                    "rev_row": rev_row_sub,
                    "gp_row": gp_row_sub,
                })
            sref["sub_rows"] = sub_rows_info
            sref["base_rev_row"] = parent_row
            sref["all_subs_have_gp"] = bool(sub_rows_info) and all(x["gp_row"] is not None for x in sub_rows_info)

        # ---- 分部毛利假设（若 bottom_up）----
        if bottom_up:
            has_px_vol = (
                dtype in ("volume_price", "capacity_util_price", "store_rollforward")
                or (dtype == "driver_product" and sref.get("price_fac_row") is not None)
            )
            if dtype == "composite_streams" and sref.get("all_subs_have_gp"):
                sref["gm_mode"] = "substreams_agg"
            elif s.get("unit_cost") is not None and has_px_vol:
                uc_row = _put_ts_row(
                    f"  └ {sname} · 单位成本 (Unit Cost)",
                    "单位成本",
                    "",
                    [val_at(s["unit_cost"], t) for t in range(H)],
                    S["FMT_NUM"],
                    "GP = (单价 − 单位成本) × 销量",
                    col_b_is_str=True,
                )
                sref["gm_mode"] = "unit_cost"
                sref["unit_cost_row"] = uc_row
            elif s.get("gm_price_link") is not None:
                gpl = s["gm_price_link"]
                ws.cell(r, 1, f"  └ {sname} · 毛利价格弹性参数 (base_gm / elast / floor / cap)").font = S["f_calc"]
                c_bg = ws.cell(r, 2, float(gpl["base_gm"]))
                c_bg.font, c_bg.alignment, c_bg.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
                c_el = ws.cell(r, 3, float(gpl.get("elasticity", 1.0)))
                c_el.font, c_el.alignment, c_el.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                c_fl = ws.cell(r, 4, float(gpl.get("floor", 0.0)))
                c_fl.font, c_fl.alignment, c_fl.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
                c_cp = ws.cell(r, 5, float(gpl.get("cap", 0.95)))
                c_cp.font, c_cp.alignment, c_cp.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
                ws.cell(r, 3 + H, "GM = MAX(floor, MIN(cap, base_gm × px_idx^elast))").font = S["f_note"]
                style_row(ws, S, r, 4 + H)
                sref["gm_mode"] = "gm_price_link"
                sref["gpl_cells"] = {
                    "base_gm": f"$B${r}",
                    "elast": f"$C${r}",
                    "floor": f"$D${r}",
                    "cap": f"$E${r}",
                }
                r += 1
            else:
                gm_row = _put_ts_row(
                    f"  └ {sname} · 分部毛利率 (GM%)",
                    "毛利率%",
                    "",
                    [val_at(s.get("gross_margin", 0.0), t) for t in range(H)],
                    S["FMT_PCT"],
                    "分部毛利率假设",
                    col_b_is_str=True,
                )
                sref["gm_mode"] = "explicit"
                sref["gm_row"] = gm_row

        refs["segments"].append(sref)

    r += 1
    # ---- 四、盈利能力、费用拆解与利润表下延假设 ----
    ws.cell(r, 1, "四、费用拆解、税率与再投资假设（OpEx / Below-EBIT / D&A / CapEx / NWC）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["经营与现金流参数", "口径/期初值"] + [f"{y}E" for y in years] + ["说明与依据", "来源编号"])
    r += 1

    def _put_op_row(lbl: str, col_b: Any, arr: List[float], fmt: str, desc: str, col_b_fmt: Optional[str] = None) -> int:
        nonlocal r
        ws.cell(r, 1, lbl).font = S["f_sub"]
        cb = ws.cell(r, 2, col_b)
        if col_b_fmt:
            cb.font, cb.alignment, cb.number_format = S["f_in"], S["al_r"], col_b_fmt
        else:
            cb.font, cb.alignment = S["f_note"], S["al_c"]
        for t in range(H):
            c = ws.cell(r, 3 + t, arr[t])
            c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], fmt
        ws.cell(r, 3 + H, desc).font = S["f_note"]
        style_row(ws, S, r, 4 + H)
        out_r = r
        r += 1
        return out_r

    if bottom_up:
        opex_cfg = M.get("opex") or {}
        opex_rat = fmt_rationale(opex_cfg, 80)
        opex_defs = [
            ("sm", "销售费用 (S&M)", "sm_amount", "sm_pct"),
            ("ga", "管理费用 (G&A)", "ga_amount", "ga_pct"),
            ("rd", "研发费用 (R&D)", "rd_amount", "rd_pct"),
            ("ts", "税金及附加", None, "tax_surcharge_pct"),
            ("oth", "其他营业费用", "other_opex_amount", "other_opex_pct"),
        ]
        for key, lbl, amt_k, pct_k in opex_defs:
            has_amt = amt_k is not None and opex_cfg.get(amt_k) is not None
            if key == "oth" and not has_amt and opex_cfg.get(pct_k) is None:
                continue
            if has_amt:
                row_i = _put_op_row(
                    f"{lbl} (绝对额)",
                    f"固定额({unit})",
                    [val_at(opex_cfg[amt_k], t) for t in range(H)],
                    S["FMT_NUM"],
                    opex_rat if key == "sm" else "经营杠杆固定金额假设",
                )
                refs["opex"][key] = {"row": row_i, "mode": "amount", "label": lbl}
            else:
                row_i = _put_op_row(
                    f"{lbl} (费用率)",
                    "占营收%",
                    [val_at(opex_cfg.get(pct_k, 0.0), t) for t in range(H)],
                    S["FMT_PCT"],
                    opex_rat if key == "sm" else "费用占营业收入比例",
                )
                refs["opex"][key] = {"row": row_i, "mode": "pct", "label": lbl}
    else:
        ebit_arr = [val_at(M["ebit_margin"], t) for t in range(H)]
        refs["ebit_margin_row"] = _put_op_row("EBIT 利润率", "占营收%", ebit_arr, S["FMT_PCT"], "息税前营业利润率")

    if tax_is_list:
        refs["tax_row"] = _put_op_row(
            "逐年有效所得税率 (Tax%)",
            "税率%",
            [val_at(M["tax_rate"], t) for t in range(H)],
            S["FMT_PCT2"],
            "逐年所得税率曲线",
        )
    else:
        refs["tax_row"] = None

    if has_below:
        below = M.get("below_ebit") or {}
        b_rat = fmt_rationale(below, 80)
        refs["below_ebit"]["net_int_row"] = _put_op_row(
            "净财务费用 (Net Interest)",
            unit,
            [val_at(below.get("net_interest", 0.0), t) for t in range(H)],
            S["FMT_NUM"],
            b_rat or "正数=净利息支出，负数=净利息收入",
        )
        refs["below_ebit"]["non_op_row"] = _put_op_row(
            "其他非经营损益 (Other Non-Op)",
            unit,
            [val_at(below.get("other_non_op", 0.0), t) for t in range(H)],
            S["FMT_NUM"],
            "政府补助/联营投资收益/汇兑等",
        )
        if below.get("minority_profit") is not None:
            refs["below_ebit"]["min_mode"] = "amount"
            refs["below_ebit"]["min_row"] = _put_op_row(
                "少数股东损益 (绝对额)",
                unit,
                [val_at(below["minority_profit"], t) for t in range(H)],
                S["FMT_NUM"],
                "非全资子公司少数股东应占利润",
            )
        elif below.get("minority_profit_pct") is not None:
            refs["below_ebit"]["min_mode"] = "pct"
            refs["below_ebit"]["min_row"] = _put_op_row(
                "少数股东损益占比",
                "占净利润%",
                [val_at(below["minority_profit_pct"], t) for t in range(H)],
                S["FMT_PCT"],
                "少数股东损益 / 净利润",
            )
        else:
            refs["below_ebit"]["min_mode"] = "amount"
            refs["below_ebit"]["min_row"] = _put_op_row(
                "少数股东损益 (默认0)",
                unit,
                [0.0] * H,
                S["FMT_NUM"],
                "未单独披露或忽略",
            )

    # D&A
    if use_asset_roll:
        refs["da_mode"] = "asset_roll"
        refs["da_row"] = _put_op_row(
            "折旧摊销率 (资产滚动法: 占期初PPE%)",
            float(M["opening_ppe_intangibles"]),
            [val_at(M.get("da_rate_on_ppe", 0.10), t) for t in range(H)],
            S["FMT_PCT"],
            str(M.get("da_mode_rationale", "左列=期初PPE+无形资产；期末PPE=期初+CapEx-D&A"))[:80],
            col_b_fmt=S["FMT_NUM"],
        )
        refs["ppe_open_cell"] = f"$B${refs['da_row']}"
    else:
        refs["da_mode"] = "revenue_pct"
        refs["da_row"] = _put_op_row(
            "折旧与摊销 (D&A% 占营收)",
            "占营收%",
            [val_at(M.get("da_pct_revenue", 0.0), t) for t in range(H)],
            S["FMT_PCT"],
            str(M.get("da_mode_rationale", "折旧摊销占收入比例"))[:80],
        )

    # CapEx
    if M.get("capex_amount") is not None:
        refs["capex_mode"] = "amount"
        refs["capex_row"] = _put_op_row(
            f"资本开支 (CapEx 绝对额/{unit})",
            f"绝对额({unit})",
            [val_at(M["capex_amount"], t) for t in range(H)],
            S["FMT_NUM"],
            str(M.get("capex_rationale", "按扩产与维护性资本开支排期"))[:80],
        )
    else:
        refs["capex_mode"] = "pct"
        refs["capex_row"] = _put_op_row(
            "资本开支 (CapEx% 占营收)",
            "占营收%",
            [val_at(M.get("capex_pct_revenue", 0.0), t) for t in range(H)],
            S["FMT_PCT"],
            str(M.get("capex_rationale", "购建固定/无形资产支出比例"))[:80],
        )

    # NWC
    if use_nwc_bal:
        refs["nwc_mode"] = "balance_pct"
        refs["nwc_row"] = _put_op_row(
            "营运资金余额占比 (余额法: NWC/营收%)",
            float(M["base_nwc"]),
            [val_at(M.get("nwc_pct_revenue", 0.0), t) for t in range(H)],
            S["FMT_PCT"],
            str(M.get("nwc_mode_rationale", "左列=基期实际NWC；ΔNWC=期末余额−期初余额"))[:80],
            col_b_fmt=S["FMT_NUM"],
        )
        refs["base_nwc_cell"] = f"$B${refs['nwc_row']}"
    else:
        refs["nwc_mode"] = "delta_rev_pct"
        refs["nwc_row"] = _put_op_row(
            "增量营运资金 (ΔNWC% 占增量营收)",
            "占增量营收%",
            [val_at(M.get("nwc_pct_revenue", 0.0), t) for t in range(H)],
            S["FMT_PCT"],
            str(M.get("nwc_mode_rationale", "ΔNWC = 增量营收 × 该比例"))[:80],
        )

    set_widths(ws, [32, 14] + [13.5] * H + [34, 13])
    return refs


# =============================================================================
# SHEET: WACC（活公式 CAPM、单/双重上市市值与完整净负债桥接）
# =============================================================================

def build_wacc_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    ass: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    has_dl = ass["has_dl"]

    banner(
        ws,
        S,
        5,
        f"{name}（{code}）· 加权平均资本成本与净负债桥接（WACC）",
        "全部绿色跨表引用 Assumptions，黑色本表活公式计算 ｜ 支持 A+H 合并市值与完整净负债桥接",
    )
    tbl_hdr(ws, S, 4, ["项目", "公式 / 口径", "数值", "单位", "说明"])

    rows_spec: List[Tuple[str, str, str, str, str, str, bool, Optional[str]]] = [
        ("无风险利率 (Rf)", f"=Assumptions!{ass['rf']}", S["FMT_PCT2"], "%", "跨表引用", "f_link", False, None),
        ("股权风险溢价 (ERP)", f"=Assumptions!{ass['erp']}", S["FMT_PCT2"], "%", "跨表引用", "f_link", False, None),
        ("股权 Beta (β)", f"=Assumptions!{ass['beta']}", "0.00", "—", "跨表引用", "f_link", False, None),
        ("规模溢价 (Size)", f"=Assumptions!{ass['size']}", S["FMT_PCT2"], "%", "跨表引用", "f_link", False, None),
        ("特定风险溢价 (Specific)", f"=Assumptions!{ass['specific']}", S["FMT_PCT2"], "%", "跨表引用", "f_link", False, None),
        ("股权成本 (re)", "=C5+C7*C6+C8+C9", S["FMT_PCT2"], "%", "Rf + β×ERP + Size + Specific", "f_calc_b", True, "re_row"),
        ("税前债务成本 (Rd)", f"=Assumptions!{ass['rd']}", S["FMT_PCT2"], "%", "跨表引用", "f_link", False, None),
        ("有效所得税率 (Tax)", f"=Assumptions!{ass['wacc_tax']}", S["FMT_PCT2"], "%", "跨表引用", "f_link", False, None),
        ("税后债务成本 (Rd_at)", "=C11*(1-C12)", S["FMT_PCT2"], "%", "Rd × (1 − Tax)", "f_calc_b", True, "rdat_row"),
    ]

    r = 5
    refs: Dict[str, Any] = {}
    for lbl, expr, fmt, u, desc, fk, hi, key in rows_spec:
        ws.cell(r, 1, lbl).font = S["f_sub"] if hi else S["f_calc"]
        ws.cell(r, 2, expr.lstrip("=")).font = S["f_note"]
        cv = ws.cell(r, 3, expr)
        cv.font, cv.alignment, cv.number_format = S[fk], S["al_r"], fmt
        ws.cell(r, 4, u).alignment, ws.cell(r, 4).font = S["al_c"], S["f_note"]
        ws.cell(r, 5, desc).font = S["f_note"]
        style_row(ws, S, r, 5, fill_key="fill_key" if hi else None)
        if key:
            refs[key] = r
        r += 1

    # 股权市值块（支持单上市与 A+H 合并市值）
    if has_dl:
        r_p_mcap = r
        p_expr = f"=Assumptions!{ass['price']}*Assumptions!{ass['fx']}*Assumptions!{ass['dl_p_shares']}"
        s_expr = f"=Assumptions!{ass['dl_s_price']}*Assumptions!{ass['dl_s_fx']}*Assumptions!{ass['dl_s_shares']}"
        r_s_mcap = r + 1
        r_mcap = r + 2
        comb_expr = (
            f"=IF(Assumptions!{ass['dl_comb_flag']}=1,C{r_p_mcap}+C{r_s_mcap},"
            f"Assumptions!{ass['price']}*Assumptions!{ass['fx']}*Assumptions!{ass['shares']})"
        )
        mcap_rows = [
            ("主上市股权市值 (财报币种)", p_expr, "主股价 × 主FX × 主股本", "f_link", False, None),
            ("第二上市股权市值 (财报币种)", s_expr, "次股价 × 次FX × 次股本", "f_link", False, None),
            ("WACC 股权总市值 (合并口径)", comb_expr, "合并市值开关=1 时取两地市值之和", "f_calc_b", True, "mcap_row"),
        ]
    else:
        mcap_rows = [
            (
                "股权总市值 (财报币种)",
                f"=Assumptions!{ass['price']}*Assumptions!{ass['fx']}*Assumptions!{ass['shares']}",
                "现价 × FX × 总股本",
                "f_link",
                False,
                "mcap_row",
            ),
        ]

    for lbl, expr, desc, fk, hi, key in mcap_rows:
        ws.cell(r, 1, lbl).font = S["f_sub"] if hi else S["f_calc"]
        ws.cell(r, 2, expr.lstrip("=")).font = S["f_note"]
        cv = ws.cell(r, 3, expr)
        cv.font, cv.alignment, cv.number_format = S[fk], S["al_r"], S["FMT_NUM"]
        ws.cell(r, 4, unit).alignment, ws.cell(r, 4).font = S["al_c"], S["f_note"]
        ws.cell(r, 5, desc).font = S["f_note"]
        style_row(ws, S, r, 5, fill_key="fill_key" if hi else None)
        if key:
            refs[key] = r
        r += 1

    # 净负债与资本结构权重块（D2=A 支持治理评分卡净现金折价）
    gov_sum = dcf_engine.evaluate_governance_scorecard(M)
    haircut_pct = float(gov_sum["effective_cash_haircut_pct"]) if gov_sum else 0.0
    r_cash = r
    r_debt = r + 1
    r_assoc = r + 2
    r_raw_nd = r + 3
    if haircut_pct > 0.0:
        r_hc_pct = r + 4
        r_hc_amt = r + 5
        r_nd = r + 6
        r_we = r + 7
        r_wd = r + 8
        r_wacc = r + 9
        mcap_r = refs["mcap_row"]
        bridge_rows = [
            ("现金及短期投资 (Total Cash)", f"=Assumptions!{ass['cash']}+Assumptions!{ass['st_inv']}", S["FMT_NUM"], unit, "货币资金 + 短期投资/理财", "f_link", False, "cash_row"),
            ("有息负债合计 (Total Debt)", f"=SUM(Assumptions!{ass['short_debt']}:{ass['leases']})", S["FMT_NUM"], unit, "短债+一年内到期+长债+债券+租赁", "f_link", False, "debt_row"),
            ("联营与非经营性资产扣减", f"=Assumptions!{ass['associates']}+Assumptions!{ass['non_op_assets']}", S["FMT_NUM"], unit, "联营股权 + 非经营性资产", "f_link", False, "assoc_row"),
            ("折前净负债 (Raw Net Debt)", f"=C{r_debt}-C{r_cash}-C{r_assoc}", S["FMT_NUM"], unit, "有息债 − 现金短投 − 联营/非经营资产（负=净现金）", "f_calc", False, "raw_netdebt_row"),
            ("治理净现金/非经营资产折价率", haircut_pct, S["FMT_PCT"], "%", f"治理分 {gov_sum['total_score']}/16（{gov_sum['tier']}）联动折价", "f_in", False, "haircut_pct_row"),
            ("治理折价调整额", f"=IF(C{r_raw_nd}<0,-C{r_raw_nd}*C{r_hc_pct},Assumptions!{ass['non_op_assets']}*C{r_hc_pct})", S["FMT_NUM"], unit, "净现金按折价率调减可用现金（调增净负债）", "f_calc", False, "haircut_amt_row"),
            ("净负债 (Net Debt · 治理折价后)", f"=C{r_raw_nd}+C{r_hc_amt}", S["FMT_NUM"], unit, "估值桥接实际扣减净负债（含治理折价）", "f_calc_b", True, "netdebt_row"),
            ("股权权重 (We)", f"=IF((C{mcap_r}+C{r_debt})>0,C{mcap_r}/(C{mcap_r}+C{r_debt}),1)", S["FMT_PCT2"], "%", "股权市值 ÷ (市值 + 总有息债)", "f_calc", False, "we_row"),
            ("债务权重 (Wd)", f"=IF((C{mcap_r}+C{r_debt})>0,C{r_debt}/(C{mcap_r}+C{r_debt}),0)", S["FMT_PCT2"], "%", "总有息债 ÷ (市值 + 总有息债)", "f_calc", False, "wd_row"),
            ("加权平均资本成本 (WACC)", f"=C{r_we}*C{refs['re_row']}+C{r_wd}*C{refs['rdat_row']}", S["FMT_PCT2"], "%", "We×re + Wd×Rd_at", "f_calc_b", True, "wacc_row"),
        ]
    else:
        r_nd = r + 3
        r_we = r + 4
        r_wd = r + 5
        r_wacc = r + 6
        mcap_r = refs["mcap_row"]
        bridge_rows = [
            ("现金及短期投资 (Total Cash)", f"=Assumptions!{ass['cash']}+Assumptions!{ass['st_inv']}", S["FMT_NUM"], unit, "货币资金 + 短期投资/理财", "f_link", False, "cash_row"),
            ("有息负债合计 (Total Debt)", f"=SUM(Assumptions!{ass['short_debt']}:{ass['leases']})", S["FMT_NUM"], unit, "短债+一年内到期+长债+债券+租赁", "f_link", False, "debt_row"),
            ("联营与非经营性资产扣减", f"=Assumptions!{ass['associates']}+Assumptions!{ass['non_op_assets']}", S["FMT_NUM"], unit, "联营股权 + 非经营性资产", "f_link", False, "assoc_row"),
            ("净负债 (Net Debt)", f"=C{r_debt}-C{r_cash}-C{r_assoc}", S["FMT_NUM"], unit, "有息债 − 现金短投 − 联营/非经营资产（负=净现金）", "f_calc_b", True, "netdebt_row"),
            ("股权权重 (We)", f"=IF((C{mcap_r}+C{r_debt})>0,C{mcap_r}/(C{mcap_r}+C{r_debt}),1)", S["FMT_PCT2"], "%", "股权市值 ÷ (市值 + 总有息债)", "f_calc", False, "we_row"),
            ("债务权重 (Wd)", f"=IF((C{mcap_r}+C{r_debt})>0,C{r_debt}/(C{mcap_r}+C{r_debt}),0)", S["FMT_PCT2"], "%", "总有息债 ÷ (市值 + 总有息债)", "f_calc", False, "wd_row"),
            ("加权平均资本成本 (WACC)", f"=C{r_we}*C{refs['re_row']}+C{r_wd}*C{refs['rdat_row']}", S["FMT_PCT2"], "%", "We×re + Wd×Rd_at", "f_calc_b", True, "wacc_row"),
        ]
    for lbl, expr, fmt, u, desc, fk, hi, key in bridge_rows:
        ws.cell(r, 1, lbl).font = S["f_sub"] if hi else S["f_calc"]
        if isinstance(expr, str):
            ws.cell(r, 2, expr.lstrip("=")).font = S["f_note"]
        else:
            ws.cell(r, 2, "治理评分卡输入").font = S["f_note"]
        cv = ws.cell(r, 3, expr)
        cv.font, cv.alignment, cv.number_format = S[fk], S["al_r"], fmt
        ws.cell(r, 4, u).alignment, ws.cell(r, 4).font = S["al_c"], S["f_note"]
        ws.cell(r, 5, desc).font = S["f_note"]
        style_row(ws, S, r, 5, border_key="b_tot" if key == "wacc_row" else "b_grid", fill_key="fill_key" if hi else None)
        refs[key] = r
        r += 1

    set_widths(ws, [30, 40, 16, 12, 42])
    return refs


# =============================================================================
# SHEET: Income Forecast（全 9 种驱动 + Bottom-Up 毛利/费用/归母净利/EPS/PE）
# =============================================================================

def _ind_col_for_year(ind_refs: Optional[Dict[str, Any]], year: int, t: int) -> Optional[str]:
    if not ind_refs:
        return None
    if year in ind_refs["year_to_col"]:
        return ind_refs["year_to_col"][year]
    if t < len(ind_refs["years"]):
        return get_column_letter(4 + t)
    return None


def build_income_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
    ind_refs: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    ccy = M.get("currency", "CNY")
    unit = M.get("unit", "亿元")
    base_year = int(M["base_year"])
    H = len(years)
    segs = M["segments"]
    bottom_up = dcf_engine.is_bottom_up_pnl(M)
    has_below = bottom_up or bool(M.get("below_ebit"))
    ind_sh_q = qsh(ind_refs["sheet"]) if ind_refs else None
    max_col = H + 3

    mode_str = "自下而上 Bottom-Up（分部毛利+费用→归母净利/EPS/PE）" if bottom_up else "经典 EBIT 利润率模式（v1 兼容）"
    ind_link_note = f" / {ind_refs['sheet']}" if ind_refs else ""
    banner(
        ws,
        S,
        max_col,
        f"{name}（{code}）· 收入与盈利预测（Income Forecast）",
        f"单位：{unit}（{ccy}）｜ 模式：{mode_str} ｜ 全活公式动态联动 Assumptions{ind_link_note}",
    )
    tbl_hdr(ws, S, 4, ["利润表项目", f"{base_year}基期"] + [f"{y}E" for y in years] + [f"{H}Y CAGR / 口径"])

    refs: Dict[str, Any] = {
        "seg_rev_rows": [],
        "seg_gp_rows": [],
        "tot_rev_row": None,
        "tot_gp_row": None,
        "gm_row": None,
        "tot_opex_row": None,
        "ebit_m_row": None,
        "ebit_row": None,
        "nopat_row": None,
        "attr_ni_row": None,
        "eps_row": None,
        "pe_row": None,
        "year_to_col": {years[t]: get_column_letter(3 + t) for t in range(H)},
    }

    r = 5
    seg_start = r
    end_col = get_column_letter(2 + H)

    # 1. 分部营业收入
    for si, sref in enumerate(ass["segments"]):
        dtype = sref["driver_type"]
        ws.cell(r, 1, sref["name"]).font = S["f_calc"]
        cb = ws.cell(r, 2, f"=Assumptions!B{sref['base_rev_row']}")
        cb.font, cb.alignment, cb.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]

        for t, y in enumerate(years):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            prev_cl = get_column_letter(col_i - 1)
            is_cross_ind = False

            if dtype == "growth":
                expr = f"={prev_cl}{r}*(1+Assumptions!{cl}{sref['growth_row']})"
            elif dtype == "volume_price":
                expr = f"=Assumptions!{cl}{sref['vol_row']}*Assumptions!{cl}{sref['px_row']}*Assumptions!$B${sref['scale_row']}"
            elif dtype == "index_index":
                icol = _ind_col_for_year(ind_refs, y, t) if sref.get("link_ind_px") else None
                if icol and ind_refs and ind_refs["px_idx_row"]:
                    pi_ref = f"{ind_sh_q}!{icol}{ind_refs['px_idx_row']}"
                    is_cross_ind = True
                else:
                    pi_ref = f"Assumptions!{cl}{sref['pi_row']}"
                expr = f"=Assumptions!$B${sref['base_rev_row']}*Assumptions!{cl}{sref['vi_row']}*{pi_ref}"
            elif dtype == "capacity_util_price":
                u_expr = f"MAX(0,MIN(Assumptions!$B${sref['max_u_row']},Assumptions!{cl}{sref['util_row']}))"
                expr = f"=Assumptions!{cl}{sref['cap_row']}*{u_expr}*Assumptions!{cl}{sref['px_row']}*Assumptions!$B${sref['scale_row']}"
            elif dtype == "tam_share":
                icol = _ind_col_for_year(ind_refs, y, t) if sref.get("ind_dem_row") else None
                if icol and sref.get("ind_dem_row"):
                    tam_ref = f"{ind_sh_q}!{icol}{sref['ind_dem_row']}"
                    is_cross_ind = True
                else:
                    tam_ref = f"Assumptions!{cl}{sref['tam_row']}"
                sh_expr = f"MAX(0,MIN(1,Assumptions!{cl}{sref['share_row']}))"
                ptr_part = f"*Assumptions!{cl}{sref['ptr_row']}" if sref.get("ptr_row") else ""
                expr = f"={tam_ref}*{sh_expr}{ptr_part}*Assumptions!$B${sref['scale_row']}"
            elif dtype == "driver_product":
                prod_expr = "1"
                for fac in sref.get("factors", []):
                    f_ref = f"Assumptions!{cl}{fac['row']}"
                    prod_expr = f"({prod_expr}/{f_ref})" if fac["op"] == "div" else f"({prod_expr}*{f_ref})"
                expr = f"={prod_expr}*Assumptions!{sref['scale_cell']}/Assumptions!{sref['div_cell']}"
            elif dtype == "factor_growth":
                mult_terms = "*".join(f"(1+Assumptions!{cl}{fr})" for fr in sref.get("fg_rows", [])) or "1"
                expr = f"={prev_cl}{r}*{mult_terms}"
            elif dtype in ("store_rollforward", "user_funnel"):
                drv_rev_row = ind_refs["driver_rev_rows"].get(si) if ind_refs else None
                if drv_rev_row is not None and ind_sh_q:
                    icol = get_column_letter(4 + t)
                    expr = f"={ind_sh_q}!{icol}{drv_rev_row}"
                    is_cross_ind = True
                else:
                    expr = f"={prev_cl}{r}"
            elif dtype == "composite_streams" and sref.get("sub_rows"):
                expr = "=" + "+".join(f"Assumptions!{cl}{sr['rev_row']}" for sr in sref["sub_rows"])
                is_cross_ind = True
            else:
                expr = f"={prev_cl}{r}"

            c = ws.cell(r, col_i, expr)
            c.font = S["f_link"] if is_cross_ind else S["f_calc"]
            c.alignment, c.number_format = S["al_r"], S["FMT_NUM"]

        c_cg = ws.cell(r, 3 + H, f"=IF(B{r}>0,({end_col}{r}/B{r})^(1/{H})-1,0)")
        c_cg.font, c_cg.alignment, c_cg.number_format = S["f_calc"], S["al_r"], S["FMT_PCT"]
        style_row(ws, S, r, max_col)
        refs["seg_rev_rows"].append(r)
        r += 1

    seg_end = r - 1

    # 2. 营业总收入合计 & 同比增速
    r_tot_rev = r
    ws.cell(r_tot_rev, 1, "营业总收入合计").font = S["f_calc_b"]
    for col_i in range(2, 3 + H):
        cl = get_column_letter(col_i)
        c = ws.cell(r_tot_rev, col_i, f"=SUM({cl}{seg_start}:{cl}{seg_end})")
        c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
    c_cagr = ws.cell(r_tot_rev, 3 + H, f"=IF(B{r_tot_rev}>0,({end_col}{r_tot_rev}/B{r_tot_rev})^(1/{H})-1,0)")
    c_cagr.font, c_cagr.alignment, c_cagr.number_format = S["f_calc_b"], S["al_r"], S["FMT_PCT"]
    style_row(ws, S, r_tot_rev, max_col, border_key="b_tot", fill_key="fill_key", height=22)
    refs["tot_rev_row"] = r_tot_rev
    r += 1

    r_yoy = r
    ws.cell(r_yoy, 1, "营业收入同比增速 (%)").font = S["f_calc"]
    ws.cell(r_yoy, 2, "—").alignment = S["al_c"]
    for t in range(H):
        col_i = 3 + t
        cl, pl = get_column_letter(col_i), get_column_letter(col_i - 1)
        c = ws.cell(r_yoy, col_i, f"=IF({pl}{r_tot_rev}>0,{cl}{r_tot_rev}/{pl}{r_tot_rev}-1,0)")
        c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_PCT"]
    style_row(ws, S, r_yoy, max_col)
    r += 1

    # 3. 盈利拆解（Bottom-Up vs Legacy EBIT）
    if bottom_up:
        gp_start = r
        for si, sref in enumerate(ass["segments"]):
            srev_r = refs["seg_rev_rows"][si]
            gmode = sref["gm_mode"]
            dtype = sref["driver_type"]
            ws.cell(r, 1, f"分部毛利 · {sref['name']}").font = S["f_calc"]
            ws.cell(r, 2, "—").alignment = S["al_c"]
            for t, y in enumerate(years):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                if gmode == "substreams_agg" and sref.get("sub_rows"):
                    expr = "=" + "+".join(f"Assumptions!{cl}{sr['gp_row']}" for sr in sref["sub_rows"] if sr.get("gp_row"))
                elif gmode == "unit_cost":
                    uc_ref = f"Assumptions!{cl}{sref['unit_cost_row']}"
                    if dtype == "volume_price":
                        expr = f"=(Assumptions!{cl}{sref['px_row']}-{uc_ref})*Assumptions!{cl}{sref['vol_row']}*Assumptions!$B${sref['scale_row']}"
                    elif dtype == "capacity_util_price":
                        u_expr = f"MAX(0,MIN(Assumptions!$B${sref['max_u_row']},Assumptions!{cl}{sref['util_row']}))"
                        expr = f"=(Assumptions!{cl}{sref['px_row']}-{uc_ref})*Assumptions!{cl}{sref['cap_row']}*{u_expr}*Assumptions!$B${sref['scale_row']}"
                    elif dtype == "store_rollforward":
                        avg_r = ind_refs["driver_avg_store_rows"].get(si) if ind_refs else None
                        ss_r = ind_refs["driver_store_sales_rows"].get(si) if ind_refs else None
                        if avg_r and ss_r and ind_sh_q:
                            icol = get_column_letter(4 + t)
                            expr = f"=({ind_sh_q}!{icol}{ss_r}-{uc_ref})*{ind_sh_q}!{icol}{avg_r}*Assumptions!$B${sref['scale_row']}"
                        else:
                            expr = f"={cl}{srev_r}"
                    else:
                        px_ref = f"Assumptions!{cl}{sref['price_fac_row']}"
                        expr = f"=IF({px_ref}<>0,{cl}{srev_r}*(1-{uc_ref}/{px_ref}),0)"
                elif gmode == "gm_price_link":
                    gpl = sref["gpl_cells"]
                    if dtype == "index_index":
                        icol = _ind_col_for_year(ind_refs, y, t) if sref.get("link_ind_px") else None
                        px_idx_ref = f"{ind_sh_q}!{icol}{ind_refs['px_idx_row']}" if (icol and ind_refs and ind_refs["px_idx_row"]) else f"Assumptions!{cl}{sref['pi_row']}"
                    elif ind_refs and ind_refs["px_idx_row"] and _ind_col_for_year(ind_refs, y, t):
                        px_idx_ref = f"{ind_sh_q}!{_ind_col_for_year(ind_refs, y, t)}{ind_refs['px_idx_row']}"
                    else:
                        px_idx_ref = "1"
                    gm_expr = (
                        f"MAX(Assumptions!{gpl['floor']},MIN(Assumptions!{gpl['cap']},"
                        f"Assumptions!{gpl['base_gm']}*(MAX({px_idx_ref},1E-9)^Assumptions!{gpl['elast']})))"
                    )
                    expr = f"={cl}{srev_r}*{gm_expr}"
                else:
                    expr = f"={cl}{srev_r}*Assumptions!{cl}{sref['gm_row']}"
                c = ws.cell(r, col_i, expr)
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            ws.cell(r, 3 + H, gmode).alignment, ws.cell(r, 3 + H).font = S["al_c"], S["f_note"]
            style_row(ws, S, r, max_col)
            refs["seg_gp_rows"].append(r)
            r += 1
        gp_end = r - 1

        # 毛利合计与综合毛利率
        r_tot_gp = r
        ws.cell(r_tot_gp, 1, "毛利合计 (Gross Profit)").font = S["f_calc_b"]
        ws.cell(r_tot_gp, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_tot_gp, col_i, f"=SUM({cl}{gp_start}:{cl}{gp_end})")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        style_row(ws, S, r_tot_gp, max_col, fill_key="fill_key")
        refs["tot_gp_row"] = r_tot_gp
        r += 1

        r_gm = r
        ws.cell(r_gm, 1, "综合毛利率 (Gross Margin %)").font = S["f_calc_b"]
        ws.cell(r_gm, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_gm, col_i, f"=IF({cl}{r_tot_rev}<>0,{cl}{r_tot_gp}/{cl}{r_tot_rev},0)")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_PCT"]
        style_row(ws, S, r_gm, max_col)
        refs["gm_row"] = r_gm
        r += 1

        # 营业费用拆解
        opex_rows_list: List[int] = []
        for key, oinfo in ass["opex"].items():
            ws.cell(r, 1, f"− {oinfo['label']}").font = S["f_calc"]
            ws.cell(r, 2, "—").alignment = S["al_c"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                if oinfo["mode"] == "amount":
                    expr = f"=Assumptions!{cl}{oinfo['row']}"
                    fnt = S["f_link"]
                else:
                    expr = f"={cl}{r_tot_rev}*Assumptions!{cl}{oinfo['row']}"
                    fnt = S["f_calc"]
                c = ws.cell(r, col_i, expr)
                c.font, c.alignment, c.number_format = fnt, S["al_r"], S["FMT_NUM"]
            ws.cell(r, 3 + H, "固定额" if oinfo["mode"] == "amount" else "占营收%").alignment = S["al_c"]
            ws.cell(r, 3 + H).font = S["f_note"]
            style_row(ws, S, r, max_col)
            opex_rows_list.append(r)
            r += 1

        r_tot_opex = r
        ws.cell(r_tot_opex, 1, "营业费用合计 (Total OpEx)").font = S["f_sub"]
        ws.cell(r_tot_opex, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_tot_opex, col_i, sum_cells_expr(cl, opex_rows_list))
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        style_row(ws, S, r_tot_opex, max_col, fill_key="fill_zebra")
        refs["tot_opex_row"] = r_tot_opex
        r += 1

        r_ebit = r
        ws.cell(r_ebit, 1, "息税前利润 (EBIT)").font = S["f_calc_b"]
        ws.cell(r_ebit, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_ebit, col_i, f"={cl}{r_tot_gp}-{cl}{r_tot_opex}")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        style_row(ws, S, r_ebit, max_col, fill_key="fill_key")
        refs["ebit_row"] = r_ebit
        r += 1

        r_ebit_m = r
        ws.cell(r_ebit_m, 1, "EBIT 利润率 (%)").font = S["f_calc"]
        ws.cell(r_ebit_m, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_ebit_m, col_i, f"=IF({cl}{r_tot_rev}<>0,{cl}{r_ebit}/{cl}{r_tot_rev},0)")
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_PCT"]
        style_row(ws, S, r_ebit_m, max_col)
        refs["ebit_m_row"] = r_ebit_m
        r += 1
    else:
        r_ebit_m = r
        ws.cell(r_ebit_m, 1, "EBIT 利润率 (%)").font = S["f_link"]
        ws.cell(r_ebit_m, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_ebit_m, col_i, f"=Assumptions!{cl}{ass['ebit_margin_row']}")
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_PCT"]
        style_row(ws, S, r_ebit_m, max_col)
        refs["ebit_m_row"] = r_ebit_m
        r += 1

        r_ebit = r
        ws.cell(r_ebit, 1, "息税前利润 (EBIT)").font = S["f_calc_b"]
        ws.cell(r_ebit, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            c = ws.cell(r_ebit, col_i, f"={cl}{r_tot_rev}*{cl}{r_ebit_m}")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        style_row(ws, S, r_ebit, max_col, fill_key="fill_key")
        refs["ebit_row"] = r_ebit
        r += 1

    # 4. 营业税负与 NOPAT
    r_etax = r
    ws.cell(r_etax, 1, "营业所得税 (EBIT × Tax)").font = S["f_calc"]
    ws.cell(r_etax, 2, "—").alignment = S["al_c"]
    for t in range(H):
        col_i = 3 + t
        cl = get_column_letter(col_i)
        tax_ref = f"Assumptions!{cl}{ass['tax_row']}" if ass["tax_row"] else "Assumptions!$B$9"
        c = ws.cell(r_etax, col_i, f"={cl}{r_ebit}*{tax_ref}")
        c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
    style_row(ws, S, r_etax, max_col)
    r += 1

    r_nopat = r
    ws.cell(r_nopat, 1, "税后净营业利润 (NOPAT)").font = S["f_calc_b"]
    ws.cell(r_nopat, 2, "—").alignment = S["al_c"]
    for t in range(H):
        col_i = 3 + t
        cl = get_column_letter(col_i)
        c = ws.cell(r_nopat, col_i, f"={cl}{r_ebit}-{cl}{r_etax}")
        c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
    style_row(ws, S, r_nopat, max_col, border_key="b_tot", fill_key="fill_key", height=22)
    refs["nopat_row"] = r_nopat
    r += 1

    # 5. 利润表下延至归母净利润 / EPS / 隐含远期 PE
    if has_below:
        be = ass["below_ebit"]
        r_fin, r_nonop, r_ebt, r_itax, r_ni, r_minp, r_ani, r_eps, r_pe = (
            r, r + 1, r + 2, r + 3, r + 4, r + 5, r + 6, r + 7, r + 8
        )
        tail_specs = [
            (r_fin, "− 净财务费用", S["FMT_NUM"], S["f_link"], False, "b_grid"),
            (r_nonop, "+ 其他非经营损益", S["FMT_NUM"], S["f_link"], False, "b_grid"),
            (r_ebt, "利润总额 (EBT)", S["FMT_NUM"], S["f_calc_b"], False, "b_grid"),
            (r_itax, "− 企业所得税", S["FMT_NUM"], S["f_calc"], False, "b_grid"),
            (r_ni, "净利润 (Net Income)", S["FMT_NUM"], S["f_calc_b"], False, "b_grid"),
            (r_minp, "− 少数股东损益", S["FMT_NUM"], S["f_calc"], False, "b_grid"),
            (r_ani, "归母净利润 (Attributable NI)", S["FMT_NUM"], S["f_calc_b"], True, "b_tot"),
            (r_eps, f"每股收益 EPS ({ccy})", S["FMT_NUM4"], S["f_calc_b"], False, "b_grid"),
            (r_pe, "现价隐含远期 PE (x)", S["FMT_MULT"], S["f_calc_b"], True, "b_grid"),
        ]
        for rr, lbl, fmt, fnt, hi, bkey in tail_specs:
            ws.cell(rr, 1, lbl).font = fnt
            ws.cell(rr, 2, "—").alignment = S["al_c"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                tax_ref = f"Assumptions!{cl}{ass['tax_row']}" if ass["tax_row"] else "Assumptions!$B$9"
                if rr == r_fin:
                    expr = f"=Assumptions!{cl}{be['net_int_row']}"
                elif rr == r_nonop:
                    expr = f"=Assumptions!{cl}{be['non_op_row']}"
                elif rr == r_ebt:
                    expr = f"={cl}{r_ebit}-{cl}{r_fin}+{cl}{r_nonop}"
                elif rr == r_itax:
                    expr = f"=MAX(0,{cl}{r_ebt})*{tax_ref}"
                elif rr == r_ni:
                    expr = f"={cl}{r_ebt}-{cl}{r_itax}"
                elif rr == r_minp:
                    if be["min_mode"] == "pct":
                        expr = f"={cl}{r_ni}*Assumptions!{cl}{be['min_row']}"
                    else:
                        expr = f"=Assumptions!{cl}{be['min_row']}"
                elif rr == r_ani:
                    expr = f"={cl}{r_ni}-{cl}{r_minp}"
                elif rr == r_eps:
                    expr = f"={cl}{r_ani}/Assumptions!$B$8"
                else:
                    expr = f"=IF({cl}{r_eps}>0,(Assumptions!$B$6*Assumptions!$B$7)/{cl}{r_eps},0)"
                c = ws.cell(rr, col_i, expr)
                c.font, c.alignment, c.number_format = fnt, S["al_r"], fmt
            style_row(ws, S, rr, max_col, border_key=bkey, fill_key="fill_key" if hi else None)
        refs["attr_ni_row"] = r_ani
        refs["eps_row"] = r_eps
        refs["pe_row"] = r_pe

    set_widths(ws, [30, 15] + [13] * H + [18])
    return refs


# =============================================================================
# SHEET: UFCF（资产滚动法 D&A / 余额法 ΔNWC / 基期过渡年折现）
# =============================================================================

def build_ufcf_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
    inc: Dict[str, Any],
    wacc: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    ccy = M.get("currency", "CNY")
    unit = M.get("unit", "亿元")
    H = len(years)
    use_asset_roll = ass["da_mode"] == "asset_roll"
    use_nwc_bal = ass["nwc_mode"] == "balance_pct"
    base_is_trans = bool(M.get("base_is_transition", False))
    stub_frac = float(M.get("stub_fraction", 0.0) or 0.0)
    max_col = H + 3
    inc_q = qsh("Income Forecast")

    sub_tags = [
        f"D&A={'资产滚动法' if use_asset_roll else '收入比例法'}",
        f"NWC={'余额法' if use_nwc_bal else '增量营收法'}",
        f"年中过渡折现(stub={stub_frac:.2f})" if stub_frac > 0.0 else ("首年t=0基期过渡" if base_is_trans else "标准t=1..N折现"),
    ]
    banner(
        ws,
        S,
        max_col,
        f"{name}（{code}）· 无杠杆自由现金流（UFCF）",
        f"单位：{unit}（{ccy}）｜ {' ｜ '.join(sub_tags)} ｜ UFCF = NOPAT + D&A − CapEx − ΔNWC",
    )
    tbl_hdr(ws, S, 4, ["现金流项目", "公式说明"] + [f"{y}E" for y in years] + ["合计 / 终年"])

    refs: Dict[str, Any] = {}
    r = 5
    first_l, last_l, sum_col = get_column_letter(3), get_column_letter(2 + H), 3 + H

    def _add_row(
        key: str,
        lbl: str,
        desc: str,
        expr_fn,
        fmt: str,
        fnt_k: str,
        sum_mode: str = "none",
        hi: bool = False,
        bkey: str = "b_grid",
    ) -> int:
        nonlocal r
        ws.cell(r, 1, lbl).font = S[fnt_k]
        ws.cell(r, 2, desc).font = S["f_note"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            pl = get_column_letter(col_i - 1)
            val = expr_fn(t, cl, pl)
            c = ws.cell(r, col_i, val)
            c.font, c.alignment, c.number_format = S[fnt_k], S["al_r"], fmt
        if sum_mode == "sum":
            cs = ws.cell(r, sum_col, f"=SUM({first_l}{r}:{last_l}{r})")
            cs.font, cs.alignment, cs.number_format = S["f_calc_b"], S["al_r"], fmt
        elif sum_mode == "last":
            cs = ws.cell(r, sum_col, f"={last_l}{r}")
            cs.font, cs.alignment, cs.number_format = S["f_calc_b"], S["al_r"], fmt
        else:
            ws.cell(r, sum_col, "—").alignment = S["al_c"]
        style_row(ws, S, r, max_col, border_key=bkey, fill_key="fill_key" if hi else None)
        refs[key] = r
        out_r = r
        r += 1
        return out_r

    r_nopat = _add_row(
        "nopat_row",
        "税后净营业利润 (NOPAT)",
        "引用 Income Forecast",
        lambda t, cl, pl: f"={inc_q}!{cl}{inc['nopat_row']}",
        S["FMT_NUM"],
        "f_link",
        sum_mode="sum",
    )

    if use_asset_roll:
        r_ppe_open = r
        r_da = r + 1
        r_capex = r + 2
        r_ppe_close = r + 3
        _add_row(
            "ppe_open_row",
            "期初固定及无形资产 (PPE Open)",
            "首年引用 Assumptions，次年=上年期末",
            lambda t, cl, pl: f"=Assumptions!{ass['ppe_open_cell']}" if t == 0 else f"={pl}{r_ppe_close}",
            S["FMT_NUM"],
            "f_calc",
            sum_mode="none",
        )
        _add_row(
            "da_row",
            "+ 折旧与摊销 (D&A · 资产滚动法)",
            "期初 PPE × 折旧率",
            lambda t, cl, pl: f"={cl}{r_ppe_open}*Assumptions!{cl}{ass['da_row']}",
            S["FMT_NUM"],
            "f_calc",
            sum_mode="sum",
        )
        _add_row(
            "capex_row",
            "− 资本开支 (CapEx)",
            "绝对额" if ass["capex_mode"] == "amount" else "营收 × CapEx%",
            lambda t, cl, pl: (
                f"=Assumptions!{cl}{ass['capex_row']}"
                if ass["capex_mode"] == "amount"
                else f"={inc_q}!{cl}{inc['tot_rev_row']}*Assumptions!{cl}{ass['capex_row']}"
            ),
            S["FMT_NUM"],
            "f_link" if ass["capex_mode"] == "amount" else "f_calc",
            sum_mode="sum",
        )
        _add_row(
            "ppe_close_row",
            "期末固定及无形资产 (PPE Close)",
            "期初 PPE + CapEx − D&A",
            lambda t, cl, pl: f"={cl}{r_ppe_open}+{cl}{r_capex}-{cl}{r_da}",
            S["FMT_NUM"],
            "f_calc",
            sum_mode="last",
        )
    else:
        r_da = _add_row(
            "da_row",
            "+ 折旧与摊销 (D&A)",
            "营收 × D&A%",
            lambda t, cl, pl: f"={inc_q}!{cl}{inc['tot_rev_row']}*Assumptions!{cl}{ass['da_row']}",
            S["FMT_NUM"],
            "f_calc",
            sum_mode="sum",
        )
        r_capex = _add_row(
            "capex_row",
            "− 资本开支 (CapEx)",
            "绝对额" if ass["capex_mode"] == "amount" else "营收 × CapEx%",
            lambda t, cl, pl: (
                f"=Assumptions!{cl}{ass['capex_row']}"
                if ass["capex_mode"] == "amount"
                else f"={inc_q}!{cl}{inc['tot_rev_row']}*Assumptions!{cl}{ass['capex_row']}"
            ),
            S["FMT_NUM"],
            "f_link" if ass["capex_mode"] == "amount" else "f_calc",
            sum_mode="sum",
        )

    if use_nwc_bal:
        r_nwc_bal = _add_row(
            "nwc_bal_row",
            "期末营运资金余额 (NWC Balance)",
            "营收 × NWC余额占比%",
            lambda t, cl, pl: f"={inc_q}!{cl}{inc['tot_rev_row']}*Assumptions!{cl}{ass['nwc_row']}",
            S["FMT_NUM"],
            "f_calc",
            sum_mode="last",
        )
        r_dnwc = _add_row(
            "dnwc_row",
            "− 增量营运资金 (ΔNWC · 余额法)",
            "期末 NWC − 期初 NWC（锚定基期）",
            lambda t, cl, pl: (
                f"={cl}{r_nwc_bal}-Assumptions!{ass['base_nwc_cell']}"
                if t == 0
                else f"={cl}{r_nwc_bal}-{pl}{r_nwc_bal}"
            ),
            S["FMT_NUM"],
            "f_calc",
            sum_mode="sum",
        )
    else:
        r_dnwc = _add_row(
            "dnwc_row",
            "− 增量营运资金 (ΔNWC)",
            "增量营收 × ΔNWC%",
            lambda t, cl, pl: f"=({inc_q}!{cl}{inc['tot_rev_row']}-{inc_q}!{pl}{inc['tot_rev_row']})*Assumptions!{cl}{ass['nwc_row']}",
            S["FMT_NUM"],
            "f_calc",
            sum_mode="sum",
        )

    r_ufcf = _add_row(
        "ufcf_row",
        "无杠杆自由现金流 (UFCF)",
        "NOPAT + D&A − CapEx − ΔNWC",
        lambda t, cl, pl: f"={cl}{r_nopat}+{cl}{r_da}-{cl}{r_capex}-{cl}{r_dnwc}",
        S["FMT_NUM"],
        "f_calc_b",
        sum_mode="sum",
        hi=True,
        bkey="b_tot",
    )
    _add_row(
        "ebitda_row",
        "息税折旧摊销前利润 (EBITDA)",
        "EBIT + D&A",
        lambda t, cl, pl: f"={inc_q}!{cl}{inc['ebit_row']}+{cl}{r_da}",
        S["FMT_NUM"],
        "f_calc_b",
        sum_mode="last",
    )
    if stub_frac > 0.0:
        r_sw = _add_row(
            "stub_w_row",
            "现金流折算比例 (Stub Weight)",
            "首年引用 stub_fraction，次年起 100%",
            lambda t, cl, pl: "=Assumptions!$B$13" if t == 0 else 1.0,
            "0.00",
            "f_calc",
            sum_mode="none",
        )
        r_dt = _add_row(
            "disc_t_row",
            "折现期 (t)",
            "首年 stub，次年起 stub+k（年中过渡）",
            lambda t, cl, pl: "=Assumptions!$B$13" if t == 0 else f"=Assumptions!$B$13+{t}",
            "0.00",
            "f_calc",
            sum_mode="none",
        )
        r_df = _add_row(
            "df_row",
            "折现因子 (DF)",
            "1/(1+WACC)^t（支持年中过渡浮点折现期）",
            lambda t, cl, pl: f"=IF({cl}{r_dt}>0,1/((1+WACC!$C${wacc['wacc_row']})^{cl}{r_dt}),0)",
            "0.0000",
            "f_calc",
            sum_mode="none",
        )
        _add_row(
            "pv_row",
            "UFCF 折现现值 (PV)",
            "UFCF × Stub比例 × 折现因子",
            lambda t, cl, pl: f"={cl}{r_ufcf}*{cl}{r_sw}*{cl}{r_df}",
            S["FMT_NUM"],
            "f_calc_b",
            sum_mode="sum",
            hi=True,
            bkey="b_tot",
        )
    else:
        refs["stub_w_row"] = None
        r_dt = _add_row(
            "disc_t_row",
            "折现期 (t)",
            "0,1..N-1（基期过渡）" if base_is_trans else "1..N",
            lambda t, cl, pl: (0 if t == 0 else t) if base_is_trans else (t + 1),
            "0",
            "f_in",
            sum_mode="none",
        )
        r_df = _add_row(
            "df_row",
            "折现因子 (DF)",
            "t>0 时 1/(1+WACC)^t，t=0 时为 0",
            lambda t, cl, pl: f"=IF({cl}{r_dt}>0,1/((1+WACC!$C${wacc['wacc_row']})^{cl}{r_dt}),0)",
            "0.0000",
            "f_calc",
            sum_mode="none",
        )
        _add_row(
            "pv_row",
            "UFCF 折现现值 (PV)",
            "UFCF × 折现因子",
            lambda t, cl, pl: f"={cl}{r_ufcf}*{cl}{r_df}",
            S["FMT_NUM"],
            "f_calc_b",
            sum_mode="sum",
            hi=True,
            bkey="b_tot",
        )

    refs["last_col"] = last_l
    refs["sum_col"] = get_column_letter(sum_col)
    set_widths(ws, [32, 28] + [13] * H + [16])
    return refs


# =============================================================================
# SHEET: DCF（PGM + EM 双方法桥接 + 终值警示 + 现价隐含预期 + 双重上市对照）
# =============================================================================

def build_dcf_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    H: int,
    ass: Dict[str, Any],
    ufcf: Dict[str, Any],
    wacc: Dict[str, Any],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    ccy = M.get("currency", "CNY")
    unit = M.get("unit", "亿元")
    p_ccy = M.get("price_currency", ccy)
    price_date = M.get("price_date", "最新收盘")
    last_l = ufcf["last_col"]
    sum_l = ufcf["sum_col"]
    w_r = wacc["wacc_row"]
    nd_r = wacc["netdebt_row"]

    banner(
        ws,
        S,
        5,
        f"{name}（{code}）· 双方法 DCF 估值桥接与现价隐含预期（PGM vs EM）",
        f"企业价值单位：{unit}（{ccy}）｜ 每股价值单位：{p_ccy} ｜ 100% 活公式联动 UFCF & WACC",
    )
    tbl_hdr(ws, S, 4, ["估值桥接项目", "PGM 永续增长法", "EM 退出倍数法", "双方法均值", "说明"])

    term_ronic_raw = M.get("terminal_ronic")
    term_g_val = float(M["terminal_growth"])
    use_ronic_tv = False
    try:
        if term_ronic_raw is not None and float(term_ronic_raw) > 0 and float(term_ronic_raw) > term_g_val:
            use_ronic_tv = True
    except (TypeError, ValueError):
        use_ronic_tv = False

    if use_ronic_tv:
        tr_val = float(term_ronic_raw)
        tv_pgm_fml = f"=UFCF!{last_l}{ufcf['nopat_row']}*(1+Assumptions!B10)*(1-Assumptions!B10/{tr_val})/(WACC!C{w_r}-Assumptions!B10)"
        tv_pgm_note = f"RONIC价值驱动终值：NOPAT×(1+g)×(1−g/RONIC)/(WACC−g)，RONIC={tr_val*100:.1f}%"
    else:
        tv_pgm_fml = f"=UFCF!{last_l}{ufcf['ufcf_row']}*(1+Assumptions!B10)/(WACC!C{w_r}-Assumptions!B10)"
        tv_pgm_note = "PGM=终年UFCF×(1+g)/(WACC-g); EM=终年EBITDA×退出倍数"

    dcf_rows = [
        (5, f"显式期 UFCF 现值合计 ({unit})", f"=UFCF!{sum_l}{ufcf['pv_row']}", f"=UFCF!{sum_l}{ufcf['pv_row']}", "=AVERAGE(B5:C5)", S["FMT_NUM"], "f_link", False, "显式预测期折现现值合计"),
        (6, f"终值 Terminal Value ({unit})", tv_pgm_fml, f"=UFCF!{last_l}{ufcf['ebitda_row']}*Assumptions!B11", "=AVERAGE(B6:C6)", S["FMT_NUM"], "f_calc", False, tv_pgm_note),
        (7, f"终值现值 PV(TV) ({unit})", f"=B6*UFCF!{last_l}{ufcf['df_row']}", f"=C6*UFCF!{last_l}{ufcf['df_row']}", "=AVERAGE(B7:C7)", S["FMT_NUM"], "f_calc", False, "按终年折现因子折现"),
        (8, "终值现值占 EV 比例 (%)", "=IF(B9<>0,B7/B9,0)", "=IF(C9<>0,C7/C9,0)", "=AVERAGE(B8:C8)", S["FMT_PCT"], "f_calc", False, ">75% 须重点提示终值敏感性"),
        (9, f"企业价值 EV ({unit})", "=B5+B7", "=C5+C7", "=AVERAGE(B9:C9)", S["FMT_NUM"], "f_calc_b", True, "显式期现值 + 终值现值"),
        (10, f"− 净负债 Net Debt ({unit})", f"=WACC!C{nd_r}", f"=WACC!C{nd_r}", f"=WACC!C{nd_r}", S["FMT_NUM"], "f_link", False, "负值表示净现金（增厚股权）"),
        (11, f"− 少数股东权益 ({unit})", f"=Assumptions!{ass['minority']}", f"=Assumptions!{ass['minority']}", f"=Assumptions!{ass['minority']}", S["FMT_NUM"], "f_link", False, "扣除少数股东权益"),
        (12, f"归母股权价值 ({unit})", "=B9-B10-B11", "=C9-C10-C11", "=AVERAGE(B12:C12)", S["FMT_NUM"], "f_calc_b", True, "EV − 净负债 − 少数股东"),
        (13, f"每股理论价值 ({p_ccy})", "=B12/Assumptions!B8/Assumptions!B7", "=C12/Assumptions!B8/Assumptions!B7", "=AVERAGE(B13:C13)", S["FMT_PX"], "f_calc_b", True, f"换算为 {p_ccy} 每股价值"),
        (14, f"当前收盘价 ({p_ccy})", "=Assumptions!B6", "=Assumptions!B6", "=Assumptions!B6", S["FMT_PX"], "f_link", False, f"{price_date} 收盘价"),
        (15, "现价偏离度 (%)", "=IF(B13>0,(B14-B13)/B13,0)", "=IF(C13>0,(C14-C13)/C13,0)", "=IF(D13>0,(D14-D13)/D13,0)", S["FMT_DIFF"], "f_calc_b", True, "负值=低估，正值=高估"),
        (16, "终值敏感性警示", '=IF(B8>0.75,"⚠ 终值>75%高度敏感","✓ 正常")', '=IF(C8>0.75,"⚠ 终值>75%高度敏感","✓ 正常")', '=IF(D8>0.75,"⚠ 关注终值假设","✓ 正常")', "@", "f_calc", False, "机构风控门槛 75%"),
    ]
    for rr, lbl, fb, fc, fd, fmt, fk, hi, desc in dcf_rows:
        ws.cell(rr, 1, lbl).font = S[fk] if hi else S["f_calc"]
        for ci, expr in ((2, fb), (3, fc), (4, fd)):
            c = ws.cell(rr, ci, expr)
            c.font = S[fk]
            c.alignment = S["al_c"] if fmt == "@" else S["al_r"]
            if fmt != "@":
                c.number_format = fmt
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, border_key="b_tot" if rr in (9, 13, 15) else "b_grid", fill_key="fill_key" if hi else None, height=22 if hi else 20)

    # ---- 二、现价隐含预期校验块（Reverse Implied）----
    r = 18
    ws.cell(r, 1, "二、现价隐含预期逆向校验（Reverse Implied Expectations）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["逆向拆解指标", "现价隐含值", "模型基准值", "偏差 / 利差", "解读与含义"])
    r += 1

    r_imcap = r
    r_iev = r + 1
    r_itv_pv = r + 2
    r_itv = r + 3
    r_iufcf = r + 4
    r_imult = r + 5
    r_iwacc = r + 6

    ri_data = R.get("reverse_implied") or {}
    iw_val = ri_data.get("implied_wacc")

    rev_rows = [
        (r_imcap, f"主上市口径总市值 ({unit})", "=Assumptions!B6*Assumptions!B7*Assumptions!B8", "=D12", f"=IF(C{r_imcap}>0,B{r_imcap}/C{r_imcap}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "现价×FX×总股本 vs 模型双方法均值股权价值"),
        (r_iev, f"现价隐含企业价值 EV ({unit})", f"=B{r_imcap}+B10+B11", "=D9", f"=IF(C{r_iev}>0,B{r_iev}/C{r_iev}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "总市值 + 净负债 + 少数股东权益"),
        (r_itv_pv, f"隐含终值现值 PV(TV) ({unit})", f"=B{r_iev}-B5", "=D7", f"=IF(C{r_itv_pv}>0,B{r_itv_pv}/C{r_itv_pv}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "扣除模型显式期现值后市场定价的终值现值"),
        (r_itv, f"隐含终值 TV ({unit})", f"=IF(UFCF!{last_l}{ufcf['df_row']}>0,B{r_itv_pv}/UFCF!{last_l}{ufcf['df_row']},0)", "=D6", f"=IF(C{r_itv}>0,B{r_itv}/C{r_itv}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "按模型终年折现因子还原的隐含终值"),
        (r_iufcf, f"隐含终年永续 UFCF ({unit})", f"=B{r_itv}*(WACC!C{w_r}-Assumptions!B10)/(1+Assumptions!B10)", f"=UFCF!{last_l}{ufcf['ufcf_row']}", f"=IF(C{r_iufcf}<>0,B{r_iufcf}/C{r_iufcf}-1,0)", S["FMT_NUM"], S["FMT_DIFF"], "固定WACC与g下现价隐含的终年稳态UFCF"),
        (r_imult, "隐含退出倍数 (EV/EBITDA)", f"=IF(UFCF!{last_l}{ufcf['ebitda_row']}>0,B{r_itv}/UFCF!{last_l}{ufcf['ebitda_row']},0)", "=Assumptions!B11", f"=B{r_imult}-C{r_imult}", S["FMT_MULT"], '+0.0"x";-0.0"x";0.0"x"', "隐含终值 ÷ 模型终年 EBITDA"),
        (r_iwacc, "现价隐含 WACC (二分法 · 外部反推快照)", iw_val if iw_val is not None else "超出求解区间", f"=WACC!C{w_r}", (f"=B{r_iwacc}-C{r_iwacc}" if iw_val is not None else "—"), S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "[外部反推快照] Python 二分法求解，固定基准UFCF与g下令PGM=现价的折现率（高=低估）"),
    ]
    for rr, lbl, fb, fc, fd, fmt, dfmt, desc in rev_rows:
        ws.cell(rr, 1, lbl).font = S["f_sub"] if rr in (r_iufcf, r_imult, r_iwacc) else S["f_calc"]
        cb = ws.cell(rr, 2, fb)
        cb.font = S["f_in_b"] if (rr == r_iwacc and iw_val is not None) else (S["f_note"] if not isinstance(fb, (int, float)) and not str(fb).startswith("=") else S["f_calc_b"])
        cb.alignment = S["al_c"] if (rr == r_iwacc and iw_val is None) else S["al_r"]
        if not (rr == r_iwacc and iw_val is None):
            cb.number_format = fmt
        cc = ws.cell(rr, 3, fc)
        cc.font, cc.alignment, cc.number_format = S["f_link"] if "!" in str(fc) else S["f_calc"], S["al_r"], fmt
        cd = ws.cell(rr, 4, fd)
        cd.font = S["f_calc_b"] if str(fd).startswith("=") else S["f_note"]
        cd.alignment = S["al_r"] if str(fd).startswith("=") else S["al_c"]
        if str(fd).startswith("="):
            cd.number_format = dfmt
        ws.cell(rr, 5, desc).font = S["f_note"]
        style_row(ws, S, rr, 5, fill_key="fill_key" if rr in (r_iufcf, r_imult, r_iwacc) else None)

    refs: Dict[str, Any] = {
        "pgm_vps_cell": "B13",
        "em_vps_cell": "C13",
        "mid_vps_cell": "D13",
        "rev_ev_row": r_iev,
        "rev_ufcf_row": r_iufcf,
        "rev_mult_row": r_imult,
        "rev_wacc_row": r_iwacc,
        "dl_rows": None,
    }

    # ---- 三、A+H / 双重上市估值对照（可选）----
    next_r = r_iwacc + 2
    if ass["has_dl"]:
        dl = M["dual_listing"]
        sec_ccy = dl.get("secondary_currency", ccy)
        sec_code = dl.get("secondary_code", "第二上市")
        r = next_r
        ws.cell(r, 1, f"三、双重上市估值对照（{code} vs {sec_code}）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["双重上市对照指标", "PGM 口径", "EM 口径", "均值 / 比价", "说明"])
        r += 1
        r_dl_px = r
        r_dl_cur = r + 1
        r_dl_dev = r + 2
        dl_rows = [
            (r_dl_px, f"折算第二上市理论价 ({sec_ccy})", f"=B12/Assumptions!B8/Assumptions!{ass['dl_s_fx']}", f"=C12/Assumptions!B8/Assumptions!{ass['dl_s_fx']}", f"=AVERAGE(B{r_dl_px}:C{r_dl_px})", S["FMT_PX"], "归母股权价值 ÷ 总股本 ÷ 次上市汇率"),
            (r_dl_cur, f"第二上市当前收盘价 ({sec_ccy})", f"=Assumptions!{ass['dl_s_price']}", f"=Assumptions!{ass['dl_s_price']}", f"=(Assumptions!B6*Assumptions!B7)/(Assumptions!{ass['dl_s_price']}*Assumptions!{ass['dl_s_fx']})", S["FMT_PX"], "均值列显示主/次上市同币种比价"),
            (r_dl_dev, f"{sec_code} 现价相对模型溢折价 (%)", f"=IF(B{r_dl_px}>0,B{r_dl_cur}/B{r_dl_px}-1,0)", f"=IF(C{r_dl_px}>0,C{r_dl_cur}/C{r_dl_px}-1,0)", f"=IF(D{r_dl_px}>0,B{r_dl_cur}/D{r_dl_px}-1,0)", S["FMT_DIFF"], "负值=第二上市低估，正值=第二上市溢价"),
        ]
        for rr, lbl, fb, fc, fd, fmt, desc in dl_rows:
            ws.cell(rr, 1, lbl).font = S["f_sub"] if rr == r_dl_dev else S["f_calc"]
            for ci, ex in ((2, fb), (3, fc), (4, fd)):
                c = ws.cell(rr, ci, ex)
                c.font, c.alignment = S["f_calc_b"] if rr == r_dl_dev else S["f_calc"], S["al_r"]
                c.number_format = "0.0000" if (rr == r_dl_cur and ci == 4) else fmt
            ws.cell(rr, 5, desc).font = S["f_note"]
            style_row(ws, S, rr, 5, fill_key="fill_key" if rr == r_dl_dev else None)
        refs["dl_rows"] = {"px": r_dl_px, "cur": r_dl_cur, "dev": r_dl_dev}
        next_r = r_dl_dev + 2

    # ---- 四、Alibaba 范式分部价值归因（PV 贡献拆解）----
    seg_attr = (R.get("base") or {}).get("segment_value_attribution") or []
    if seg_attr:
        sec_no = "四" if ass["has_dl"] else "三"
        r = next_r
        ws.cell(r, 1, f"{sec_no}、分部价值归因（经营 EV 拆解 · PGM 口径）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["业务分部", "显式期现值贡献", "终值现值贡献", "合计 EV 贡献", "占 EV 比例 / 权重说明"])
        r += 1
        sa_start = r
        for sa in seg_attr:
            wt_f = float(sa.get("weight_pct", 0.0)) / 100.0
            ws.cell(r, 1, sa.get("name", "")).font = S["f_calc"]
            c_exp = ws.cell(r, 2, f"=$B$5*{wt_f:.6f}")
            c_exp.font, c_exp.alignment, c_exp.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            c_tv = ws.cell(r, 3, f"=$B$7*{wt_f:.6f}")
            c_tv.font, c_tv.alignment, c_tv.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            c_ev = ws.cell(r, 4, f"=B{r}+C{r}")
            c_ev.font, c_ev.alignment, c_ev.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            ws.cell(r, 5, f"=IF($B$9<>0,D{r}/$B$9,0)").number_format = S["FMT_PCT"]
            ws.cell(r, 5).font, ws.cell(r, 5).alignment = S["f_calc_b"], S["al_r"]
            style_row(ws, S, r, 5)
            r += 1
        sa_end = r - 1
        ws.cell(r, 1, "分部合计（校验 = EV）").font = S["f_calc_b"]
        for cc in (2, 3, 4):
            ltr = get_column_letter(cc)
            c = ws.cell(r, cc, f"=SUM({ltr}{sa_start}:{ltr}{sa_end})")
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        c_pct = ws.cell(r, 5, f"=SUM(E{sa_start}:E{sa_end})")
        c_pct.font, c_pct.alignment, c_pct.number_format = S["f_calc_b"], S["al_r"], S["FMT_PCT"]
        style_row(ws, S, r, 5, border_key="b_tot", fill_key="fill_key")

    set_widths(ws, [32, 18, 18, 18, 44])
    return refs


# =============================================================================
# SHEET: Sensitivity（全活公式二维敏感性；严格适配 base_is_transition）
# =============================================================================

def build_sensitivity_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    H: int,
    ass: Dict[str, Any],
    ufcf: Dict[str, Any],
    wacc: Dict[str, Any],
) -> Dict[str, Optional[str]]:
    sens_refs: Dict[str, Optional[str]] = {"pgm_base_cell": None, "em_base_cell": None}
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    base_is_trans = bool(M.get("base_is_transition", False))
    stub_frac = float(M.get("stub_fraction", 0.0) or 0.0)
    n_disc_num = round(stub_frac + (H - 1), 6) if stub_frac > 0.0 else ((H - 1) if base_is_trans else H)
    n_disc_expr = f"(Assumptions!$B$13+{H - 1})" if stub_frac > 0.0 else str(n_disc_num)
    last_l = ufcf["last_col"]
    w_r = wacc["wacc_row"]
    nd_r = wacc["netdebt_row"]
    u_r = ufcf["ufcf_row"]
    eb_r = ufcf["ebitda_row"]

    w_rng = M.get("wacc_range", [-0.02, 0.02, 0.005])
    g_rng = M.get("terminal_growth_range", [-0.005, 0.005, 0.0025])
    m_rng = M.get("exit_multiple_range", [-2.0, 2.0, 0.5])
    w_deltas = frange(w_rng[0], w_rng[1], w_rng[2])
    g_deltas = frange(g_rng[0], g_rng[1], g_rng[2])
    m_deltas = frange(m_rng[0], m_rng[1], m_rng[2])

    if stub_frac > 0.0:
        trans_note = f"年中过渡折现 (stub={stub_frac:.2f})，首年计 {stub_frac:.2f}×UFCF、终值折现 {n_disc_num:.2f} 期"
    elif base_is_trans:
        trans_note = f"基期过渡年已跳过 t=0，显式期折现 1..{n_disc_num}、终值折现 {n_disc_num} 期"
    else:
        trans_note = f"标准显式期折现 1..{n_disc_num}"
    banner(
        ws,
        S,
        len(w_deltas) + 2,
        f"{name}（{code}）· 二维估值敏感性分析（{p_ccy}/股）",
        f"全原生 Excel 活公式动态重算 ｜ {trans_note} ｜ 蓝框标出基准假设格",
    )

    def pv_explicit_expr(w_ref: str) -> str:
        terms = []
        for t in range(H):
            col_u = get_column_letter(3 + t)
            if stub_frac > 0.0:
                if t == 0:
                    terms.append(f"(Assumptions!$B$13*UFCF!{col_u}${u_r}/((1+{w_ref})^Assumptions!$B$13))")
                else:
                    terms.append(f"(UFCF!{col_u}${u_r}/((1+{w_ref})^(Assumptions!$B$13+{t})))")
            else:
                dt = (0 if t == 0 else t) if base_is_trans else (t + 1)
                if dt > 0:
                    terms.append(f"(UFCF!{col_u}${u_r}/((1+{w_ref})^{dt}))")
        return "+".join(terms) if terms else "0"

    # 表 1：PGM (行=永续g, 列=WACC)
    ws.cell(4, 1, "一、PGM 永续增长法敏感性（行 = 永续增长率 g，列 = WACC）").font = S["f_sec"]
    c0 = ws.cell(5, 1, "g \\ WACC")
    c0.font, c0.fill, c0.alignment, c0.border = S["f_hdr"], S["fill_navy"], S["al_c"], S["b_grid"]
    ws.row_dimensions[5].height = 22
    for ci, dw in enumerate(w_deltas):
        c = ws.cell(5, 2 + ci, f"=WACC!$C${w_r}+({dw})")
        c.font, c.fill, c.alignment, c.number_format, c.border = S["f_hdr"], S["fill_navy"], S["al_c"], S["FMT_PCT2"], S["b_grid"]

    sens_tronic_raw = M.get("terminal_ronic")
    sens_tronic_val: Optional[float] = None
    try:
        if sens_tronic_raw is not None and float(sens_tronic_raw) > 0:
            sens_tronic_val = float(sens_tronic_raw)
    except (TypeError, ValueError):
        sens_tronic_val = None
    nop_r = ufcf["nopat_row"]

    for ri, dg in enumerate(g_deltas):
        r = 6 + ri
        ws.row_dimensions[r].height = 20
        cg = ws.cell(r, 1, f"=Assumptions!$B$10+({dg})")
        cg.font, cg.fill, cg.alignment, cg.number_format, cg.border = S["f_sub"], S["fill_sub"], S["al_c"], S["FMT_PCT2"], S["b_grid"]
        for ci, dw in enumerate(w_deltas):
            col_i = 2 + ci
            col_l = get_column_letter(col_i)
            w_ref = f"{col_l}$5"
            g_ref = f"$A{r}"
            pv_e = pv_explicit_expr(w_ref)
            if sens_tronic_val is not None:
                tv_p = f"(IF({sens_tronic_val}>{g_ref},UFCF!${last_l}${nop_r}*(1+{g_ref})*(1-{g_ref}/{sens_tronic_val}),UFCF!${last_l}${u_r}*(1+{g_ref}))/({w_ref}-{g_ref}))/((1+{w_ref})^{n_disc_expr})"
            else:
                tv_p = f"(UFCF!${last_l}${u_r}*(1+{g_ref})/({w_ref}-{g_ref}))/((1+{w_ref})^{n_disc_expr})"
            expr = f"=IF({w_ref}>{g_ref}+0.0001,(({pv_e})+({tv_p})-WACC!$C${nd_r}-Assumptions!{_abs_cell(ass['minority'])})/Assumptions!$B$8/Assumptions!$B$7,0)"
            c = ws.cell(r, col_i, expr)
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_PX"]
            is_base = abs(dw) < 1e-9 and abs(dg) < 1e-9
            c.border = S["b_base"] if is_base else S["b_grid"]
            if is_base:
                c.font, c.fill = S["f_calc_b"], S["fill_key"]
                sens_refs["pgm_base_cell"] = f"{col_l}{r}"

    # 表 2：EM (行=退出倍数, 列=WACC)
    em_start = 6 + len(g_deltas) + 2
    ws.cell(em_start - 1, 1, "二、EM 退出倍数法敏感性（行 = 退出 EV/EBITDA 倍数，列 = WACC）").font = S["f_sec"]
    c1 = ws.cell(em_start, 1, "倍数 \\ WACC")
    c1.font, c1.fill, c1.alignment, c1.border = S["f_hdr"], S["fill_navy"], S["al_c"], S["b_grid"]
    ws.row_dimensions[em_start].height = 22
    for ci, dw in enumerate(w_deltas):
        c = ws.cell(em_start, 2 + ci, f"=WACC!$C${w_r}+({dw})")
        c.font, c.fill, c.alignment, c.number_format, c.border = S["f_hdr"], S["fill_navy"], S["al_c"], S["FMT_PCT2"], S["b_grid"]

    for ri, dm in enumerate(m_deltas):
        r = em_start + 1 + ri
        ws.row_dimensions[r].height = 20
        cm = ws.cell(r, 1, f"=Assumptions!$B$11+({dm})")
        cm.font, cm.fill, cm.alignment, cm.number_format, cm.border = S["f_sub"], S["fill_sub"], S["al_c"], S["FMT_MULT"], S["b_grid"]
        for ci, dw in enumerate(w_deltas):
            col_i = 2 + ci
            col_l = get_column_letter(col_i)
            w_ref = f"{col_l}${em_start}"
            m_ref = f"$A{r}"
            pv_e = pv_explicit_expr(w_ref)
            tv_m = f"(UFCF!${last_l}${eb_r}*{m_ref})/((1+{w_ref})^{n_disc_expr})"
            expr = f"=(({pv_e})+({tv_m})-WACC!$C${nd_r}-Assumptions!{_abs_cell(ass['minority'])})/Assumptions!$B$8/Assumptions!$B$7"
            c = ws.cell(r, col_i, expr)
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_PX"]
            is_base = abs(dw) < 1e-9 and abs(dm) < 1e-9
            c.border = S["b_base"] if is_base else S["b_grid"]
            if is_base:
                c.font, c.fill = S["f_calc_b"], S["fill_key"]
                sens_refs["em_base_cell"] = f"{col_l}{r}"

    set_widths(ws, [15] + [12] * len(w_deltas))
    return sens_refs


# =============================================================================
# SHEET: Scenarios（真实业务驱动三情景活公式推演与概率加权中枢）
# =============================================================================

def _abs_cell(cell_ref: str) -> str:
    m = re.fullmatch(r"\$?([A-Z]+)\$?([0-9]+)", cell_ref.strip())
    return f"${m.group(1)}${m.group(2)}" if m else cell_ref


def _summarize_overrides(ov: Dict[str, Any], note: str) -> str:
    if note:
        return note[:90]
    parts: List[str] = []
    if ov.get("industry_overrides"):
        iov = ov["industry_overrides"]
        if "supply_scenario" in iov:
            parts.append(f"供给情景={iov['supply_scenario']}")
        if "demand_cagr_add" in iov:
            parts.append(f"需求CAGR{iov['demand_cagr_add']*100:+.1f}pct")
        if "price_index" in iov:
            parts.append("覆写价格指数")
    if ov.get("segment_overrides"):
        parts.append(f"分部覆盖({len(ov['segment_overrides'])}项)")
    if "beta" in ov:
        parts.append(f"Beta={ov['beta']}")
    if "wacc" in ov:
        parts.append(f"WACC={ov['wacc']*100:.2f}%")
    if "wacc_add" in ov:
        parts.append(f"WACC{ov['wacc_add']*100:+.2f}pct")
    if "growth_scale" in ov and ov["growth_scale"] != 1.0:
        parts.append(f"增速×{ov['growth_scale']:.2f}")
    if "growth_add" in ov and ov["growth_add"] != 0.0:
        parts.append(f"增速{ov['growth_add']*100:+.1f}pct")
    if "ebit_margin_add" in ov and ov["ebit_margin_add"] != 0.0:
        parts.append(f"EBIT率{ov['ebit_margin_add']*100:+.1f}pct")
    if "gross_margin_add" in ov and ov["gross_margin_add"] != 0.0:
        parts.append(f"毛利率{ov['gross_margin_add']*100:+.1f}pct")
    return "；".join(parts) if parts else "基准假设（无覆盖）"


def build_scenarios_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    years: List[int],
    ass: Dict[str, Any],
    inc: Dict[str, Any],
    ufcf: Dict[str, Any],
    wacc: Dict[str, Any],
    ind_refs: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    H = len(years)
    base_year = int(M["base_year"])
    base_is_trans = bool(M.get("base_is_transition", False))
    stub_frac_base = float(M.get("stub_fraction", 0.0) or 0.0)
    bottom_up = dcf_engine.is_bottom_up_pnl(M)
    has_below = bottom_up or bool(M.get("below_ebit"))
    use_asset_roll = ass["da_mode"] == "asset_roll"
    use_nwc_bal = ass["nwc_mode"] == "balance_pct"
    inc_q = qsh("Income Forecast")
    ind_sh_q = qsh(ind_refs["sheet"]) if ind_refs else None

    scenarios = M.get("scenarios") or [
        {"name": "乐观情景", "weight": 0.25, "overrides": {"growth_add": 0.02, "ebit_margin_add": 0.01}},
        {"name": "基准情景", "weight": 0.50, "overrides": {}},
        {"name": "悲观情景", "weight": 0.25, "overrides": {"growth_add": -0.02, "ebit_margin_add": -0.015}},
    ]
    first_disc_idx = 1 if (base_is_trans and stub_frac_base == 0.0 and H > 1) else 0
    first_disc_yr = years[first_disc_idx]
    last_yr = years[-1]

    banner(
        ws,
        S,
        12,
        f"{name}（{code}）· 业务驱动三情景概率加权估值（Scenarios）",
        f"全原生 Excel 活公式独立推演（支持分部/行业/CAPM/毛利/现金流覆盖）｜ 单位：{p_ccy}/股",
    )
    profit_hdr = f"{last_yr}E归母净利" if has_below else f"{last_yr}E EBIT"
    tbl_hdr(
        ws,
        S,
        4,
        [
            "情景名称",
            "权重",
            "WACC",
            "永续 g",
            "退出倍数",
            f"{first_disc_yr}E营收",
            f"{last_yr}E营收",
            profit_hdr,
            f"PGM ({p_ccy})",
            f"EM ({p_ccy})",
            f"中枢 ({p_ccy})",
            "核心驱动差异 / 情景说明",
        ],
    )

    r_wavg = 5 + len(scenarios)
    calc_cursor = r_wavg + 3
    w_r = wacc["wacc_row"]
    nd_r = wacc["netdebt_row"]
    first_l, last_l_s, sum_col_s = get_column_letter(3), get_column_letter(2 + H), 3 + H
    sum_l_s = get_column_letter(sum_col_s)
    first_disc_col = get_column_letter(3 + first_disc_idx)

    for si, sc in enumerate(scenarios):
        ov = sc.get("overrides") or {}
        sum_r = 5 + si
        ws.row_dimensions[sum_r].height = 24
        ws.cell(sum_r, 1, sc["name"]).font = S["f_sub"]
        cw = ws.cell(sum_r, 2, float(sc["weight"]))
        cw.font, cw.alignment, cw.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
        ws.cell(sum_r, 12, _summarize_overrides(ov, str(sc.get("note", "")))).font = S["f_note"]
        ws.cell(sum_r, 12).alignment = S["al_l"]

        # WACC 活公式（支持 wacc / wacc_add / CAPM 参数重算）
        capm_keys = ("beta", "rf", "erp", "size_premium", "specific_premium", "rd", "tax_rate")
        if ov.get("wacc") is not None:
            w_val: Any = float(ov["wacc"])
            w_fnt = S["f_in"]
        elif ov.get("wacc_add") is not None:
            w_val = f"=WACC!$C${w_r}+({float(ov['wacc_add'])})"
            w_fnt = S["f_calc"]
        elif any(k in ov and ov[k] is not None for k in capm_keys) or ov.get("recompute_wacc"):
            rf_e = str(float(ov["rf"])) if ov.get("rf") is not None else f"Assumptions!{_abs_cell(ass['rf'])}"
            erp_e = str(float(ov["erp"])) if ov.get("erp") is not None else f"Assumptions!{_abs_cell(ass['erp'])}"
            beta_e = str(float(ov["beta"])) if ov.get("beta") is not None else f"Assumptions!{_abs_cell(ass['beta'])}"
            sz_e = str(float(ov["size_premium"])) if ov.get("size_premium") is not None else f"Assumptions!{_abs_cell(ass['size'])}"
            sp_e = str(float(ov["specific_premium"])) if ov.get("specific_premium") is not None else f"Assumptions!{_abs_cell(ass['specific'])}"
            rd_e = str(float(ov["rd"])) if ov.get("rd") is not None else f"Assumptions!{_abs_cell(ass['rd'])}"
            tr_e = str(dcf_engine._wacc_tax_rate(M, ov)) if ov.get("tax_rate") is not None else f"Assumptions!{_abs_cell(ass['wacc_tax'])}"
            w_val = f"=WACC!$C${wacc['we_row']}*({rf_e}+{beta_e}*{erp_e}+{sz_e}+{sp_e})+WACC!$C${wacc['wd_row']}*({rd_e}*(1-{tr_e}))"
            w_fnt = S["f_calc"]
        else:
            w_val = f"=WACC!$C${w_r}"
            w_fnt = S["f_link"]

        cwa = ws.cell(sum_r, 3, w_val)
        cwa.font, cwa.alignment, cwa.number_format = w_fnt, S["al_r"], S["FMT_PCT2"]

        ctg = ws.cell(sum_r, 4, float(ov["terminal_growth"]) if "terminal_growth" in ov else "=Assumptions!$B$10")
        ctg.font, ctg.alignment, ctg.number_format = (S["f_in"] if "terminal_growth" in ov else S["f_link"]), S["al_r"], S["FMT_PCT2"]

        cem = ws.cell(sum_r, 5, float(ov["exit_multiple"]) if "exit_multiple" in ov else "=Assumptions!$B$11")
        cem.font, cem.alignment, cem.number_format = (S["f_in"] if "exit_multiple" in ov else S["f_link"]), S["al_r"], S["FMT_MULT"]

        # ---- 情景独立活公式推演明细块 ----
        ws.cell(calc_cursor, 1, f"【{sc['name']}】活公式推演明细").font = S["f_sec"]
        tbl_hdr(ws, S, calc_cursor + 1, ["推演科目", f"{base_year}基期"] + [f"{y}E" for y in years] + ["合计 / 终年"])
        r = calc_cursor + 2

        # 若有 industry_overrides，生成情景行业价格指数 / 需求行
        sc_ind_px_row = None
        sc_ind_tot_dem_row = None
        sc_ind_cat_dem_rows: Dict[str, int] = {}
        has_ind_ov = bool(ov.get("industry_overrides") and M.get("industry_model"))
        if has_ind_ov:
            sc_ind = dcf_engine.compute_industry_model(M, ov["industry_overrides"])
            aligned_px = dcf_engine._align_year_series(sc_ind["_price_index_by_year"], sc_ind["_price_index_raw"], years, 1.0)
            ws.cell(r, 1, "行业情景覆写 · 价格指数").font = S["f_note"]
            ws.cell(r, 2, "—").alignment = S["al_c"]
            for t in range(H):
                c = ws.cell(r, 3 + t, aligned_px[t])
                c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
            style_row(ws, S, r, 3 + H)
            sc_ind_px_row = r
            r += 1

            aligned_dem = dcf_engine._align_year_series(sc_ind["_total_demand_by_year"], sc_ind["_total_demand_raw"], years, 0.0)
            ws.cell(r, 1, "行业情景覆写 · 行业总需求").font = S["f_note"]
            ws.cell(r, 2, "—").alignment = S["al_c"]
            for t in range(H):
                c = ws.cell(r, 3 + t, aligned_dem[t])
                c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r, 3 + H)
            sc_ind_tot_dem_row = r
            r += 1

            for cat_k, cat_map in sc_ind["_cat_demand_by_year"].items():
                aligned_c = dcf_engine._align_year_series(cat_map, [], years, 0.0)
                ws.cell(r, 1, f"行业情景覆写 · 品类需求({cat_k})").font = S["f_note"]
                ws.cell(r, 2, "—").alignment = S["al_c"]
                for t in range(H):
                    c = ws.cell(r, 3 + t, aligned_c[t])
                    c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                style_row(ws, S, r, 3 + H)
                sc_ind_cat_dem_rows[cat_k] = r
                r += 1

        seg_ovs = ov.get("segment_overrides") or {}
        g_scale_glob = float(ov.get("growth_scale", 1.0))
        g_add_glob = float(ov.get("growth_add", 0.0))
        gm_add_glob = float(ov.get("gross_margin_add", 0.0))

        seg_rev_rows: List[int] = []
        seg_gp_rows: List[int] = []
        seg_px_exprs: List[List[str]] = []  # 供 unit_cost / gm_price_link 复用
        seg_vol_exprs: List[List[str]] = []
        seg_pi_exprs: List[List[str]] = []
        seg_scale_exprs: List[str] = []
        seg_sub_gp_override: Dict[int, List[float]] = {}
        seg_untouched_rev: List[bool] = []

        for k, seg in enumerate(M["segments"]):
            sref = ass["segments"][k]
            sov = seg_ovs.get(seg["name"]) or seg_ovs.get(str(k)) or {}
            dtype = sov.get("driver_type", sref["driver_type"])
            uses_ind = (
                (dtype == "index_index" and sref.get("link_ind_px"))
                or (dtype == "tam_share" and sref.get("ind_dem_row") is not None)
                or (sref["gm_mode"] == "gm_price_link" and ind_refs is not None)
            )
            untouched_rev = (
                not sov
                and (not has_ind_ov or not uses_ind)
                and (dtype not in ("growth", "factor_growth") or (g_scale_glob == 1.0 and g_add_glob == 0.0))
            )
            seg_untouched_rev.append(untouched_rev)

            px_list: List[str] = []
            vol_list: List[str] = []
            pi_list: List[str] = []
            scale_expr = str(float(sov["scale_factor"])) if "scale_factor" in sov else (
                f"Assumptions!{sref['scale_cell']}" if "scale_cell" in sref else (
                    f"Assumptions!$B${sref['scale_row']}" if "scale_row" in sref else str(float(seg.get("scale_factor", 1.0)))
                )
            )
            seg_scale_exprs.append(scale_expr)

            # 对存在情景覆盖的 store_rollforward / user_funnel，先行输出原生推演辅助行（严格无环）
            if (not untouched_rev) and dtype == "store_rollforward":
                r_sc_open, r_sc_close, r_sc_avg, r_sc_ss = r, r + 1, r + 2, r + 3
                r_sc_rev = r + 4

                no_add = float(sov.get("new_openings_add", 0.0))
                no_scale = float(sov.get("new_openings_scale", 1.0))
                cl_add = float(sov.get("closures_add", 0.0))
                ss_scale = float(sov.get("store_sales_scale", 1.0))
                sssg_add = float(sov.get("sssg_add", 0.0))
                explicit_ss_ov = sov.get("store_sales")
                base_explicit_ss = seg.get("store_sales")
                use_explicit_ss = (explicit_ss_ov is not None) or (
                    base_explicit_ss is not None and sov.get("sssg") is None
                )

                ws.cell(r_sc_open, 1, f"  └ 期初门店 · {seg['name']}").font = S["f_note"]
                ws.cell(r_sc_close, 1, f"  └ 期末门店 · {seg['name']}").font = S["f_note"]
                ws.cell(r_sc_avg, 1, f"  └ 年均有效门店 · {seg['name']}").font = S["f_note"]
                ws.cell(r_sc_ss, 1, f"  └ 单店年销 · {seg['name']}").font = S["f_note"]
                ws.cell(r_sc_rev, 1, f"营收 · {seg['name']}").font = S["f_calc"]

                open0_e = str(float(sov["opening_stores"])) if "opening_stores" in sov else f"Assumptions!$B${sref['closures_row']}"
                c_ob = ws.cell(r_sc_open, 2, f"={open0_e}")
                c_ob.font, c_ob.alignment, c_ob.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                ws.cell(r_sc_close, 2, f"=B{r_sc_open}").alignment = S["al_r"]
                ws.cell(r_sc_close, 2).font, ws.cell(r_sc_close, 2).number_format = S["f_calc"], S["FMT_NUM"]
                ws.cell(r_sc_avg, 2, "—").alignment = S["al_c"]
                if not use_explicit_ss:
                    bss_e = str(float(sov["base_store_sales"])) if "base_store_sales" in sov else f"Assumptions!$B${sref['sales_row']}"
                    c_bs = ws.cell(r_sc_ss, 2, f"={bss_e}")
                    c_bs.font, c_bs.alignment, c_bs.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                else:
                    ws.cell(r_sc_ss, 2, "—").alignment = S["al_c"]
                c_br = ws.cell(r_sc_rev, 2, f"=Assumptions!B{sref['base_rev_row']}")
                c_br.font, c_br.alignment, c_br.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]

                for t, y in enumerate(years):
                    col_i = 3 + t
                    cl, pl = get_column_letter(col_i), get_column_letter(col_i - 1)
                    no_base = str(val_at(sov["new_openings"], t, 0.0)) if "new_openings" in sov else f"Assumptions!{cl}{sref['new_open_row']}"
                    cl_base = str(val_at(sov["closures"], t, 0.0)) if "closures" in sov else f"Assumptions!{cl}{sref['closures_row']}"
                    mat_e = str(val_at(sov["new_store_maturity"], t, 0.5)) if "new_store_maturity" in sov else f"Assumptions!{cl}{sref['mat_row']}"
                    cl_mat_e = str(val_at(sov["closure_maturity"], t, 0.5)) if "closure_maturity" in sov else f"Assumptions!{cl}{sref['cl_mat_row']}"
                    new_ratio_e = str(val_at(sov["new_store_sales_ratio"], t, 1.0)) if "new_store_sales_ratio" in sov else f"Assumptions!{cl}{sref['new_ratio_row']}"
                    no_e = f"MAX(0,{no_base}*{no_scale}+({no_add}))"
                    cl_e = f"MAX(0,{cl_base}+({cl_add}))"

                    c1 = ws.cell(r_sc_open, col_i, f"={open0_e}" if t == 0 else f"={pl}{r_sc_close}")
                    c2 = ws.cell(r_sc_close, col_i, f"={cl}{r_sc_open}+{no_e}-{cl_e}")
                    c3 = ws.cell(r_sc_avg, col_i, f"=({cl}{r_sc_open}-(1-{cl_mat_e})*{cl_e})+{mat_e}*{new_ratio_e}*{no_e}")
                    if use_explicit_ss:
                        ss_base = str(val_at(explicit_ss_ov, t, 0.0)) if explicit_ss_ov is not None else f"Assumptions!{cl}{sref['sales_row']}"
                        ss_mul = f"*((1+({sssg_add}))^{t+1})" if sssg_add != 0.0 else ""
                        c4 = ws.cell(r_sc_ss, col_i, f"={ss_base}*{ss_scale}{ss_mul}")
                        eff_ss_e = f"{cl}{r_sc_ss}"
                    else:
                        sssg_base = str(val_at(sov["sssg"], t, 0.0)) if "sssg" in sov else f"Assumptions!{cl}{sref['sales_row']}"
                        c4 = ws.cell(r_sc_ss, col_i, f"={pl}{r_sc_ss}*(1+{sssg_base}+({sssg_add}))")
                        eff_ss_e = f"({cl}{r_sc_ss}*{ss_scale})" if ss_scale != 1.0 else f"{cl}{r_sc_ss}"
                    c5 = ws.cell(r_sc_rev, col_i, f"={cl}{r_sc_avg}*{eff_ss_e}*{scale_expr}")
                    for cx in (c1, c2, c3, c4, c5):
                        cx.font, cx.alignment, cx.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                    vol_list.append(f"{cl}{r_sc_avg}")
                    px_list.append(eff_ss_e)

                for rr in (r_sc_open, r_sc_close, r_sc_avg, r_sc_ss, r_sc_rev):
                    style_row(ws, S, rr, 3 + H)
                seg_rev_rows.append(r_sc_rev)
                seg_px_exprs.append(px_list)
                seg_vol_exprs.append(vol_list)
                seg_pi_exprs.append(pi_list)
                r = r_sc_rev + 1
                continue

            if (not untouched_rev) and dtype == "composite_streams":
                _ind_tmp_sc = dcf_engine.compute_industry_model(M, ov.get("industry_overrides")) if M.get("industry_model") else None
                _sc_sub_res, _sc_tot_r, _sc_tot_gp = dcf_engine._resolve_segment_revenues_and_gm(
                    {"segments": seg.get("substreams") or []},
                    years,
                    _ind_tmp_sc,
                    {"segment_overrides": sov.get("substream_overrides") or {}, "gross_margin_add": float(sov.get("gross_margin_add", gm_add_glob))},
                )
                if _sc_sub_res and all(sr.get("gross_profits") is not None for sr in _sc_sub_res):
                    seg_sub_gp_override[k] = [float(x) for x in _sc_tot_gp]
                r_sc_rev = r
                ws.cell(r_sc_rev, 1, f"营收 · {seg['name']}").font = S["f_calc"]
                cb = ws.cell(r_sc_rev, 2, f"=Assumptions!B{sref['base_rev_row']}")
                cb.font, cb.alignment, cb.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
                for t in range(H):
                    c = ws.cell(r_sc_rev, 3 + t, float(_sc_tot_r[t]))
                    c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                style_row(ws, S, r_sc_rev, 3 + H)
                seg_rev_rows.append(r_sc_rev)
                seg_px_exprs.append([])
                seg_vol_exprs.append([])
                seg_pi_exprs.append([])
                r += 1
                continue

            if (not untouched_rev) and dtype == "user_funnel":
                deferred_keys = (
                    "base_deferred_revenue",
                    "base_deferred_months_remaining",
                    "opening_recog_rate",
                    "recog_rate_current",
                    "deferred_months",
                )
                has_def_sc = any((sov.get(dk) is not None) or (seg.get(dk) is not None) for dk in deferred_keys) or (
                    sov.get("recog_rate_add") is not None
                )
                mau_sc = float(sov.get("mau_scale", 1.0))
                pr_add = float(sov.get("pay_rate_add", 0.0))
                arppu_sc = float(sov.get("arppu_scale", 1.0))
                per_e = str(float(sov["periods_per_year"])) if "periods_per_year" in sov else f"Assumptions!$B${sref['pay_rate_row']}"
                if "divisor" in sov:
                    div_e = str(float(sov["divisor"]))
                elif sref.get("div_cell"):
                    div_e = f"Assumptions!{sref['div_cell']}"
                else:
                    div_e = "1"
                rr_add = float(sov.get("recog_rate_add", 0.0))

                r_sc_book = r
                ws.cell(r_sc_book, 1, f"  └ 当期流水 · {seg['name']}").font = S["f_note"]
                ws.cell(r_sc_book, 2, "—").alignment = S["al_c"]

                if has_def_sc:
                    r_sc_do = r + 1
                    r_sc_rev = r + 2
                    r_sc_dc = r + 3
                    ws.cell(r_sc_do, 1, f"  └ 期初递延 · {seg['name']}").font = S["f_note"]
                    ws.cell(r_sc_rev, 1, f"营收 · {seg['name']}").font = S["f_calc"]
                    ws.cell(r_sc_dc, 1, f"  └ 期末递延 · {seg['name']}").font = S["f_note"]
                    bdef_e = (
                        str(float(sov["base_deferred_revenue"]))
                        if "base_deferred_revenue" in sov
                        else (f"Assumptions!$B${sref['open_recog_row']}" if sref.get("open_recog_row") else "0")
                    )
                    c_bd = ws.cell(r_sc_do, 2, f"={bdef_e}")
                    c_bd.font, c_bd.alignment, c_bd.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                    c_br = ws.cell(r_sc_rev, 2, f"=Assumptions!B{sref['base_rev_row']}")
                    c_br.font, c_br.alignment, c_br.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
                    ws.cell(r_sc_dc, 2, f"=B{r_sc_do}").alignment = S["al_r"]
                    ws.cell(r_sc_dc, 2).font, ws.cell(r_sc_dc, 2).number_format = S["f_calc"], S["FMT_NUM"]
                else:
                    r_sc_do = None
                    r_sc_rev = r + 1
                    r_sc_dc = None
                    ws.cell(r_sc_rev, 1, f"营收 · {seg['name']}").font = S["f_calc"]
                    c_br = ws.cell(r_sc_rev, 2, f"=Assumptions!B{sref['base_rev_row']}")
                    c_br.font, c_br.alignment, c_br.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]

                for t, y in enumerate(years):
                    col_i = 3 + t
                    cl, pl = get_column_letter(col_i), get_column_letter(col_i - 1)
                    mau_base = str(val_at(sov["mau"], t, 0.0)) if "mau" in sov else f"Assumptions!{cl}{sref['mau_row']}"
                    pr_base = str(val_at(sov["pay_rate"], t, 0.0)) if "pay_rate" in sov else f"Assumptions!{cl}{sref['pay_rate_row']}"
                    arppu_base = str(val_at(sov["arppu"], t, 0.0)) if "arppu" in sov else f"Assumptions!{cl}{sref['arppu_row']}"
                    mau_e = f"MAX(0,{mau_base}*{mau_sc})"
                    pr_e = f"MAX(0,MIN(1,{pr_base}+({pr_add})))"
                    arppu_e = f"MAX(0,{arppu_base}*{arppu_sc})"
                    c_bk = ws.cell(r_sc_book, col_i, f"={mau_e}*{pr_e}*{arppu_e}*{per_e}*{scale_expr}/{div_e}")
                    c_bk.font, c_bk.alignment, c_bk.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]

                    if has_def_sc:
                        if "opening_recog_rate" in sov:
                            orr_raw = str(val_at(sov["opening_recog_rate"], t, 1.0))
                        elif "base_deferred_months_remaining" in sov and seg.get("opening_recog_rate") is None:
                            rem_m_sc = float(sov["base_deferred_months_remaining"])
                            orr_raw = str(min(1.0, 12.0 / rem_m_sc) if rem_m_sc > 0.0 else 1.0) if t == 0 else "1"
                        elif sref.get("open_recog_row"):
                            orr_raw = f"Assumptions!{cl}{sref['open_recog_row']}"
                        else:
                            orr_raw = "1"
                        orr_e = f"MAX(0,{orr_raw})"
                        if "recog_rate_current" in sov:
                            crr_raw = str(val_at(sov["recog_rate_current"], t, 1.0))
                        elif "deferred_months" in sov:
                            crr_raw = str(1.0 - val_at(sov["deferred_months"], t, 0.0) / 24.0)
                        elif sref.get("curr_recog_row"):
                            crr_raw = f"Assumptions!{cl}{sref['curr_recog_row']}"
                        else:
                            crr_raw = "1"
                        crr_e = f"MAX(0,{crr_raw}+({rr_add}))"

                        c_do = ws.cell(r_sc_do, col_i, f"={bdef_e}" if t == 0 else f"={pl}{r_sc_dc}")
                        c_rv = ws.cell(r_sc_rev, col_i, f"={cl}{r_sc_do}*{orr_e}+{cl}{r_sc_book}*{crr_e}")
                        c_dc = ws.cell(r_sc_dc, col_i, f"={cl}{r_sc_do}+{cl}{r_sc_book}-{cl}{r_sc_rev}")
                        for cx in (c_do, c_rv, c_dc):
                            cx.font, cx.alignment, cx.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
                    else:
                        c_rv = ws.cell(r_sc_rev, col_i, f"={cl}{r_sc_book}")
                        c_rv.font, c_rv.alignment, c_rv.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]

                if has_def_sc:
                    for rr in (r_sc_book, r_sc_do, r_sc_rev, r_sc_dc):
                        style_row(ws, S, rr, 3 + H)
                    next_r = r_sc_dc + 1
                else:
                    for rr in (r_sc_book, r_sc_rev):
                        style_row(ws, S, rr, 3 + H)
                    next_r = r_sc_rev + 1

                seg_rev_rows.append(r_sc_rev)
                seg_px_exprs.append(px_list)
                seg_vol_exprs.append(vol_list)
                seg_pi_exprs.append(pi_list)
                r = next_r
                continue

            ws.cell(r, 1, f"营收 · {seg['name']}").font = S["f_calc"]
            cb = ws.cell(r, 2, f"=Assumptions!B{sref['base_rev_row']}")
            cb.font, cb.alignment, cb.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]

            for t, y in enumerate(years):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                pl = get_column_letter(col_i - 1)
                if untouched_rev:
                    expr = f"={inc_q}!{cl}{inc['seg_rev_rows'][k]}"
                    # 仍记录单价/量/价指数供下方毛利公式（当仅有 gross_margin_add 时）
                    if dtype == "volume_price":
                        vol_list.append(f"Assumptions!{cl}{sref['vol_row']}")
                        px_list.append(f"Assumptions!{cl}{sref['px_row']}")
                    elif dtype == "capacity_util_price":
                        u_e = f"MAX(0,MIN(Assumptions!$B${sref['max_u_row']},Assumptions!{cl}{sref['util_row']}))"
                        vol_list.append(f"(Assumptions!{cl}{sref['cap_row']}*{u_e})")
                        px_list.append(f"Assumptions!{cl}{sref['px_row']}")
                    elif dtype == "store_rollforward" and ind_refs and ind_sh_q:
                        avg_r = ind_refs["driver_avg_store_rows"].get(k)
                        ss_r = ind_refs["driver_store_sales_rows"].get(k)
                        if avg_r and ss_r:
                            icol = get_column_letter(4 + t)
                            vol_list.append(f"{ind_sh_q}!{icol}{avg_r}")
                            px_list.append(f"{ind_sh_q}!{icol}{ss_r}")
                    elif dtype == "driver_product" and sref.get("price_fac_row") is not None:
                        px_list.append(f"Assumptions!{cl}{sref['price_fac_row']}")
                        vol_list.append("0")
                    elif dtype == "index_index":
                        icol = _ind_col_for_year(ind_refs, y, t) if sref.get("link_ind_px") else None
                        pi_e = f"{ind_sh_q}!{icol}{ind_refs['px_idx_row']}" if (icol and ind_refs and ind_refs["px_idx_row"]) else f"Assumptions!{cl}{sref['pi_row']}"
                        pi_list.append(pi_e)
                    c = ws.cell(r, col_i, expr)
                    c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
                    continue

                if dtype == "volume_price":
                    v_sc = float(sov.get("volume_scale", 1.0))
                    p_sc = float(sov.get("price_scale", 1.0))
                    v_base = str(val_at(sov["volume"], t)) if "volume" in sov else f"Assumptions!{cl}{sref['vol_row']}"
                    p_base = str(val_at(sov["price"], t)) if "price" in sov else f"Assumptions!{cl}{sref['px_row']}"
                    v_e = f"({v_base}*{v_sc})" if v_sc != 1.0 else v_base
                    p_e = f"({p_base}*{p_sc})" if p_sc != 1.0 else p_base
                    vol_list.append(v_e)
                    px_list.append(p_e)
                    expr = f"={v_e}*{p_e}*{scale_expr}"

                elif dtype == "index_index":
                    v_sc = float(sov.get("volume_scale", 1.0))
                    p_sc = float(sov.get("price_scale", 1.0))
                    vi_base = str(val_at(sov["volume_index"], t, 1.0)) if "volume_index" in sov else f"Assumptions!{cl}{sref['vi_row']}"
                    if "price_index" in sov:
                        pi_base = str(val_at(sov["price_index"], t, 1.0))
                    elif sref.get("link_ind_px") and sc_ind_px_row is not None:
                        pi_base = f"{cl}{sc_ind_px_row}"
                    elif sref.get("link_ind_px") and ind_refs and ind_refs["px_idx_row"] and _ind_col_for_year(ind_refs, y, t):
                        pi_base = f"{ind_sh_q}!{_ind_col_for_year(ind_refs, y, t)}{ind_refs['px_idx_row']}"
                    else:
                        pi_base = f"Assumptions!{cl}{sref['pi_row']}"
                    pi_e = f"({pi_base}*{p_sc})" if p_sc != 1.0 else pi_base
                    pi_list.append(pi_e)
                    expr = f"=Assumptions!$B${sref['base_rev_row']}*({vi_base}*{v_sc})*{pi_e}"

                elif dtype == "capacity_util_price":
                    p_sc = float(sov.get("price_scale", 1.0))
                    u_add = float(sov.get("utilization_add", 0.0))
                    max_u_e = str(float(sov["max_utilization"])) if "max_utilization" in sov else f"Assumptions!$B${sref['max_u_row']}"
                    c_e = str(val_at(sov["capacity"], t)) if "capacity" in sov else f"Assumptions!{cl}{sref['cap_row']}"
                    u_base = str(val_at(sov["utilization"], t)) if "utilization" in sov else f"Assumptions!{cl}{sref['util_row']}"
                    u_e = f"MAX(0,MIN({max_u_e},{u_base}+({u_add})))"
                    p_base = str(val_at(sov["price"], t)) if "price" in sov else f"Assumptions!{cl}{sref['px_row']}"
                    p_e = f"({p_base}*{p_sc})" if p_sc != 1.0 else p_base
                    vol_list.append(f"({c_e}*{u_e})")
                    px_list.append(p_e)
                    expr = f"={c_e}*{u_e}*{p_e}*{scale_expr}"

                elif dtype == "tam_share":
                    link_dem = seg.get("link_industry_demand")
                    if "tam" in sov:
                        tam_e = str(val_at(sov["tam"], t))
                    elif link_dem and has_ind_ov:
                        if isinstance(link_dem, str) and link_dem.startswith("category:"):
                            cname = link_dem.split(":", 1)[1]
                            crow = sc_ind_cat_dem_rows.get(cname)
                            tam_e = f"{cl}{crow}" if crow else "0"
                        else:
                            tam_e = f"{cl}{sc_ind_tot_dem_row}"
                    elif sref.get("ind_dem_row") and _ind_col_for_year(ind_refs, y, t):
                        tam_e = f"{ind_sh_q}!{_ind_col_for_year(ind_refs, y, t)}{sref['ind_dem_row']}"
                    else:
                        tam_e = f"Assumptions!{cl}{sref['tam_row']}"
                    sh_add = float(sov.get("share_add", 0.0))
                    sh_base = str(val_at(sov["share"], t)) if "share" in sov else f"Assumptions!{cl}{sref['share_row']}"
                    sh_e = f"MAX(0,MIN(1,{sh_base}+({sh_add})))"
                    p_sc = float(sov.get("price_scale", 1.0))
                    if "price_or_take_rate" in sov:
                        ptr_e = f"({val_at(sov['price_or_take_rate'], t, 1.0)}*{p_sc})"
                    elif sref.get("ptr_row"):
                        ptr_e = f"(Assumptions!{cl}{sref['ptr_row']}*{p_sc})"
                    else:
                        ptr_e = str(p_sc)
                    expr = f"={tam_e}*{sh_e}*{ptr_e}*{scale_expr}"

                elif dtype == "driver_product":
                    fac_ovs = sov.get("factor_overrides") or {}
                    div_e = str(float(sov["divisor"])) if "divisor" in sov else f"Assumptions!{sref['div_cell']}"
                    prod_e = "1"
                    px_f_e = None
                    if "factors" in sov:
                        for fac in sov["factors"]:
                            f_src = fac["values"] if fac.get("values") is not None else fac.get("value", 1.0)
                            fv = str(val_at(f_src, t, 1.0))
                            if fac.get("role") == "price":
                                px_f_e = fv
                            prod_e = f"({prod_e}/{fv})" if fac.get("op") == "div" else f"({prod_e}*{fv})"
                    else:
                        for fac in sref.get("factors", []):
                            fname = fac["name"]
                            fov = fac_ovs.get(fname)
                            base_f = f"Assumptions!{cl}{fac['row']}"
                            if isinstance(fov, dict):
                                if fov.get("values") is not None or fov.get("value") is not None:
                                    f_src = fov["values"] if fov.get("values") is not None else fov["value"]
                                    raw_f = str(val_at(f_src, t, 1.0))
                                else:
                                    raw_f = base_f
                                fv = f"({raw_f}*{float(fov.get('scale', 1.0))}+({float(fov.get('add', 0.0))}))"
                            elif fov is not None:
                                fv = str(val_at(fov, t, 1.0))
                            else:
                                fv = base_f
                            if fac.get("role") == "price":
                                px_f_e = fv
                            prod_e = f"({prod_e}/{fv})" if fac["op"] == "div" else f"({prod_e}*{fv})"
                    if px_f_e is not None:
                        px_list.append(px_f_e)
                        vol_list.append("0")
                    expr = f"={prod_e}*{scale_expr}/{div_e}"

                elif dtype == "factor_growth":
                    f_sc = float(sov.get("growth_scale", g_scale_glob))
                    f_add = float(sov.get("growth_add", g_add_glob))
                    if "factors" in sov:
                        m_terms = "*".join(
                            f"(1+{val_at(fac.get('growth', []), t)}*{f_sc}+({f_add}))" for fac in sov["factors"]
                        ) or "1"
                    else:
                        m_terms = "*".join(
                            f"(1+Assumptions!{cl}{fr}*{f_sc}+({f_add}))" for fr in sref.get("fg_rows", [])
                        ) or "1"
                    expr = f"={pl}{r}*{m_terms}"

                else:  # growth
                    g_sc = float(sov.get("growth_scale", g_scale_glob))
                    g_add = float(sov.get("growth_add", g_add_glob))
                    g_base = str(val_at(sov["growth"], t)) if "growth" in sov else f"Assumptions!{cl}{sref['growth_row']}"
                    expr = f"={pl}{r}*(1+{g_base}*{g_sc}+({g_add}))"

                c = ws.cell(r, col_i, expr)
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]

            style_row(ws, S, r, 3 + H)
            seg_rev_rows.append(r)
            seg_px_exprs.append(px_list)
            seg_vol_exprs.append(vol_list)
            seg_pi_exprs.append(pi_list)
            r += 1

        # 合并营收
        r_s_rev = r
        ws.cell(r_s_rev, 1, "合并营业收入").font = S["f_calc_b"]
        for col_i in range(2, 3 + H):
            cl = get_column_letter(col_i)
            c = ws.cell(r_s_rev, col_i, sum_cells_expr(cl, seg_rev_rows))
            c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        style_row(ws, S, r_s_rev, 3 + H, fill_key="fill_key")
        r += 1

        # 分部毛利 & 合并毛利 & OpEx & EBIT (Bottom-Up vs Legacy)
        ebit_m_add = float(ov.get("ebit_margin_add", 0.0))
        tax_ov = ov.get("tax_rate")

        if bottom_up:
            for k, seg in enumerate(M["segments"]):
                sref = ass["segments"][k]
                sov = seg_ovs.get(seg["name"]) or seg_ovs.get(str(k)) or {}
                gm_add = float(sov.get("gross_margin_add", gm_add_glob))
                dtype = sov.get("driver_type", sref["driver_type"])
                srev_r = seg_rev_rows[k]

                ws.cell(r, 1, f"毛利 · {seg['name']}").font = S["f_note"]
                ws.cell(r, 2, "—").alignment = S["al_c"]
                for t, y in enumerate(years):
                    col_i = 3 + t
                    cl = get_column_letter(col_i)
                    cell_fnt = S["f_calc"]
                    if sov.get("gross_margin") is not None:
                        gm_v = val_at(sov["gross_margin"], t) + gm_add
                        expr: Any = f"={cl}{srev_r}*{gm_v}"
                    elif sref["gm_mode"] == "substreams_agg":
                        if k in seg_sub_gp_override:
                            expr = float(seg_sub_gp_override[k][t])
                            cell_fnt = S["f_in"]
                        elif gm_add == 0.0 and seg_untouched_rev[k]:
                            expr = f"={inc_q}!{cl}{inc['seg_gp_rows'][k]}"
                            cell_fnt = S["f_link"]
                        else:
                            sub_gp_sum = "+".join(f"Assumptions!{cl}{sr['gp_row']}" for sr in sref.get("sub_rows", []) if sr.get("gp_row")) or "0"
                            expr = f"=({sub_gp_sum})+{cl}{srev_r}*({gm_add})"
                    elif (sov.get("unit_cost") is not None or sref["gm_mode"] == "unit_cost") and seg_px_exprs[k]:
                        uc_sc = float(sov.get("unit_cost_scale", 1.0))
                        uc_add = float(sov.get("unit_cost_add", 0.0))
                        uc_base = str(val_at(sov["unit_cost"], t)) if "unit_cost" in sov else f"Assumptions!{cl}{sref['unit_cost_row']}"
                        uc_e = f"({uc_base}*{uc_sc}+({uc_add}))"
                        px_e = seg_px_exprs[k][t]
                        if dtype in ("volume_price", "capacity_util_price", "store_rollforward"):
                            gp_raw = f"(({px_e}-{uc_e})*{seg_vol_exprs[k][t]}*{seg_scale_exprs[k]})"
                        else:
                            gp_raw = f"IF({px_e}<>0,{cl}{srev_r}*(1-{uc_e}/{px_e}),0)"
                        expr = f"=IF({cl}{srev_r}<>0,{gp_raw}+{cl}{srev_r}*({gm_add}),0)" if gm_add != 0.0 else f"={gp_raw}"
                    elif sov.get("gm_price_link") is not None or sref["gm_mode"] == "gm_price_link":
                        if sov.get("gm_price_link") is not None:
                            gpl = sov["gm_price_link"]
                            bg_e, el_e, fl_e, cp_e = str(float(gpl["base_gm"])), str(float(gpl.get("elasticity", 1.0))), str(float(gpl.get("floor", 0.0))), str(float(gpl.get("cap", 0.95)))
                        else:
                            gc = sref["gpl_cells"]
                            bg_e, el_e, fl_e, cp_e = f"Assumptions!{gc['base_gm']}", f"Assumptions!{gc['elast']}", f"Assumptions!{gc['floor']}", f"Assumptions!{gc['cap']}"
                        if seg_pi_exprs[k]:
                            px_idx_e = seg_pi_exprs[k][t]
                        elif sc_ind_px_row is not None:
                            px_idx_e = f"{cl}{sc_ind_px_row}"
                        elif ind_refs and ind_refs["px_idx_row"] and _ind_col_for_year(ind_refs, y, t):
                            px_idx_e = f"{ind_sh_q}!{_ind_col_for_year(ind_refs, y, t)}{ind_refs['px_idx_row']}"
                        else:
                            px_idx_e = "1"
                        expr = f"={cl}{srev_r}*(MAX({fl_e},MIN({cp_e},{bg_e}*(MAX({px_idx_e},1E-9)^{el_e})))+({gm_add}))"
                    else:
                        expr = f"={cl}{srev_r}*(Assumptions!{cl}{sref['gm_row']}+({gm_add}))"
                    c = ws.cell(r, col_i, expr)
                    c.font, c.alignment, c.number_format = cell_fnt, S["al_r"], S["FMT_NUM"]
                style_row(ws, S, r, 3 + H)
                seg_gp_rows.append(r)
                r += 1

            r_s_gp = r
            ws.cell(r_s_gp, 1, "合并毛利").font = S["f_sub"]
            ws.cell(r_s_gp, 2, "—").alignment = S["al_c"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                c = ws.cell(r_s_gp, col_i, sum_cells_expr(cl, seg_gp_rows))
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_gp, 3 + H)
            r += 1

            # OpEx 汇总行
            opex_ov = ov.get("opex_overrides") or {}
            opex_pct_add = float(ov.get("opex_pct_add", 0.0))
            r_s_opex = r
            ws.cell(r_s_opex, 1, "营业费用合计 (OpEx)").font = S["f_calc"]
            ws.cell(r_s_opex, 2, "—").alignment = S["al_c"]
            key_map = [
                ("sm", "sm_amount", "sm_pct"),
                ("ga", "ga_amount", "ga_pct"),
                ("rd", "rd_amount", "rd_pct"),
                ("ts", None, "tax_surcharge_pct"),
                ("oth", "other_opex_amount", "other_opex_pct"),
            ]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                terms = []
                for ok, amt_k, pct_k in key_map:
                    if amt_k and opex_ov.get(amt_k) is not None:
                        terms.append(str(val_at(opex_ov[amt_k], t)))
                    elif opex_ov.get(pct_k) is not None:
                        terms.append(f"({cl}{r_s_rev}*{val_at(opex_ov[pct_k], t)})")
                    elif ok in ass["opex"]:
                        oi = ass["opex"][ok]
                        if oi["mode"] == "amount":
                            terms.append(f"Assumptions!{cl}{oi['row']}")
                        else:
                            terms.append(f"({cl}{r_s_rev}*Assumptions!{cl}{oi['row']})")
                if opex_pct_add != 0.0:
                    terms.append(f"({cl}{r_s_rev}*({opex_pct_add}))")
                c = ws.cell(r_s_opex, col_i, "=" + ("+".join(terms) if terms else "0"))
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_opex, 3 + H)
            r += 1

            r_s_ebit = r
            ws.cell(r_s_ebit, 1, "EBIT").font = S["f_sub"]
            ws.cell(r_s_ebit, 2, "—").alignment = S["al_c"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                extra = f"+{cl}{r_s_rev}*({ebit_m_add})" if ebit_m_add != 0.0 else ""
                c = ws.cell(r_s_ebit, col_i, f"={cl}{r_s_gp}-{cl}{r_s_opex}{extra}")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_ebit, 3 + H)
            r += 1
        else:
            r_s_ebit = r
            ws.cell(r_s_ebit, 1, "EBIT").font = S["f_sub"]
            ws.cell(r_s_ebit, 2, "—").alignment = S["al_c"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                c = ws.cell(r_s_ebit, col_i, f"={cl}{r_s_rev}*(Assumptions!{cl}{ass['ebit_margin_row']}+({ebit_m_add}))")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_ebit, 3 + H)
            r += 1

        # 归母净利润（若有 bottom_up 或 below_ebit）
        r_s_ani = None
        if has_below:
            be = ass["below_ebit"]
            r_s_ani = r
            ws.cell(r_s_ani, 1, "归母净利润 (Attributable NI)").font = S["f_sub"]
            ws.cell(r_s_ani, 2, "—").alignment = S["al_c"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                tr_e = str(val_at(tax_ov, t)) if tax_ov is not None else (f"Assumptions!{cl}{ass['tax_row']}" if ass["tax_row"] else "Assumptions!$B$9")
                fi_e = str(val_at(ov["net_interest"], t)) if "net_interest" in ov else f"Assumptions!{cl}{be['net_int_row']}"
                no_e = str(val_at(ov["other_non_op"], t)) if "other_non_op" in ov else f"Assumptions!{cl}{be['non_op_row']}"
                ebt_e = f"({cl}{r_s_ebit}-{fi_e}+{no_e})"
                ni_e = f"({ebt_e}-MAX(0,{ebt_e})*{tr_e})"
                if "minority_profit" in ov:
                    ani_e = f"={ni_e}-({val_at(ov['minority_profit'], t)})"
                elif "minority_profit_pct" in ov:
                    ani_e = f"={ni_e}*(1-({val_at(ov['minority_profit_pct'], t)}))"
                elif be["min_mode"] == "pct":
                    ani_e = f"={ni_e}*(1-Assumptions!{cl}{be['min_row']})"
                else:
                    ani_e = f"={ni_e}-Assumptions!{cl}{be['min_row']}"
                c = ws.cell(r_s_ani, col_i, ani_e)
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_ani, 3 + H)
            r += 1

        # D&A / CapEx / ΔNWC / UFCF / EBITDA / PV
        da_rate_ov = ov.get("da_rate_on_ppe")
        da_pct_ov = ov.get("da_pct_revenue")
        cap_amt_ov = ov.get("capex_amount")
        cap_pct_ov = ov.get("capex_pct_revenue")
        nwc_ov = ov.get("nwc_pct_revenue")

        r_s_capex = r
        ws.cell(r_s_capex, 1, "CapEx").font = S["f_note"]
        ws.cell(r_s_capex, 2, "—").alignment = S["al_c"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            if cap_amt_ov is not None:
                c_expr = f"={val_at(cap_amt_ov, t)}"
            elif cap_pct_ov is not None:
                c_expr = f"={cl}{r_s_rev}*{val_at(cap_pct_ov, t)}"
            elif ass["capex_mode"] == "amount":
                c_expr = f"=Assumptions!{cl}{ass['capex_row']}"
            else:
                c_expr = f"={cl}{r_s_rev}*Assumptions!{cl}{ass['capex_row']}"
            c = ws.cell(r_s_capex, col_i, c_expr)
            c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
        style_row(ws, S, r_s_capex, 3 + H)
        r += 1

        if use_asset_roll:
            r_s_ppe_o, r_s_da, r_s_ppe_c = r, r + 1, r + 2
            ws.cell(r_s_ppe_o, 1, "期初 PPE").font = S["f_note"]
            ws.cell(r_s_da, 1, "D&A (资产滚动)").font = S["f_note"]
            ws.cell(r_s_ppe_c, 1, "期末 PPE").font = S["f_note"]
            for t in range(H):
                col_i = 3 + t
                cl, pl = get_column_letter(col_i), get_column_letter(col_i - 1)
                po_e = f"=Assumptions!{ass['ppe_open_cell']}" if t == 0 else f"={pl}{r_s_ppe_c}"
                dr_e = str(val_at(da_rate_ov, t)) if da_rate_ov is not None else f"Assumptions!{cl}{ass['da_row']}"
                c1 = ws.cell(r_s_ppe_o, col_i, po_e)
                c2 = ws.cell(r_s_da, col_i, f"={cl}{r_s_ppe_o}*{dr_e}")
                c3 = ws.cell(r_s_ppe_c, col_i, f"={cl}{r_s_ppe_o}+{cl}{r_s_capex}-{cl}{r_s_da}")
                for cx in (c1, c2, c3):
                    cx.font, cx.alignment, cx.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            for rr in (r_s_ppe_o, r_s_da, r_s_ppe_c):
                style_row(ws, S, rr, 3 + H)
            r += 3
        else:
            r_s_da = r
            ws.cell(r_s_da, 1, "D&A").font = S["f_note"]
            for t in range(H):
                col_i = 3 + t
                cl = get_column_letter(col_i)
                dr_e = str(val_at(da_pct_ov, t)) if da_pct_ov is not None else f"Assumptions!{cl}{ass['da_row']}"
                c = ws.cell(r_s_da, col_i, f"={cl}{r_s_rev}*{dr_e}")
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_da, 3 + H)
            r += 1

        if use_nwc_bal:
            r_s_nwc_b, r_s_dnwc = r, r + 1
            ws.cell(r_s_nwc_b, 1, "期末 NWC 余额").font = S["f_note"]
            ws.cell(r_s_dnwc, 1, "ΔNWC (余额法)").font = S["f_note"]
            for t in range(H):
                col_i = 3 + t
                cl, pl = get_column_letter(col_i), get_column_letter(col_i - 1)
                nr_e = str(val_at(nwc_ov, t)) if nwc_ov is not None else f"Assumptions!{cl}{ass['nwc_row']}"
                c1 = ws.cell(r_s_nwc_b, col_i, f"={cl}{r_s_rev}*{nr_e}")
                dn_e = f"={cl}{r_s_nwc_b}-Assumptions!{ass['base_nwc_cell']}" if t == 0 else f"={cl}{r_s_nwc_b}-{pl}{r_s_nwc_b}"
                c2 = ws.cell(r_s_dnwc, col_i, dn_e)
                for cx in (c1, c2):
                    cx.font, cx.alignment, cx.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_nwc_b, 3 + H)
            style_row(ws, S, r_s_dnwc, 3 + H)
            r += 2
        else:
            r_s_dnwc = r
            ws.cell(r_s_dnwc, 1, "ΔNWC").font = S["f_note"]
            for t in range(H):
                col_i = 3 + t
                cl, pl = get_column_letter(col_i), get_column_letter(col_i - 1)
                nr_e = str(val_at(nwc_ov, t)) if nwc_ov is not None else f"Assumptions!{cl}{ass['nwc_row']}"
                c = ws.cell(r_s_dnwc, col_i, f"=({cl}{r_s_rev}-{pl}{r_s_rev})*{nr_e}")
                c.font, c.alignment, c.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            style_row(ws, S, r_s_dnwc, 3 + H)
            r += 1

        sc_stub = float(ov.get("stub_fraction", stub_frac_base) or 0.0)
        sc_stub_e = str(sc_stub) if "stub_fraction" in ov else "Assumptions!$B$13"
        sc_n_disc_e = f"({sc_stub_e}+{H - 1})" if sc_stub > 0.0 else str((H - 1) if base_is_trans else H)

        r_s_ufcf, r_s_ebitda, r_s_pv = r, r + 1, r + 2
        ws.cell(r_s_ufcf, 1, "UFCF").font = S["f_sub"]
        ws.cell(r_s_ebitda, 1, "EBITDA").font = S["f_sub"]
        ws.cell(r_s_pv, 1, "UFCF 折现现值").font = S["f_sub"]
        for t in range(H):
            col_i = 3 + t
            cl = get_column_letter(col_i)
            tr_e = str(val_at(tax_ov, t)) if tax_ov is not None else (f"Assumptions!{cl}{ass['tax_row']}" if ass["tax_row"] else "Assumptions!$B$9")
            cu = ws.cell(r_s_ufcf, col_i, f"={cl}{r_s_ebit}*(1-{tr_e})+{cl}{r_s_da}-{cl}{r_s_capex}-{cl}{r_s_dnwc}")
            ce = ws.cell(r_s_ebitda, col_i, f"={cl}{r_s_ebit}+{cl}{r_s_da}")
            if sc_stub > 0.0:
                if t == 0:
                    pv_expr = f"=({sc_stub_e}*{cl}{r_s_ufcf})/((1+$C${sum_r})^{sc_stub_e})"
                else:
                    pv_expr = f"={cl}{r_s_ufcf}/((1+$C${sum_r})^({sc_stub_e}+{t}))"
            elif "stub_fraction" in ov:
                dt_sc = (0 if t == 0 else t) if base_is_trans else (t + 1)
                pv_expr = f"={cl}{r_s_ufcf}/((1+$C${sum_r})^{dt_sc})" if dt_sc > 0 else "=0"
            else:
                pv_expr = f"=IF(UFCF!{cl}${ufcf['disc_t_row']}>0,{cl}{r_s_ufcf}/((1+$C${sum_r})^UFCF!{cl}${ufcf['disc_t_row']}),0)"
            cp = ws.cell(r_s_pv, col_i, pv_expr)
            for cx in (cu, ce, cp):
                cx.font, cx.alignment, cx.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]

        cs_pv = ws.cell(r_s_pv, sum_col_s, f"=SUM({first_l}{r_s_pv}:{last_l_s}{r_s_pv})")
        cs_pv.font, cs_pv.alignment, cs_pv.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
        for rr in (r_s_ufcf, r_s_ebitda, r_s_pv):
            style_row(ws, S, rr, 3 + H, fill_key="fill_key" if rr == r_s_pv else None)

        # 回填顶部汇总表：首折现年营收 / 终年营收 / 终年归母净利(或EBIT) / PGM / EM / 中枢
        sc_ronic_raw = ov.get("terminal_ronic", M.get("terminal_ronic"))
        sc_ronic_val: Optional[float] = None
        try:
            if sc_ronic_raw is not None and float(sc_ronic_raw) > 0:
                sc_ronic_val = float(sc_ronic_raw)
        except (TypeError, ValueError):
            sc_ronic_val = None
        if sc_ronic_val is not None:
            last_tr_e = str(val_at(tax_ov, H - 1)) if tax_ov is not None else (f"Assumptions!{last_l_s}{ass['tax_row']}" if ass["tax_row"] else "Assumptions!$B$9")
            last_nopat_e = f"({last_l_s}{r_s_ebit}*(1-{last_tr_e}))"
            sc_tv_pgm_e = f"IF({sc_ronic_val}>D{sum_r},{last_nopat_e}*(1+D{sum_r})*(1-D{sum_r}/{sc_ronic_val}),{last_l_s}{r_s_ufcf}*(1+D{sum_r}))/(C{sum_r}-D{sum_r})"
        else:
            sc_tv_pgm_e = f"({last_l_s}{r_s_ufcf}*(1+D{sum_r})/(C{sum_r}-D{sum_r}))"

        for ci, expr, fmt in (
            (6, f"={first_disc_col}{r_s_rev}", S["FMT_NUM"]),
            (7, f"={last_l_s}{r_s_rev}", S["FMT_NUM"]),
            (8, f"={last_l_s}{r_s_ani if r_s_ani else r_s_ebit}", S["FMT_NUM"]),
            (9, f"=({sum_l_s}{r_s_pv}+({sc_tv_pgm_e})/((1+C{sum_r})^{sc_n_disc_e})-WACC!$C${nd_r}-Assumptions!{_abs_cell(ass['minority'])})/Assumptions!$B$8/Assumptions!$B$7", S["FMT_PX"]),
            (10, f"=({sum_l_s}{r_s_pv}+({last_l_s}{r_s_ebitda}*E{sum_r})/((1+C{sum_r})^{sc_n_disc_e})-WACC!$C${nd_r}-Assumptions!{_abs_cell(ass['minority'])})/Assumptions!$B$8/Assumptions!$B$7", S["FMT_PX"]),
            (11, f"=AVERAGE(I{sum_r}:J{sum_r})", S["FMT_PX"]),
        ):
            cc = ws.cell(sum_r, ci, expr)
            cc.font = S["f_calc_b"] if ci >= 9 else S["f_calc"]
            cc.alignment, cc.number_format = S["al_r"], fmt

        style_row(ws, S, sum_r, 12, fill_key="fill_zebra" if si == 1 else None, height=24)
        calc_cursor = r_s_pv + 2

    # 概率加权汇总行
    ws.cell(r_wavg, 1, "概率加权估值中枢").font = S["f_calc_b"]
    c_wt = ws.cell(r_wavg, 2, f"=SUM(B5:B{r_wavg - 1})")
    c_wt.font, c_wt.alignment, c_wt.number_format = S["f_calc_b"], S["al_r"], S["FMT_PCT"]
    ws.cell(r_wavg, 12, "按各情景概率权重加权（SUMPRODUCT 活公式）").font = S["f_note"]
    for ci, col_l in ((9, "I"), (10, "J"), (11, "K")):
        c = ws.cell(r_wavg, ci, f"=SUMPRODUCT($B$5:$B${r_wavg - 1},{col_l}5:{col_l}{r_wavg - 1})")
        c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_PX"]
    style_row(ws, S, r_wavg, 12, border_key="b_tot", fill_key="fill_key", height=24)

    set_widths(ws, [28, 10, 12.5, 12.5, 12.5, 13, 13, 13, 12.5, 12.5, 12.5, 36])
    return {"wavg_row": r_wavg, "wavg_pgm_cell": f"I{r_wavg}", "wavg_em_cell": f"J{r_wavg}", "wavg_mid_cell": f"K{r_wavg}"}


# =============================================================================
# SHEET: 一致预期与校验（当 consensus 或 ytd_bridge 存在时自动生成）
# =============================================================================

def build_consensus_sheet(
    ws,
    M: Dict[str, Any],
    S: Dict[str, Any],
    inc: Dict[str, Any],
    scen: Dict[str, Any],
    R: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    cons = M.get("consensus") or {}
    src_s, norm_cons_rows = dcf_engine.normalize_consensus_years(M)
    ytd = dcf_engine.normalize_ytd_bridge(M) or {}
    inc_q = qsh("Income Forecast")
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
        f"单位：{unit} ｜ 蓝=输入、黑=同表公式、绿=跨表链接 ｜ SBC/调整项仅用于利润同口径对照，严禁加回 UFCF",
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
                f"模型净利({unit})",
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

        has_any_adj = False
        for item in norm_cons_rows:
            yr = int(item["year"])
            fcol = inc["year_to_col"].get(yr)
            proj_y = proj_by_yr.get(yr) or {}
            rm = dcf_engine.resolve_consensus_row_metrics(
                item,
                proj_y.get("revenue"),
                proj_y.get("attributable_net_income"),
            )
            ws.cell(r, 1, f"{yr}E").alignment, ws.cell(r, 1).font = S["al_c"], S["f_sub"]

            if fcol:
                cmr = ws.cell(r, 2, f"={inc_q}!{fcol}{inc['tot_rev_row']}")
                cmr.font, cmr.alignment, cmr.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            else:
                ws.cell(r, 2, "—").alignment = S["al_c"]

            c_rev = item.get("revenue")
            if c_rev is not None:
                ccr = ws.cell(r, 3, float(c_rev))
                ccr.font, ccr.alignment, ccr.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                cdr = ws.cell(r, 4, f'=IF(AND(ISNUMBER(B{r}),C{r}>0),B{r}/C{r}-1,"—")')
                cdr.font, cdr.alignment, cdr.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
            else:
                ws.cell(r, 3, "—").alignment = S["al_c"]
                ws.cell(r, 4, "—").alignment = S["al_c"]

            if fcol and inc["attr_ni_row"]:
                cmn = ws.cell(r, 5, f"={inc_q}!{fcol}{inc['attr_ni_row']}")
                cmn.font, cmn.alignment, cmn.number_format = S["f_link"], S["al_r"], S["FMT_NUM"]
            else:
                ws.cell(r, 5, "—").alignment = S["al_c"]

            # E1: SBC/调整项 & 同口径调整净利（严格仅用于利润偏差对照，不加回 UFCF）
            sbc_v = rm["sbc_addback"]
            raw_adj_v = float(item["model_adjusted_ni"]) if dcf_engine._is_numeric(item.get("model_adjusted_ni")) else None
            if raw_adj_v is not None:
                has_any_adj = True
                ws.cell(r, 6, "—").alignment, ws.cell(r, 6).font = S["al_c"], S["f_note"]
                cadj = ws.cell(r, 7, float(raw_adj_v))
                cadj.font, cadj.alignment, cadj.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
            elif sbc_v is not None:
                has_any_adj = True
                csbc = ws.cell(r, 6, float(sbc_v))
                csbc.font, csbc.alignment, csbc.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                cadj = ws.cell(r, 7, f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(F{r})),E{r}+F{r},"—")')
                cadj.font, cadj.alignment, cadj.number_format = S["f_calc"], S["al_r"], S["FMT_NUM"]
            else:
                ws.cell(r, 6, "—").alignment, ws.cell(r, 6).font = S["al_c"], S["f_note"]
                ws.cell(r, 7, "—").alignment, ws.cell(r, 7).font = S["al_c"], S["f_note"]

            c_ni = item.get("attributable_net_income")
            if c_ni is not None:
                ccn = ws.cell(r, 8, float(c_ni))
                ccn.font, ccn.alignment, ccn.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
                cdn = ws.cell(
                    r,
                    9,
                    f'=IF(AND(ISNUMBER(G{r}),H{r}>0),G{r}/H{r}-1,IF(AND(ISNUMBER(E{r}),H{r}>0),E{r}/H{r}-1,"—"))',
                )
                cdn.font, cdn.alignment, cdn.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
                if yr in comp_by_yr and comp_by_yr[yr][1].get("ni_diff_pct") is not None:
                    cons_refs["ni_diff_cells"].append((comp_by_yr[yr][0], yr, f"I{r}"))
            else:
                ws.cell(r, 8, "—").alignment = S["al_c"]
                ws.cell(r, 9, "—").alignment = S["al_c"]

            if item.get("eps") is not None:
                ceps = ws.cell(r, 10, float(item["eps"]))
                ceps.font, ceps.alignment, ceps.number_format = S["f_in"], S["al_r"], S["FMT_NUM4"]
            else:
                ws.cell(r, 10, "—").alignment = S["al_c"]

            lo, hi = item.get("ni_low"), item.get("ni_high")
            rng_s = f"{lo:.2f} ~ {hi:.2f}" if (lo is not None and hi is not None) else "—"
            ws.cell(r, 11, rng_s).alignment, ws.cell(r, 11).font = S["al_c"], S["f_note"]
            ws.cell(r, 12, str(item.get("note", ""))[:800]).font = S["f_note"]
            style_row(ws, S, r, 12)
            r += 1

        if has_any_adj:
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
            nc = ws.cell(r, 1, "注：SBC/调整项及「同口径调整净利」仅用于与卖方 Non-IFRS/Non-GAAP 利润对齐计算真实偏差率，DCF 现金流估值中严禁将 SBC 加回 UFCF。")
            nc.font, nc.fill = S["f_note"], S["fill_zebra"]
            nc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
            ws.row_dimensions[r].height = 20
            r += 1

        if cons.get("target_price_consensus") is not None:
            r += 1
            ws.cell(r, 1, f"一致目标价 ({p_ccy})").font = S["f_sub"]
            ctp = ws.cell(r, 2, float(cons["target_price_consensus"]))
            ctp.font, ctp.alignment, ctp.number_format = S["f_in_b"], S["al_r"], S["FMT_PX"]
            ws.cell(r, 3, "模型基准均值").alignment, ws.cell(r, 3).font = S["al_c"], S["f_note"]
            cmid = ws.cell(r, 4, "=DCF!D13")
            cmid.font, cmid.alignment, cmid.number_format = S["f_link_b"], S["al_r"], S["FMT_PX"]
            ws.cell(r, 5, "模型vs一致(%)").alignment, ws.cell(r, 5).font = S["al_c"], S["f_note"]
            cd1 = ws.cell(r, 6, f"=IF(B{r}>0,D{r}/B{r}-1,0)")
            cd1.font, cd1.alignment, cd1.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
            ws.cell(r, 7, "概率加权中枢").alignment, ws.cell(r, 7).font = S["al_c"], S["f_note"]
            cwm = ws.cell(r, 8, f"=Scenarios!{scen['wavg_mid_cell']}")
            cwm.font, cwm.alignment, cwm.number_format = S["f_link_b"], S["al_r"], S["FMT_PX"]
            cd2 = ws.cell(r, 9, f"=IF(B{r}>0,H{r}/B{r}-1,0)")
            cd2.font, cd2.alignment, cd2.number_format = S["f_calc_b"], S["al_r"], S["FMT_DIFF"]
            ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
            ws.cell(r, 10, str(cons.get("target_price_note", ""))[:800]).font = S["f_note"]
            style_row(ws, S, r, 12, fill_key="fill_key")
            r += 1
        r += 1

    if ytd:
        period = ytd.get("period", "YTD")
        target_yr = int(ytd["year"]) if ytd.get("year") is not None else sorted(inc["year_to_col"].keys())[0]
        ycol = inc["year_to_col"].get(target_yr)
        tgt_label = f"全年模型预测({target_yr}E)" if ycol else f"全年一致/基准目标({target_yr}E)"
        ws.cell(r, 1, f"二、YTD 已披露业绩与隐含余期桥接（{target_yr}E ｜ {period}）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["核心科目", tgt_label, f"YTD 实际({period})", "隐含余期(全年−YTD)", "YTD 完成度(%)", "季节性与合理性说明", "", "", "", "", "", ""])
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
        r += 1

        ytd_items = [
            ("营业收入", f"{inc_q}!{ycol}{inc['tot_rev_row']}" if (ycol and inc["tot_rev_row"]) else None, ytd.get("full_year_target_revenue"), ytd.get("actual_revenue")),
            ("毛利", f"{inc_q}!{ycol}{inc['tot_gp_row']}" if (ycol and inc["tot_gp_row"]) else None, None, ytd.get("actual_gp")),
            ("归母净利润", f"{inc_q}!{ycol}{inc['attr_ni_row']}" if (ycol and inc["attr_ni_row"]) else None, ytd.get("full_year_target_ni"), ytd.get("actual_ni")),
        ]
        for lbl, cell_ref, fallback_tgt, act_v in ytd_items:
            if act_v is None:
                continue
            if cell_ref:
                ws.cell(r, 1, lbl).font = S["f_sub"]
                cf = ws.cell(r, 2, f"={cell_ref}")
                cf.font, cf.alignment, cf.number_format = S["f_link_b"], S["al_r"], S["FMT_NUM"]
            elif fallback_tgt is not None:
                ws.cell(r, 1, lbl).font = S["f_sub"]
                cf = ws.cell(r, 2, float(fallback_tgt))
                cf.font, cf.alignment, cf.number_format = S["f_in_b"], S["al_r"], S["FMT_NUM"]
            else:
                continue
            ca = ws.cell(r, 3, float(act_v))
            ca.font, ca.alignment, ca.number_format = S["f_in"], S["al_r"], S["FMT_NUM"]
            cr = ws.cell(r, 4, f"=B{r}-C{r}")
            cr.font, cr.alignment, cr.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            cp = ws.cell(r, 5, f"=IF(B{r}>0,C{r}/B{r},0)")
            cp.font, cp.alignment, cp.number_format = S["f_calc"], S["al_r"], S["FMT_PCT"]
            ws.cell(r, 6, str(ytd.get("note", ""))[:800]).font = S["f_note"]
            ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
            style_row(ws, S, r, 12)
            r += 1
        r += 1

    # 三、可选卖方逐家明细表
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
            ws.cell(r, 2, str(bk.get("date") or "")).alignment = S["al_c"]
            ws.cell(r, 3, str(bk.get("rating") or "")).alignment = S["al_c"]
            tp_v = bk.get("target_price")
            if tp_v is not None:
                c_tp = ws.cell(r, 4, float(tp_v))
                c_tp.font, c_tp.alignment, c_tp.number_format = S["f_in"], S["al_r"], S["FMT_PX"]
            else:
                ws.cell(r, 4, "—").alignment = S["al_c"]
            ws.cell(r, 5, str(bk.get("forecast_summary") or "")).font = S["f_calc"]
            ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
            ws.cell(r, 7, str(bk.get("thesis") or bk.get("note") or "")[:800]).font = S["f_note"]
            ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=12)
            style_row(ws, S, r, 12)
            r += 1

    set_widths(ws, [15, 12, 12, 11, 12, 12, 13.5, 12, 11, 10.5, 14, 30])
    return cons_refs


def build_trading_comps_sheet(
    wb,
    S: Dict[str, Any],
    M: Dict[str, Any],
    R: Dict[str, Any],
    wacc_refs: Dict[str, Any],
    ass_refs: Dict[str, Any],
) -> None:
    """v4.0 可比估值工作表（第三支柱：仅作合理区间边界，绝不与 DCF 机械加权平均）。"""
    tc = M.get("trading_comps") or {}
    cb = R.get("comps_band") or {}
    peers = [p for p in (tc.get("peers") or []) if isinstance(p, dict)]
    if not peers or not cb:
        return
    basis = str(cb.get("basis") or "ev_ebit_ntm")
    basis_lbl = {
        "ev_ebit_ntm": "EV/EBIT (NTM)",
        "ev_ebitda_ntm": "EV/EBITDA (NTM)",
        "pe_ntm": "P/E (NTM)",
        "pb_mrq": "P/B (MRQ)",
    }.get(basis, basis.upper())
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    unit = M.get("unit", "亿元")
    ws = wb.create_sheet("可比估值")
    ws.views.sheetView[0].showGridLines = True
    banner(
        ws,
        S,
        7,
        f"{M['name']}（{M['code']}）· 同业可比估值分位带（{basis_lbl}）",
        "v4.0 第三支柱：仅作合理区间边界校验（P10–P90 越界触发 R8），绝不与 DCF 机械加权平均",
    )
    r = 4
    ws.cell(r, 1, "一、同行可比公司估值倍数明细").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["可比公司", "代码", "分层", basis_lbl, "P/E (NTM)", "2Y EPS CAGR", "来源编号"])
    r += 1
    r_start = r
    for p in peers:
        ws.cell(r, 1, str(p.get("name") or "")).font = S["f_sub"]
        ws.cell(r, 2, str(p.get("code") or "")).alignment = S["al_c"]
        ws.cell(r, 3, str(p.get("tier") or "")).alignment = S["al_c"]
        mv = p.get(basis)
        if mv is not None:
            cm = ws.cell(r, 4, float(mv))
            cm.font, cm.alignment, cm.number_format = S["f_in"], S["al_r"], S["FMT_MULT"]
        else:
            ws.cell(r, 4, "—").alignment = S["al_c"]
        pev = p.get("pe_ntm")
        if pev is not None:
            cp = ws.cell(r, 5, float(pev))
            cp.font, cp.alignment, cp.number_format = S["f_in"], S["al_r"], S["FMT_MULT"]
        else:
            ws.cell(r, 5, "—").alignment = S["al_c"]
        cgv = p.get("eps_cagr_2y")
        if cgv is not None:
            cg = ws.cell(r, 6, float(cgv))
            cg.font, cg.alignment, cg.number_format = S["f_in"], S["al_r"], S["FMT_PCT"]
        else:
            ws.cell(r, 6, "—").alignment = S["al_c"]
        ws.cell(r, 7, fmt_source_ids(p)).alignment, ws.cell(r, 7).font = S["al_c"], S["f_note"]
        style_row(ws, S, r, 7)
        r += 1
    r_end = r - 1

    r += 1
    ws.cell(r, 1, f"二、同业分位统计与隐含每股价值带（{p_ccy}）").font = S["f_sec"]
    r += 1
    metric_val = cb.get("metric_value")
    ws.cell(r, 1, f"目标公司对应指标 ({unit})").font = S["f_sub"]
    cmv = ws.cell(r, 2, float(metric_val) if metric_val is not None else 0.0)
    cmv.font, cmv.alignment, cmv.number_format = S["f_in_b"], S["al_r"], S["FMT_NUM"]
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=7)
    ws.cell(r, 3, f"指标口径：{basis_lbl}；EV 类公式 = (倍数×指标 − 净负债 − 少数股东) ÷ 总股本 ÷ FX").font = S["f_note"]
    style_row(ws, S, r, 7, fill_key="fill_zebra")
    r_metric = r
    r += 1

    tbl_hdr(ws, S, r, ["分位档位", f"同业 {basis_lbl}", f"隐含每股价值 ({p_ccy})", "较现价空间", "说明", "", ""])
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    r += 1
    is_ev = basis.startswith("ev_")
    nd_ref = f"WACC!C{wacc_refs['netdebt_row']}"
    min_ref = f"Assumptions!{ass_refs['minority']}"
    sh_ref = f"Assumptions!{ass_refs['shares']}"
    fx_ref = f"Assumptions!{ass_refs['fx']}"
    px_ref = f"Assumptions!{ass_refs['price']}"

    for lbl, f_mult, note in (
        ("P10（下沿极端）", f"=PERCENTILE(D{r_start}:D{r_end},0.1)", "DCF 低于 P10 自动触发 R8"),
        ("P25（保守下沿）", f"=PERCENTILE(D{r_start}:D{r_end},0.25)", "合理估值区间下沿"),
        ("中位数 Median", f"=MEDIAN(D{r_start}:D{r_end})", "同业中心参考（不与 DCF 加权）"),
        ("P75（乐观上沿）", f"=PERCENTILE(D{r_start}:D{r_end},0.75)", "合理估值区间上沿"),
        ("P90（上沿极端）", f"=PERCENTILE(D{r_start}:D{r_end},0.9)", "DCF 高于 P90 自动触发 R8"),
    ):
        ws.cell(r, 1, lbl).font = S["f_sub"]
        c_m = ws.cell(r, 2, f_mult)
        c_m.font, c_m.alignment, c_m.number_format = S["f_calc_b"], S["al_r"], S["FMT_MULT"]
        if is_ev:
            vps_f = f"=IF(AND({sh_ref}>0,{fx_ref}>0),(B{r}*B{r_metric}-{nd_ref}-{min_ref})/{sh_ref}/{fx_ref},0)"
        else:
            vps_f = f"=IF(AND({sh_ref}>0,{fx_ref}>0),(B{r}*B{r_metric})/{sh_ref}/{fx_ref},0)"
        c_v = ws.cell(r, 3, vps_f)
        c_v.font, c_v.alignment, c_v.number_format = S["f_calc_b"], S["al_r"], S["FMT_PX"]
        c_u = ws.cell(r, 4, f"=IF({px_ref}>0,C{r}/{px_ref}-1,0)")
        c_u.font, c_u.alignment, c_u.number_format = S["f_calc"], S["al_r"], S["FMT_DIFF"]
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        ws.cell(r, 5, note).font = S["f_note"]
        style_row(ws, S, r, 7, fill_key="fill_key" if "中位数" in lbl else None)
        r += 1

    set_widths(ws, [20, 14, 15, 13, 13, 13, 14])


# =============================================================================
# SHEET: 历史数据 & Sources
# =============================================================================

def build_historical_and_sources(ws_hist, ws_src, M: Dict[str, Any], S: Dict[str, Any]) -> None:
    name, code = M["name"], M["code"]
    unit = M.get("unit", "亿元")

    # 历史数据
    hist = M.get("historical") or {}
    h_years = hist.get("years") or []
    banner(ws_hist, S, max(5, len(h_years) + 2), f"{name}（{code}）· 历史财务数据（{unit}）", "经披露历史财报原值（蓝色），衍生指标采用活公式计算")
    if h_years:
        tbl_hdr(ws_hist, S, 4, ["历史财务科目"] + [str(y) for y in h_years] + ["说明"])
        h_keys = [
            ("revenue", "营业收入", S["FMT_NUM"]),
            ("gross_profit", "毛利", S["FMT_NUM"]),
            ("gross_margin", "毛利率", S["FMT_PCT"]),
            ("operating_income", "营业利润", S["FMT_NUM"]),
            ("net_income", "归母净利润", S["FMT_NUM"]),
            ("non_gaap_net_income", "扣非 / Non-GAAP 净利", S["FMT_NUM"]),
            ("ocf", "经营活动现金流 (OCF)", S["FMT_NUM"]),
            ("capex", "资本开支 (CapEx)", S["FMT_NUM"]),
            ("da", "折旧与摊销 (D&A)", S["FMT_NUM"]),
        ]
        rr = 5
        r_rev = r_gp = r_gm = r_ocf = r_cap = None
        for k, lbl, fmt in h_keys:
            arr = hist.get(k)
            if not arr or len(arr) != len(h_years):
                continue
            ws_hist.cell(rr, 1, lbl).font = S["f_sub"]
            for i, v in enumerate(arr):
                c = ws_hist.cell(rr, 2 + i, None if v is None else float(v))
                c.font, c.alignment, c.number_format = S["f_in"], S["al_r"], fmt
            ws_hist.cell(rr, 2 + len(h_years), "披露原值").font = S["f_note"]
            style_row(ws_hist, S, rr, 2 + len(h_years))
            if k == "revenue":
                r_rev = rr
            elif k == "gross_profit":
                r_gp = rr
            elif k == "gross_margin":
                r_gm = rr
            elif k == "ocf":
                r_ocf = rr
            elif k == "capex":
                r_cap = rr
            rr += 1

        if r_rev and r_gp and not r_gm:
            ws_hist.cell(rr, 1, "毛利率 (GP / Revenue)").font = S["f_calc_b"]
            for i in range(len(h_years)):
                cl = get_column_letter(2 + i)
                c = ws_hist.cell(rr, 2 + i, f"=IF(AND(ISNUMBER({cl}{r_rev}),{cl}{r_rev}>0),{cl}{r_gp}/{cl}{r_rev},0)")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_PCT"]
            ws_hist.cell(rr, 2 + len(h_years), "活公式计算").font = S["f_note"]
            style_row(ws_hist, S, rr, 2 + len(h_years), fill_key="fill_zebra")
            rr += 1

        if r_ocf and r_cap:
            ws_hist.cell(rr, 1, "自由现金流 (FCF = OCF − CapEx)").font = S["f_calc_b"]
            for i in range(len(h_years)):
                cl = get_column_letter(2 + i)
                c = ws_hist.cell(rr, 2 + i, f"=IF(AND(ISNUMBER({cl}{r_ocf}),ISNUMBER({cl}{r_cap})),{cl}{r_ocf}-{cl}{r_cap},0)")
                c.font, c.alignment, c.number_format = S["f_calc_b"], S["al_r"], S["FMT_NUM"]
            ws_hist.cell(rr, 2 + len(h_years), "活公式计算").font = S["f_note"]
            style_row(ws_hist, S, rr, 2 + len(h_years), border_key="b_tot", fill_key="fill_key")
        set_widths(ws_hist, [28] + [14] * len(h_years) + [22])
    else:
        ws_hist.cell(4, 1, "提示：model.json 中未包含 historical 历史数组，可按需补充。").font = S["f_note"]
        set_widths(ws_hist, [52])

    # Sources (5 列标准化归一化，完整保留 URL 与类别，不截断不裁切)
    norm_srcs = dcf_engine.normalize_sources(M)
    banner(ws_src, S, 5, f"{name}（{code}）· 数据来源索引（Sources）", "全套交付物同源事实索引（S0~Sn）｜ 5 类标准信源归类")
    tbl_hdr(ws_src, S, 4, ["编号", "类别 / 标签", "来源名称与关键信息", "日期", "链接 / 检索标识"])
    for idx, src in enumerate(norm_srcs):
        r = 5 + idx
        vals = [src.get("id", f"S{idx}"), src.get("category", ""), src.get("name", ""), src.get("date", ""), src.get("url", "")]
        for ci, v in enumerate(vals, 1):
            c = ws_src.cell(r, ci, v)
            c.font = S["f_sub"] if ci == 1 else S["f_calc"]
            c.alignment = S["al_c"] if ci in (1, 2, 4) else S["al_l"]
        style_row(ws_src, S, r, 5, height=17.5)
    set_widths(ws_src, [8.5, 11.5, 58.0, 11.5, 36.0])


# =============================================================================
# SHEET: 导读（首页核心结论 + 现价隐含预期 + 双重上市 + L0 扎实度 6 项面板）
# =============================================================================

def build_guide_sheet(
    ws,
    M: Dict[str, Any],
    R: Dict[str, Any],
    S: Dict[str, Any],
    sheet_names: List[str],
    wacc: Dict[str, Any],
    dcf: Dict[str, Any],
    scen: Dict[str, Any],
) -> None:
    name, code = M["name"], M["code"]
    p_ccy = M.get("price_currency", M.get("currency", "CNY"))
    price_date = M.get("price_date", "最新收盘")
    n_sheets = len(sheet_names)
    w_r = wacc["wacc_row"]

    banner(
        ws,
        S,
        6,
        f"{name}（{code}）· 机构级 {n_sheets}-Sheet 业务驱动活公式 DCF 模型",
        f"stock-rating v{R.get('schema_version', '4.0')} 自动生成 ｜ 基准日：{price_date} ｜ 蓝=输入、黑=同表公式、绿=跨表链接 ｜ 核心估值与敏感性 100% 活公式",
    )

    # ---- 一、核心估值结论 ----
    tbl_hdr(ws, S, 4, ["核心估值指标", "基准 PGM", "基准 EM", "基准均值", "概率加权中枢", "说明"])
    guide_rows = [
        (f"每股理论价值 ({p_ccy})", "=DCF!B13", "=DCF!C13", "=DCF!D13", f"=Scenarios!{scen['wavg_mid_cell']}", S["FMT_PX"], "双方法与三情景加权中枢"),
        (f"当前收盘价 ({p_ccy})", "=DCF!B14", "=DCF!C14", "=DCF!D14", "=DCF!D14", S["FMT_PX"], f"{price_date} 收盘价"),
        ("现价偏离度 (%)", "=DCF!B15", "=DCF!C15", "=DCF!D15", f"=IF(Scenarios!{scen['wavg_mid_cell']}>0,(DCF!D14-Scenarios!{scen['wavg_mid_cell']})/Scenarios!{scen['wavg_mid_cell']},0)", S["FMT_DIFF"], "负值=低估，正值=高估"),
        ("加权资本成本 (WACC)", f"=WACC!C{w_r}", f"=WACC!C{w_r}", f"=WACC!C{w_r}", f"=WACC!C{w_r}", S["FMT_PCT2"], "CAPM 市值加权"),
        ("终值现值占 EV 比例", "=DCF!B8", "=DCF!C8", "=DCF!D8", "—", S["FMT_PCT"], ">75% 须关注终值敏感性"),
    ]
    r = 5
    for i, (lbl, fb, fc, fd, fe, fmt, desc) in enumerate(guide_rows):
        ws.cell(r, 1, lbl).font = S["f_sub"]
        for ci, ex in ((2, fb), (3, fc), (4, fd), (5, fe)):
            c = ws.cell(r, ci, ex)
            c.font = S["f_link_b"] if i in (0, 2) else S["f_link"]
            c.alignment = S["al_c"] if ex == "—" else S["al_r"]
            if ex != "—":
                c.number_format = fmt
        ws.cell(r, 6, desc).font = S["f_note"]
        style_row(ws, S, r, 6, border_key="b_tot" if i in (0, 2) else "b_grid", fill_key="fill_key" if i in (0, 2) else None, height=22)
        r += 1

    # 双重上市摘要（可选）
    if dcf.get("dl_rows"):
        dl = M["dual_listing"]
        sec_code = dl.get("secondary_code", "第二上市")
        sec_ccy = dl.get("secondary_currency", M.get("currency", "CNY"))
        dlr = dcf["dl_rows"]
        r += 1
        ws.cell(r, 1, f"双重上市估值对比（{code} vs {sec_code}）").font = S["f_sec"]
        r += 1
        tbl_hdr(ws, S, r, ["双重上市指标", "PGM 口径", "EM 口径", "均值/比价", "第二上市现价", "说明"])
        r += 1
        ws.cell(r, 1, f"{sec_code} 折算理论价 ({sec_ccy})").font = S["f_sub"]
        for ci, ex, fmt in (
            (2, f"=DCF!B{dlr['px']}", S["FMT_PX"]),
            (3, f"=DCF!C{dlr['px']}", S["FMT_PX"]),
            (4, f"=DCF!D{dlr['px']}", S["FMT_PX"]),
            (5, f"=DCF!B{dlr['cur']}", S["FMT_PX"]),
        ):
            c = ws.cell(r, ci, ex)
            c.font, c.alignment, c.number_format = S["f_link_b"], S["al_r"], fmt
        ws.cell(r, 6, "同股同权归母股权价值折算第二上市币种").font = S["f_note"]
        style_row(ws, S, r, 6, fill_key="fill_zebra")
        r += 1
        ws.cell(r, 1, f"{sec_code} 现价溢折价 (%)").font = S["f_sub"]
        for ci, ex, fmt in (
            (2, f"=DCF!B{dlr['dev']}", S["FMT_DIFF"]),
            (3, f"=DCF!C{dlr['dev']}", S["FMT_DIFF"]),
            (4, f"=DCF!D{dlr['dev']}", S["FMT_DIFF"]),
            (5, f"=DCF!D{dlr['cur']}", "0.0000"),
        ):
            c = ws.cell(r, ci, ex)
            c.font, c.alignment, c.number_format = S["f_link"], S["al_r"], fmt
        ws.cell(r, 6, "第5列为主/次上市同币种股价比值").font = S["f_note"]
        style_row(ws, S, r, 6)
        r += 1

    # ---- 二、现价隐含预期摘要 ----
    r += 1
    ws.cell(r, 1, "二、现价隐含预期摘要（Reverse Implied · 跨表引用 DCF）").font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["逆向校验指标", "现价隐含值", "模型基准值", "偏差/利差", "单位", "结论提示"])
    r += 1
    rev_items = [
        ("隐含企业价值 EV", dcf["rev_ev_row"], S["FMT_NUM"], S["FMT_DIFF"], M.get("unit", "亿元"), "现价对应 EV vs 模型均值 EV"),
        ("隐含终年永续 UFCF", dcf["rev_ufcf_row"], S["FMT_NUM"], S["FMT_DIFF"], M.get("unit", "亿元"), "高出模型越多=市场定价越乐观"),
        ("隐含退出倍数", dcf["rev_mult_row"], S["FMT_MULT"], '+0.0"x";-0.0"x";0.0"x"', "EV/EBITDA", "隐含终值 ÷ 模型终年 EBITDA"),
        ("现价隐含 WACC", dcf["rev_wacc_row"], S["FMT_PCT2"], "+0.00%;-0.00%;0.00%", "%", "[外部反推快照] 隐含WACC > 模型WACC 代表低估"),
    ]
    iw_ok = (R.get("reverse_implied") or {}).get("implied_wacc") is not None
    for lbl, dr, fmt, dfmt, u, desc in rev_items:
        is_iw_na = (dr == dcf["rev_wacc_row"] and not iw_ok)
        ws.cell(r, 1, lbl).font = S["f_sub"]
        cb = ws.cell(r, 2, f"=DCF!B{dr}")
        cb.font, cb.alignment = S["f_link_b"], S["al_c"] if is_iw_na else S["al_r"]
        if not is_iw_na:
            cb.number_format = fmt
        cc = ws.cell(r, 3, f"=DCF!C{dr}")
        cc.font, cc.alignment, cc.number_format = S["f_link"], S["al_r"], fmt
        cd = ws.cell(r, 4, f"=DCF!D{dr}")
        cd.font, cd.alignment = S["f_link_b"], S["al_c"] if is_iw_na else S["al_r"]
        if not is_iw_na:
            cd.number_format = dfmt
        ws.cell(r, 5, u).alignment, ws.cell(r, 5).font = S["al_c"], S["f_note"]
        ws.cell(r, 6, desc).font = S["f_note"]
        style_row(ws, S, r, 6)
        r += 1

    # ---- 三、L0 建模扎实度 6 项仪表面板 ----
    rigor = R.get("rigor_check") or {}
    base_meta = R.get("base") or {}
    r += 1
    score = rigor.get("score", 0)
    mx = rigor.get("max_score", 6)
    grade = rigor.get("grade", "")
    ws.cell(
        r,
        1,
        f"三、L0 建模扎实度 {mx} 项质检仪表面板：{score}/{mx}（{grade}）｜ "
        f"P&L={base_meta.get('pnl_mode')} ｜ D&A={base_meta.get('da_mode')} ｜ NWC={base_meta.get('nwc_mode')}",
    ).font = S["f_sec"]
    r += 1
    tbl_hdr(ws, S, r, ["质检编号", "扎实度维度", "状态", "量化覆盖 / 核验明细", "门禁要求", "备注"])
    r += 1
    gate_reqs = {
        "R1": "核心分部 ≥70% 结构化驱动+依据（必过）",
        "R2": "Bottom-Up 毛利+费用→归母净利（必过）",
        "R3": "行业需求/产能+口径或锚点校验",
        "R4": "重资产滚动折旧 + 余额法NWC",
        "R5": "一致预期偏差或 YTD 桥接",
        "R6": "业务驱动情景 + ≥4来源可追溯",
        "R7": "信源≥15/25且覆盖≥4/5类(含竞品/行业) + 核心≥70%深拆 + 前瞻判断≥2（v3.3+必过）",
        "R8": "极端偏离触发时须补齐 variant_perception 预期差三问与证伪催化（v3.6+/v4.0必过）",
    }
    for ck in rigor.get("checks", []):
        cid = ck.get("id", "")
        passed = bool(ck.get("pass", False))
        ws.cell(r, 1, cid).alignment, ws.cell(r, 1).font = S["al_c"], S["f_sub"]
        ws.cell(r, 2, ck.get("name", "")).font = S["f_calc"]
        cs = ws.cell(r, 3, "PASS ✓" if passed else "WARN !")
        cs.alignment = S["al_c"]
        cs.font = S["f_pass"] if passed else S["f_warn"]
        cs.fill = S["fill_hi"] if passed else S["fill_lo"]
        ws.cell(r, 4, ck.get("detail", "")).font = S["f_calc"]
        ws.cell(r, 5, gate_reqs.get(cid, "")).font = S["f_note"]
        ws.cell(r, 6, "L0 单源镜像同算").alignment, ws.cell(r, 6).font = S["al_c"], S["f_note"]
        style_row(ws, S, r, 6)
        ws.cell(r, 3).fill = S["fill_hi"] if passed else S["fill_lo"]
        r += 1

    # ---- v3.2 研究深度与多页深拆摘要行 ----
    rdep = R.get("research_depth") or {}
    if rdep:
        r += 1
        cov_s = " / ".join(rdep.get("source_categories_covered") or []) or "待补"
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        rd_c = ws.cell(
            r, 1,
            f"研究深度仪：有效去重信源 {rdep.get('unique_source_count', rdep.get('source_count', 0))} 条（建议≥{rdep.get('recommended_min_sources', 15)}）｜ "
            f"5 类标准信源覆盖 {rdep.get('source_categories_covered_count', 0)}/{rdep.get('source_categories_total', 5)}（{cov_s}）｜ "
            f"分部深拆页 {rdep.get('deep_dive_segments_count', 0)}/{rdep.get('total_segments_count', 0)}",
        )
        rd_c.font = S["f_note"]
        rd_c.fill = S["fill_zebra"]
        rd_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
        ws.row_dimensions[r].height = 24

    # ---- 四、工作簿目录导航 ----
    r += 1
    ws.cell(r, 1, f"四、工作簿目录导航（共 {n_sheets} 张工作表）").font = S["f_sec"]
    r += 1
    nav_desc = {
        "导读": "核心估值结论、双重上市对比、现价隐含预期与 L0 扎实度仪表面板",
        "行业供需与价格": "口径裁定、方法论/换算推导、分环节需求、存量产能与扩产爬坡 INDEX 开关、供需缺口与价格传导、历史周期对照与外部锚点校验",
        "行业盘子与门店渠道": "行业 TAM 盘子、原生开闭店滚动与年均门店/单店 SSSG 活公式、外部锚点残差校验",
        "行业盘子与用户变现": "行业 TAM 盘子、原生 MAU×付费率×ARPPU 用户漏斗与流水递延收入确认活公式、外部锚点残差校验",
        "下游渗透与订单份额": "下游大盘与渗透率测算、公司市占率/出货量与 ASP 年降活公式汇总、外部锚点残差校验",
        "Assumptions": "全模型唯一蓝色输入区：全 9 种分部业务驱动、逻辑依据/来源、CAPM/A+H、D&A/CapEx/NWC 参数",
        "Income Forecast": "全 9 种分部驱动活公式 + Bottom-Up 毛利/四项费用/EBIT/NOPAT/归母净利/EPS/隐含 PE",
        "UFCF": "自适应资产滚动法 D&A / 余额法 ΔNWC / 基期过渡年折现与显式期现值",
        "WACC": "CAPM 股权成本、单/双重上市合并市值权重与完整净负债桥接",
        "DCF": "PGM + EM 双方法估值桥接、终值占比警示、现价隐含预期逆向校验",
        "Sensitivity": "全活公式二维敏感性（WACC×g 与 WACC×退出倍数，严格适配基期过渡年）",
        "Scenarios": "真实业务驱动三情景独立活公式推演与 SUMPRODUCT 概率加权中枢",
        "一致预期与校验": "模型预测 vs 市场一致预期活公式偏差（含 SBC 同口径对照）+ YTD 已披露与隐含余期桥接",
        "可比估值": "v4.0 第三支柱：同业估值倍数 P10–P90 分位与隐含每股价值带（仅作边界不与 DCF 加权）",
        "历史数据": "经披露历史财务原值与自由现金流衍生公式",
        "Sources": "S0~Sn 同源事实与研报公告来源索引",
    }
    for idx, shn in enumerate(sheet_names, 1):
        ws.cell(r, 1, f"{idx}. {shn}").font = S["f_sub"]
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        desc_s = nav_desc.get(shn, "")
        if not desc_s:
            if shn == "SOTP交叉验证":
                desc_s = "Alibaba 范式分部可比估值交叉验证与现价隐含核心业务倍数反推"
            elif shn.startswith("分部_"):
                desc_s = f"Alibaba 范式分部深拆页：上半部活公式预测（含子流），下半部商业本质/行业数据/竞品/指引"
        ws.cell(r, 2, desc_s).font = S["f_calc"]
        style_row(ws, S, r, 6)
        r += 1

    set_widths(ws, [24, 18, 14, 28, 18, 28])


# =============================================================================
# 主构建器
# =============================================================================

def _write_dcf_manifest(
    manifest_path: str,
    H: int,
    R: Dict[str, Any],
    wacc_refs: Dict[str, Any],
    inc_refs: Dict[str, Any],
    dcf_refs: Dict[str, Any],
    sens_refs: Dict[str, Optional[str]],
    scen_refs: Dict[str, Any],
    cons_refs: Optional[Dict[str, Any]] = None,
) -> None:
    """输出坐标级审计清单 audit_manifest.json，供 audit_xlsx.py --manifest 精确核验。"""
    first_inc_col = get_column_letter(3)
    last_inc_col = get_column_letter(2 + H)
    checks: List[Dict[str, Any]] = [
        {"name": "WACC", "sheet": "WACC", "cell": f"C{wacc_refs['wacc_row']}", "must_be_formula": True, "mirror_path": "wacc", "decimals": 6},
        {"name": "显式期现值 PV(Explicit)", "sheet": "DCF", "cell": "B5", "must_be_formula": True, "mirror_path": "base.pv_explicit_fcf", "decimals": 2},
        {"name": "PGM 每股价值", "sheet": "DCF", "cell": dcf_refs["pgm_vps_cell"], "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4},
        {"name": "EM 每股价值", "sheet": "DCF", "cell": dcf_refs["em_vps_cell"], "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4},
        {"name": "双方法均值每股价值", "sheet": "DCF", "cell": dcf_refs["mid_vps_cell"], "must_be_formula": True, "mirror_path": "valuation_range.base_mid", "decimals": 4},
        {"name": "PGM 终值占比", "sheet": "DCF", "cell": "B8", "must_be_formula": True, "mirror_path": "base.pgm.terminal_value_share_of_ev", "decimals": 4},
        {"name": "EM 终值占比", "sheet": "DCF", "cell": "C8", "must_be_formula": True, "mirror_path": "base.em.terminal_value_share_of_ev", "decimals": 4},
        {"name": "首年营业收入", "sheet": "Income Forecast", "cell": f"{first_inc_col}{inc_refs['tot_rev_row']}", "must_be_formula": True, "mirror_path": "base.projections[0].revenue", "decimals": 2},
        {"name": "终年营业收入", "sheet": "Income Forecast", "cell": f"{last_inc_col}{inc_refs['tot_rev_row']}", "must_be_formula": True, "mirror_path": "base.projections[-1].revenue", "decimals": 2},
    ]
    if inc_refs.get("tot_gp_row") is not None:
        checks.append({"name": "首年毛利", "sheet": "Income Forecast", "cell": f"{first_inc_col}{inc_refs['tot_gp_row']}", "must_be_formula": True, "mirror_path": "base.projections[0].gross_profit", "decimals": 2})
        checks.append({"name": "终年毛利", "sheet": "Income Forecast", "cell": f"{last_inc_col}{inc_refs['tot_gp_row']}", "must_be_formula": True, "mirror_path": "base.projections[-1].gross_profit", "decimals": 2})
    checks.append({"name": "首年 EBIT", "sheet": "Income Forecast", "cell": f"{first_inc_col}{inc_refs['ebit_row']}", "must_be_formula": True, "mirror_path": "base.projections[0].ebit", "decimals": 2})
    checks.append({"name": "终年 EBIT", "sheet": "Income Forecast", "cell": f"{last_inc_col}{inc_refs['ebit_row']}", "must_be_formula": True, "mirror_path": "base.projections[-1].ebit", "decimals": 2})
    if inc_refs.get("attr_ni_row") is not None:
        checks.append({"name": "终年归母净利润", "sheet": "Income Forecast", "cell": f"{last_inc_col}{inc_refs['attr_ni_row']}", "must_be_formula": True, "mirror_path": "base.projections[-1].attributable_net_income", "decimals": 2})
    if R.get("weighted") and R["weighted"].get("weighted_mid") is not None:
        checks.append({"name": "概率加权中枢", "sheet": "Scenarios", "cell": scen_refs["wavg_mid_cell"], "must_be_formula": True, "mirror_path": "weighted.weighted_mid", "decimals": 4})
    if sens_refs.get("pgm_base_cell"):
        checks.append({"name": "敏感性中心格 (PGM)", "sheet": "Sensitivity", "cell": sens_refs["pgm_base_cell"], "must_be_formula": True, "mirror_path": "base.pgm.value_per_share", "decimals": 4})
    if sens_refs.get("em_base_cell"):
        checks.append({"name": "敏感性中心格 (EM)", "sheet": "Sensitivity", "cell": sens_refs["em_base_cell"], "must_be_formula": True, "mirror_path": "base.em.value_per_share", "decimals": 4})
    if (R.get("reverse_implied") or {}).get("implied_wacc") is not None:
        checks.append({"name": "现价隐含 WACC [外部反推快照]", "sheet": "DCF", "cell": f"B{dcf_refs['rev_wacc_row']}", "must_be_formula": False, "mirror_path": "reverse_implied.implied_wacc", "decimals": 6, "optional": True})
    for c_idx, yr, cell_ref in (cons_refs or {}).get("ni_diff_cells") or []:
        checks.append({
            "name": f"一致预期净利偏差 ({yr}E)",
            "sheet": "一致预期与校验",
            "cell": cell_ref,
            "must_be_formula": True,
            "mirror_path": f"consensus_comparison[{c_idx}].ni_diff_pct",
            "mirror_scale": 0.01,
            "decimals": 4,
            "rel_tol_pct": 0.25,
            "abs_tol": 0.0005,
        })

    manifest = {
        "schema_version": str(R.get("schema_version", "4.0")),
        "valuation_method": "dcf",
        "checks": checks,
    }
    os.makedirs(os.path.dirname(os.path.abspath(manifest_path)), exist_ok=True)
    with open(manifest_path, "w", encoding="utf-8") as mf:
        json.dump(manifest, mf, ensure_ascii=False, indent=2)


def build_workbook(M: Dict[str, Any], out_path: str, manifest_path: Optional[str] = None) -> None:
    # 估值方法路由：非 DCF 方法延迟导入 xlsx_alt_builders 委托生成全活公式工作簿
    vmethod = resolve_valuation_method(M)
    if vmethod in ("residual_income", "rnpv", "sotp"):
        import xlsx_alt_builders  # noqa: E402
        if vmethod == "residual_income":
            xlsx_alt_builders.build_residual_income_wb(M, out_path, manifest_path=manifest_path)
        elif vmethod == "rnpv":
            xlsx_alt_builders.build_rnpv_wb(M, out_path, manifest_path=manifest_path)
        else:
            xlsx_alt_builders.build_sotp_wb(M, out_path, manifest_path=manifest_path)
        return

    # DCF 路径：先跑镜像引擎校验 schema 并计算 L0 扎实度与二分法隐含 WACC
    R = dcf_engine.run_model(M)
    years = dcf_engine.get_forecast_years(M)
    H = len(years)
    S = make_styles()

    segs = M.get("segments") or []
    has_native_drv = any(s.get("driver_type") in ("store_rollforward", "user_funnel") for s in segs)
    has_ind = bool(M.get("industry_model")) or has_native_drv
    ind_sheet_name = resolve_industry_sheet_name(M) if has_ind else None
    has_cons = bool(M.get("consensus") or M.get("ytd_bridge"))

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ws_guide = wb.create_sheet("导读")
    ws_ind = wb.create_sheet(ind_sheet_name) if has_ind and ind_sheet_name else None
    ws_ass = wb.create_sheet("Assumptions")
    ws_inc = wb.create_sheet("Income Forecast")
    ws_ufcf = wb.create_sheet("UFCF")
    ws_wacc = wb.create_sheet("WACC")
    ws_dcf = wb.create_sheet("DCF")
    ws_sens = wb.create_sheet("Sensitivity")
    ws_scen = wb.create_sheet("Scenarios")
    ws_cons = wb.create_sheet("一致预期与校验") if has_cons else None
    ws_hist = wb.create_sheet("历史数据")
    ws_src = wb.create_sheet("Sources")

    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True

    ind_refs = build_industry_sheet(ws_ind, M, S, years) if ws_ind is not None else None
    ass_refs = build_assumptions_sheet(ws_ass, M, S, years, ind_refs)
    if ws_ind is not None and ind_refs is not None:
        append_industry_driver_and_checks(ws_ind, M, S, years, ass_refs, ind_refs)
    wacc_refs = build_wacc_sheet(ws_wacc, M, S, ass_refs)
    inc_refs = build_income_sheet(ws_inc, M, S, years, ass_refs, ind_refs)
    ufcf_refs = build_ufcf_sheet(ws_ufcf, M, S, years, ass_refs, inc_refs, wacc_refs)
    dcf_refs = build_dcf_sheet(ws_dcf, M, R, S, H, ass_refs, ufcf_refs, wacc_refs)
    sens_refs = build_sensitivity_sheet(ws_sens, M, S, H, ass_refs, ufcf_refs, wacc_refs)
    scen_refs = build_scenarios_sheet(ws_scen, M, S, years, ass_refs, inc_refs, ufcf_refs, wacc_refs, ind_refs)
    cons_refs = None
    if ws_cons is not None:
        cons_refs = build_consensus_sheet(ws_cons, M, S, inc_refs, scen_refs, R=R)
    if M.get("trading_comps") and R.get("comps_band"):
        build_trading_comps_sheet(wb, S, M, R, wacc_refs, ass_refs)
    # v3.2: Alibaba 范式分部深拆页 & SOTP交叉验证 Tab
    existing_tab_names = set(wb.sheetnames)
    base_seg_projs = (R.get("base") or {}).get("segment_projections") or []
    for si, seg_cfg in enumerate(M.get("segments") or []):
        if isinstance(seg_cfg.get("deep_dive"), dict) and seg_cfg.get("deep_dive"):
            seg_res_i = base_seg_projs[si] if si < len(base_seg_projs) else {}
            inc_rev_r = inc_refs["seg_rev_rows"][si] if si < len(inc_refs.get("seg_rev_rows", [])) else None
            inc_gp_r = inc_refs["seg_gp_rows"][si] if si < len(inc_refs.get("seg_gp_rows", [])) else None
            build_segment_deep_dive_sheet(
                wb, S, seg_cfg, seg_res_i, years, M.get("unit", "亿元"),
                inc_sheet_name="Income Forecast",
                inc_rev_row=inc_rev_r, inc_gp_row=inc_gp_r,
                existing_names=existing_tab_names,
            )
    if R.get("sotp_cross_check"):
        build_sotp_cross_check_sheet(
            wb, S, M, R,
            dcf_vps=(R.get("base") or {}).get("pgm", {}).get("value_per_share"),
            existing_names=existing_tab_names,
        )
    build_historical_and_sources(ws_hist, ws_src, M, S)
    move_sources_last(wb)
    build_guide_sheet(ws_guide, M, R, S, wb.sheetnames, wacc_refs, dcf_refs, scen_refs)

    # v3.2: 全工作簿 CJK 自适应列宽与动态行高精修（根治文字截断与表头重叠）
    auto_fit_workbook(wb)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    if manifest_path:
        _write_dcf_manifest(manifest_path, H, R, wacc_refs, inc_refs, dcf_refs, sens_refs, scen_refs, cons_refs=cons_refs)
    rigor = R["rigor_check"]
    m_note = f", manifest={manifest_path}" if manifest_path else ""
    print(
        f"[build_dcf_xlsx v{R.get('schema_version', '4.0')}] OK: {out_path} ({len(wb.sheetnames)} sheets, "
        f"method=dcf, archetype={resolve_dcf_archetype(M)}, "
        f"{len(M['segments'])} segments, {H}Y horizon, L0={rigor['score']}/{rigor['max_score']}{m_note})"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="三维股票评级体系 · 机构级全行业活公式估值 Excel 生成器 v3.1 (DCF / RI / rNPV / SOTP)")
    parser.add_argument("model_json", help="model.json 路径")
    parser.add_argument("-o", "--output", required=True, help="输出 .xlsx 路径")
    parser.add_argument("--manifest", default=None, help="输出坐标级审计清单 audit_manifest.json 路径（供 audit_xlsx.py --manifest 使用）")
    args = parser.parse_args()

    with open(args.model_json, "r", encoding="utf-8") as f:
        M = json.load(f)
    build_workbook(M, args.output, manifest_path=args.manifest)


if __name__ == "__main__":
    main()
