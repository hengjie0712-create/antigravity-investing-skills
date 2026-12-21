#!/usr/bin/env python3
"""
三维股票评级体系 · Excel CJK 自适应排版引擎与 Alibaba 范式分部深拆模块 (xlsx_layout_and_deepdive.py)

职责：
  1. 精准 CJK 字符显示宽度计算与 openpyxl 自动列宽 / 动态行高引擎（auto_fit_worksheet / auto_fit_workbook）
     —— 彻底根治中文单元格文字截断、顶部/底部裁切、表头挤压与合并单元格拉宽首列问题。
  2. 多业务集团分部深拆 Tab 渲染器（build_segment_deep_dive_sheet）
     —— 上半部：季度历史（可选）+ 年度活公式预测（含 composite_streams 子流）；
        下半部：商业本质、核心判断、行业数据表、同业竞品对比、管理层指引、监管与风险。
  3. Alibaba 范式 SOTP 交叉验证 Tab（build_sotp_cross_check_sheet）
     —— 活公式计算 Low/Base/High 估值区间、相对现价空间及隐含核心业务倍数。
  4. Biotech 全管线资产清单 Tab（build_pipeline_catalog_sheet）与单药深度页（build_pipeline_deep_dive_sheet）
     —— 全量管线索引台账 + 流行病学漏斗 + 头对头临床疗效对比表 + BD 条款 + 催化剂与风险。
"""

import math
import re
import unicodedata
from typing import Any, Dict, List, Optional, Set, Tuple

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ILLEGAL_SHEET_CHARS = re.compile(r'[:\\/?*\[\]]')
WIDE_PUNCT = set("—…–·•「」『』【】《》（）①②③④⑤⑥⑦⑧⑨⑩≥≤≠±×÷→←↑↓、，。；：？！“”‘’")


def cjk_display_width(text: Any) -> float:
    """估算字符串在 Excel/LibreOffice 中的近似 ASCII 半角显示宽度。"""
    if text is None:
        return 0.0
    s = str(text)
    total = 0.0
    for ch in s:
        if ch in ("\n", "\r"):
            continue
        eaw = unicodedata.east_asian_width(ch)
        if eaw in ("W", "F"):
            total += 1.88
        elif ch in WIDE_PUNCT:
            total += 1.50 if ord(ch) > 127 else 0.96
        elif "A" <= ch <= "Z":
            total += 1.12
        elif ch == "\t":
            total += 4.0
        else:
            total += 0.96
    return total


def estimate_wrapped_lines(
    text: Any,
    col_width: float,
    safety_factor: float = 0.90,
    font_size: float = 9.5,
) -> int:
    """根据列宽与字号估算启用自动换行后的渲染行数（9.5pt 比 11pt 多容纳 ~15% 字符）。"""
    if text is None:
        return 1
    s = str(text)
    if not s:
        return 1
    scale = 11.0 / max(7.0, float(font_size))
    eff_w = max(4.0, float(col_width) * scale * safety_factor)
    total_lines = 0
    for para in s.split("\n"):
        w = cjk_display_width(para)
        if w <= 0.0:
            total_lines += 1
        else:
            total_lines += max(1, math.ceil(w / eff_w))
    return max(1, total_lines)


def estimate_required_row_height(
    text: Any,
    col_width: float,
    font_size: float = 9.5,
    is_title: bool = False,
    is_header: bool = False,
    is_note: bool = False,
    is_merged_long: bool = False,
    safety_factor: float = 0.90,
) -> float:
    """对标阿里/MiniMax 紧凑排版：估算防裁切所需最小行高（pt）。"""
    lines = estimate_wrapped_lines(text, col_width, safety_factor=safety_factor, font_size=font_size)
    if is_title or font_size >= 13.0:
        req = max(24.0, lines * 18.5 + 5.0)
    elif is_header:
        req = max(20.0, lines * 13.8 + 5.5)
    elif is_note or font_size <= 9.2:
        req = max(16.0, lines * 12.8 + 3.5)
    else:
        line_h = max(13.2, font_size * 1.38)
        req = max(17.5, lines * line_h + 3.5)
    if is_merged_long and lines >= 2:
        req += 2.5
    return min(200.0, round(req, 1))


def move_sources_last(wb: Any) -> None:
    """确保 Sources 工作表永久置于全工作簿最后一页。"""
    if "Sources" not in wb.sheetnames:
        return
    if wb.sheetnames[-1] == "Sources":
        return
    ws_src = wb["Sources"]
    wb._sheets.remove(ws_src)
    wb._sheets.append(ws_src)


def safe_sheet_name(prefix: str, raw_name: str, existing_names: Optional[Set[str]] = None, max_len: int = 31) -> str:
    """清洗并截断 Excel Sheet 名（≤31 字符且不重名）。"""
    clean_p = ILLEGAL_SHEET_CHARS.sub("", str(prefix or "")).strip()
    clean_n = ILLEGAL_SHEET_CHARS.sub("", str(raw_name or "")).strip()
    clean_n = re.sub(r"\s+", " ", clean_n)
    base = f"{clean_p}{clean_n}" if clean_p else clean_n
    if not base:
        base = "Sheet"
    cand = base[:max_len].strip()
    if existing_names is None:
        return cand
    if cand not in existing_names:
        return cand
    idx = 2
    while True:
        suf = f"_{idx}"
        trial = f"{base[:max_len - len(suf)].strip()}{suf}"
        if trial not in existing_names:
            return trial
        idx += 1


def _fill_hex(cell: Any) -> str:
    try:
        fill = cell.fill
        if fill and fill.fill_type and fill.fgColor and fill.fgColor.rgb:
            rgb = str(fill.fgColor.rgb).upper()
            return rgb[-6:] if len(rgb) >= 6 else rgb
    except Exception:
        pass
    return ""


def _is_dark_header_fill(rgb_hex: str) -> bool:
    return rgb_hex in ("1F4E79", "2E5D8A", "16365C", "0F2C59", "1B365D", "2C5282", "1E3A5F", "244062")


def _is_section_title_text(text: str) -> bool:
    s = text.strip()
    if not s:
        return False
    return bool(
        re.match(r"^(?:[一二三四五六七八九十]+、|[A-F]\.\s|\d+\.\s|注：|※|研究深度仪|口径说明：|说明：|DCF\s*交叉对照：)", s)
    )


def _auto_merge_section_titles(ws: Any, max_row: int, max_col: int, merge_top_left: Dict[Tuple[int, int], Tuple[int, int, int, int]], merged_non_tl: Set[Tuple[int, int]]) -> None:
    """前置扫描：将仅 Col 1 有文字且 Cols 2..max_col 全空的分节标题/注记行自动跨列合并，彻底防止撑爆 Col A。"""
    if max_col <= 1:
        return
    for r in range(1, max_row + 1):
        if (r, 1) in merge_top_left or (r, 1) in merged_non_tl:
            continue
        c1 = ws.cell(r, 1)
        v1 = c1.value
        if not isinstance(v1, str):
            continue
        s1 = v1.strip()
        if not s1 or s1.startswith("="):
            continue
        # 检查右侧是否全部为空且无合并占格
        all_empty = True
        for c in range(2, max_col + 1):
            if (r, c) in merge_top_left or (r, c) in merged_non_tl:
                all_empty = False
                break
            vc = ws.cell(r, c).value
            if vc is not None and str(vc).strip() != "":
                all_empty = False
                break
        if not all_empty:
            continue

        fs = float(c1.font.size) if (c1.font and c1.font.size) else 10.0
        col_hex = ""
        try:
            if c1.font and c1.font.color and c1.font.color.rgb:
                col_hex = str(c1.font.color.rgb).upper()[-6:]
        except Exception:
            pass
        is_sec_style = (fs >= 10.5 and bool(c1.font and c1.font.bold)) or (col_hex in ("1F4E79", "2E5D8A", "0F2C59") and bool(c1.font and c1.font.bold))
        if is_sec_style or _is_section_title_text(s1):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=max_col)
            merge_top_left[(r, 1)] = (1, r, max_col, r)
            for cc in range(2, max_col + 1):
                merged_non_tl.add((r, cc))
            # 仅对主节标题补浅蓝底色条（对标阿里巴巴 #D9E1F2 分区视觉），注记行保持清爽
            if is_sec_style and not (s1.startswith("注：") or s1.startswith("※") or s1.startswith("研究深度仪")):
                if not _fill_hex(c1):
                    sec_fill = PatternFill("solid", fgColor="E8EFF6")
                    for cc in range(1, max_col + 1):
                        ws.cell(r, cc).fill = sec_fill


def _percentile(vals: List[float], q: float) -> float:
    if not vals:
        return 0.0
    s = sorted(vals)
    if len(s) == 1:
        return s[0]
    pos = (len(s) - 1) * max(0.0, min(1.0, q))
    lo = int(math.floor(pos))
    hi = min(len(s) - 1, lo + 1)
    frac = pos - lo
    return s[lo] + (s[hi] - s[lo]) * frac


def _header_looks_numeric(header_txt: str) -> bool:
    if not header_txt:
        return False
    if re.search(r"\b20\d{2}[EAF]?\b", header_txt):
        return True
    num_kws = (
        "PGM", "EM", "WACC", "营收", "净利", "毛利", "EBITDA", "EBIT", "FCF", "UFCF",
        "EPS", "偏差", "完成度", "目标价", "权重", "倍数", "估值", "YoY", "PoS", "rNPV",
        "现值", "折现", "均价", "单价", "销量", "渗透率", "市值", "股价", "指标值",
        "数值", "基准值", "隐含值", "利差", "收入", "利润", "成本", "费用", "税率",
    )
    return any(k in header_txt for k in num_kws)


def auto_fit_worksheet(
    ws: Any,
    min_col_w: float = 9.0,
    max_text_col_w: float = 42.0,
    header_rows: Optional[Set[int]] = None,
    skip_width_cols: Optional[Set[int]] = None,
) -> None:
    """对标阿里巴巴/长飞标杆：紧凑统一数值列宽 + 长文本自动换行增高 + 分节标题自动跨列合并。"""
    max_row = ws.max_row or 1
    max_col = ws.max_column or 1
    if max_row <= 0 or max_col <= 0:
        return

    skip_cols = set(skip_width_cols or set())
    hdr_rows = set(header_rows or set())

    # 1. 解析所有合并单元格范围
    merge_top_left: Dict[Tuple[int, int], Tuple[int, int, int, int]] = {}
    merged_non_tl: Set[Tuple[int, int]] = set()
    for rng in list(ws.merged_cells.ranges):
        c1, r1, c2, r2 = rng.min_col, rng.min_row, rng.max_col, rng.max_row
        merge_top_left[(r1, c1)] = (c1, r1, c2, r2)
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                if (rr, cc) != (r1, c1):
                    merged_non_tl.add((rr, cc))

    # 1.5 前置自动合并孤立分节标题 / 注记行（彻底杜绝撑宽 Col A）
    _auto_merge_section_titles(ws, max_row, max_col, merge_top_left, merged_non_tl)

    # 2. 自动识别标题行 / 表头行
    detected_title_rows: Set[int] = set()
    detected_hdr_rows: Set[int] = set(hdr_rows)
    for r in range(1, max_row + 1):
        dark_cnt = 0
        non_empty_cnt = 0
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            val = cell.value
            if val is not None and str(val).strip() != "":
                non_empty_cnt += 1
            fs = float(cell.font.size) if (cell.font and cell.font.size) else 10.0
            if fs >= 13.0 and val is not None and str(val).strip() != "":
                detected_title_rows.add(r)
            if _is_dark_header_fill(_fill_hex(cell)):
                dark_cnt += 1
        if dark_cnt >= 2 or (dark_cnt >= 1 and non_empty_cnt == 1 and r not in detected_title_rows):
            if r == 1 and dark_cnt >= 1 and (1, 1) in merge_top_left:
                detected_title_rows.add(r)
            elif dark_cnt >= 2:
                detected_hdr_rows.add(r)

    # 3. 推断列角色（严格保护 numeric/年份列不被长文本劫持撑爆）
    col_role: Dict[int, str] = {}
    col_hdr_widths: Dict[int, float] = {}
    col_txt_widths: Dict[int, List[float]] = {}
    col_max_num_w: Dict[int, float] = {}

    title_str = str(ws.title)
    is_sources_sheet = any(k in title_str for k in ("Sources", "来源", "索引"))
    is_dcf_or_wacc = title_str in ("DCF", "WACC", "估值汇总")
    is_guide_sheet = title_str == "导读"

    for c in range(1, max_col + 1):
        header_txt = ""
        num_or_fml_cnt = 0
        max_hdr_w = 0.0
        max_num_w = 0.0
        txt_widths: List[float] = []
        max_non_merged_len = 0.0

        for r in range(1, max_row + 1):
            if (r, c) in merged_non_tl:
                continue
            rng_info = merge_top_left.get((r, c))
            if rng_info and rng_info[2] > rng_info[0]:
                continue  # 跳过跨列合并单元格
            v = ws.cell(r, c).value
            if v is None:
                continue
            if isinstance(v, str) and v.startswith("="):
                num_or_fml_cnt += 1
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                num_or_fml_cnt += 1
                nw = len(f"{abs(v):,.2f}") + 2.5 if abs(v) >= 1 else 8.0
                max_num_w = max(max_num_w, nw)
                continue
            s = str(v).strip()
            if not s:
                continue
            line_max = max((cjk_display_width(ln) for ln in s.split("\n")), default=0.0)
            if r in detected_hdr_rows:
                header_txt += " " + s
                max_hdr_w = max(max_hdr_w, line_max)
            else:
                txt_widths.append(line_max)
                max_non_merged_len = max(max_non_merged_len, line_max)

        col_hdr_widths[c] = max_hdr_w
        col_txt_widths[c] = txt_widths
        col_max_num_w[c] = max_num_w

        # 严格优先级裁定
        if is_sources_sheet:
            if c == 1:
                col_role[c] = "index"
            elif any(k in header_txt for k in ("来源名称", "关键信息", "来源内容", "摘要")):
                col_role[c] = "sources_content"
            elif any(k in header_txt for k in ("链接", "URL", "检索")):
                col_role[c] = "sources_url"
            elif any(k in header_txt for k in ("类别", "标签", "日期", "属性")):
                col_role[c] = "short_tag"
            else:
                col_role[c] = "normal"
        elif c == 1:
            if any(k in header_txt for k in ("编号", "序号", "#", "质检编号")) and max_non_merged_len <= 14.0:
                col_role[c] = "index"
            else:
                col_role[c] = "label"
        elif is_guide_sheet:
            if c in (2, 3, 5):
                col_role[c] = "normal"
            elif c == 4:
                col_role[c] = "long_text"
            else:
                col_role[c] = "long_text"
        elif is_dcf_or_wacc and c == 5 and any(k in header_txt for k in ("说明", "备注", "依据")):
            col_role[c] = "long_text"
        elif (any(k in header_txt for k in ("编号", "序号", "#")) and max_non_merged_len <= 14.0 and num_or_fml_cnt == 0):
            col_role[c] = "index"
        elif any(k in header_txt for k in ("说明", "依据", "逻辑", "描述", "摘要", "判断", "观点", "备注", "要点", "政策", "风险", "详情", "核心驱动", "分歧", "结论", "提示")) and num_or_fml_cnt <= 3:
            col_role[c] = "long_text"
        elif num_or_fml_cnt >= 2 or (_header_looks_numeric(header_txt) and not any(k in header_txt for k in ("说明", "依据", "摘要", "逻辑", "观点", "备注", "差异", "结论", "要点", "描述", "判断"))):
            col_role[c] = "numeric"
        elif any(k in header_txt for k in ("单位", "日期", "评级", "状态", "类别", "阶段", "置信度", "持股", "季度", "模式", "口径", "标签", "年份")) and not any(k in header_txt for k in ("说明", "依据", "摘要")):
            col_role[c] = "short_tag"
        elif any(k in header_txt for k in ("依据", "逻辑", "说明", "描述", "摘要", "判断", "观点", "备注", "要点", "政策", "风险", "详情", "核心驱动", "分歧", "结论", "提示")):
            col_role[c] = "long_text"
        else:
            col_role[c] = "normal"

    # 4. 计算紧凑目标宽度（硬性角色上下限，对齐阿里巴巴/长飞标杆）
    ROLE_BOUNDS: Dict[str, Tuple[float, float]] = {
        "index": (7.5, 10.5),
        "numeric": (12.0, 14.5),
        "short_tag": (10.0, 14.5),
        "label": (24.0, 34.0),
        "sources_content": (54.0, 62.0),
        "sources_url": (30.0, 38.0),
        "long_text": (30.0, 42.0),
        "normal": (12.5, 24.0),
    }
    if is_dcf_or_wacc:
        ROLE_BOUNDS["long_text"] = (34.0, 46.0)
        ROLE_BOUNDS["label"] = (28.0, 38.0)
    elif is_guide_sheet:
        ROLE_BOUNDS["label"] = (22.0, 26.0)
        ROLE_BOUNDS["normal"] = (14.0, 20.0)
        ROLE_BOUNDS["long_text"] = (24.0, 32.0)

    col_widths: Dict[int, float] = {}
    for c in range(1, max_col + 1):
        ltr = get_column_letter(c)
        cur_w = ws.column_dimensions[ltr].width
        cur_w = float(cur_w) if (cur_w is not None and cur_w > 0) else min_col_w
        if c in skip_cols:
            col_widths[c] = cur_w
            continue

        role = col_role.get(c, "normal")
        r_min, r_max = ROLE_BOUNDS.get(role, (min_col_w, max_text_col_w))

        if role == "numeric":
            # 数值列紧致统一（12.0–14.5，容纳千分位及2行简短表头）
            hdr_target = min(r_max, max(12.5, col_hdr_widths[c] * 0.65 + 3.0))
            num_target = max(12.5, col_max_num_w[c] + 1.5)
            desired = max(hdr_target, num_target)
            w_final = max(r_min, min(r_max, desired))
        elif role == "sources_content":
            w_final = max(r_min, min(r_max, max(cur_w, _percentile(col_txt_widths[c], 0.85) * 0.95 + 2.0)))
        elif role == "sources_url":
            w_final = max(r_min, min(r_max, max(cur_w, 30.0)))
        elif role == "label":
            p90 = _percentile(col_txt_widths[c], 0.90)
            hdr_t = col_hdr_widths[c] * 1.05 + 3.0
            desired = max(p90 * 1.02 + 2.5, hdr_t)
            if r_min <= cur_w <= r_max:
                desired = max(desired, cur_w)
            w_final = max(r_min, min(r_max, desired))
        elif role == "long_text":
            p80 = _percentile(col_txt_widths[c], 0.80)
            desired = max(p80 * 0.95 + 3.0, col_hdr_widths[c] * 1.05 + 3.0, 30.0)
            if r_min <= cur_w <= r_max:
                desired = max(desired, cur_w)
            w_final = max(r_min, min(r_max, desired))
        elif role == "index":
            w_final = max(r_min, min(r_max, max(col_hdr_widths[c] + 2.5, _percentile(col_txt_widths[c], 1.0) + 2.5)))
        elif role == "short_tag":
            p85 = _percentile(col_txt_widths[c], 0.85)
            desired = max(p85 + 2.5, col_hdr_widths[c] * 0.9 + 2.5)
            w_final = max(r_min, min(r_max, desired))
        else:
            p80 = _percentile(col_txt_widths[c], 0.80)
            desired = max(p80 + 2.5, col_hdr_widths[c] * 0.9 + 3.0)
            if r_min <= cur_w <= r_max:
                desired = max(desired, cur_w)
            w_final = max(r_min, min(r_max, desired))

        w_final = round(w_final, 1)
        ws.column_dimensions[ltr].width = w_final
        col_widths[c] = w_final

    # 5. 设置 wrap_text 并逐行精准计算最小行高（对标阿里极致收敛，非合并行 customHeight=False）
    for r in range(1, max_row + 1):
        is_title = r in detected_title_rows
        is_hdr = r in detected_hdr_rows
        cur_ht = ws.row_dimensions[r].height
        base_ht = float(cur_ht) if (cur_ht is not None and cur_ht > 0) else 0.0
        has_any_text = False
        row_has_merge = False
        req_ht = 0.0

        for c in range(1, max_col + 1):
            if (r, c) in merged_non_tl:
                continue
            cell = ws.cell(r, c)
            v = cell.value
            if v is None:
                continue
            rng_info = merge_top_left.get((r, c))
            span_multi_col = False
            span_multi_row = False
            if rng_info:
                c1, r1, c2, r2 = rng_info
                span_w = sum(col_widths.get(cc, min_col_w) for cc in range(c1, c2 + 1))
                span_multi_col = c2 > c1
                span_multi_row = r2 > r1
                if span_multi_col or span_multi_row:
                    row_has_merge = True
            else:
                span_w = col_widths.get(c, min_col_w)

            if isinstance(v, str) and v.startswith("="):
                has_any_text = True
                req_ht = max(req_ht, 20.0 if is_hdr else 17.5)
                continue

            if isinstance(v, (int, float)):
                has_any_text = True
                req_ht = max(req_ht, 20.0 if is_hdr else 17.5)
                continue

            s = str(v)
            if not s.strip():
                continue
            has_any_text = True

            font_size = float(cell.font.size) if (cell.font and cell.font.size) else 9.5
            is_italic_note = bool(cell.font and cell.font.italic and font_size <= 9.5)
            is_note = is_italic_note or (font_size <= 9.2) or (s.startswith("注：") or s.startswith("※"))

            al = cell.alignment
            # 0.84 精确抵消 LibreOffice 重算回写时的 ~8% 列宽折减，保持重算后 L6 零溢出且极致收敛
            lines_est = estimate_wrapped_lines(s, span_w, safety_factor=0.84, font_size=font_size)
            horiz = al.horizontal if al and al.horizontal else ("center" if is_hdr else "left")
            if is_title or is_hdr:
                vert = "center"
            elif lines_est >= 4 and not span_multi_row:
                vert = "top"
            else:
                vert = "center"
            cell.alignment = Alignment(
                horizontal=horiz,
                vertical=vert,
                wrap_text=True,
                indent=(al.indent if al and al.indent else 0),
            )

            if span_multi_row:
                r_span = max(1, rng_info[3] - rng_info[1] + 1)
                cell_req = estimate_required_row_height(
                    s, span_w, font_size=font_size, is_title=is_title,
                    is_header=is_hdr, is_note=is_note, is_merged_long=span_multi_col and lines_est >= 2,
                    safety_factor=0.84,
                ) / r_span
            else:
                cell_req = estimate_required_row_height(
                    s, span_w, font_size=font_size, is_title=is_title,
                    is_header=is_hdr, is_note=is_note, is_merged_long=span_multi_col and lines_est >= 2,
                    safety_factor=0.84,
                )
            req_ht = max(req_ht, cell_req)

        if has_any_text:
            min_floor = 16.5 if (r == 2) else 17.5
            final_ht = max(req_ht, min_floor)
            if not is_title and not is_hdr and not row_has_merge:
                # openpyxl 中 height=None 即输出 customHeight=False，Excel/WPS/LibreOffice 打开时自动收敛至像素级最紧高度
                ws.row_dimensions[r].height = None
            else:
                ws.row_dimensions[r].height = round(min(200.0, final_ht), 1)
        elif base_ht == 0.0 or r == 3:
            ws.row_dimensions[r].height = 7.5

    # 6. 视图与打印设置（对标阿里巴巴：关闭网格线噪点，表内细边框更清爽）
    try:
        ws.views.sheetView[0].showGridLines = False
    except Exception:
        pass
    try:
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    except Exception:
        pass


def auto_fit_workbook(wb: Any) -> None:
    """对工作簿内全部 Sheet 执行 CJK 自适应列宽与动态行高精修。"""
    for ws in wb.worksheets:
        auto_fit_worksheet(ws)


# ==============================================================================
# Alibaba 范式深拆页渲染辅助样式
# ==============================================================================

def _norm_styles(styles: Dict[str, Any]) -> Dict[str, Any]:
    """兼容 build_dcf_xlsx.make_styles() 的键名映射。"""
    if "title_fill" in styles:
        return styles
    return {
        "title_fill": styles.get("fill_navy", PatternFill("solid", fgColor="1F4E79")),
        "title_font": styles.get("f_title", Font(name="PingFang SC", size=14, bold=True, color="FFFFFF")),
        "sub_fill": styles.get("fill_sub", PatternFill("solid", fgColor="D9E2EC")),
        "sub_font": styles.get("f_note", Font(name="PingFang SC", size=9, italic=True, color="475569")),
        "sec_font": styles.get("f_sec", Font(name="PingFang SC", size=10.5, bold=True, color="1F4E79")),
        "hdr_fill": styles.get("fill_navy", PatternFill("solid", fgColor="1F4E79")),
        "hdr_font": styles.get("f_hdr", Font(name="PingFang SC", size=9.5, bold=True, color="FFFFFF")),
        "total_fill": styles.get("fill_key", PatternFill("solid", fgColor="EDF3F9")),
        "cell_font": styles.get("f_calc", Font(name="PingFang SC", size=9.5, color="16181D")),
        "bold_font": styles.get("f_calc_b", Font(name="PingFang SC", size=9.5, bold=True, color="16181D")),
        "input_font": styles.get("f_in", Font(name="PingFang SC", size=9.5, color="0000CC")),
        "link_font": styles.get("f_link", Font(name="PingFang SC", size=9.5, color="006633")),
        "note_font": styles.get("f_note", Font(name="PingFang SC", size=9, italic=True, color="5A6069")),
    }


def _thin_border() -> Border:
    s = Side(style="thin", color="CBD5E1")
    return Border(left=s, right=s, top=s, bottom=s)


def _banner_block(ws: Any, title: str, subtitle: str, ncols: int, styles: Dict[str, Any]) -> int:
    styles = _norm_styles(styles)
    ncols = max(4, ncols)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c1 = ws.cell(1, 1, title)
    c1.fill = styles["title_fill"]
    c1.font = styles["title_font"]
    c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    c2 = ws.cell(2, 1, subtitle)
    c2.fill = styles["sub_fill"]
    c2.font = styles["sub_font"]
    c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[2].height = 16.5
    return 4


def _section_hdr(ws: Any, row: int, title: str, ncols: int, styles: Dict[str, Any]) -> int:
    styles = _norm_styles(styles)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, title)
    c.font = styles["sec_font"]
    c.fill = PatternFill("solid", fgColor="EBF2F7")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[row].height = 20
    return row + 1


def _allocate_grid_spans(
    headers: List[str],
    rows_data: List[List[Any]],
    grid_widths: List[float],
) -> List[Tuple[int, int]]:
    """将 k 个逻辑表列按内容显示宽度权重，映射到 m 个网格列 (1-based 闭区间)，杜绝撑爆窄数值列。"""
    k = len(headers)
    m = len(grid_widths)
    if k <= 0 or m <= 0:
        return []
    if k >= m:
        return [(i + 1, i + 1) for i in range(k)]

    weights: List[float] = []
    short_kws = ("编号", "序号", "#", "评级", "阶段", "置信度", "日期", "季度", "单位", "YoY", "状态", "来源编号")
    long_kws = ("依据", "逻辑", "说明", "摘要", "判断", "观点", "疗效", "安全性", "风险", "要点", "定位", "核心", "表述", "指引", "缓释", "含义", "内容", "备注")
    for ci, h in enumerate(headers):
        hs = str(h or "")
        hw = cjk_display_width(hs)
        vals_w: List[float] = []
        for rd in rows_data:
            if ci < len(rd) and rd[ci] is not None:
                vs = str(rd[ci]).strip()
                if vs:
                    vals_w.append(max((cjk_display_width(ln) for ln in vs.split("\n")), default=0.0))
        p85 = _percentile(vals_w, 0.85) if vals_w else hw
        if p85 <= 11.0 and hw <= 10.0:
            w = 1.0
        elif p85 <= 22.0:
            w = 1.6
        elif p85 <= 38.0:
            w = 2.6
        else:
            w = 3.8
        if any(sk in hs for sk in short_kws) and not any(lk in hs for lk in long_kws) and p85 <= 20.0:
            w = min(w, 1.2)
        if any(lk in hs for lk in long_kws) and p85 > 12.0:
            w = max(w, 2.5)
        weights.append(w)

    total_gw = sum(grid_widths)
    total_wt = sum(weights) or float(k)
    desired = [total_gw * (w / total_wt) for w in weights]

    # 每个逻辑列先分 1 个网格列，剩余逐一分给缺口最大的列（保持左→右连续区间）
    counts = [1] * k
    remaining = m - k
    while remaining > 0:
        # 近似当前宽度（按位置连续切片估计）
        pos = 0
        best_j = 0
        best_gap = -1e9
        for j in range(k):
            cur_w = sum(grid_widths[pos:pos + counts[j]])
            pos += counts[j]
            # 对短标签列略加惩罚，优先给长文本列加跨列
            eff_des = desired[j]
            gap = eff_des - cur_w
            if gap > best_gap:
                best_gap = gap
                best_j = j
        counts[best_j] += 1
        remaining -= 1

    spans: List[Tuple[int, int]] = []
    cur = 1
    for cnt in counts:
        spans.append((cur, cur + cnt - 1))
        cur += cnt
    return spans


def _write_table(
    ws: Any,
    row: int,
    headers: List[str],
    rows_data: List[List[Any]],
    styles: Dict[str, Any],
    col_span_last: int = 1,
    col_spans: Optional[List[Tuple[int, int]]] = None,
) -> int:
    styles = _norm_styles(styles)
    bdr = _thin_border()
    use_spans = bool(col_spans and len(col_spans) == len(headers))
    if use_spans and col_spans:
        spans = col_spans
    else:
        spans = [(i + 1, i + 1) for i in range(len(headers))]
        if col_span_last > 1 and spans:
            spans[-1] = (spans[-1][0], spans[-1][0] + col_span_last - 1)

    for ci, h in enumerate(headers):
        c1, c2 = spans[ci]
        c = ws.cell(row, c1, h)
        for cc in range(c1, c2 + 1):
            sc = ws.cell(row, cc)
            sc.fill = styles["hdr_fill"]
            sc.font = styles["hdr_font"]
            sc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            sc.border = bdr
        if c2 > c1:
            ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    ws.row_dimensions[row].height = 22

    r = row + 1
    for idx, rdata in enumerate(rows_data):
        bg = PatternFill("solid", fgColor="F8FAFC") if idx % 2 == 1 else None
        for ci in range(len(headers)):
            c1, c2 = spans[ci]
            val = rdata[ci] if ci < len(rdata) else None
            c = ws.cell(r, c1, val)
            for cc in range(c1, c2 + 1):
                sc = ws.cell(r, cc)
                sc.font = styles["cell_font"]
                sc.border = bdr
                if bg:
                    sc.fill = bg
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00" if abs(val) < 10000 else "#,##0"
            elif isinstance(val, str) and val.startswith("="):
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
            if c2 > c1:
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        r += 1
    return r + 1


def _write_kv_callout(ws: Any, row: int, text: str, ncols: int, styles: Dict[str, Any], bg_hex: str = "F8FAFC") -> int:
    styles = _norm_styles(styles)
    bdr = _thin_border()
    fill = PatternFill("solid", fgColor=bg_hex)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row, 1, text)
    c.font = styles["cell_font"]
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
    for cc in range(1, ncols + 1):
        sc = ws.cell(row, cc)
        sc.fill = fill
        sc.border = bdr
    return row + 2


def _write_generic_dict_table(
    ws: Any,
    row: int,
    items: List[Any],
    styles: Dict[str, Any],
    ncols: int,
    grid_widths: Optional[List[float]] = None,
) -> int:
    """将 dict 列表自动转为整齐的表格（支持按网格列宽动态分配跨列合并）。"""
    if not items:
        return row
    if isinstance(items[0], str):
        rows = [[f"{i+1}", txt] for i, txt in enumerate(items)]
        return _write_table(ws, row, ["#", "关键内容与分析要点"], rows, styles, col_span_last=max(1, ncols - 1))
    key_map = {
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
    cols: List[str] = []
    for it in items:
        if isinstance(it, dict):
            for k in it.keys():
                if k not in cols:
                    cols.append(k)
    headers = [key_map.get(k, k) for k in cols]
    rows_data = []
    for it in items:
        if not isinstance(it, dict):
            continue
        rvals = []
        for k in cols:
            v = it.get(k, "")
            if isinstance(v, list):
                v = ", ".join(str(x) for x in v)
            rvals.append(v)
        rows_data.append(rvals)
    if grid_widths and len(headers) < len(grid_widths):
        col_spans = _allocate_grid_spans(headers, rows_data, grid_widths)
        return _write_table(ws, row, headers, rows_data, styles, col_spans=col_spans)
    span_last = max(1, ncols - len(headers) + 1) if len(headers) < ncols else 1
    return _write_table(ws, row, headers, rows_data, styles, col_span_last=span_last)


def build_segment_deep_dive_sheet(
    wb: Any,
    styles: Dict[str, Any],
    seg_cfg: Dict[str, Any],
    seg_res: Dict[str, Any],
    years: List[int],
    unit: str,
    inc_sheet_name: str = "Income Forecast",
    inc_rev_row: Optional[int] = None,
    inc_gp_row: Optional[int] = None,
    existing_names: Optional[Set[str]] = None,
) -> Any:
    """构建 Alibaba 范式分部深拆工作表：上半部量化预测（含子流），下半部定性拆解与行业/竞品表。"""
    styles = _norm_styles(styles)
    dd = seg_cfg.get("deep_dive") or {}
    seg_name = str(seg_cfg.get("name") or "分部")
    tab_raw = str(dd.get("tab_name") or seg_name[:12])
    sname = safe_sheet_name("分部_", tab_raw, existing_names=existing_names)
    if existing_names is not None:
        existing_names.add(sname)
    ws = wb.create_sheet(sname)

    ncols = max(7, len(years) + 2)
    grid_widths = [28.0, 10.5] + [13.0] * (ncols - 2)
    for gi, gw in enumerate(grid_widths, start=1):
        ws.column_dimensions[get_column_letter(gi)].width = gw

    title = f"{seg_name} · 分部深度拆解与经营模型"
    sub = f"驱动类型：{seg_res.get('driver_type', '')} | 单位：{unit} | 上半部量化预测（绿字跨表引用），下半部商业本质、行业数据与竞品对标"
    r = _banner_block(ws, title, sub, ncols, styles)

    # 一、可选历史季度表
    hq = dd.get("historical_quarters")
    if isinstance(hq, list) and hq:
        r = _section_hdr(ws, r, "一、近期季度经营与财务跟踪", ncols, styles)
        r = _write_generic_dict_table(ws, r, hq, styles, ncols, grid_widths=grid_widths)
        sec_idx = "二"
    else:
        sec_idx = "一"

    # 二、年度预测（优先绿字引用 Income Forecast）
    r = _section_hdr(ws, r, f"{sec_idx}、年度收入、毛利与子业务流拆解（{years[0]}E–{years[-1]}E）", ncols, styles)
    headers = ["指标 / 子业务流", "单位/口径"] + [f"{y}E" for y in years]
    bdr = _thin_border()
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(r, ci, h)
        c.fill = styles["hdr_fill"]
        c.font = styles["hdr_font"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bdr
    ws.row_dimensions[r].height = 26
    r += 1

    rev_row_here = r
    ws.cell(r, 1, f"{seg_name} · 总收入").font = styles["bold_font"]
    ws.cell(r, 2, unit).font = styles["cell_font"]
    revs = seg_res.get("revenues") or []
    for ti, y in enumerate(years):
        col_c = 3 + ti
        col_ltr = get_column_letter(col_c)
        inc_col_ltr = get_column_letter(3 + ti)
        if inc_rev_row is not None:
            cell = ws.cell(r, col_c, f"='{inc_sheet_name}'!{inc_col_ltr}{inc_rev_row}")
            cell.font = styles["link_font"]
        else:
            cell = ws.cell(r, col_c, revs[ti] if ti < len(revs) else 0.0)
            cell.font = styles["input_font"]
        cell.number_format = "#,##0.0"
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.border = bdr
    ws.cell(r, 1).border = bdr
    ws.cell(r, 2).border = bdr
    r += 1

    # YoY% 活公式行
    base_rev = float(seg_cfg.get("base_revenue", 0.0))
    ws.cell(r, 1, "  同比增速 YoY (%)").font = styles["cell_font"]
    ws.cell(r, 2, "%").font = styles["cell_font"]
    for ti in range(len(years)):
        col_c = 3 + ti
        cur_ltr = get_column_letter(col_c)
        if ti == 0:
            fml = f"=IF({base_rev}>0,{cur_ltr}{rev_row_here}/{base_rev}-1,\"—\")"
        else:
            prev_ltr = get_column_letter(col_c - 1)
            fml = f"=IF({prev_ltr}{rev_row_here}>0,{cur_ltr}{rev_row_here}/{prev_ltr}{rev_row_here}-1,\"—\")"
        cell = ws.cell(r, col_c, fml)
        cell.font = styles["cell_font"]
        cell.number_format = "0.0%"
        cell.alignment = Alignment(horizontal="right", vertical="center")
        cell.border = bdr
    ws.cell(r, 1).border = bdr
    ws.cell(r, 2).border = bdr
    r += 1

    # 毛利与毛利率
    gps = seg_res.get("gross_profits")
    if gps is not None:
        gp_row_here = r
        ws.cell(r, 1, f"{seg_name} · 总毛利").font = styles["bold_font"]
        ws.cell(r, 2, unit).font = styles["cell_font"]
        for ti in range(len(years)):
            col_c = 3 + ti
            inc_col_ltr = get_column_letter(3 + ti)
            if inc_gp_row is not None:
                cell = ws.cell(r, col_c, f"='{inc_sheet_name}'!{inc_col_ltr}{inc_gp_row}")
                cell.font = styles["link_font"]
            else:
                cell = ws.cell(r, col_c, gps[ti] if ti < len(gps) else 0.0)
                cell.font = styles["input_font"]
            cell.number_format = "#,##0.0"
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = bdr
        ws.cell(r, 1).border = bdr
        ws.cell(r, 2).border = bdr
        r += 1

        ws.cell(r, 1, "  综合毛利率 GM (%)").font = styles["cell_font"]
        ws.cell(r, 2, "%").font = styles["cell_font"]
        for ti in range(len(years)):
            col_c = 3 + ti
            ltr = get_column_letter(col_c)
            cell = ws.cell(r, col_c, f"=IF({ltr}{rev_row_here}<>0,{ltr}{gp_row_here}/{ltr}{rev_row_here},0)")
            cell.font = styles["cell_font"]
            cell.number_format = "0.0%"
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.border = bdr
        ws.cell(r, 1).border = bdr
        ws.cell(r, 2).border = bdr
        r += 1

    # 子业务流明细（composite_streams）
    sub_details = seg_res.get("substreams_detail") or []
    if sub_details:
        sub_cfgs = seg_cfg.get("substreams") or []
        for s_idx, sr in enumerate(sub_details):
            scfg = sub_cfgs[s_idx] if s_idx < len(sub_cfgs) else {}
            sname_sub = sr.get("name", f"子流{s_idx+1}")
            sdt = sr.get("driver_type", "")
            ws.cell(r, 1, f"  子流 {s_idx+1}：{sname_sub}（{sdt}）").font = styles["bold_font"]
            ws.cell(r, 2, unit).font = styles["cell_font"]
            s_revs = sr.get("revenues") or []
            for ti in range(len(years)):
                col_c = 3 + ti
                cell = ws.cell(r, col_c, s_revs[ti] if ti < len(s_revs) else 0.0)
                cell.font = styles["input_font"]
                cell.number_format = "#,##0.0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.border = bdr
            ws.cell(r, 1).border = bdr
            ws.cell(r, 2).border = bdr
            r += 1
            s_gms = sr.get("gross_margins")
            if s_gms is not None:
                ws.cell(r, 1, "    毛利率 (%)").font = styles["cell_font"]
                ws.cell(r, 2, "%").font = styles["cell_font"]
                for ti in range(len(years)):
                    col_c = 3 + ti
                    cell = ws.cell(r, col_c, s_gms[ti] if ti < len(s_gms) else 0.0)
                    cell.font = styles["input_font"]
                    cell.number_format = "0.0%"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.border = bdr
                ws.cell(r, 1).border = bdr
                ws.cell(r, 2).border = bdr
                r += 1
            rat = str(scfg.get("rationale") or "").strip()
            if rat:
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
                rc = ws.cell(r, 1, f"    依据：{rat}")
                rc.font = styles["note_font"]
                rc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
                r += 1

    r += 1

    # 三、商业本质
    essence = str(dd.get("business_essence") or seg_cfg.get("rationale") or "").strip()
    if essence:
        r = _section_hdr(ws, r, "商业本质与盈利模型逻辑", ncols, styles)
        r = _write_kv_callout(ws, r, essence, ncols, styles, bg_hex="EFF6FF")

    # 四、核心判断与思考
    cj = dd.get("core_judgments") or []
    if cj:
        r = _section_hdr(ws, r, "核心判断与前瞻推演", ncols, styles)
        r = _write_generic_dict_table(ws, r, cj, styles, ncols, grid_widths=grid_widths)

    # 五、行业数据表
    itables = dd.get("industry_tables") or []
    for itb in itables:
        if not isinstance(itb, dict):
            continue
        ititle = str(itb.get("title") or "行业支撑数据")
        r = _section_hdr(ws, r, ititle, ncols, styles)
        hdrs = [str(x) for x in (itb.get("headers") or [])]
        rws = itb.get("rows") or []
        if hdrs and rws:
            if len(hdrs) < len(grid_widths):
                cspans = _allocate_grid_spans(hdrs, rws, grid_widths)
                r = _write_table(ws, r, hdrs, rws, styles, col_spans=cspans)
            else:
                r = _write_table(ws, r, hdrs, rws, styles)
        if itb.get("note"):
            r = _write_kv_callout(ws, r, f"口径说明：{itb['note']}", ncols, styles, bg_hex="F8FAFC")

    # 六、同业 / 竞品对比
    comps = dd.get("competitor_benchmarks") or []
    if comps:
        r = _section_hdr(ws, r, "竞争对手与同业格局对标", ncols, styles)
        r = _write_generic_dict_table(ws, r, comps, styles, ncols, grid_widths=grid_widths)

    # 七、管理层指引与业绩会要点
    mg = dd.get("management_guidance") or []
    if mg:
        r = _section_hdr(ws, r, "管理层指引与业绩会关键表述", ncols, styles)
        r = _write_generic_dict_table(ws, r, mg, styles, ncols, grid_widths=grid_widths)

    # 八、监管与关键风险
    rr = dd.get("regulatory_and_risks") or []
    if rr:
        r = _section_hdr(ws, r, "监管政策、壁垒与关键风险", ncols, styles)
        r = _write_generic_dict_table(ws, r, rr, styles, ncols, grid_widths=grid_widths)

    ws.freeze_panes = "C5"
    return ws


def build_sotp_cross_check_sheet(
    wb: Any,
    styles: Dict[str, Any],
    M: Dict[str, Any],
    res: Dict[str, Any],
    dcf_vps: Optional[float] = None,
    existing_names: Optional[Set[str]] = None,
) -> Optional[Any]:
    """构建 Alibaba 范式「SOTP交叉验证」Tab（含活公式与隐含核心业务倍数）。"""
    styles = _norm_styles(styles)
    scc = res.get("sotp_cross_check")
    if not scc or not isinstance(scc, dict) or not scc.get("parts"):
        return None
    sname = safe_sheet_name("", "SOTP交叉验证", existing_names=existing_names)
    if existing_names is not None:
        existing_names.add(sname)
    ws = wb.create_sheet(sname)

    unit = str(M.get("unit") or f"百万{M.get('currency', 'CNY')}")
    p_cur = str(M.get("price_currency") or M.get("currency") or "CNY")
    shares = float(M["shares"])
    fx_rate = float(M.get("fx_rate", 1.0))
    cur_px = float(M["current_price"])

    ncols = 11
    m_name = str(M.get("name", ""))
    sotp_title = str(scc.get("title", "SOTP 交叉验证"))
    banner_title = sotp_title if (m_name and sotp_title.startswith(m_name)) else f"{m_name} · {sotp_title}"
    r = _banner_block(
        ws,
        banner_title,
        f"单位：{unit} | 股本：{shares:,.2f} 百万股 | 现价：{cur_px:,.2f} {p_cur} | 汇率：{fx_rate:.4f} | 全表活公式联动",
        ncols,
        styles,
    )

    r = _section_hdr(ws, r, "一、分部可比估值汇总（低 / 基准 / 高）", ncols, styles)
    headers = ["业务分部", "估值方法", "核心指标", "指标值", "持股%", "低倍数", "基准倍数", "高倍数", "低估值", "基准估值", "高估值"]
    bdr = _thin_border()
    for ci, h in enumerate(headers, start=1):
        c = ws.cell(r, ci, h)
        c.fill = styles["hdr_fill"]
        c.font = styles["hdr_font"]
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bdr
    ws.row_dimensions[r].height = 26
    r += 1

    start_data_r = r
    target_row: Optional[int] = None
    for p in scc["parts"]:
        ws.cell(r, 1, p.get("name", "")).font = styles["bold_font"]
        ws.cell(r, 2, p.get("method", "")).font = styles["cell_font"]
        ws.cell(r, 3, p.get("metric_name", "")).font = styles["cell_font"]
        mv = p.get("metric_value")
        c_mv = ws.cell(r, 4, float(mv) if mv is not None else 0.0)
        c_mv.font = styles["input_font"]
        c_mv.number_format = "#,##0.0"

        own = float(p.get("ownership", 1.0))
        c_own = ws.cell(r, 5, own)
        c_own.font = styles["input_font"]
        c_own.number_format = "0.0%"

        if mv is not None and p.get("mult_base") is not None:
            ml = float(p.get("mult_low", p["mult_base"]))
            mb = float(p["mult_base"])
            mh = float(p.get("mult_high", p["mult_base"]))
            ws.cell(r, 6, ml).number_format = "0.0\"x\""
            ws.cell(r, 7, mb).number_format = "0.0\"x\""
            ws.cell(r, 8, mh).number_format = "0.0\"x\""
            ws.cell(r, 6).font = styles["input_font"]
            ws.cell(r, 7).font = styles["input_font"]
            ws.cell(r, 8).font = styles["input_font"]
            ws.cell(r, 9, f"=D{r}*F{r}*E{r}")
            ws.cell(r, 10, f"=D{r}*G{r}*E{r}")
            ws.cell(r, 11, f"=D{r}*H{r}*E{r}")
        else:
            ws.cell(r, 6, "—")
            ws.cell(r, 7, "—")
            ws.cell(r, 8, "—")
            ws.cell(r, 9, float(p.get("value_low", p.get("value_base", 0.0)))).font = styles["input_font"]
            ws.cell(r, 10, float(p.get("value_base", 0.0))).font = styles["input_font"]
            ws.cell(r, 11, float(p.get("value_high", p.get("value_base", 0.0)))).font = styles["input_font"]
        for cc in (9, 10, 11):
            ws.cell(r, cc).number_format = "#,##0.0"
        for cc in range(1, 12):
            ws.cell(r, cc).border = bdr
            if cc >= 4:
                ws.cell(r, cc).alignment = Alignment(horizontal="right", vertical="center")
        if p.get("is_implied_target"):
            target_row = r
        r += 1
    end_data_r = r - 1

    # 合计行
    tot_r = r
    ws.cell(tot_r, 1, "分部资产合计").font = styles["bold_font"]
    for cc in (9, 10, 11):
        ltr = get_column_letter(cc)
        c = ws.cell(tot_r, cc, f"=SUM({ltr}{start_data_r}:{ltr}{end_data_r})")
        c.font = styles["bold_font"]
        c.number_format = "#,##0.0"
        c.fill = styles["total_fill"]
    for cc in range(1, 12):
        ws.cell(tot_r, cc).border = bdr
        ws.cell(tot_r, cc).fill = styles["total_fill"]
    r += 1

    # 桥接行
    nc_r = r
    ws.cell(nc_r, 1, "加：净现金及投资性资产").font = styles["cell_font"]
    for cc in (9, 10, 11):
        c = ws.cell(nc_r, cc, float(scc.get("net_cash_adjustment", 0.0)))
        c.font = styles["input_font"]
        c.number_format = "#,##0.0"
    for cc in range(1, 12):
        ws.cell(nc_r, cc).border = bdr
    r += 1

    min_r = r
    ws.cell(min_r, 1, "减：少数股东权益").font = styles["cell_font"]
    for cc in (9, 10, 11):
        c = ws.cell(min_r, cc, float(scc.get("minority_adjustment", 0.0)))
        c.font = styles["input_font"]
        c.number_format = "#,##0.0"
    for cc in range(1, 12):
        ws.cell(min_r, cc).border = bdr
    r += 1

    disc_r = r
    ws.cell(disc_r, 1, "控股折价率").font = styles["cell_font"]
    c_hd = ws.cell(disc_r, 9, float(scc.get("holding_discount", 0.0)))
    c_hd.font = styles["input_font"]
    c_hd.number_format = "0.0%"
    for cc in range(1, 12):
        ws.cell(disc_r, cc).border = bdr
    r += 1

    eq_r = r
    ws.cell(eq_r, 1, "归母股权价值").font = styles["bold_font"]
    for cc in (9, 10, 11):
        ltr = get_column_letter(cc)
        c = ws.cell(eq_r, cc, f"=({ltr}{tot_r}+{ltr}{nc_r}-{ltr}{min_r})*(1-$I${disc_r})")
        c.font = styles["bold_font"]
        c.number_format = "#,##0.0"
    for cc in range(1, 12):
        ws.cell(eq_r, cc).border = bdr
        ws.cell(eq_r, cc).fill = styles["total_fill"]
    r += 1

    vps_r = r
    ws.cell(vps_r, 1, f"每股价值 ({p_cur})").font = styles["bold_font"]
    for cc in (9, 10, 11):
        ltr = get_column_letter(cc)
        c = ws.cell(vps_r, cc, f"={ltr}{eq_r}/({shares}*{fx_rate})")
        c.font = styles["bold_font"]
        c.number_format = "#,##0.00"
    for cc in range(1, 12):
        ws.cell(vps_r, cc).border = bdr
        ws.cell(vps_r, cc).fill = PatternFill("solid", fgColor="E2EFDA")
    r += 1

    up_r = r
    ws.cell(up_r, 1, "较现价空间 (%)").font = styles["bold_font"]
    for cc in (9, 10, 11):
        ltr = get_column_letter(cc)
        c = ws.cell(up_r, cc, f"=IF({cur_px}>0,{ltr}{vps_r}/{cur_px}-1,0)")
        c.font = styles["bold_font"]
        c.number_format = "+0.0%;-0.0%;0.0%"
    for cc in range(1, 12):
        ws.cell(up_r, cc).border = bdr
    r += 2

    # 隐含核心业务倍数区块（跨列合并，避免长标签撑宽 Col A）
    if target_row is not None:
        r = _section_hdr(ws, r, "二、当前股价隐含核心业务倍数反推（Alibaba 范式）", ncols, styles)
        cur_mc = cur_px * shares * fx_rate
        tname = ws.cell(target_row, 1).value
        mname = ws.cell(target_row, 3).value

        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        ws.cell(r, 1, "当前总市值（汇报币种）").alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_mc = ws.cell(r, 4, cur_mc)
        c_mc.number_format = "#,##0.0"
        c_mc.font = styles["input_font"]
        c_mc.alignment = Alignment(horizontal="right", vertical="center")
        for cc in range(1, 6):
            ws.cell(r, cc).border = bdr
        mc_r = r
        r += 1

        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        ws.cell(r, 1, f"扣除净现金及非核心分部后「{tname}」隐含估值").alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_ev = ws.cell(r, 4, f"=D{mc_r}/(1-$I${disc_r})-J{nc_r}+J{min_r}-(J{tot_r}-J{target_row})")
        c_ev.number_format = "#,##0.0"
        c_ev.font = styles["bold_font"]
        c_ev.alignment = Alignment(horizontal="right", vertical="center")
        for cc in range(1, 6):
            ws.cell(r, cc).border = bdr
        imp_ev_r = r
        r += 1

        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
        ws.cell(r, 1, f"隐含倍数（{mname}）").alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c_im = ws.cell(r, 4, f"=IF(D{target_row}*E{target_row}>0,D{imp_ev_r}/(D{target_row}*E{target_row}),0)")
        c_im.number_format = "0.00\"x\""
        c_im.font = styles["bold_font"]
        c_im.alignment = Alignment(horizontal="right", vertical="center")
        c_ref = ws.cell(r, 6, f"基准设定：{ws.cell(target_row, 7).value}x")
        c_ref.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for cc in range(1, 9):
            ws.cell(r, cc).border = bdr
        r += 2

    if dcf_vps is not None:
        r = _write_kv_callout(
            ws, r,
            f"DCF 交叉对照：主 DCF（PGM）每股价值 = {dcf_vps:,.2f} {p_cur}；SOTP 基准每股价值 = {scc['vps_base']:,.2f} {p_cur}（区间 {scc['vps_low']:,.2f}–{scc['vps_high']:,.2f}）。",
            ncols, styles, bg_hex="EFF6FF",
        )

    if scc.get("note"):
        r = _write_kv_callout(ws, r, f"说明：{scc['note']}", ncols, styles)

    for gi, gw in enumerate([24.0, 14.5, 16.0, 12.0, 9.0, 9.0, 9.0, 9.0, 13.0, 13.0, 13.0], start=1):
        ws.column_dimensions[get_column_letter(gi)].width = gw
    ws.freeze_panes = "B5"
    return ws


def build_pipeline_catalog_sheet(
    wb: Any,
    styles: Dict[str, Any],
    M: Dict[str, Any],
    rm: Dict[str, Any],
    existing_names: Optional[Set[str]] = None,
) -> Optional[Any]:
    """构建 Biotech「全管线资产清单」台账 Tab（索引公司全部临床与临床前药物）。"""
    styles = _norm_styles(styles)
    catalog = rm.get("pipeline_catalog")
    if not isinstance(catalog, list) or not catalog:
        return None
    sname = safe_sheet_name("", "全管线资产清单", existing_names=existing_names)
    if existing_names is not None:
        existing_names.add(sname)
    ws = wb.create_sheet(sname)

    ncols = 9
    r = _banner_block(
        ws,
        f"{M.get('name', '')} · 全管线资产清单台账（共 {len(catalog)} 项）",
        "完整索引公司已上市、NDA/BLA、III期、II期、I期及临床前核心管线，避免二梯队打包遗漏",
        ncols,
        styles,
    )
    r = _section_hdr(ws, r, "一、全管线研发进展、权益结构与建模覆盖矩阵", ncols, styles)
    headers = ["编号/代号", "药物名称", "靶点/技术平台", "核心适应症", "最高阶段", "权益/合作方", "近期催化/读出", "是否单独入模", "说明与来源"]
    rows_data = []
    for idx, it in enumerate(catalog):
        if not isinstance(it, dict):
            continue
        sids = it.get("source_ids") or ([it["source_id"]] if it.get("source_id") else [])
        note_str = str(it.get("note") or it.get("rationale") or "")
        if sids:
            note_str = f"{note_str} [{','.join(str(x) for x in sids)}]".strip()
        rows_data.append([
            it.get("code") or f"P-{idx+1:02d}",
            it.get("name", ""),
            it.get("target") or it.get("modality", ""),
            it.get("indication", ""),
            it.get("stage", ""),
            it.get("rights") or it.get("partner", ""),
            it.get("next_catalyst", ""),
            "是" if it.get("in_rnpv_model", True) else "否（定性跟踪）",
            note_str,
        ])
    r = _write_table(ws, r, headers, rows_data, styles)
    for gi, gw in enumerate([10.0, 16.0, 14.0, 18.0, 13.0, 14.0, 18.0, 11.0, 32.0], start=1):
        ws.column_dimensions[get_column_letter(gi)].width = gw
    ws.freeze_panes = "C5"
    return ws


def build_pipeline_deep_dive_sheet(
    wb: Any,
    styles: Dict[str, Any],
    pipe_cfg: Dict[str, Any],
    pipe_res: Dict[str, Any],
    years: List[int],
    unit: str,
    shares: float,
    fx_rate: float,
    existing_names: Optional[Set[str]] = None,
) -> Any:
    """构建 Biotech 单药/适应症深度分析 Tab（含流行病学漏斗 + 头对头临床对比表 + 全周期现金流）。"""
    styles = _norm_styles(styles)
    dd = pipe_cfg.get("deep_dive") or {}
    pname = str(pipe_cfg.get("name") or "管线")
    tab_raw = str(dd.get("tab_name") or pname[:12])
    sname = safe_sheet_name("管线_", tab_raw, existing_names=existing_names)
    if existing_names is not None:
        existing_names.add(sname)
    ws = wb.create_sheet(sname)

    ncols = max(8, min(12, len(years) + 2))
    grid_widths = [26.0] + [12.0] * (ncols - 1)
    for gi, gw in enumerate(grid_widths, start=1):
        ws.column_dimensions[get_column_letter(gi)].width = gw
    r = _banner_block(
        ws,
        f"{pname} · 单管线深度拆解与临床商业化模型",
        f"适应症：{pipe_res.get('indication', '')} | 阶段：{pipe_res.get('stage', '')} | PoS：{pipe_res.get('pos', 0)*100:.0f}% | 单位：{unit}",
        ncols,
        styles,
    )

    # 一、核心 rNPV 汇总卡片
    r = _section_hdr(ws, r, "一、单管线商业化与 rNPV 核心参数汇总", ncols, styles)
    sum_rows = [
        ["上市 / 峰值 / LOE 年", f"{pipe_res.get('launch_year')} / {pipe_res.get('peak_year')} / {pipe_res.get('loe_year')}", "PoS 成功概率", f"{pipe_res.get('pos', 0)*100:.1f}%", "未调整峰值销售", f"{pipe_res.get('peak_unadj_sales', 0):,.1f}"],
        ["风险调整峰值销售", f"{pipe_res.get('risk_adj_peak_sales', 0):,.1f}", "单管线 rNPV", f"{pipe_res.get('rnpv', 0):,.1f}", "每股贡献 (交易币种)", f"{pipe_res.get('rnpv_per_share', 0):,.2f}"],
    ]
    r = _write_table(ws, r, ["指标1", "数值1", "指标2", "数值2", "指标3", "数值3"], sum_rows, styles, col_spans=_allocate_grid_spans(["指标1", "数值1", "指标2", "数值2", "指标3", "数值3"], sum_rows, grid_widths))

    # 二、商业本质
    essence = str(dd.get("business_essence") or pipe_cfg.get("rationale") or "").strip()
    if essence:
        r = _section_hdr(ws, r, "二、临床价值与商业本质判断", ncols, styles)
        r = _write_kv_callout(ws, r, essence, ncols, styles, bg_hex="EFF6FF")

    # 三、核心判断
    cj = dd.get("core_judgments") or []
    if cj:
        r = _section_hdr(ws, r, "核心判断与差异化优势", ncols, styles)
        r = _write_generic_dict_table(ws, r, cj, styles, ncols, grid_widths=grid_widths)

    # 四、流行病学漏斗步骤
    epi_steps = dd.get("epidemiology_steps") or []
    if epi_steps:
        r = _section_hdr(ws, r, "流行病学目标患者漏斗拆解", ncols, styles)
        r = _write_generic_dict_table(ws, r, epi_steps, styles, ncols, grid_widths=grid_widths)

    # 五、头对头临床疗效与安全性对比
    comp_eff = dd.get("competitor_efficacy_table") or []
    if comp_eff:
        r = _section_hdr(ws, r, "竞品头对头临床疗效、安全性与定价对比", ncols, styles)
        r = _write_generic_dict_table(ws, r, comp_eff, styles, ncols, grid_widths=grid_widths)

    # 六、BD 授权合作条款
    bd = dd.get("bd_deal_terms")
    if bd:
        r = _section_hdr(ws, r, "BD 合作授权与里程碑条款", ncols, styles)
        if isinstance(bd, str):
            r = _write_kv_callout(ws, r, bd, ncols, styles)
        elif isinstance(bd, dict):
            r = _write_generic_dict_table(ws, r, [{"项目": k, "内容": v} for k, v in bd.items()], styles, ncols, grid_widths=grid_widths)

    # 七、全周期现金流快照
    r = _section_hdr(ws, r, f"全周期风险调整收入与现金流轨迹（{years[0]}E–{years[-1]}E，{unit}）", ncols, styles)
    # 若预测期较长，横向分块或展示完整年份（此处完整横向展示）
    cf_hdrs = ["科目"] + [f"{y}E" for y in years]
    cf_rows = [
        ["爬坡/LOE 系数"] + [round(x, 3) for x in (pipe_res.get("yearly_curve_factors") or [])],
        ["风险调整销售收入"] + [round(x, 1) for x in (pipe_res.get("yearly_risk_adj_sales") or [])],
        ["里程碑现金流"] + [round(x, 1) for x in (pipe_res.get("yearly_milestones") or [])],
        ["研发费用支出"] + [round(x, 1) for x in (pipe_res.get("yearly_rd_costs") or [])],
        ["管线净现金流 CF"] + [round(x, 1) for x in (pipe_res.get("yearly_cf") or [])],
        ["折现现值 PV(CF)"] + [round(x, 1) for x in (pipe_res.get("yearly_pv_cf") or [])],
    ]
    r = _write_table(ws, r, cf_hdrs, cf_rows, styles)

    # 八、管理层指引 / 催化剂与风险
    mg = dd.get("management_guidance") or []
    if mg:
        r = _section_hdr(ws, r, "管理层指引与重要催化", ncols, styles)
        r = _write_generic_dict_table(ws, r, mg, styles, ncols, grid_widths=grid_widths)

    risks = dd.get("catalysts_and_risks") or dd.get("regulatory_and_risks") or []
    if risks:
        r = _section_hdr(ws, r, "关键催化日历与临床/监管风险", ncols, styles)
        r = _write_generic_dict_table(ws, r, risks, styles, ncols, grid_widths=grid_widths)

    ws.freeze_panes = "B5"
    return ws
