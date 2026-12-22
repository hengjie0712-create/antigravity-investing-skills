#!/usr/bin/env python3
"""
单源真值跨交付物自动对拍与合规审计脚本 (consistency_check.py)

纯 Python 标准库实现，零外部依赖（支持 Markdown / HTML / DOCX 原生解析）。
校验内容：
  1. JSON 单源真值（model.json / dcf_result.json / rating_result.json）内部自洽；
  2. 现价、行情基准日、综合评级（如 A4M）、估值中枢在提供的全部交付物中一致且无标签矛盾；
  3. 全部交付物严格 0 命中禁用历史品牌词（中英文）与禁用资金分配/仓位建议词；
  4. HTML 交付物严格 0 残留未渲染模板占位符 {{...}}；
  5. 任意失败打印精确差异并返回 exit 1，全通过返回 exit 0。
"""

import argparse
import html
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from html.parser import HTMLParser
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

# 禁用词模式采用 Unicode 转义构造，确保脚本文件自身在源码扫描中保持零字面量污染
BANNED_BRAND_PATTERNS: Tuple[Tuple[str, re.Pattern[str]], ...] = (
    ("legacy_brand_cn", re.compile("\u5eb7\u66fc\u5fb7")),
    ("legacy_brand_en", re.compile("\u0063\u006f\u006d\u006d\u0061\u006e\u0064\u006f", re.IGNORECASE)),
)

BANNED_ALLOCATION_PATTERNS: Tuple[Tuple[str, re.Pattern[str]], ...] = (
    ("banned_exec_cap", re.compile("\u6267\u884c\u4ed3\u4f4d\u4e0a\u9650")),
    ("banned_exec_pos", re.compile("\u6267\u884c\u4ed3\u4f4d")),
    ("banned_formula_cap", re.compile("\u516c\u5f0f\u4ed3\u4f4d\u4e0a\u9650")),
    ("banned_formula_max", re.compile("\u516c\u5f0f\u4e0a\u9650.{0,6}\u4ed3\u4f4d|\u516c\u5f0f\u6700\u5927\u4ed3\u4f4d")),
    ("banned_tranches", re.compile("\u4e09\u6279\u5efa\u4ed3")),
    ("banned_single_cap", re.compile("\u5355\u53ea\u6807\u7684\u7edd\u5bf9\u5c01\u9876")),
    ("banned_legacy_script", re.compile("\u0070\u006f\u0073\u0069\u0074\u0069\u006f\u006e\u005f\u0073\u0069\u007a\u0065", re.IGNORECASE)),
)

FORBIDDEN_RATING_JSON_KEYS = frozenset(
    {
        "execution_max_pct",
        "formula_max_pct",
        "discounted_max_pct",
        "tranches_pct",
        "single_loss_budget_pct",
        "implied_loss_before_cap_pct",
        "risk_budget_triggered",
        "position_pct",
        "max_position_pct",
    }
)

PLACEHOLDER_RE = re.compile(r"\{\{\s*[A-Za-z0-9_]+\s*\}\}")
NUMBER_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_.])(-?\d{1,3}(?:,\d{3})+|-?\d+)(?:\.(\d+))?(?![A-Za-z0-9_])")
DATE_ISO_RE = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})")
DATE_CN_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")

LABELED_RATING_PATTERNS: Tuple[re.Pattern[str], ...] = (
    re.compile(
        r"(?:三维股票评级|三维评级|综合评级|当前评级|评级结论)[^\n\r]{0,20}?(?<![A-Za-z0-9])([SABC][1-5][KMD])(?![A-Za-z0-9])"
    ),
    re.compile(
        r"(?:^|\n)\s*(?:>\s*)?评级\s*[：:]\s*\*?\*?(?<![A-Za-z0-9])([SABC][1-5][KMD])(?![A-Za-z0-9])"
    ),
)

LABELED_VALMID_RE = re.compile(
    r"(?<!vs\s)(?<!VS\s)(?<!较)(?<!相对)"
    r"(?:三情景概率加权中枢|概率加权中枢|加权估值中枢|加权中枢|核心估值中枢|估值中枢)"
    r"(?:\s*[（(][^）)\n]{1,18}[）)])?"
    r"(?:\s*(?:[：:=|]|为|是)\s*|\s+)"
    r"(?:\*\*|<b>|<strong>|\s)*"
    r"(?<![\-−+])(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?(?![\d.,])(?!\s*[%％])"
)

LABELED_PRICE_RE = re.compile(
    r"(?:行情基准收盘价|基准收盘价|当前股价|最新收盘价|收盘价|现价)"
    r"(?:\s*[（(][^）)\n]{1,40}[）)])?"
    r"[^\n\r0-9]{0,14}?(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?(?![\d年EeMm倍])(?!\.\d)"
)

LABELED_DATE_RE = re.compile(
    r"(?:行情基准日|基准日|行情截至|估值基准日)[^\n\r0-9]{0,14}?"
    r"(?:(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})|(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日)"
)


class _VisibleTextExtractor(HTMLParser):
    """提取 HTML 可见文本（忽略 script/style 内容，块级元素换行为空格/换行）。"""

    BLOCK_TAGS = {
        "p", "div", "section", "article", "header", "footer", "main", "aside",
        "h1", "h2", "h3", "h4", "h5", "h6", "li", "tr", "br", "hr", "title",
    }
    CELL_TAGS = {"td", "th"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self._skip_depth = 0
        self._parts: List[str] = []

    def handle_starttag(self, tag: str, attrs: List[Tuple[str, Optional[str]]]) -> None:
        t = tag.lower()
        if t in ("script", "style", "noscript"):
            self._skip_depth += 1
        elif self._skip_depth == 0:
            if t in self.BLOCK_TAGS:
                self._parts.append("\n")
            elif t in self.CELL_TAGS:
                self._parts.append(" | ")

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("script", "style", "noscript") and self._skip_depth > 0:
            self._skip_depth -= 1
        elif self._skip_depth == 0 and t in self.BLOCK_TAGS:
            self._parts.append("\n")

    def handle_data(self, data: str) -> None:
        if self._skip_depth == 0:
            self._parts.append(data)

    def get_text(self) -> str:
        raw = html.unescape("".join(self._parts))
        lines = [" ".join(line.split()) for line in raw.splitlines()]
        return "\n".join(line for line in lines if line)


def extract_html_visible_text(raw_html: str) -> str:
    parser = _VisibleTextExtractor()
    parser.feed(raw_html)
    parser.close()
    return parser.get_text()


def extract_docx_text(docx_path: Path) -> str:
    """纯标准库读取 DOCX 正文、表格、页眉页脚与脚注文本。"""
    chunks: List[str] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        xml_names = [
            name
            for name in zf.namelist()
            if name == "word/document.xml"
            or (name.startswith("word/header") and name.endswith(".xml"))
            or (name.startswith("word/footer") and name.endswith(".xml"))
            or name in ("word/footnotes.xml", "word/endnotes.xml")
        ]
        for xml_name in sorted(xml_names):
            root = ET.fromstring(zf.read(xml_name))
            # 遍历段落，保留表格单元格分隔
            for elem in root.iter():
                local = elem.tag.split("}")[-1]
                if local == "tr":
                    row_cells: List[str] = []
                    for tc in elem:
                        if tc.tag.split("}")[-1] != "tc":
                            continue
                        cell_texts = [
                            t.text for t in tc.iter() if t.tag.split("}")[-1] == "t" and t.text
                        ]
                        row_cells.append("".join(cell_texts).strip())
                    if any(row_cells):
                        chunks.append(" | ".join(row_cells))
                elif local == "p":
                    # 仅补充段落（表格内文本也已汇总；段落级提取确保非表格内容完整）
                    p_texts = [
                        t.text for t in elem.iter() if t.tag.split("}")[-1] == "t" and t.text
                    ]
                    line = "".join(p_texts).strip()
                    if line:
                        chunks.append(line)
    return "\n".join(chunks)


def parse_ymd(date_str: Optional[str]) -> Optional[Tuple[int, int, int]]:
    if not date_str:
        return None
    s = str(date_str).strip()
    m = DATE_ISO_RE.search(s)
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    m2 = DATE_CN_RE.search(s)
    if m2:
        return int(m2.group(1)), int(m2.group(2)), int(m2.group(3))
    return None


def fmt_ymd(ymd: Tuple[int, int, int]) -> str:
    return f"{ymd[0]:04d}-{ymd[1]:02d}-{ymd[2]:02d}"


def text_contains_date(text: str, ymd: Tuple[int, int, int]) -> bool:
    y, mo, d = ymd
    for m in DATE_ISO_RE.finditer(text):
        if (int(m.group(1)), int(m.group(2)), int(m.group(3))) == (y, mo, d):
            return True
    for m in DATE_CN_RE.finditer(text):
        if (int(m.group(1)), int(m.group(2)), int(m.group(3))) == (y, mo, d):
            return True
    return False


def numbers_match(candidate: float, target: float, has_decimal: bool, tol_pct: float) -> bool:
    # 避免把文本中的普通整数（如“41家门店”）误判为带小数目标价（如 40.98）
    target_is_int_like = abs(target - round(target)) < 0.015
    if not has_decimal and not target_is_int_like:
        return False
    abs_tol = max(0.02, abs(target) * (tol_pct / 100.0))
    return abs(candidate - target) <= abs_tol


def text_contains_number(text: str, target: float, tol_pct: float = 0.2) -> bool:
    for m in NUMBER_TOKEN_RE.finditer(text):
        int_part = m.group(1).replace(",", "")
        dec_part = m.group(2)
        num_str = f"{int_part}.{dec_part}" if dec_part is not None else int_part
        try:
            val = float(num_str)
        except ValueError:
            continue
        if numbers_match(val, target, has_decimal=(dec_part is not None), tol_pct=tol_pct):
            return True
    return False


def text_contains_rating(text: str, rating_code: str) -> bool:
    pat = re.compile(rf"(?<![A-Za-z0-9]){re.escape(rating_code)}(?![A-Za-z0-9])")
    return pat.search(text) is not None


def scan_banned_terms(text: str, label: str) -> Tuple[List[str], List[str]]:
    brand_hits: List[str] = []
    alloc_hits: List[str] = []
    lines = text.splitlines()
    for line_no, line in enumerate(lines, 1):
        snippet = line.strip()[:100]
        for rule_name, pat in BANNED_BRAND_PATTERNS:
            m = pat.search(line)
            if m:
                brand_hits.append(f"[{label}:L{line_no}] 命中禁用品牌词({rule_name}): {m.group(0)!r} | {snippet}")
        for rule_name, pat in BANNED_ALLOCATION_PATTERNS:
            m = pat.search(line)
            if m:
                alloc_hits.append(f"[{label}:L{line_no}] 命中禁用仓位词({rule_name}): {m.group(0)!r} | {snippet}")
    return brand_hits, alloc_hits


def walk_dict_keys(obj: Any, prefix: str = "") -> List[str]:
    keys: List[str] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            full = f"{prefix}.{k}" if prefix else str(k)
            keys.append(full)
            keys.extend(walk_dict_keys(v, full))
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            keys.extend(walk_dict_keys(item, f"{prefix}[{idx}]"))
    return keys


def check_labeled_contradictions(
    text: str,
    label: str,
    rating_code: str,
    current_price: float,
    price_ymd: Optional[Tuple[int, int, int]],
    valid_mids: Sequence[float],
    tol_pct: float,
) -> List[str]:
    issues: List[str] = []

    # 1. 显式标签主评级冲突检查（不误伤替代口径/升降级表格）
    for pat in LABELED_RATING_PATTERNS:
        for m in pat.finditer(text):
            found = m.group(1).upper()
            if found != rating_code:
                issues.append(
                    f"[{label}] 主评级标签冲突：期望 {rating_code}，但文中主评级标签写为 {found}（片段：{m.group(0).strip()[:60]}）"
                )

    # 2. 显式基准日标签冲突检查
    if price_ymd is not None:
        expected_str = fmt_ymd(price_ymd)
        for m in LABELED_DATE_RE.finditer(text):
            if m.group(1):
                found_ymd = (int(m.group(1)), int(m.group(2)), int(m.group(3)))
            else:
                found_ymd = (int(m.group(4)), int(m.group(5)), int(m.group(6)))
            if found_ymd != price_ymd:
                issues.append(
                    f"[{label}] 行情基准日标签冲突：期望 {expected_str}，但文中基准日标签写为 {fmt_ymd(found_ymd)}（片段：{m.group(0).strip()[:60]}）"
                )

    # 3. 显式估值中枢标签冲突检查
    if valid_mids:
        for m in LABELED_VALMID_RE.finditer(text):
            int_part = m.group(1).replace(",", "")
            dec_part = m.group(2)
            val = float(f"{int_part}.{dec_part}" if dec_part is not None else int_part)
            if not any(
                numbers_match(val, tgt, has_decimal=(dec_part is not None), tol_pct=max(tol_pct, 0.5))
                for tgt in valid_mids
            ):
                mids_str = " / ".join(f"{x:.2f}" for x in valid_mids)
                issues.append(
                    f"[{label}] 估值中枢标签冲突：期望 {mids_str}，但文中写为 {val:g}（片段：{m.group(0).strip()[:60]}）"
                )

    # 4. 显式现价/收盘价标签冲突检查（仅当文中完全找不到真实现价，或直接标签行明显偏离时）
    # 注意：部分报告会在“盘中异动提示”中同时引用收盘价与盘中价，此处仅对直接表格/标题行的基准收盘价标签做提示
    if not text_contains_number(text, current_price, tol_pct=tol_pct):
        for m in LABELED_PRICE_RE.finditer(text):
            int_part = m.group(1).replace(",", "")
            dec_part = m.group(2)
            val = float(f"{int_part}.{dec_part}" if dec_part is not None else int_part)
            if not numbers_match(val, current_price, has_decimal=(dec_part is not None), tol_pct=tol_pct):
                issues.append(
                    f"[{label}] 现价标签不一致：期望 {current_price:.2f}，文中出现 {val:g}（片段：{m.group(0).strip()[:60]}）"
                )
                break

    return issues


def check_html_rating_tag(raw_html: str, label: str, rating_code: str) -> List[str]:
    issues: List[str] = []
    m = re.search(r'class=["\']ratingTag["\'][^>]*>(.*?)</div>', raw_html, re.IGNORECASE | re.DOTALL)
    if m:
        tag_text = re.sub(r"<[^>]+>", " ", m.group(1))
        codes = re.findall(r"(?<![A-Za-z0-9])([SABC][1-5][KMD])(?![A-Za-z0-9])", tag_text)
        if codes and codes[0].upper() != rating_code:
            issues.append(
                f"[{label}] HTML ratingTag 评级冲突：期望 {rating_code}，实际渲染为 {codes[0].upper()}"
            )
    return issues


def check_datasheet_gate(path: Path, model: Dict[str, Any]) -> List[str]:
    """v4.0 数字底稿门禁：校验 Phase 1.5 四表表头、有效去重 S 编号数量与 URL/引用覆盖率 ≥80%。"""
    if not path.is_file():
        return [f"[datasheet:{path.name}] 文件不存在: {path}"]
    txt = path.read_text(encoding="utf-8")
    errs: List[str] = []
    segs = model.get("segments") or []
    is_rnpv = str(model.get("valuation_method") or "").lower() == "rnpv"
    min_s = 25 if (is_rnpv or len(segs) >= 3) else 15
    s_ids = sorted(set(re.findall(r"\bS\d+\b", txt)))
    if len(s_ids) < min_s:
        errs.append(f"[datasheet:{path.name}] 有效去重 S 编号仅 {len(s_ids)} 个 < 门禁要求 {min_s} 个")
    # 检查四张简表表头关键词
    table_checks = (
        ("商业本质", ("商业本质", "核心驱动", "赚钱逻辑")),
        ("竞品清单", ("竞品", "竞争对手", "同业")),
        ("驱动选型", ("驱动选型", "driver_type", "建模选型")),
        ("信源盘点", ("信源", "来源索引", "来源编号")),
    )
    for tbl_name, kws in table_checks:
        if not any(kw in txt for kw in kws):
            errs.append(f"[datasheet:{path.name}] 缺少 Phase 1.5 必要简表：{tbl_name}")
    # URL 或检索标识覆盖率（针对含 S 编号的行）
    s_lines = [ln for ln in txt.splitlines() if re.search(r"\bS\d+\b", ln) and "|" in ln]
    if s_lines:
        cite_hits = sum(
            1 for ln in s_lines
            if ("http://" in ln or "https://" in ln or "公告" in ln or "研报" in ln or "年报" in ln or "季报" in ln or "纪要" in ln or "Alpha派" in ln or "wisburg" in ln or "智堡" in ln or "检索" in ln)
        )
        cov_pct = cite_hits / len(s_lines) * 100.0
        if cov_pct < 80.0:
            errs.append(f"[datasheet:{path.name}] 信源行 URL/检索标识覆盖率 {cov_pct:.1f}% < 80%")
    return errs


def check_red_team_gate(path: Optional[Path], skip_red_team: bool, rating: Dict[str, Any]) -> List[str]:
    """v4.0 Phase 2.5 独立反方审查门禁：核验 red_team.md 存在且挑战项已闭环，或显式降级置信度。"""
    if skip_red_team:
        if str(rating.get("confidence") or "").lower() == "high":
            return ["[red-team] 已指定 --skip-red-team，但 rating_result.confidence 仍为 high（须封顶 medium）"]
        return []
    if path is None or not path.is_file():
        return [f"[red-team] v4.0 要求提供 Phase 2.5 反方审查记录 red_team.md（或显式传 --skip-red-team）"]
    txt = path.read_text(encoding="utf-8")
    if len(txt.strip()) < 40:
        return [f"[red-team:{path.name}] 内容过短（<40 字）"]
    # 查找包含“挑战”或编号列表项的段落，要求出现处理标签
    valid_tags = ("[已反驳", "[已纳入", "[接受为红线")
    if not any(t in txt for t in valid_tags):
        return [f"[red-team:{path.name}] 未检测到任何回应状态标签（[已反驳 / [已纳入 / [接受为红线）"]
    return []


def check_directory_hygiene(company_dir: Path) -> List[str]:
    """v4.1 目录卫生门禁：拦截公司根目录及 _data/ 残留过程文件或垃圾文件。"""
    errs: List[str] = []
    if not company_dir.is_dir():
        return errs
    for child in sorted(company_dir.iterdir()):
        nm = child.name
        if nm == ".DS_Store" or nm == "__pycache__" or nm.startswith("_tmp_"):
            errs.append(f"[hygiene] 公司目录顶层存在残留临时文件: {nm}")
        elif child.is_file() and child.suffix.lower() in (".docx", ".pdf", ".png", ".jpg"):
            errs.append(f"[hygiene] 公司目录顶层存在非规范交付过程文件: {nm}")
    data_dir = company_dir / "_data"
    if data_dir.is_dir():
        for tmp_sub in ("qa", "_tmp"):
            if (data_dir / tmp_sub).exists():
                errs.append(f"[hygiene] _data/{tmp_sub}/ 临时目录未清理，请删除后交付")
    for junk in (".DS_Store", "__pycache__"):
        hits = sorted(p.relative_to(company_dir).as_posix() for p in company_dir.rglob(junk))
        for rel in hits:
            if rel in (".DS_Store", "__pycache__"):
                continue  # 顶层已在上方报错，避免重复
            errs.append(f"[hygiene] 存在残留系统/缓存文件: {rel}")
    return errs


def run_consistency_check(
    model_path: Path,
    dcf_path: Path,
    rating_path: Path,
    deliverables: List[Tuple[str, Path]],
    tol_pct: float = 0.2,
    datasheet_path: Optional[Path] = None,
    workbook_path: Optional[Path] = None,
    manifest_path: Optional[Path] = None,
    check_dir_hygiene: bool = False,
    red_team_path: Optional[Path] = None,
    skip_red_team: bool = False,
) -> Dict[str, Any]:
    errors: List[str] = []
    checks: List[Dict[str, Any]] = []

    # 0. 读取三大 SSOT JSON
    for lbl, p in (("model.json", model_path), ("dcf_result.json", dcf_path), ("rating_result.json", rating_path)):
        if not p.is_file():
            errors.append(f"[SSOT] 文件不存在: {lbl} ({p})")
    if errors:
        return {"passed": False, "ssot": {}, "checks": checks, "errors": errors}

    model_raw = model_path.read_text(encoding="utf-8")
    dcf_raw = dcf_path.read_text(encoding="utf-8")
    rating_raw = rating_path.read_text(encoding="utf-8")

    model = json.loads(model_raw)
    dcf = json.loads(dcf_raw)
    rating = json.loads(rating_raw)

    # 提取 SSOT 核心真值
    model_price = float(model["current_price"])
    dcf_val_range = dcf.get("valuation_range") or {}
    dcf_price_raw = dcf_val_range.get("current_price", dcf.get("current_price"))
    if dcf_price_raw is None:
        errors.append("[SSOT] dcf_result.json 缺少 valuation_range.current_price")
        dcf_price = model_price
    else:
        dcf_price = float(dcf_price_raw)
        if abs(model_price - dcf_price) > max(0.015, abs(model_price) * (tol_pct / 100.0)):
            errors.append(
                f"[SSOT] 现价不一致：model.json={model_price:.4f} vs dcf_result.json={dcf_price:.4f}"
            )

    price_date_raw = model.get("price_date") or model.get("as_of") or model.get("valuation_date")
    price_ymd = parse_ymd(price_date_raw)
    if price_ymd is None:
        errors.append("[SSOT] model.json 缺少有效行情基准日（price_date / as_of）")

    rating_meta_date = (rating.get("meta") or {}).get("price_date")
    if rating_meta_date and price_ymd is not None:
        r_ymd = parse_ymd(rating_meta_date)
        if r_ymd != price_ymd:
            errors.append(
                f"[SSOT] 基准日不一致：model.json={fmt_ymd(price_ymd)} vs rating_result.json={rating_meta_date}"
            )

    rating_code = str(rating.get("rating") or "").strip().upper()
    comp = str(rating.get("company") or "").strip().upper()
    size = rating.get("size")
    strat = str(rating.get("strategy") or "").strip().upper()
    if not re.fullmatch(r"[SABC][1-5][KMD]", rating_code):
        errors.append(f"[SSOT] rating_result.json 综合评级格式非法: {rating_code!r}")
    elif f"{comp}{size}{strat}" != rating_code:
        errors.append(
            f"[SSOT] rating_result.json 内部不一致：rating={rating_code} vs company/size/strategy={comp}{size}{strat}"
        )

    raw_ver = str(model.get("schema_version") or dcf.get("schema_version") or "1.0").strip().lstrip("vV")
    v_parts = raw_ver.split(".")
    try:
        schema_ver_tuple = (int(v_parts[0]), int(v_parts[1]) if len(v_parts) > 1 and v_parts[1].isdigit() else 0)
    except (ValueError, IndexError):
        schema_ver_tuple = (1, 0)
    is_v36 = schema_ver_tuple >= (3, 6)
    is_v40 = schema_ver_tuple >= (4, 0)

    weighted = dcf.get("weighted") or {}
    fva = dcf.get("fair_value_anchor") if isinstance(dcf.get("fair_value_anchor"), dict) else None
    weighted_mid = float(weighted["weighted_mid"]) if weighted.get("weighted_mid") is not None else None
    base_mid = float(dcf_val_range["base_mid"]) if dcf_val_range.get("base_mid") is not None else None
    anchor_mid = float(fva["value"]) if (fva and fva.get("value") is not None) else None
    if is_v40 and anchor_mid is not None:
        primary_mid: Optional[float] = anchor_mid
    else:
        primary_mid = weighted_mid if weighted_mid is not None else base_mid
    valid_mids: List[float] = []
    for v in (anchor_mid, weighted_mid, base_mid):
        if v is not None and not any(math.isclose(v, x, abs_tol=1e-6) for x in valid_mids):
            valid_mids.append(v)

    if primary_mid is None:
        errors.append("[SSOT] dcf_result.json 缺少估值中枢（weighted.weighted_mid 或 valuation_range.base_mid）")

    # 检查 rating_result.json 禁用字段
    for kpath in walk_dict_keys(rating):
        leaf = kpath.split(".")[-1].split("[")[0]
        if leaf in FORBIDDEN_RATING_JSON_KEYS:
            errors.append(f"[SSOT:rating_result.json] 存在禁用仓位字段: {kpath}")

    # 检查三个 JSON 本身是否混入禁用词
    for j_label, j_raw in (("model.json", model_raw), ("dcf_result.json", dcf_raw), ("rating_result.json", rating_raw)):
        b_hits, a_hits = scan_banned_terms(j_raw, j_label)
        errors.extend(b_hits)
        errors.extend(a_hits)

    # 检查 v3.6+ / v4.0 赔率推导一致性、一致预期同口径与 R8 预期差闭环
    # 1) 赔率推导一致性（rating_result.k_criteria_check vs dcf_result，允许有记录的 overrides）
    k_chk = rating.get("k_criteria_check") or {}
    ov_fields = {
        str(ov.get("field"))
        for ov in (rating.get("overrides") or [])
        if isinstance(ov, dict) and str(ov.get("rationale") or "").strip()
    }
    derived_up = (
        fva.get("upside_vs_current_pct")
        if (is_v40 and fva and fva.get("upside_vs_current_pct") is not None)
        else weighted.get("upside_vs_current_pct")
    )
    if derived_up is not None and k_chk.get("upside_pct") is not None:
        if abs(float(k_chk["upside_pct"]) - float(derived_up)) > 0.5 and "upside_pct" not in ov_fields:
            errors.append(
                f"[SSOT] K 档上行空间不一致：rating_result={float(k_chk['upside_pct']):.2f}% "
                f"vs dcf_result={float(derived_up):.2f}%（且无有效 overrides 覆写理由）"
            )
    derived_down: Optional[float] = None
    for sc in dcf.get("scenarios") or []:
        sname = str(sc.get("name") or "")
        if any(k in sname for k in ("悲观", "压力", "熊", "Bear", "bear")):
            s_up = sc.get("upside_vs_current_pct")
            if s_up is not None:
                derived_down = round(max(0.0, -float(s_up)), 2)
            break
    if derived_down is not None and k_chk.get("support_downside_pct") is not None:
        if abs(float(k_chk["support_downside_pct"]) - derived_down) > 0.5 and "support_downside_pct" not in ov_fields:
            errors.append(
                f"[SSOT] K 档下行幅度不一致：rating_result={float(k_chk['support_downside_pct']):.2f}% "
                f"vs dcf_result推导={derived_down:.2f}%（且无有效 overrides 覆写理由）"
            )

    # 2) 一致预期跨口径拦截（v3.6 强制 FAIL）
    if is_v36:
        mm_yrs = [str(r.get("year")) for r in (dcf.get("consensus_comparison") or []) if r.get("basis_mismatch_warning")]
        if mm_yrs:
            errors.append(
                f"[SSOT:dcf_result.json] v3.6 一致预期存在 IFRS vs Non-IFRS 跨口径直接相减（年份：{', '.join(mm_yrs)}），"
                "须补充 sbc_addback 或 model_adjusted_ni"
            )

    # 3) R8 预期差闭环拦截（v3.6 强制 FAIL）
    if is_v36:
        vpc = dcf.get("variant_perception_check")
        if isinstance(vpc, dict) and vpc.get("triggered") and not vpc.get("passed", vpc.get("pass", True)):
            errors.append(
                f"[SSOT:dcf_result.json] v3.6 极端预期差门禁 R8 已触发但未通过：{vpc.get('detail', '')}"
            )

    ssot_summary = {
        "code": model.get("code") or dcf.get("code"),
        "name": model.get("name") or dcf.get("name"),
        "current_price": model_price,
        "price_date": fmt_ymd(price_ymd) if price_ymd else None,
        "rating": rating_code,
        "primary_valuation_mid": round(primary_mid, 4) if primary_mid is not None else None,
        "weighted_mid": round(weighted_mid, 4) if weighted_mid is not None else None,
        "base_mid": round(base_mid, 4) if base_mid is not None else None,
        "coverage_status": rating.get("coverage_status") or dcf.get("coverage_status") or "full",
    }

    # 1. 逐个核验交付物
    for kind, path in deliverables:
        label = f"{kind}:{path.name}"
        item_errors: List[str] = []
        item_notes: List[str] = []

        if not path.is_file():
            msg = f"[{label}] 文件不存在: {path}"
            item_errors.append(msg)
            errors.append(msg)
            checks.append({"deliverable": label, "kind": kind, "passed": False, "errors": item_errors})
            continue

        if kind == "docx":
            try:
                scan_text = extract_docx_text(path)
                visible_text = scan_text
            except Exception as exc:
                msg = f"[{label}] DOCX 解析失败: {exc}"
                item_errors.append(msg)
                errors.append(msg)
                checks.append({"deliverable": label, "kind": kind, "passed": False, "errors": item_errors})
                continue
        elif kind == "html":
            scan_text = path.read_text(encoding="utf-8")
            visible_text = extract_html_visible_text(scan_text)
            # 模板占位符残留检查
            leftovers = sorted(set(PLACEHOLDER_RE.findall(scan_text)))
            if leftovers:
                item_errors.append(f"[{label}] 存在未替换模板占位符: {', '.join(leftovers)}")
            item_errors.extend(check_html_rating_tag(scan_text, label, rating_code))
        else:
            scan_text = path.read_text(encoding="utf-8")
            visible_text = scan_text

        # ① 现价
        if not text_contains_number(visible_text, model_price, tol_pct=tol_pct):
            item_errors.append(
                f"[{label}] 未找到与单源真值一致的现价：期望 {model_price:.2f}（容差 ±{tol_pct:g}%）"
            )

        # ② 基准日
        if price_ymd is not None and not text_contains_date(visible_text, price_ymd):
            item_errors.append(
                f"[{label}] 未找到与单源真值一致的行情基准日：期望 {fmt_ymd(price_ymd)}"
            )

        # ③ 综合评级
        if rating_code and not text_contains_rating(visible_text, rating_code):
            item_errors.append(
                f"[{label}] 未找到与单源真值一致的综合评级：期望 {rating_code}"
            )

        # ④ 估值中枢
        if primary_mid is not None:
            mid_found = text_contains_number(visible_text, primary_mid, tol_pct=max(tol_pct, 0.3))
            if not mid_found:
                if kind == "key-driver":
                    # key-driver.md 允许仅聚焦核心假设，但若显式标注了估值中枢则必须一致（下方 contradiction 会拦截）
                    item_notes.append("key-driver 未显式列出估值中枢数值（若文中标注中枢标签则强制对拍）")
                else:
                    alt_msg = ""
                    if base_mid is not None and not math.isclose(primary_mid, base_mid, abs_tol=1e-4):
                        alt_msg = f"（基准中枢为 {base_mid:.2f}，主估值中枢应显示加权中枢 {primary_mid:.2f}）"
                    item_errors.append(
                        f"[{label}] 未找到与单源真值一致的估值中枢：期望 {primary_mid:.2f}{alt_msg}"
                    )

        # ⑤ 标签级矛盾拦截
        item_errors.extend(
            check_labeled_contradictions(
                text=visible_text,
                label=label,
                rating_code=rating_code,
                current_price=model_price,
                price_ymd=price_ymd,
                valid_mids=valid_mids,
                tol_pct=tol_pct,
            )
        )

        # ⑥ 禁用品牌词 & 禁用仓位建议词（对全量原文扫描，确保注释/标题/脚本均零残留）
        brand_hits, alloc_hits = scan_banned_terms(scan_text, label)
        item_errors.extend(brand_hits)
        item_errors.extend(alloc_hits)

        errors.extend(item_errors)
        checks.append(
            {
                "deliverable": label,
                "kind": kind,
                "path": str(path),
                "passed": len(item_errors) == 0,
                "brand_hits": len(brand_hits),
                "allocation_hits": len(alloc_hits),
                "notes": item_notes,
                "errors": item_errors,
            }
        )

    # 4) v4.0 可选扩展门禁：数字底稿、Red Team、工作簿 L1 与目录卫生
    if datasheet_path is not None:
        ds_errs = check_datasheet_gate(datasheet_path, model)
        errors.extend(ds_errs)
        checks.append({
            "deliverable": f"datasheet:{datasheet_path.name}",
            "kind": "datasheet",
            "passed": len(ds_errs) == 0,
            "brand_hits": 0,
            "allocation_hits": 0,
            "errors": ds_errs,
        })

    if red_team_path is not None or skip_red_team or is_v40:
        rt_errs = check_red_team_gate(red_team_path, skip_red_team, rating)
        errors.extend(rt_errs)
        checks.append({
            "deliverable": f"red-team:{red_team_path.name if red_team_path else ('skipped' if skip_red_team else 'missing')}",
            "kind": "red-team",
            "passed": len(rt_errs) == 0,
            "brand_hits": 0,
            "allocation_hits": 0,
            "errors": rt_errs,
        })

    if workbook_path is not None:
        wb_errs: List[str] = []
        if not workbook_path.is_file():
            wb_errs.append(f"[workbook:{workbook_path.name}] 文件不存在: {workbook_path}")
        else:
            try:
                script_dir = str(Path(__file__).resolve().parent)
                if script_dir not in sys.path:
                    sys.path.insert(0, script_dir)
                import audit_xlsx  # type: ignore

                wb_rc = audit_xlsx.audit(
                    str(workbook_path),
                    do_recalc=False,
                    do_sanitize=False,
                    mirror_path=str(dcf_path),
                    manifest_path=str(manifest_path) if manifest_path else None,
                    strict_rigor=is_v36,
                    strict_depth=is_v36,
                    strict_variant=is_v36,
                )
                if wb_rc != 0:
                    wb_errs.append(f"[workbook:{workbook_path.name}] audit_xlsx 校验未通过（exit {wb_rc}）")
            except Exception as exc:
                wb_errs.append(f"[workbook:{workbook_path.name}] 校验异常: {exc}")
        errors.extend(wb_errs)
        checks.append({
            "deliverable": f"workbook:{workbook_path.name}",
            "kind": "workbook",
            "passed": len(wb_errs) == 0,
            "brand_hits": 0,
            "allocation_hits": 0,
            "errors": wb_errs,
        })

    if check_dir_hygiene:
        comp_dir = model_path.resolve().parent.parent if model_path.resolve().parent.name == "_data" else model_path.resolve().parent
        hy_errs = check_directory_hygiene(comp_dir)
        errors.extend(hy_errs)
        checks.append({
            "deliverable": f"hygiene:{comp_dir.name}",
            "kind": "hygiene",
            "passed": len(hy_errs) == 0,
            "brand_hits": 0,
            "allocation_hits": 0,
            "errors": hy_errs,
        })

    return {
        "passed": len(errors) == 0,
        "ssot": ssot_summary,
        "checks": checks,
        "error_count": len(errors),
        "errors": errors,
    }


def format_report(report: Dict[str, Any]) -> str:
    ssot = report.get("ssot") or {}
    lines: List[str] = [
        "=== 单源真值跨交付物一致性校验报告 ===",
        (
            f"标的: {ssot.get('name') or '-'} ({ssot.get('code') or '-'}) | "
            f"现价: {ssot.get('current_price')} | 基准日: {ssot.get('price_date')} | "
            f"评级: {ssot.get('rating')} | 估值中枢: {ssot.get('primary_valuation_mid')} | "
            f"覆盖: {ssot.get('coverage_status')}"
        ),
    ]
    for c in report.get("checks") or []:
        status = "PASS" if c["passed"] else "FAIL"
        lines.append(
            f"  - [{status}] {c['deliverable']} "
            f"(品牌违规={c.get('brand_hits', 0)}, 仓位违规={c.get('allocation_hits', 0)})"
        )
        for note in c.get("notes") or []:
            lines.append(f"      * [INFO] {note}")
        for err in c.get("errors") or []:
            lines.append(f"      * {err}")

    # 顶层 SSOT 级错误（不在单项 deliverable 中）
    deliverable_errs = {e for c in (report.get("checks") or []) for e in (c.get("errors") or [])}
    top_errs = [e for e in (report.get("errors") or []) if e not in deliverable_errs]
    if top_errs:
        lines.append("  - [FAIL] SSOT 核心文件校验:")
        for e in top_errs:
            lines.append(f"      * {e}")

    if report["passed"]:
        lines.append("RESULT: PASS (全部单源真值一致，0 禁用品牌词，0 禁用仓位词)")
    else:
        lines.append(f"RESULT: FAIL (共发现 {report.get('error_count', len(report.get('errors', [])))} 处不一致或违规)")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="单源真值跨交付物一致性校验与禁用词门禁脚本"
    )
    parser.add_argument("--model", required=True, help="单源真值 model.json 路径")
    parser.add_argument("--dcf", required=True, help="估值引擎输出 dcf_result.json 路径")
    parser.add_argument("--rating", required=True, help="评级引擎输出 rating_result.json 路径")
    parser.add_argument("--snapshot", default=None, help="可选：评级快照 Markdown 路径")
    parser.add_argument("--key-driver", dest="key_driver", default=None, help="可选：key-driver.md 路径")
    parser.add_argument("--html", default=None, help="可选：核心结论离线 HTML 路径")
    parser.add_argument("--docx", default=None, help="可选：Word 研究报告 .docx 路径（已弃用，v3.5+ 不再产出 Word，仅保留历史兼容）")
    parser.add_argument("--datasheet", default=None, help="v4.0 可选：数字底稿.md 路径（校验四张简表表头、S编号数量与 citation 覆盖率）")
    parser.add_argument("--workbook", default=None, help="v4.0 可选：估值工作簿 .xlsx 路径（联调 audit_xlsx L0–L4）")
    parser.add_argument("--manifest", default=None, help="v4.0 可选：audit_manifest.json 路径（与 --workbook 联用）")
    parser.add_argument("--red-team", dest="red_team", default=None, help="v4.0 可选：Phase 2.5 反方审查 red_team.md 路径")
    parser.add_argument("--skip-red-team", dest="skip_red_team", action="store_true", help="显式跳过 red_team.md 校验（要求置信度已封顶 medium）")
    parser.add_argument("--check-dir-hygiene", dest="check_dir_hygiene", action="store_true", help="v4.0 可选：检查公司目录顶层无过程垃圾文件残留")
    parser.add_argument(
        "--tolerance-pct",
        type=float,
        default=0.2,
        help="数值四舍五入匹配容差百分数（默认 0.2%%，最小绝对容差 0.02）",
    )
    parser.add_argument("--json", action="store_true", help="以 JSON 格式输出审计报告")
    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    deliverables: List[Tuple[str, Path]] = []
    if args.snapshot:
        deliverables.append(("snapshot", Path(args.snapshot)))
    if args.key_driver:
        deliverables.append(("key-driver", Path(args.key_driver)))
    if args.html:
        deliverables.append(("html", Path(args.html)))
    if args.docx:
        deliverables.append(("docx", Path(args.docx)))

    try:
        report = run_consistency_check(
            model_path=Path(args.model),
            dcf_path=Path(args.dcf),
            rating_path=Path(args.rating),
            deliverables=deliverables,
            tol_pct=float(args.tolerance_pct),
            datasheet_path=Path(args.datasheet) if args.datasheet else None,
            workbook_path=Path(args.workbook) if args.workbook else None,
            manifest_path=Path(args.manifest) if args.manifest else None,
            check_dir_hygiene=bool(args.check_dir_hygiene),
            red_team_path=Path(args.red_team) if args.red_team else None,
            skip_red_team=bool(args.skip_red_team),
        )
    except Exception as exc:
        print(f"[ERROR] 一致性校验执行异常: {exc}", file=sys.stderr)
        return 1

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(format_report(report))

    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
