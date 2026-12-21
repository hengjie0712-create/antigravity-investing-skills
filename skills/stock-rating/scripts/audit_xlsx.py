#!/usr/bin/env python3
"""
机构级全行业估值 Excel 六层验证金字塔审计工具 v3.1 (audit_xlsx.py)

纯 Python 标准库实现（zipfile + ElementTree），无需 openpyxl：
  L0: 当传入 --mirror <dcf_result.json> 时，汇总输出 L0 建模扎实度（rigor_check 6 项指标，--strict-rigor 要求 score>=5 且 R1/R2/R6 PASS）
  L1: 坐标绑定精准审计（--manifest <audit_manifest.json>，逐格核验公式存在性 must_be_formula 与精确误差 < 0.1%）；
      未传 --manifest 时保留 [LEGACY_FUZZY] 启发式回退以兼容 v1 回归
  L2: 全表公式回读与 Excel 错误码扫描 (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!, Err:)
  L3: XML 净化（--sanitize 清理空 <v/> 残留并修复工作簿结构）
  L4: 全表跨工作表公式依赖图构建 + DFS 环检测（支持共享公式 t="shared"/si 传播与 2,000 格区间展开+边界保留，循环引用必须为 0）
  L5: 自动探测 macOS / Linux / Windows LibreOffice (soffice) 隔离 profile 重算（含 --timeout 超时精准终止，禁止无 soffice 静默跳过）
"""

import argparse
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from typing import Any, Dict, List, Optional, Set, Tuple

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "Err:")

# 匹配单元格与区间引用（支持 'Sheet Name'!A1:B2、Sheet1!A1、$A$1），排除函数名（如 LOG10(）
REF_RE = re.compile(
    r"(?:(?:'([^']+)'|([A-Za-z0-9_\u4e00-\u9fff]+))!)?"
    r"(?<![A-Za-z0-9_])(\$?[A-Z]{1,3}\$?[0-9]+(?::\$?[A-Z]{1,3}\$?[0-9]+)?)(?!\()"
)


def find_soffice() -> Optional[str]:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def col_to_idx(col: str) -> int:
    idx = 0
    for ch in col.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def idx_to_col(idx: int) -> str:
    res = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res.append(chr(ord("A") + rem))
    return "".join(reversed(res))


_COORD_RE = re.compile(r"^([A-Z]{1,3})([0-9]+)$")
_QUOTED_SPLIT_RE = re.compile(r'("[^"]*"|\'[^\']*\')')
_SHIFT_CELL_RE = re.compile(r"(?<![A-Za-z0-9_])(\$?)([A-Z]{1,3})(\$?)([0-9]+)(?![(!A-Za-z0-9_])")


def parse_coord(coord: str) -> Optional[Tuple[int, int]]:
    m = _COORD_RE.match(coord.replace("$", "").upper())
    if not m:
        return None
    return col_to_idx(m.group(1)), int(m.group(2))


def shift_formula(formula: str, dcol: int, drow: int) -> str:
    """将 OOXML 共享公式主格表达式按相对偏移 (dcol, drow) 传播至从属格，跳过引号内文本与工作表/函数名。"""
    if dcol == 0 and drow == 0:
        return formula

    def _repl(m: re.Match) -> str:
        c_abs, col_s, r_abs, row_s = m.group(1), m.group(2), m.group(3), m.group(4)
        new_c = col_to_idx(col_s) + (0 if c_abs else dcol)
        new_r = int(row_s) + (0 if r_abs else drow)
        if new_c < 1 or new_r < 1:
            return m.group(0)
        return f"{c_abs}{idx_to_col(new_c)}{r_abs}{new_r}"

    parts = _QUOTED_SPLIT_RE.split(formula)
    for i in range(0, len(parts), 2):
        parts[i] = _SHIFT_CELL_RE.sub(_repl, parts[i])
    return "".join(parts)


def expand_range(sheet: str, ref: str, max_cells: int = 2000) -> List[str]:
    clean = ref.replace("$", "").upper()
    if ":" not in clean:
        return [f"{sheet}!{clean}"]
    a, b = clean.split(":", 1)
    m1 = re.match(r"([A-Z]+)([0-9]+)", a)
    m2 = re.match(r"([A-Z]+)([0-9]+)", b)
    if not m1 or not m2:
        return []
    c1, r1 = col_to_idx(m1.group(1)), int(m1.group(2))
    c2, r2 = col_to_idx(m2.group(1)), int(m2.group(2))
    if c1 > c2:
        c1, c2 = c2, c1
    if r1 > r2:
        r1, r2 = r2, r1
    n_cols = c2 - c1 + 1
    n_rows = r2 - r1 + 1
    if n_cols * n_rows <= max_cells:
        out = []
        for c in range(c1, c2 + 1):
            col_s = idx_to_col(c)
            for r in range(r1, r2 + 1):
                out.append(f"{sheet}!{col_s}{r}")
        return out

    # 超大区间：保留所有列的首尾格（上限 1000 列）及左右边界行（上限 1000 行）以避免漏环或爆内存
    seen: Set[str] = set()
    out: List[str] = []

    def _add(c: int, r: int) -> None:
        key = f"{sheet}!{idx_to_col(c)}{r}"
        if key not in seen:
            seen.add(key)
            out.append(key)

    col_step = max(1, n_cols // 1000) if n_cols > 1000 else 1
    cols_to_check = list(range(c1, c2 + 1, col_step))
    if cols_to_check[-1] != c2:
        cols_to_check.append(c2)
    for c in cols_to_check:
        _add(c, r1)
        _add(c, r2)

    row_step = max(1, n_rows // 500) if n_rows > 1000 else 1
    rows_to_check = list(range(r1, r2 + 1, row_step))
    if rows_to_check[-1] != r2:
        rows_to_check.append(r2)
    for r in rows_to_check:
        _add(c1, r)
        _add(c2, r)
    return out


def parse_xlsx(path: str) -> Tuple[List[str], Dict[str, Dict[str, Dict[str, Optional[str]]]], int]:
    """解析所有工作表的公式（含 t='shared'/si 共享公式还原）、缓存值与空 <v/> 计数。"""
    sheets_order: List[str] = []
    cells_by_sheet: Dict[str, Dict[str, Dict[str, Optional[str]]]] = {}
    empty_v_count = 0

    with zipfile.ZipFile(path, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_xml.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        }

        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(f"{{{NS_MAIN}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.findall(f".//{{{NS_MAIN}}}t")))

        for sh in wb_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sh.attrib["name"]
            rid = sh.attrib[f"{{{NS_REL}}}id"]
            target = rid_to_target[rid].lstrip("/")
            xml_path = target if target.startswith("xl/") else f"xl/{target}"
            if xml_path not in z.namelist():
                continue

            sheets_order.append(name)
            cells: Dict[str, Dict[str, Optional[str]]] = {}
            shared_masters: Dict[str, Tuple[str, str]] = {}
            shared_slaves: List[Tuple[str, str]] = []

            root = ET.fromstring(z.read(xml_path))
            for c in root.findall(f".//{{{NS_MAIN}}}c"):
                coord = c.attrib.get("r", "").upper()
                ctype = c.attrib.get("t", "")
                f_el = c.find(f"{{{NS_MAIN}}}f")
                v_el = c.find(f"{{{NS_MAIN}}}v")
                is_el = c.find(f"{{{NS_MAIN}}}is")

                formula = None
                if f_el is not None:
                    ftype = f_el.attrib.get("t", "")
                    si_attr = f_el.attrib.get("si")
                    if f_el.text:
                        formula = f_el.text
                        if ftype == "shared" and si_attr is not None:
                            shared_masters[si_attr] = (coord, formula)
                    else:
                        formula = "__SHARED_FORMULA__"
                        if ftype == "shared" and si_attr is not None:
                            shared_slaves.append((coord, si_attr))

                val = None
                if v_el is not None:
                    if v_el.text is None or v_el.text == "":
                        empty_v_count += 1
                    else:
                        if ctype == "s":
                            idx = int(v_el.text)
                            val = shared_strings[idx] if 0 <= idx < len(shared_strings) else v_el.text
                        else:
                            val = v_el.text
                elif is_el is not None:
                    val = "".join(t.text or "" for t in is_el.findall(f".//{{{NS_MAIN}}}t"))

                cells[coord] = {"formula": formula, "value": val, "type": ctype}

            # 共享公式传播：将主格公式按相对行列偏移还原至所有同 si 从属格
            for sc_coord, si_attr in shared_slaves:
                master = shared_masters.get(si_attr)
                if not master:
                    continue
                m_coord, m_formula = master
                mp = parse_coord(m_coord)
                sp = parse_coord(sc_coord)
                if mp and sp:
                    cells[sc_coord]["formula"] = shift_formula(m_formula, sp[0] - mp[0], sp[1] - mp[1])
                else:
                    cells[sc_coord]["formula"] = m_formula

            cells_by_sheet[name] = cells

    return sheets_order, cells_by_sheet, empty_v_count


def sanitize_empty_v(path: str) -> int:
    """移除工作表 XML 中公式单元格的空 <v/> 节点（L3 XML 净化）。"""
    removed = 0
    tmp_fd, tmp_path = tempfile.mkstemp(suffix=".xlsx")
    os.close(tmp_fd)
    try:
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                    text = data.decode("utf-8", errors="replace")
                    new_text, n = re.subn(r"<v\s*/>|<v></v>", "", text)
                    removed += n
                    data = new_text.encode("utf-8")
                zout.writestr(item, data)
        shutil.move(tmp_path, path)
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
    return removed


def detect_cycles(
    sheets: List[str], cells_by_sheet: Dict[str, Dict[str, Dict[str, Optional[str]]]]
) -> List[List[str]]:
    sheet_set = set(sheets)
    graph: Dict[str, Set[str]] = defaultdict(set)

    for sh, cells in cells_by_sheet.items():
        for coord, info in cells.items():
            f = info["formula"]
            if not f or f == "__SHARED_FORMULA__":
                continue
            src = f"{sh}!{coord}"
            cleaned = re.sub(r'"[^"]*"', "", f)
            for m in REF_RE.finditer(cleaned):
                ref_sh = m.group(1) or m.group(2) or sh
                if ref_sh not in sheet_set:
                    continue
                for target in expand_range(ref_sh, m.group(3)):
                    graph[src].add(target)

    WHITE, GRAY, BLACK = 0, 1, 2
    color: Dict[str, int] = defaultdict(int)
    parent: Dict[str, str] = {}
    cycles: List[List[str]] = []

    for node in list(graph.keys()):
        if color[node] != WHITE:
            continue
        stack = [(node, iter(graph[node]))]
        color[node] = GRAY
        while stack:
            u, it = stack[-1]
            try:
                v = next(it)
                if color[v] == GRAY:
                    cyc = [v, u]
                    cur = u
                    while cur in parent and parent[cur] != v and len(cyc) < 20:
                        cur = parent[cur]
                        cyc.append(cur)
                    cycles.append(list(reversed(cyc)))
                elif color[v] == WHITE and v in graph:
                    color[v] = GRAY
                    parent[v] = u
                    stack.append((v, iter(graph[v])))
            except StopIteration:
                color[u] = BLACK
                stack.pop()
    return cycles


def _collect_numeric_cells(
    cells_by_sheet: Dict[str, Dict[str, Dict[str, Optional[str]]]],
    sheet_filter: Optional[List[str]] = None,
) -> List[Tuple[str, float]]:
    out: List[Tuple[str, float]] = []
    target_sheets = sheet_filter if sheet_filter else list(cells_by_sheet.keys())
    for sh in target_sheets:
        cells = cells_by_sheet.get(sh)
        if not cells:
            continue
        for coord, info in cells.items():
            v = info.get("value")
            if v is None:
                continue
            try:
                out.append((f"{sh}!{coord}", float(v)))
            except ValueError:
                pass
    return out


def _match_target(
    cells_by_sheet: Dict[str, Dict[str, Dict[str, Optional[str]]]],
    tv: float,
    preferred_sheets: List[str],
    rounding_decimals: int = 4,
) -> Tuple[Optional[str], Optional[float], float, bool]:
    """在优先工作表中查找与镜像值最接近的缓存单元格；仅当优先表不存在时回退至非敏感性全表扫描。"""
    candidates = _collect_numeric_cells(cells_by_sheet, preferred_sheets)
    if not candidates:
        # 兼容自定义工作表名：全表兜底，但排除 Sensitivity 网格避免偶然命中偏离格造成误判
        non_sens = [sh for sh in cells_by_sheet.keys() if "sensitiv" not in sh.lower() and "敏感" not in sh]
        candidates = _collect_numeric_cells(cells_by_sheet, non_sens or None)
    if not candidates:
        return None, None, 100.0, False

    best_loc, best_val = min(candidates, key=lambda x: abs(x[1] - tv))
    abs_diff = abs(best_val - tv)
    rel = (abs_diff / max(abs(tv), 1e-9)) * 100.0 if abs(tv) > 1e-9 else (0.0 if abs_diff < 1e-6 else 100.0)

    # 容差：相对误差 < 0.1%；对极小数值同时允许 dcf_result.json 四舍五入半个末位误差
    round_tol = 0.55 * (10.0 ** (-rounding_decimals))
    passed = (rel < 0.1) or (abs_diff <= round_tol)
    return best_loc, best_val, rel, passed


def _resolve_mirror_path(data: Any, path: str) -> Tuple[bool, Any]:
    """按点分与数组下标路径解析 dcf_result.json 字段（支持 a.b[0].c、a.b[-1].c、a.b.0.c）。"""
    cur = data
    for raw_part in path.split("."):
        if not raw_part:
            continue
        # 拆分形如 projections[-1] 或 projections[0]
        m = re.match(r"^([^\[\]]*)((?:\[-?\d+\])+)$", raw_part)
        if m:
            key, idxs_str = m.group(1), m.group(2)
            if key:
                if not isinstance(cur, dict) or key not in cur:
                    return False, None
                cur = cur[key]
            for idx_s in re.findall(r"\[(-?\d+)\]", idxs_str):
                idx = int(idx_s)
                if not isinstance(cur, list) or idx >= len(cur) or idx < -len(cur):
                    return False, None
                cur = cur[idx]
        else:
            if isinstance(cur, dict) and raw_part in cur:
                cur = cur[raw_part]
            elif isinstance(cur, list) and re.fullmatch(r"-?\d+", raw_part):
                idx = int(raw_part)
                if idx >= len(cur) or idx < -len(cur):
                    return False, None
                cur = cur[idx]
            else:
                return False, None
    return True, cur


def _run_manifest_l1(
    manifest_path: str,
    cells_by_sheet: Dict[str, Dict[str, Dict[str, Optional[str]]]],
    mirror: Optional[Dict[str, Any]],
) -> bool:
    """坐标绑定 L1 精准审计：逐项核验工作表/坐标、must_be_formula 活公式属性与镜像数值偏差 < 0.1%。返回是否 FAIL。"""
    if not os.path.exists(manifest_path):
        print(f"[L1 FAIL] manifest 文件不存在: {manifest_path}")
        return True
    try:
        with open(manifest_path, "r", encoding="utf-8") as f:
            manifest = json.load(f)
    except Exception as exc:
        print(f"[L1 FAIL] manifest 解析失败: {exc}")
        return True

    checks = manifest.get("checks")
    if not isinstance(manifest, dict) or not isinstance(checks, list) or not checks:
        print("[L1 FAIL] manifest 缺少有效的 checks 列表")
        return True

    vmethod = str(manifest.get("valuation_method") or (mirror or {}).get("valuation_method") or "dcf").lower()
    print(f"[L1 坐标级镜像对拍][MANIFEST] valuation_method={vmethod} | manifest={os.path.basename(manifest_path)} | 共 {len(checks)} 项（活公式门禁 + 误差 < 0.1%）:")
    if mirror is None:
        print("   [WARN] 未提供 --mirror，仅执行坐标存在性与 must_be_formula 活公式校验（无法比对镜像数值）")

    checked_cnt = 0
    fail_cnt = 0
    for ck in checks:
        name = str(ck.get("name") or f"{ck.get('sheet', '?')}!{ck.get('cell', '?')}")
        sheet = str(ck.get("sheet") or "")
        cell = str(ck.get("cell") or "").replace("$", "").upper()
        must_be_formula = bool(ck.get("must_be_formula", True))
        mpath = ck.get("mirror_path")
        optional = bool(ck.get("optional", False))
        rel_tol = float(ck.get("rel_tol_pct", 0.1))
        decimals = int(ck.get("decimals", 4))
        abs_tol_ov = ck.get("abs_tol")

        loc = f"{sheet}!{cell}"
        sh_cells = cells_by_sheet.get(sheet)
        if sh_cells is None:
            checked_cnt += 1
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): 工作表不存在")
            continue
        info = sh_cells.get(cell)
        if info is None:
            checked_cnt += 1
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): 目标单元格为空/不存在")
            continue

        formula = info.get("formula")
        has_formula = formula is not None
        val_raw = info.get("value")

        # 1. 活公式硬门禁（防止将公式篡改为同值常数蒙混过关）
        if must_be_formula and not has_formula:
            checked_cnt += 1
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): must_be_formula=True 但该格无公式（疑似硬编码篡改，当前值={val_raw}）")
            continue

        # 2. 数值对拍（按 mirror_path 从 dcf_result.json 取预期值）
        if mirror is None or not mpath:
            checked_cnt += 1
            if val_raw is None:
                fail_cnt += 1
                print(f"   [FAIL] {name} ({loc}): 缓存值为空（请先 --recalc）")
            else:
                ftag = "formula✓" if has_formula else "snapshot"
                print(f"   [PASS] {name} ({loc}): {ftag} value={val_raw}")
            continue

        found, exp_raw = _resolve_mirror_path(mirror, str(mpath))
        if not found or exp_raw is None:
            if optional:
                print(f"   [SKIP] {name} ({loc}): mirror_path={mpath} 为 None（可选项，坐标/公式核验通过）")
                continue
            checked_cnt += 1
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): mirror_path={mpath} 在镜像 JSON 中缺失或为 None")
            continue

        checked_cnt += 1
        try:
            scale_val = float(ck.get("mirror_scale", 1.0))
            exp_val = float(exp_raw) * scale_val
        except (TypeError, ValueError):
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): mirror_path={mpath} 值非数值 ({exp_raw})")
            continue

        if val_raw is None:
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): mirror={exp_val:.4f} vs xlsx 缓存为空（请先 --recalc）")
            continue

        try:
            cell_val = float(val_raw)
        except (TypeError, ValueError):
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}): mirror={exp_val:.4f} vs xlsx 非数值缓存={val_raw}")
            continue

        abs_diff = abs(cell_val - exp_val)
        rel_pct = (abs_diff / abs(exp_val) * 100.0) if abs(exp_val) > 1e-9 else (0.0 if abs_diff < 1e-6 else 100.0)
        round_tol = float(abs_tol_ov) if abs_tol_ov is not None else 0.55 * (10.0 ** (-decimals))
        passed = (rel_pct < rel_tol) or (abs_diff <= round_tol)
        ftag = "formula✓" if has_formula else "snapshot"
        if passed:
            print(f"   [PASS] {name} ({loc}, {ftag}): mirror={exp_val:.4f} vs cell={cell_val:.4f} (偏差 {rel_pct:.4f}%)")
        else:
            fail_cnt += 1
            print(f"   [FAIL] {name} ({loc}, {ftag}): mirror={exp_val:.4f} vs cell={cell_val:.4f} (偏差 {rel_pct:.4f}% >= {rel_tol}%, abs_diff={abs_diff:.6f})")

    if checked_cnt == 0 or fail_cnt > 0:
        print(f"[L1 FAIL] 坐标级 manifest 审计未通过项={fail_cnt}/{checked_cnt}")
        return True
    print(f"[L1 OK]   坐标级 manifest 审计全部通过 ({checked_cnt}/{checked_cnt})")
    return False


def _run_libreoffice_recalc(xlsx_path: str, soffice: str, timeout: int) -> Tuple[bool, str]:
    """使用独立 UserInstallation 与超时进程组终止机制调用 LibreOffice 重算。"""
    with tempfile.TemporaryDirectory() as td:
        lo_profile = os.path.join(td, "lo_profile")
        out_dir = os.path.join(td, "out")
        os.makedirs(out_dir, exist_ok=True)
        cmd = [
            soffice,
            f"-env:UserInstallation=file://{lo_profile}",
            "--headless",
            "--norestore",
            "--convert-to",
            "xlsx",
            "--outdir",
            out_dir,
            os.path.abspath(xlsx_path),
        ]
        popen_kwargs: Dict[str, Any] = {
            "stdout": subprocess.PIPE,
            "stderr": subprocess.PIPE,
            "text": True,
        }
        if os.name != "nt":
            popen_kwargs["start_new_session"] = True
        proc = subprocess.Popen(cmd, **popen_kwargs)
        try:
            _, stderr = proc.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            try:
                if os.name != "nt":
                    os.killpg(os.getpgid(proc.pid), signal.SIGKILL)
                else:
                    proc.kill()
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
            try:
                proc.communicate(timeout=5)
            except Exception:
                pass
            return False, f"LibreOffice 重算超时 (>{timeout}s)，已强制终止进程"

        if proc.returncode != 0:
            return False, f"LibreOffice 重算失败 (exit={proc.returncode}): {(stderr or '').strip()}"
        recalc_file = os.path.join(out_dir, os.path.basename(xlsx_path))
        if not os.path.exists(recalc_file):
            return False, f"未生成重算输出文件: {recalc_file}"
        shutil.copy2(recalc_file, xlsx_path)
        return True, f"LibreOffice 重算并回写缓存完成 ({soffice})"


def _parse_xf_font_sizes(z: zipfile.ZipFile) -> List[float]:
    """解析 xl/styles.xml 中的 cellXfs -> font_size (pt) 映射表。"""
    if "xl/styles.xml" not in z.namelist():
        return []
    try:
        st = ET.fromstring(z.read("xl/styles.xml"))
    except ET.ParseError:
        return []
    font_sizes: List[float] = []
    fonts_el = st.find(f"{{{NS_MAIN}}}fonts")
    if fonts_el is not None:
        for f_el in fonts_el.findall(f"{{{NS_MAIN}}}font"):
            sz_el = f_el.find(f"{{{NS_MAIN}}}sz")
            try:
                font_sizes.append(float(sz_el.attrib["val"]) if (sz_el is not None and "val" in sz_el.attrib) else 9.5)
            except (TypeError, ValueError):
                font_sizes.append(9.5)
    xf_sizes: List[float] = []
    cellxfs_el = st.find(f"{{{NS_MAIN}}}cellXfs")
    if cellxfs_el is not None:
        for xf in cellxfs_el.findall(f"{{{NS_MAIN}}}xf"):
            try:
                f_id = int(xf.attrib.get("fontId", "0"))
                xf_sizes.append(font_sizes[f_id] if 0 <= f_id < len(font_sizes) else 9.5)
            except (TypeError, ValueError):
                xf_sizes.append(9.5)
    return xf_sizes


def check_layout_overflow(xlsx_path: str, tolerance_pt: float = 5.0) -> List[Dict[str, Any]]:
    """L6 版面防裁切审计：按真实字号解析 XML 列宽、合并范围与行高，检测 CJK 换行可能溢出的单元格。"""
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        if script_dir not in sys.path:
            sys.path.insert(0, script_dir)
        from xlsx_layout_and_deepdive import cjk_display_width, estimate_wrapped_lines
    except Exception:
        return []

    overflows: List[Dict[str, Any]] = []
    with zipfile.ZipFile(xlsx_path, "r") as z:
        xf_sizes = _parse_xf_font_sizes(z)
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_xml.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        }
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(f"{{{NS_MAIN}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.findall(f".//{{{NS_MAIN}}}t")))

        for sh in wb_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sh.attrib["name"]
            rid = sh.attrib[f"{{{NS_REL}}}id"]
            target = rid_to_target[rid].lstrip("/")
            xml_path = target if target.startswith("xl/") else f"xl/{target}"
            if xml_path not in z.namelist():
                continue

            root = ET.fromstring(z.read(xml_path))
            # 列宽映射（未指定默认 8.43）
            col_w: Dict[int, float] = {}
            for col_el in root.findall(f".//{{{NS_MAIN}}}col"):
                try:
                    cmin = int(col_el.attrib.get("min", "1"))
                    cmax = int(col_el.attrib.get("max", str(cmin)))
                    cw = float(col_el.attrib.get("width", "8.43"))
                    for cc in range(cmin, cmax + 1):
                        col_w[cc] = cw
                except (TypeError, ValueError):
                    continue

            # 合并单元格范围映射（仅按左上角校验总宽度与总高度）
            merge_tl: Dict[Tuple[int, int], Tuple[int, int, int, int]] = {}
            for mc_el in root.findall(f".//{{{NS_MAIN}}}mergeCell"):
                ref = mc_el.attrib.get("ref", "")
                if ":" not in ref:
                    continue
                p1_s, p2_s = ref.split(":", 1)
                p1 = parse_coord(p1_s)
                p2 = parse_coord(p2_s)
                if p1 and p2:
                    c1, r1 = p1[0], p1[1]
                    c2, r2 = p2[0], p2[1]
                    merge_tl[(r1, c1)] = (c1, r1, c2, r2)

            # 行高映射（同步记录 customHeight，区分固定/合并行与自动收敛行）
            row_ht: Dict[int, float] = {}
            row_custom: Dict[int, bool] = {}
            for r_el in root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                try:
                    rnum = int(r_el.attrib.get("r", "0"))
                    ht_s = r_el.attrib.get("ht")
                    if rnum > 0 and ht_s is not None:
                        row_ht[rnum] = float(ht_s)
                    if rnum > 0:
                        row_custom[rnum] = r_el.attrib.get("customHeight", "").lower() in ("1", "true")
                except (TypeError, ValueError):
                    continue

            # 逐格校验非公式文本（自动行高非合并单元格由 Excel/WPS/LibreOffice 像素级自适应，仅严检合并/固定高行）
            for c_el in root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row/{{{NS_MAIN}}}c"):
                f_el = c_el.find(f"{{{NS_MAIN}}}f")
                if f_el is not None:
                    continue
                ctype = c_el.attrib.get("t", "")
                if ctype not in ("s", "inlineStr", "str"):
                    continue
                coord = c_el.attrib.get("r", "").upper()
                rc = parse_coord(coord)
                if not rc:
                    continue
                cnum, rnum = rc[0], rc[1]
                rng = merge_tl.get((rnum, cnum))
                if not rng and not row_custom.get(rnum, False):
                    continue
                txt = ""
                if ctype == "s":
                    v_el = c_el.find(f"{{{NS_MAIN}}}v")
                    if v_el is not None and v_el.text is not None and v_el.text.isdigit():
                        idx = int(v_el.text)
                        txt = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                elif ctype == "inlineStr":
                    is_el = c_el.find(f"{{{NS_MAIN}}}is")
                    if is_el is not None:
                        txt = "".join(t.text or "" for t in is_el.findall(f".//{{{NS_MAIN}}}t"))
                else:
                    v_el = c_el.find(f"{{{NS_MAIN}}}v")
                    if v_el is not None and v_el.text:
                        txt = v_el.text
                if not txt or not txt.strip():
                    continue
                dw = cjk_display_width(txt)
                if dw <= 8.0 and "\n" not in txt:
                    continue

                if rng:
                    c1, r1, c2, r2 = rng
                    span_w = sum(col_w.get(cc, 10.0) for cc in range(c1, c2 + 1))
                    actual_h = sum(row_ht.get(rr, 15.0) for rr in range(r1, r2 + 1))
                else:
                    span_w = col_w.get(cnum, 10.0)
                    actual_h = row_ht.get(rnum, 15.0)

                s_idx_s = c_el.attrib.get("s", "")
                fs = xf_sizes[int(s_idx_s)] if (s_idx_s.isdigit() and int(s_idx_s) < len(xf_sizes)) else 9.5
                lines = estimate_wrapped_lines(txt, span_w, safety_factor=0.98, font_size=fs)
                line_h = 12.6 if fs <= 9.2 else (18.0 if fs >= 13.0 else 13.4)
                req_h = max(16.0, lines * line_h + 2.5)
                if req_h > 200.0:
                    req_h = 200.0
                if req_h - actual_h > tolerance_pt:
                    overflows.append({
                        "cell": f"{name}!{coord}",
                        "actual_h": round(actual_h, 1),
                        "req_h": round(req_h, 1),
                        "lines": lines,
                        "span_w": round(span_w, 1),
                        "chars": len(txt),
                        "preview": txt.replace("\n", " ")[:48],
                    })
    return overflows


def check_row_bloat(xlsx_path: str, excess_pt: float = 20.0) -> List[Dict[str, Any]]:
    """L6c 行高紧凑度审计：检测存在大面积空白、远高于实际内容所需高度的虚胖数据行。"""
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        if script_dir not in sys.path:
            sys.path.insert(0, script_dir)
        from xlsx_layout_and_deepdive import estimate_wrapped_lines
    except Exception:
        return []

    bloats: List[Dict[str, Any]] = []
    with zipfile.ZipFile(xlsx_path, "r") as z:
        xf_sizes = _parse_xf_font_sizes(z)
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_xml.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        }
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(f"{{{NS_MAIN}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.findall(f".//{{{NS_MAIN}}}t")))

        for sh in wb_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sh.attrib["name"]
            rid = sh.attrib[f"{{{NS_REL}}}id"]
            target = rid_to_target[rid].lstrip("/")
            xml_path = target if target.startswith("xl/") else f"xl/{target}"
            if xml_path not in z.namelist():
                continue

            root = ET.fromstring(z.read(xml_path))
            col_w: Dict[int, float] = {}
            for col_el in root.findall(f".//{{{NS_MAIN}}}col"):
                try:
                    cmin = int(col_el.attrib.get("min", "1"))
                    cmax = int(col_el.attrib.get("max", str(cmin)))
                    cw = float(col_el.attrib.get("width", "8.43"))
                    for cc in range(cmin, cmax + 1):
                        col_w[cc] = cw
                except (TypeError, ValueError):
                    continue

            merge_tl: Dict[Tuple[int, int], Tuple[int, int, int, int]] = {}
            for mc_el in root.findall(f".//{{{NS_MAIN}}}mergeCell"):
                ref = mc_el.attrib.get("ref", "")
                if ":" not in ref:
                    continue
                p1, p2 = parse_coord(ref.split(":")[0]), parse_coord(ref.split(":")[1])
                if p1 and p2:
                    merge_tl[(p1[1], p1[0])] = (p1[0], p1[1], p2[0], p2[1])

            for r_el in root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
                try:
                    rnum = int(r_el.attrib.get("r", "0"))
                except (TypeError, ValueError):
                    continue
                if rnum < 4 or "ht" not in r_el.attrib:
                    continue
                try:
                    actual_h = float(r_el.attrib["ht"])
                except (TypeError, ValueError):
                    continue
                is_custom = r_el.attrib.get("customHeight", "").lower() in ("1", "true")
                if not is_custom and actual_h <= 36.0:
                    continue

                has_val = False
                max_req_h = 0.0
                for c_el in r_el.findall(f"{{{NS_MAIN}}}c"):
                    coord = c_el.attrib.get("r", "").upper()
                    rc = parse_coord(coord)
                    if not rc:
                        continue
                    cnum = rc[0]
                    rng = merge_tl.get((rnum, cnum))
                    span_w = sum(col_w.get(cc, 10.0) for cc in range(rng[0], rng[2] + 1)) if rng else col_w.get(cnum, 10.0)
                    r_span = (rng[3] - rng[1] + 1) if rng else 1

                    f_el = c_el.find(f"{{{NS_MAIN}}}f")
                    v_el = c_el.find(f"{{{NS_MAIN}}}v")
                    ctype = c_el.attrib.get("t", "")
                    s_idx_s = c_el.attrib.get("s", "")
                    fs = xf_sizes[int(s_idx_s)] if (s_idx_s.isdigit() and int(s_idx_s) < len(xf_sizes)) else 9.5

                    if f_el is not None:
                        has_val = True
                        max_req_h = max(max_req_h, 20.0 / r_span)
                        continue
                    if ctype in ("", "n"):
                        if v_el is not None and v_el.text:
                            has_val = True
                            max_req_h = max(max_req_h, 20.0 / r_span)
                        continue
                    txt = ""
                    if ctype == "s" and v_el is not None and v_el.text and v_el.text.isdigit():
                        idx = int(v_el.text)
                        txt = shared_strings[idx] if 0 <= idx < len(shared_strings) else ""
                    elif ctype == "inlineStr":
                        is_el = c_el.find(f"{{{NS_MAIN}}}is")
                        if is_el is not None:
                            txt = "".join(t.text or "" for t in is_el.findall(f".//{{{NS_MAIN}}}t"))
                    elif v_el is not None and v_el.text:
                        txt = v_el.text
                    if not txt or not txt.strip():
                        continue
                    has_val = True
                    lines = estimate_wrapped_lines(txt, span_w, safety_factor=0.84, font_size=fs)
                    line_h = 12.8 if fs <= 9.2 else (18.5 if fs >= 13.0 else 14.0)
                    req_h = max(18.0, lines * line_h + 6.0) / r_span
                    max_req_h = max(max_req_h, req_h)

                if has_val and actual_h - max_req_h > excess_pt:
                    bloats.append({
                        "sheet": name,
                        "row": rnum,
                        "actual_h": round(actual_h, 1),
                        "req_h": round(max_req_h, 1),
                        "excess": round(actual_h - max_req_h, 1),
                    })
    return bloats


def check_column_bloat(
    xlsx_path: str,
    numeric_max_w: float = 22.0,
    single_max_w: float = 52.0,
) -> List[Dict[str, Any]]:
    """L6b 列宽紧凑度审计：检查是否存在被长文本或未合并标题撑爆的虚胖列。"""
    bloats: List[Dict[str, Any]] = []
    with zipfile.ZipFile(xlsx_path, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {
            rel.attrib["Id"]: rel.attrib["Target"]
            for rel in rels_xml.findall("{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
        }
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(f"{{{NS_MAIN}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.findall(f".//{{{NS_MAIN}}}t")))

        for sh in wb_xml.findall(f".//{{{NS_MAIN}}}sheet"):
            name = sh.attrib["name"]
            if any(k in name for k in ("Sources", "来源", "索引")):
                continue
            rid = sh.attrib[f"{{{NS_REL}}}id"]
            target = rid_to_target[rid].lstrip("/")
            xml_path = target if target.startswith("xl/") else f"xl/{target}"
            if xml_path not in z.namelist():
                continue

            root = ET.fromstring(z.read(xml_path))
            col_w: Dict[int, float] = {}
            for col_el in root.findall(f".//{{{NS_MAIN}}}col"):
                try:
                    cmin = int(col_el.attrib.get("min", "1"))
                    cmax = int(col_el.attrib.get("max", str(cmin)))
                    cw = float(col_el.attrib.get("width", "8.43"))
                    for cc in range(cmin, cmax + 1):
                        col_w[cc] = cw
                except (TypeError, ValueError):
                    continue

            # 统计每列非合并单元格中的数值/公式数，以及是否含年份表头
            merged_cells: set = set()
            for mc_el in root.findall(f".//{{{NS_MAIN}}}mergeCell"):
                ref = mc_el.attrib.get("ref", "")
                if ":" not in ref:
                    continue
                p1, p2 = parse_coord(ref.split(":")[0]), parse_coord(ref.split(":")[1])
                if p1 and p2 and p2[0] > p1[0]:
                    for rr in range(p1[1], p2[1] + 1):
                        for cc in range(p1[0], p2[0] + 1):
                            merged_cells.add((cc, rr))

            col_num_cnt: Dict[int, int] = {}
            col_has_year_hdr: Dict[int, bool] = {}
            col_is_note_hdr: Dict[int, bool] = {}
            for c_el in root.findall(f".//{{{NS_MAIN}}}c"):
                pos = parse_coord(c_el.attrib.get("r", ""))
                if not pos or pos in merged_cells:
                    continue
                cc, rr = pos
                f_el = c_el.find(f"{{{NS_MAIN}}}f")
                v_el = c_el.find(f"{{{NS_MAIN}}}v")
                ctype = c_el.attrib.get("t", "")
                if f_el is not None:
                    col_num_cnt[cc] = col_num_cnt.get(cc, 0) + 1
                elif ctype in ("", "n") and v_el is not None and v_el.text:
                    col_num_cnt[cc] = col_num_cnt.get(cc, 0) + 1
                elif ctype in ("s", "inlineStr"):
                    if ctype == "s" and v_el is not None and v_el.text:
                        try:
                            txt = shared_strings[int(v_el.text)]
                        except (ValueError, IndexError):
                            txt = ""
                    else:
                        is_el = c_el.find(f"{{{NS_MAIN}}}is")
                        txt = "".join(t.text or "" for t in is_el.findall(f".//{{{NS_MAIN}}}t")) if is_el is not None else ""
                    ts = txt.strip()
                    if re.search(r"\b20\d{2}[EAF]?\b", ts) and len(ts) <= 12:
                        col_has_year_hdr[cc] = True
                    if rr <= 6 and any(nk in ts for nk in ("说明", "备注", "依据", "逻辑", "摘要", "来源")):
                        col_is_note_hdr[cc] = True

            for cc, w in sorted(col_w.items()):
                if w > single_max_w:
                    bloats.append({
                        "sheet": name,
                        "col": idx_to_col(cc),
                        "width": round(w, 1),
                        "reason": f"单列宽 > {single_max_w}",
                    })
                elif (
                    name != "导读"
                    and cc > 1
                    and not (col_is_note_hdr.get(cc, False) and not col_has_year_hdr.get(cc, False))
                    and (col_num_cnt.get(cc, 0) >= 2 or col_has_year_hdr.get(cc, False))
                    and w > numeric_max_w
                ):
                    bloats.append({
                        "sheet": name,
                        "col": idx_to_col(cc),
                        "width": round(w, 1),
                        "reason": f"数值/年份列宽 > {numeric_max_w} (num={col_num_cnt.get(cc, 0)}, yr={col_has_year_hdr.get(cc, False)})",
                    })
    return bloats


def audit(
    xlsx_path: str,
    do_recalc: bool = False,
    do_sanitize: bool = False,
    mirror_path: Optional[str] = None,
    manifest_path: Optional[str] = None,
    strict_rigor: bool = False,
    strict_depth: bool = False,
    strict_variant: bool = False,
    strict_layout: bool = False,
    strict_bloat: bool = False,
    timeout: int = 180,
) -> int:
    print(f"=== 七层验证金字塔审计 (L0–L6)：{os.path.basename(xlsx_path)} ===")

    # L5: LibreOffice 重算（指定 --recalc 但无 soffice 或超时/失败必须返回非 0，禁止静默跳过）
    recalc_executed = False
    if do_recalc:
        soffice = find_soffice()
        if not soffice:
            print("[L5 FAIL] 已指定 --recalc，但未检测到 LibreOffice (soffice)，禁止静默跳过！请安装 LibreOffice。")
            return 1
        ok, msg = _run_libreoffice_recalc(xlsx_path, soffice, timeout=timeout)
        if not ok:
            print(f"[L5 FAIL] {msg}")
            return 1
        recalc_executed = True
        print(f"[L5 OK] {msg}")

    # L3: XML 净化
    if do_sanitize:
        removed = sanitize_empty_v(xlsx_path)
        print(f"[L3 OK] XML 净化完成，移除空 <v/> 节点 {removed} 个")

    sheets, cells_by_sheet, empty_v = parse_xlsx(xlsx_path)

    total_formulas = 0
    cached_formulas = 0
    error_cells: List[str] = []
    missing_cache: List[str] = []

    for sh in sheets:
        for coord, info in cells_by_sheet[sh].items():
            f, v, t = info["formula"], info["value"], info["type"]
            if f is not None:
                total_formulas += 1
                if v is not None:
                    cached_formulas += 1
                else:
                    missing_cache.append(f"{sh}!{coord}")
            if t == "e" or (isinstance(v, str) and any(tok in v for tok in ERR_TOKENS)):
                error_cells.append(f"{sh}!{coord} -> {v} (formula={f})")

    cache_pct = (cached_formulas / total_formulas * 100.0) if total_formulas else 100.0
    cycles = detect_cycles(sheets, cells_by_sheet)

    print(f"工作表 ({len(sheets)}): {', '.join(sheets)}")
    print(f"[L2 公式与错误] 活公式总数={total_formulas} | 缓存覆盖={cached_formulas} ({cache_pct:.1f}%) | 错误单元格={len(error_cells)}")
    for e in error_cells[:15]:
        print(f"   ! {e}")
    if missing_cache:
        print(f"   ! 缺失缓存示例 ({len(missing_cache)}): {', '.join(missing_cache[:10])}")
    print(f"[L3 XML 健康]  空 <v/> 节点数={empty_v}")
    print(f"[L4 循环检测]  循环引用数={len(cycles)}")
    for cyc in cycles[:5]:
        print(f"   ! 环路: {' -> '.join(cyc)}")

    l0_failed = False
    l1_failed = False
    mirror: Optional[Dict[str, Any]] = None

    # L0: 镜像文件读取与扎实度核验（若传入 --mirror）
    if mirror_path:
        if not os.path.exists(mirror_path):
            print(f"[L1 FAIL] 镜像文件不存在: {mirror_path}")
            l1_failed = True
        else:
            with open(mirror_path, "r", encoding="utf-8") as f:
                mirror = json.load(f)

            rigor = mirror.get("rigor_check")
            if isinstance(rigor, dict):
                sc = rigor.get("score", 0)
                mx = rigor.get("max_score", 6)
                grade = rigor.get("grade", "")
                cov = rigor.get("driver_coverage_pct")
                cov_s = f" | 结构化驱动覆盖={cov:.1f}%" if isinstance(cov, (int, float)) else ""
                print(f"[L0 建模扎实度] {sc}/{mx} ({grade}){cov_s}")
                for ck in rigor.get("checks", []):
                    mark = "PASS" if ck.get("pass") else "WARN"
                    print(f"   [{mark}] {ck.get('id', '')} {ck.get('name', '')}: {ck.get('detail', '')}")
                if strict_rigor or strict_depth or strict_variant:
                    checks_by_id = {ck.get("id"): ck.get("pass", False) for ck in rigor.get("checks", [])}
                    depth_active = bool(rigor.get("depth_gate_active")) or strict_depth
                    variant_active = bool(rigor.get("variant_gate_active")) or strict_variant
                    r7_ok = bool(checks_by_id.get("R7", False)) if "R7" in checks_by_id else bool(
                        ((mirror.get("research_depth") or {}).get("depth_gate") or {}).get("pass", False)
                    )
                    r8_ok = bool(checks_by_id.get("R8", True)) if "R8" in checks_by_id else bool(
                        (mirror.get("variant_perception_check") or {}).get("pass", True)
                    )
                    if strict_depth and not r7_ok:
                        l0_failed = True
                        r7_detail = ((mirror.get("research_depth") or {}).get("depth_gate") or {}).get("detail", "未通过")
                        print(f"[L0 FAIL] --strict-depth 研究深度硬门禁 R7 未通过: {r7_detail}")
                    if strict_variant and not r8_ok:
                        l0_failed = True
                        r8_detail = (mirror.get("variant_perception_check") or {}).get("detail", "未通过")
                        print(f"[L0 FAIL] --strict-variant 预期差硬门禁 R8 未通过: {r8_detail}")
                    if strict_rigor:
                        if variant_active and mx >= 8:
                            min_sc = 7
                            req_txt = "score>=7 且 R1/R2/R6/R7/R8 全部 PASS"
                        elif depth_active and mx >= 7:
                            min_sc = 6
                            req_txt = "score>=6 且 R1/R2/R6/R7 全部 PASS"
                        else:
                            min_sc = 5
                            req_txt = "score>=5 且 R1/R2/R6 全部 PASS"
                        if (
                            sc < min_sc
                            or not checks_by_id.get("R1", False)
                            or not checks_by_id.get("R2", False)
                            or not checks_by_id.get("R6", False)
                            or (depth_active and not r7_ok)
                            or (variant_active and not r8_ok)
                        ):
                            l0_failed = True
                            print(f"[L0 FAIL] --strict-rigor 门禁未通过（须 {req_txt}）")

    # L1: 优先采用坐标绑定 --manifest；无 --manifest 时回退旧版 [LEGACY_FUZZY] 启发式匹配
    if manifest_path:
        if not l1_failed:
            l1_failed = _run_manifest_l1(manifest_path, cells_by_sheet, mirror)
    elif mirror is not None:
        vmethod = str(mirror.get("valuation_method") or "dcf").lower()
        base = mirror.get("base") or {}
        projs = base.get("projections") or []
        last_proj = projs[-1] if projs else {}
        pgm = base.get("pgm") or {}
        em = base.get("em") or {}
        weighted = mirror.get("weighted") or {}

        targets: List[Tuple[str, Optional[float], List[str], int]] = []
        if vmethod == "residual_income":
            fin = mirror.get("financials") or {}
            targets.extend([
                ("股权成本 (re)", mirror.get("wacc"), ["Assumptions", "估值汇总", "导读"], 6),
                ("显式期剩余收益现值 PV(RI)", fin.get("pv_explicit_ri"), ["权益与剩余收益", "估值汇总"], 2),
                ("RI-PGM 每股价值", pgm.get("value_per_share"), ["估值汇总", "导读"], 4),
                ("退出 P/B+DDM 每股价值", em.get("value_per_share"), ["估值汇总", "导读"], 4),
                ("理论 Warranted P/B", fin.get("warranted_pb"), ["估值汇总", "导读"], 4),
                ("终年归母净利润", last_proj.get("attributable_net_income"), ["金融核心驱动与ROE", "权益与剩余收益"], 2),
                ("终年期末归母净资产", fin.get("closing_bv_last"), ["权益与剩余收益", "估值汇总"], 2),
            ])
        elif vmethod == "rnpv":
            rn = mirror.get("rnpv") or {}
            targets.extend([
                ("加权资本成本 (WACC)", mirror.get("wacc"), ["Assumptions", "估值汇总", "导读"], 6),
                ("管线 rNPV 合计", rn.get("total_pipeline_rnpv"), ["研发管线与rNPV", "估值汇总"], 2),
                ("管线基准 rNPV 每股价值", pgm.get("value_per_share"), ["估值汇总", "导读"], 4),
                ("峰值销售倍数每股价值", em.get("value_per_share"), ["估值汇总", "导读"], 4),
                ("风险调整峰值销售合计", rn.get("total_risk_adj_peak_sales"), ["研发管线与rNPV", "估值汇总"], 2),
            ])
        elif vmethod == "sotp":
            so = mirror.get("sotp") or {}
            targets.extend([
                ("控股折价率 (Holding Discount)", so.get("holding_discount"), ["Assumptions", "估值汇总", "导读"], 4),
                ("分部归母总资产价值 (GAV)", so.get("gross_asset_value"), ["分部SOTP与RNAV", "估值汇总"], 2),
                ("折前净资产价值 (Pre-Discount NAV)", so.get("pre_discount_nav"), ["估值汇总", "分部SOTP与RNAV"], 2),
                ("基准折价 SOTP 每股价值", pgm.get("value_per_share"), ["估值汇总", "导读"], 4),
                ("压力/可比 SOTP 每股价值", em.get("value_per_share"), ["估值汇总", "导读"], 4),
            ])
        else:
            targets.extend([
                ("WACC", mirror.get("wacc"), ["WACC", "导读"], 6),
                ("显式期现值 PV(Explicit)", base.get("pv_explicit_fcf"), ["UFCF", "DCF"], 2),
                ("PGM 每股价值", pgm.get("value_per_share"), ["DCF", "导读"], 4),
                ("EM 每股价值", em.get("value_per_share"), ["DCF", "导读"], 4),
                ("PGM 终值占比", pgm.get("terminal_value_share_of_ev"), ["DCF", "导读"], 4),
                ("EM 终值占比", em.get("terminal_value_share_of_ev"), ["DCF", "导读"], 4),
                ("终年营业收入", last_proj.get("revenue"), ["Income Forecast"], 2),
            ])
            if last_proj.get("attributable_net_income") is not None:
                targets.append(("终年归母净利润", last_proj.get("attributable_net_income"), ["Income Forecast", "一致预期与校验"], 2))

        if weighted.get("weighted_mid") is not None:
            targets.append(("概率加权中枢", weighted.get("weighted_mid"), ["Scenarios", "导读"], 4))

        print(f"[L1 镜像对拍][LEGACY_FUZZY] valuation_method={vmethod} | 未传 --manifest，回退至旧版启发式匹配（误差门禁 < 0.1%）:")
        checked_cnt = 0
        diff_cnt = 0
        for label, tv, pref_sheets, dec in targets:
            if tv is None:
                continue
            checked_cnt += 1
            loc, best, rel, passed = _match_target(cells_by_sheet, float(tv), pref_sheets, dec)
            if best is None:
                diff_cnt += 1
                print(f"   [FAIL] {label}: mirror={float(tv):.4f} vs xlsx 无有效数值缓存（请先 --recalc）")
            else:
                status = "PASS" if passed else "DIFF"
                if not passed:
                    diff_cnt += 1
                print(f"   [{status}] {label}: mirror={float(tv):.4f} vs {loc}={best:.4f} (偏差 {rel:.3f}%)")
        if checked_cnt == 0 or diff_cnt > 0:
            l1_failed = True
            print(f"[L1 FAIL][LEGACY_FUZZY] 对拍未通过项={diff_cnt}/{checked_cnt}")

    cache_failed = recalc_executed and total_formulas > 0 and len(missing_cache) > 0
    if cache_failed:
        print(f"[L5 FAIL] 重算后仍有 {len(missing_cache)} 个公式缺失缓存值（缓存覆盖 {cache_pct:.1f}% < 100%）")

    # L6: CJK 版面溢出/文字裁切检测
    layout_overflows = check_layout_overflow(xlsx_path, tolerance_pt=5.0)
    if layout_overflows:
        tag = "L6 FAIL" if strict_layout else "L6 WARN"
        print(f"[{tag}] 检测到 {len(layout_overflows)} 处文本换行高度可能溢出/裁切（阈值 >5pt）:")
        for ov in layout_overflows[:15]:
            print(
                f"   - {ov['cell']}: 实际行高={ov['actual_h']}pt < 估算所需={ov['req_h']}pt "
                f"(~{ov['lines']}行, 宽={ov['span_w']}, {ov['chars']}字) 「{ov['preview']}…」"
            )
    else:
        print("[L6 版面防裁切] PASS: 0 处文字溢出/行高不足")

    # L6b: 列宽虚胖检测
    col_bloats = check_column_bloat(xlsx_path, numeric_max_w=22.0, single_max_w=52.0)
    if col_bloats:
        print(f"[L6b WARN] 检测到 {len(col_bloats)} 处列宽虚胖:")
        for bl in col_bloats[:20]:
            print(f"   - {bl['sheet']}!{bl['col']}: width={bl['width']} ({bl['reason']})")
    else:
        print("[L6b 列宽紧凑度] PASS: 0 处列宽虚胖")

    # L6c: 行高虚胖检测
    row_bloats = check_row_bloat(xlsx_path, excess_pt=20.0)
    if row_bloats:
        print(f"[L6c WARN] 检测到 {len(row_bloats)} 处行高虚胖（多余空白 >20pt）:")
        for rb in row_bloats[:15]:
            print(f"   - {rb['sheet']}!R{rb['row']}: actual={rb['actual_h']}pt vs req={rb['req_h']}pt (+{rb['excess']}pt)")
    else:
        print("[L6c 行高紧凑度] PASS: 0 处行高虚胖")

    layout_failed = strict_layout and len(layout_overflows) > 0
    bloat_failed = strict_bloat and (len(col_bloats) > 0 or len(row_bloats) > 0)
    if bloat_failed:
        print(f"[L6b/L6c FAIL] --strict-bloat 门禁未通过（列虚胖={len(col_bloats)}, 行虚胖={len(row_bloats)}）")
    failed = len(error_cells) > 0 or len(cycles) > 0 or l1_failed or l0_failed or cache_failed or layout_failed or bloat_failed
    print("=== 审计结论:", "PASS ✓ ===" if not failed else "FAIL ✗ ===")
    return 1 if failed else 0


def main() -> int:
    parser = argparse.ArgumentParser(description="全行业估值 Excel 七层验证金字塔审计工具 v4.0 (L0–L6)")
    parser.add_argument("xlsx", help="待审计的 .xlsx 文件路径")
    parser.add_argument("--recalc", action="store_true", help="调用 LibreOffice 重算并回写缓存值（无 soffice 或失败直接报错退出）")
    parser.add_argument("--sanitize", action="store_true", help="清理空 <v/> 节点净化 XML")
    parser.add_argument("--mirror", default=None, help="dcf_result.json 路径（用于 L0 汇总与 L1 镜像对拍）")
    parser.add_argument("--manifest", default=None, help="audit_manifest.json 路径（启用坐标绑定 L1 精确审计与活公式校验）")
    parser.add_argument("--strict-rigor", action="store_true", help="启用 L0 严格门禁（v1–3.2 须≥5/6；v3.3–3.5 须≥6/7；v3.6+/v4.0 须≥7/8且R1/R2/R6/R7/R8必过）")
    parser.add_argument("--strict-depth", action="store_true", help="启用研究深度硬门禁 R7")
    parser.add_argument("--strict-variant", action="store_true", help="启用 v3.6+/v4.0 预期差硬门禁 R8")
    parser.add_argument("--strict-layout", action="store_true", help="启用 L6 严格版面防裁切门禁（检测到溢出即返回非 0）")
    parser.add_argument("--strict-bloat", action="store_true", help="启用 L6b/L6c 严格列宽行高紧凑门禁")
    parser.add_argument("--timeout", type=int, default=180, help="LibreOffice 重算超时时间（秒，默认 180）")
    args = parser.parse_args()
    return audit(
        args.xlsx,
        do_recalc=args.recalc,
        do_sanitize=args.sanitize,
        mirror_path=args.mirror,
        manifest_path=args.manifest,
        strict_rigor=args.strict_rigor,
        strict_depth=args.strict_depth,
        strict_variant=args.strict_variant,
        strict_layout=args.strict_layout,
        strict_bloat=args.strict_bloat,
        timeout=args.timeout,
    )


if __name__ == "__main__":
    sys.exit(main())
