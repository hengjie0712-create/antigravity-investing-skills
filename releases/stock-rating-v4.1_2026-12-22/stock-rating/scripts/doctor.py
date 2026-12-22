#!/usr/bin/env python3
"""
stock-rating v4.0 环境体检脚本 (doctor.py)

纯标准库实现，一键检测：
  1. Python 版本 (>= 3.9)
  2. 核心依赖 openpyxl 可用性
  3. LibreOffice (soffice) 可用性（SOFFICE_BIN 或默认路径）
  4. Alpha派专用 Python 3.12 环境（ALPHAPAI_PY）
  5. 同级 reverse-dcf 引擎路径
  6. GitHub 备份仓 _antigravity-investing-skills 状态
"""

import importlib
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import List, Tuple


def check_env() -> List[Tuple[str, str, str]]:
    results: List[Tuple[str, str, str]] = []

    # 1. Python
    pv = sys.version_info
    py_str = f"{pv.major}.{pv.minor}.{pv.micro}"
    if (pv.major, pv.minor) >= (3, 9):
        results.append(("OK", "Python 版本", f"{py_str} ({sys.executable})"))
    else:
        results.append(("MISSING", "Python 版本", f"{py_str} < 3.9（请升级）"))

    # 2. openpyxl
    try:
        mod = importlib.import_module("openpyxl")
        results.append(("OK", "openpyxl", f"v{getattr(mod, '__version__', '?')}"))
    except Exception as exc:
        results.append(("MISSING", "openpyxl", f"未安装或损坏: {exc}"))

    # 3. LibreOffice (soffice)
    soffice_candidates = [
        os.environ.get("SOFFICE_BIN", ""),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        shutil.which("soffice") or "",
        shutil.which("libreoffice") or "",
    ]
    soffice_found = next((p for p in soffice_candidates if p and os.path.isfile(p) and os.access(p, os.X_OK)), "")
    if soffice_found:
        results.append(("OK", "LibreOffice (soffice)", soffice_found))
    else:
        results.append(("DEGRADED", "LibreOffice (soffice)", "未检测到，audit_xlsx.py --recalc 将报错"))

    # 4. AlphaPai Python 3.12 env
    home = Path.home()
    ap_py = Path(os.environ.get("ALPHAPAI_PY", str(home / ".gemini/config/skills/alphapai-research/.venv/bin/python3")))
    ap_cli = Path(os.environ.get("ALPHAPAI_CLI", str(home / ".gemini/config/skills/alphapai-research/scripts/alphapai_client.py")))
    if ap_py.exists() and ap_cli.exists():
        results.append(("OK", "AlphaPai 通道", f"{ap_py}"))
    else:
        results.append(("DEGRADED", "AlphaPai 通道", "未检测到专用 venv/cli（可改用智堡 MCP 或公开源）"))

    # 5. Sibling reverse-dcf
    script_dir = Path(__file__).resolve().parent
    ws_root = script_dir.parents[3]  # 01_公司研究
    rev_eng = script_dir.parents[1] / "reverse-dcf/scripts/reverse_dcf_engine.py"
    if rev_eng.is_file():
        results.append(("OK", "reverse-dcf 引擎", str(rev_eng)))
    else:
        results.append(("MISSING", "reverse-dcf 引擎", f"未找到: {rev_eng}"))

    # 6. GitHub backup repo
    backup_repo = ws_root / "_antigravity-investing-skills"
    if not backup_repo.is_dir():
        backup_repo = ws_root / "_antigravity-skills"
    if (backup_repo / ".git").is_dir():
        try:
            head = subprocess.check_output(
                ["git", "-C", str(backup_repo), "rev-parse", "--short", "HEAD"],
                text=True,
                stderr=subprocess.DEVNULL,
            ).strip()
            results.append(("OK", "GitHub 备份仓", f"{backup_repo.name} @ {head}"))
        except Exception:
            results.append(("DEGRADED", "GitHub 备份仓", f"{backup_repo.name} (git 读取失败)"))
    else:
        results.append(("DEGRADED", "GitHub 备份仓", "未在工作区找到 _antigravity-investing-skills"))

    return results


def main() -> int:
    rows = check_env()
    print("=== stock-rating v4.0 环境体检报告 (doctor.py) ===")
    missing_cnt = 0
    for status, label, detail in rows:
        print(f"  [{status:8s}] {label}: {detail}")
        if status == "MISSING":
            missing_cnt += 1
    if missing_cnt > 0:
        print(f"CONCLUSION: MISSING ({missing_cnt} 项核心依赖缺失)")
        return 1
    print("CONCLUSION: READY (核心环境就绪)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
