#!/usr/bin/env python3
"""
stock-rating v4.0 全局评级台账回测脚本 (backtest_ratings.py)

纯标准库实现（零外部依赖）：
  读取 _ratings_ledger.csv 与各公司 _data/kline.json，计算：
    - 3M / 6M / 12M 及最新收盘绝对收益（按交易日近似 63 / 126 / 252 日）；
    - 预测区间命中率（最新/到期股价是否落在 [bear_vps, bull_vps] 内）；
    - 中枢系统性偏差（anchor_value / current_price vs 实际收益）；
    - 分评级档位（S/A/B/C × K/M/D）汇总统计，支持导出可选离线 HTML 看板。
"""

import argparse
import csv
import html
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def _find_kline_path(workspace_dir: Path, name: str, code: str) -> Path:
    candidates: List[str] = []
    if name:
        candidates.append(name)
        for sfx in ("-SW", "-W", "-B", "-S"):
            if name.endswith(sfx):
                candidates.append(name[: -len(sfx)])
                break
    for cand in candidates:
        kp = workspace_dir / cand / "_data" / "kline.json"
        if kp.is_file():
            return kp
    if code:
        for mp in sorted(workspace_dir.glob("*/_data/model.json")):
            try:
                m = json.loads(mp.read_text(encoding="utf-8"))
            except Exception:
                continue
            if str(m.get("code") or "").strip().upper() == code.strip().upper():
                kp = mp.parent / "kline.json"
                if kp.is_file():
                    return kp
    return workspace_dir / name / "_data" / "kline.json"


def _load_kline_series(kline_path: Path) -> List[Tuple[str, float]]:
    if not kline_path.is_file():
        return []
    raw = json.loads(kline_path.read_text(encoding="utf-8"))
    out: List[Tuple[str, float]] = []
    if isinstance(raw, dict) and isinstance(raw.get("dates"), list) and isinstance(raw.get("closes"), list):
        for d, c in zip(raw["dates"], raw["closes"]):
            if d and c is not None:
                out.append((str(d), float(c)))
    elif isinstance(raw, list):
        for row in raw:
            if isinstance(row, dict) and row.get("date") and row.get("close") is not None:
                out.append((str(row["date"]), float(row["close"])))
    out.sort(key=lambda x: x[0])
    return out


def _forward_return(series: List[Tuple[str, float]], start_date: str, start_px: float, offset_days: Optional[int]) -> Optional[float]:
    if not series or start_px <= 0:
        return None
    idx = next((i for i, (d, _) in enumerate(series) if d >= start_date), None)
    if idx is None:
        return None
    if offset_days is None:
        tgt_idx = len(series) - 1
    else:
        tgt_idx = idx + offset_days
        if tgt_idx >= len(series):
            return None
    return round((series[tgt_idx][1] / start_px - 1.0) * 100.0, 2)


def run_backtest(ledger_path: Path, workspace_dir: Path) -> Dict[str, Any]:
    if not ledger_path.is_file():
        raise FileNotFoundError(f"台账文件不存在: {ledger_path}")

    rows: List[Dict[str, str]] = []
    with ledger_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for r in reader:
            rows.append(dict(r))

    records: List[Dict[str, Any]] = []
    by_bucket: Dict[str, List[Dict[str, Any]]] = {}

    for r in rows:
        name = (r.get("name") or "").strip()
        pdate = (r.get("price_date") or "").strip()
        try:
            cur_px = float(r.get("current_price") or 0.0)
        except ValueError:
            cur_px = 0.0
        try:
            anchor = float(r.get("anchor_value") or 0.0) if r.get("anchor_value") else None
        except ValueError:
            anchor = None
        try:
            bear = float(r.get("bear_vps") or 0.0) if r.get("bear_vps") else None
        except ValueError:
            bear = None
        try:
            bull = float(r.get("bull_vps") or 0.0) if r.get("bull_vps") else None
        except ValueError:
            bull = None

        kline_p = _find_kline_path(workspace_dir, name, str(r.get("code") or ""))
        series = _load_kline_series(kline_p)
        last_px = series[-1][1] if series else None
        r3 = _forward_return(series, pdate, cur_px, 63)
        r6 = _forward_return(series, pdate, cur_px, 126)
        r12 = _forward_return(series, pdate, cur_px, 252)
        r_latest = _forward_return(series, pdate, cur_px, None)

        in_range: Optional[bool] = None
        if last_px is not None and bear is not None and bull is not None:
            lo, hi = min(bear, bull), max(bear, bull)
            in_range = lo <= last_px <= hi

        pred_up = ((anchor / cur_px - 1.0) * 100.0) if (anchor is not None and cur_px > 0) else None
        bias = (r_latest - pred_up) if (r_latest is not None and pred_up is not None) else None

        rec = {
            "price_date": pdate,
            "code": r.get("code", ""),
            "name": name,
            "rating": r.get("rating", ""),
            "bucket": f"{r.get('company', '?')}×{r.get('strategy', '?')}",
            "confidence": r.get("confidence", ""),
            "current_price": cur_px,
            "anchor_value": anchor,
            "bear_vps": bear,
            "bull_vps": bull,
            "latest_price": last_px,
            "ret_3m_pct": r3,
            "ret_6m_pct": r6,
            "ret_12m_pct": r12,
            "ret_latest_pct": r_latest,
            "in_range": in_range,
            "predicted_upside_pct": round(pred_up, 2) if pred_up is not None else None,
            "bias_pct": round(bias, 2) if bias is not None else None,
        }
        records.append(rec)
        by_bucket.setdefault(rec["bucket"], []).append(rec)

    def _avg(vals: List[Optional[float]]) -> Optional[float]:
        clean = [float(x) for x in vals if x is not None]
        return round(sum(clean) / len(clean), 2) if clean else None

    buckets_summary: List[Dict[str, Any]] = []
    for bk, items in sorted(by_bucket.items()):
        hits = [x["in_range"] for x in items if x["in_range"] is not None]
        hit_rate = round(sum(1 for h in hits if h) / len(hits) * 100.0, 1) if hits else None
        buckets_summary.append({
            "bucket": bk,
            "count": len(items),
            "avg_3m_pct": _avg([x["ret_3m_pct"] for x in items]),
            "avg_6m_pct": _avg([x["ret_6m_pct"] for x in items]),
            "avg_12m_pct": _avg([x["ret_12m_pct"] for x in items]),
            "avg_latest_pct": _avg([x["ret_latest_pct"] for x in items]),
            "interval_hit_rate_pct": hit_rate,
            "avg_bias_pct": _avg([x["bias_pct"] for x in items]),
        })

    all_hits = [x["in_range"] for x in records if x["in_range"] is not None]
    overall_hit = round(sum(1 for h in all_hits if h) / len(all_hits) * 100.0, 1) if all_hits else None

    return {
        "total_records": len(records),
        "overall_interval_hit_rate_pct": overall_hit,
        "overall_avg_latest_pct": _avg([x["ret_latest_pct"] for x in records]),
        "overall_avg_bias_pct": _avg([x["bias_pct"] for x in records]),
        "buckets": buckets_summary,
        "records": records,
    }


def render_html_report(res: Dict[str, Any]) -> str:
    b_rows = []
    for b in res["buckets"]:
        hr_s = f"{b['interval_hit_rate_pct']:.1f}%" if b["interval_hit_rate_pct"] is not None else "—"
        b_rows.append(
            "<tr>"
            f"<td><b>{html.escape(b['bucket'])}</b></td>"
            f"<td class='n'>{b['count']}</td>"
            f"<td class='n'>{b['avg_3m_pct'] if b['avg_3m_pct'] is not None else '—'}</td>"
            f"<td class='n'>{b['avg_6m_pct'] if b['avg_6m_pct'] is not None else '—'}</td>"
            f"<td class='n'>{b['avg_12m_pct'] if b['avg_12m_pct'] is not None else '—'}</td>"
            f"<td class='n'>{b['avg_latest_pct'] if b['avg_latest_pct'] is not None else '—'}</td>"
            f"<td class='n'>{hr_s}</td>"
            f"<td class='n'>{b['avg_bias_pct'] if b['avg_bias_pct'] is not None else '—'}</td>"
            "</tr>"
        )
    r_rows = []
    for x in res["records"]:
        hr = "✓" if x["in_range"] is True else ("✗" if x["in_range"] is False else "—")
        anc_s = f"{x['anchor_value']:.2f}" if x["anchor_value"] is not None else "—"
        r_rows.append(
            "<tr>"
            f"<td>{html.escape(x['price_date'])}</td>"
            f"<td>{html.escape(x['name'])} ({html.escape(x['code'])})</td>"
            f"<td><b>{html.escape(x['rating'])}</b></td>"
            f"<td class='n'>{x['current_price']:.2f}</td>"
            f"<td class='n'>{anc_s}</td>"
            f"<td class='n'>{x['ret_latest_pct'] if x['ret_latest_pct'] is not None else '—'}</td>"
            f"<td class='n'>{hr}</td>"
            "</tr>"
        )
    oh = f"{res['overall_interval_hit_rate_pct']:.1f}%" if res["overall_interval_hit_rate_pct"] is not None else "—"
    return (
        "<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'>"
        "<title>stock-rating v4.0 评级回测看板</title>"
        "<style>body{font-family:-apple-system,sans-serif;max-width:1080px;margin:28px auto;padding:0 16px;color:#1b2430}"
        "table{width:100%;border-collapse:collapse;margin:14px 0;font-size:13px}"
        "th,td{border:1px solid #d9dee5;padding:7px 10px;text-align:left}th{background:#f4f6f9}.n{text-align:right}"
        ".kpi{display:flex;gap:14px;margin:14px 0}.card{flex:1;background:#f8fafc;border:1px solid #e2e8f0;padding:12px;border-radius:8px}"
        "</style></head><body><h1>stock-rating v4.0 全局评级回测看板</h1>"
        f"<div class='kpi'><div class='card'>台账记录数<br><b>{res['total_records']}</b></div>"
        f"<div class='card'>区间命中率（目标~80%）<br><b>{oh}</b></div>"
        f"<div class='card'>最新平均收益(%)<br><b>{res['overall_avg_latest_pct'] if res['overall_avg_latest_pct'] is not None else '—'}</b></div>"
        f"<div class='card'>中枢平均偏差(%)<br><b>{res['overall_avg_bias_pct'] if res['overall_avg_bias_pct'] is not None else '—'}</b></div></div>"
        "<h2>分档位汇总（公司轴 × 策略轴）</h2><table><thead><tr>"
        "<th>档位</th><th class='n'>样本</th><th class='n'>3M%</th><th class='n'>6M%</th>"
        "<th class='n'>12M%</th><th class='n'>最新%</th><th class='n'>区间命中率</th><th class='n'>偏差%</th>"
        f"</tr></thead><tbody>{''.join(b_rows)}</tbody></table>"
        "<h2>台账明细</h2><table><thead><tr>"
        "<th>基准日</th><th>标的</th><th>评级</th><th class='n'>基准现价</th>"
        "<th class='n'>主锚价</th><th class='n'>最新收益%</th><th class='n'>区间内</th>"
        f"</tr></thead><tbody>{''.join(r_rows)}</tbody></table></body></html>"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="stock-rating v4.0 全局评级台账回测脚本")
    parser.add_argument("--ledger", required=True, help="_ratings_ledger.csv 路径")
    parser.add_argument("--workspace", default=None, help="公司目录所在工作区根路径（默认取台账同级目录）")
    parser.add_argument("--html", default=None, help="可选：导出离线 HTML 回测看板路径")
    parser.add_argument("--json", action="store_true", help="输出 JSON 到 stdout")
    args = parser.parse_args()

    ledger_p = Path(args.ledger).resolve()
    ws_p = Path(args.workspace).resolve() if args.workspace else ledger_p.parent
    res = run_backtest(ledger_p, ws_p)

    if args.html:
        hp = Path(args.html)
        hp.parent.mkdir(parents=True, exist_ok=True)
        hp.write_text(render_html_report(res), encoding="utf-8")

    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"=== stock-rating v4.0 评级回测汇总（样本 {res['total_records']} 条）===")
        print(f"  区间命中率={res['overall_interval_hit_rate_pct']} | 最新均收益={res['overall_avg_latest_pct']} | 系统偏差={res['overall_avg_bias_pct']}")
        for b in res["buckets"]:
            print(f"  - {b['bucket']}: n={b['count']}, 3M={b['avg_3m_pct']}, 6M={b['avg_6m_pct']}, 最新={b['avg_latest_pct']}, 命中={b['interval_hit_rate_pct']}%")
    return 0


if __name__ == "__main__":
    sys.exit(main())
