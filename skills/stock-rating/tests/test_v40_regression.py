#!/usr/bin/env python3
"""
stock-rating v4.0 端到端黄金回归测试套件 (unittest)

覆盖：
  - Batch 1: E1 (Excel SBC 同口径对齐 + manifest), E2 (四大引擎统一 v4.0 + R5/R8),
             E3 (reverse_dcf_engine --from-model-json 全原型兼容), E4 (统一 L0 门禁与 L6b 标签列豁免),
             E5/E6/E7/E8 (HTML 键对齐、跳过/几何CAGR、去重横幅、RI/SOTP 深拆 Tab)
  - Batch 2: fair_value_anchor 主锚切换 (D1=A), governance_scorecard 净现金折价 (D2=A),
             全局 M→D 降档, bear_above_price 封顶 medium, rating_evidence 推导反查,
             --kline 动量与自适应红线, 去共线化共振, --datasheet / --check-dir-hygiene
  - Batch 3: fade_years 终值衰减对照, trading_comps 同业分位带, --skip-red-team,
             --ledger 幂等写入, backtest_ratings.py, doctor.py
"""

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

TESTS_DIR = Path(__file__).resolve().parent
FIXTURES_DIR = TESTS_DIR / "fixtures"
SKILL_DIR = TESTS_DIR.parent
SCRIPTS_DIR = SKILL_DIR / "scripts"
REV_DCF_SCRIPT = SKILL_DIR.parent / "reverse-dcf" / "scripts" / "reverse_dcf_engine.py"

sys.path.insert(0, str(SCRIPTS_DIR))
import audit_xlsx  # noqa: E402
import dcf_engine  # noqa: E402
import rating_engine  # noqa: E402
import render_core_html  # noqa: E402
import consistency_check  # noqa: E402
import backtest_ratings  # noqa: E402
import doctor  # noqa: E402


def _load_fixture(name: str):
    return json.loads((FIXTURES_DIR / name).read_text(encoding="utf-8"))


class TestStockRatingV40(unittest.TestCase):
    def test_01_dcf_v40_anchor_haircut_fade_comps(self):
        m = _load_fixture("dcf_composite_streams.json")
        res = dcf_engine.run_model(m, strict=False, strict_depth=False, strict_variant=True)
        self.assertEqual(res["schema_version"], "4.0")
        # D2=A: governance score = 10 -> 10% net cash haircut
        gov = res["governance_summary"]
        self.assertEqual(gov["total_score"], 10)
        self.assertAlmostEqual(gov["effective_cash_haircut_pct"], 0.10, places=4)
        self.assertGreater(res["cash_haircut_amount"], 0.0)
        self.assertAlmostEqual(res["net_debt"], res["raw_net_debt"] + res["cash_haircut_amount"], places=2)
        # Batch 3: fade_years & comps_band
        self.assertIsNotNone(res["terminal_fade_check"])
        self.assertEqual(res["terminal_fade_check"]["fade_years_used"], 5)
        self.assertIsNotNone(res["comps_band"])
        self.assertEqual(res["comps_band"]["peer_count"], 5)
        # E1: SBC adjusted NI basis aligned
        self.assertTrue(all(r["basis_aligned"] for r in res["consensus_comparison"]))
        self.assertTrue(all(r["model_adjusted_ni"] is not None for r in res["consensus_comparison"]))
        # E2: R8 merged
        ids = {c["id"] for c in res["rigor_check"]["checks"]}
        self.assertIn("R8", ids)
        self.assertEqual(res["rigor_check"]["max_score"], 8)

    def test_02_alt_engines_unified_v40_and_r8_block(self):
        # Verify E2: all 3 alt engines emit schema_version="4.0" and enforce R8
        for fname, expected_method in (
            ("ri_bank.json", "residual_income"),
            ("rnpv_biotech.json", "rnpv"),
            ("sotp_holding.json", "sotp"),
        ):
            m = _load_fixture(fname)
            res = dcf_engine.run_model(m, strict_variant=True)
            self.assertEqual(res["schema_version"], "4.0", fname)
            self.assertEqual(res["valuation_method"], expected_method, fname)
            ids = {c["id"] for c in res["rigor_check"]["checks"]}
            self.assertIn("R8", ids, fname)
            self.assertIsNotNone(res["fair_value_anchor"], fname)

            # Remove variant_perception when triggered -> R8 must fail and CLI exit 2
            m_bad = json.loads(json.dumps(m))
            m_bad.pop("variant_perception", None)
            m_bad["current_price"] = 1.0  # guarantee bear > price trigger
            with tempfile.TemporaryDirectory() as td:
                mp = Path(td) / "model.json"
                op = Path(td) / "out.json"
                mp.write_text(json.dumps(m_bad, ensure_ascii=False), encoding="utf-8")
                proc = subprocess.run(
                    [sys.executable, str(SCRIPTS_DIR / "dcf_engine.py"), str(mp), "-o", str(op), "--strict-variant"],
                    capture_output=True,
                    text=True,
                )
                self.assertEqual(proc.returncode, 2, f"{fname} should exit 2 on missing R8: {proc.stderr}")
                self.assertFalse(op.exists(), f"{fname} must not write output on gate fail")

    def test_03_reverse_dcf_cross_skill_compat(self):
        # E3: rNPV & SOTP skip cleanly (exit 0), RI maps to financial_ri (exit 0)
        for fname, expect_skipped in (
            ("rnpv_biotech.json", True),
            ("sotp_holding.json", True),
            ("ri_bank.json", False),
        ):
            with tempfile.TemporaryDirectory() as td:
                op = Path(td) / "rev.json"
                proc = subprocess.run(
                    [sys.executable, str(REV_DCF_SCRIPT), "--from-model-json", str(FIXTURES_DIR / fname), "-o", str(op)],
                    capture_output=True,
                    text=True,
                )
                self.assertEqual(proc.returncode, 0, f"{fname} failed: {proc.stderr}")
                data = json.loads(op.read_text(encoding="utf-8"))
                if expect_skipped:
                    self.assertTrue(data.get("skipped"), fname)
                else:
                    self.assertEqual(data["meta"]["model_type"], "financial_ri", fname)

    def test_04_rating_engine_guardrails_and_kline(self):
        # Global M -> D guard: company C with M -> forced D
        r_c = rating_engine.evaluate_rating(company="C", size=3, strategy="M", confidence="medium")
        self.assertEqual(r_c["strategy"], "D")
        # Global M -> D guard: upside <= -20% with M -> forced D
        r_ov = rating_engine.evaluate_rating(company="A", size=4, strategy="M", confidence="medium", upside_pct=-25.0)
        self.assertEqual(r_ov["strategy"], "D")
        # bear_above_price caps confidence to medium
        r_bp = rating_engine.evaluate_rating(
            company="A", size=4, strategy="M", confidence="high",
            dcf_derived={"bear_above_price": True, "upside_pct": 60.0, "support_downside_pct": 0.0},
        )
        self.assertEqual(r_bp["confidence"], "medium")
        # --skip-red-team caps confidence to medium
        r_rt = rating_engine.evaluate_rating(company="S", size=5, strategy="M", confidence="high", skip_red_team=True)
        self.assertEqual(r_rt["confidence"], "medium")
        # De-collinearized resonance: catalyst=0, momentum=0 -> blocks 强烈看多
        r_dc = rating_engine.evaluate_rating(
            company="S", size=5, strategy="K", confidence="high",
            resonance_dims={"valuation": 1.0, "sector": 1.0, "catalyst": 0.0, "momentum": 0.0},
            support_downside_pct=5.0, upside_pct=60.0, catalyst_ok=True,
        )
        self.assertNotEqual(r_dc["action_signal"], "强烈看多/核心关注")
        # kline metrics computation
        with tempfile.TemporaryDirectory() as td:
            kp = Path(td) / "kline.json"
            closes = [10.0 + i * 0.1 for i in range(80)]
            kp.write_text(json.dumps({"dates": [f"2026-01-{i+1:02d}" for i in range(80)], "closes": closes}), encoding="utf-8")
            km = rating_engine.compute_kline_metrics(str(kp))
            self.assertEqual(km["momentum_score"], 1.0)
            self.assertGreaterEqual(km["daily_move_pct"], 5.0)

    def test_05_rating_evidence_and_ledger_upsert(self):
        m = _load_fixture("dcf_composite_streams.json")
        res = dcf_engine.run_model(m, strict_variant=True)
        ev = rating_engine.derive_rating_from_evidence(m, res)
        self.assertEqual(ev["derived_company"], "S")
        self.assertEqual(ev["derived_size"], 5)
        with tempfile.TemporaryDirectory() as td:
            lp = Path(td) / "ledger.csv"
            r_obj = rating_engine.evaluate_rating(
                company="S", size=5, strategy="M", confidence="medium",
                code=m["code"], name=m["name"], price_date=m["price_date"],
            )
            rating_engine.upsert_ratings_ledger(str(lp), r_obj, res)
            rating_engine.upsert_ratings_ledger(str(lp), r_obj, res)  # idempotent upsert
            lines = lp.read_text(encoding="utf-8-sig").splitlines()
            self.assertEqual(len(lines), 2)  # header + 1 row

    def test_06_html_fixes_e4_e5_e7_e8_and_comps(self):
        # E4: 5/8 must NOT show 机构级 green badge
        bad_badge = render_core_html.build_rigor_badge_html({
            "rigor_check": {
                "score": 5, "max_score": 8,
                "checks": [{"id": f"R{i}", "pass": i <= 5, "name": f"R{i}"} for i in range(1, 9)],
            }
        })
        self.assertNotIn("b-ok", bad_badge)
        tpl_path = str(SKILL_DIR / "resources" / "core-conclusion-template.html")
        ec_path = str(SKILL_DIR / "resources" / "echarts.min.js")
        # E5 & E8: RI HTML renders nii/provision and deep_dive tabs
        m_ri = _load_fixture("ri_bank.json")
        r_ri = dcf_engine.run_model(m_ri)
        h_ri = render_core_html.render_html(m_ri, r_ri, {"rating": "A4M", "company": "A", "size": 4, "strategy": "M"}, {}, None, tpl_path, ec_path, False)
        self.assertIn("行业/同业深拆", h_ri)
        self.assertIn("卖方预期", h_ri)
        # E8: SOTP HTML renders deep_dive tabs
        m_so = _load_fixture("sotp_holding.json")
        r_so = dcf_engine.run_model(m_so)
        h_so = render_core_html.render_html(m_so, r_so, {"rating": "B3M", "company": "B", "size": 3, "strategy": "M"}, {}, None, tpl_path, ec_path, False)
        self.assertIn("核心制造子公司", h_so)
        # Batch 3: DCF HTML renders comps markArea
        m_dcf = _load_fixture("dcf_composite_streams.json")
        r_dcf = dcf_engine.run_model(m_dcf)
        h_dcf = render_core_html.render_html(m_dcf, r_dcf, {"rating": "S5M", "company": "S", "size": 5, "strategy": "M"}, {}, None, tpl_path, ec_path, False)
        self.assertIn("同业 P25–P75", h_dcf)

    def test_07a_excel_build_and_manifest_dcf_with_comps(self):
        m = _load_fixture("dcf_composite_streams.json")
        with tempfile.TemporaryDirectory() as td:
            mp = Path(td) / "model.json"
            rp = Path(td) / "dcf_result.json"
            xp = Path(td) / "model.xlsx"
            man = Path(td) / "manifest.json"
            mp.write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
            subprocess.run([sys.executable, str(SCRIPTS_DIR / "dcf_engine.py"), str(mp), "-o", str(rp), "--strict-variant"], check=True)
            subprocess.run([sys.executable, str(SCRIPTS_DIR / "build_dcf_xlsx.py"), str(mp), "-o", str(xp), "--manifest", str(man)], check=True)
            self.assertTrue(xp.is_file())
            # Ensure manifest includes consensus ni_diff_pct check (E1)
            man_obj = json.loads(man.read_text(encoding="utf-8"))
            self.assertTrue(any("一致预期净利偏差" in c["name"] for c in man_obj["checks"]))
            # Verify sheet presence and zero circular references (works without LibreOffice)
            sheets, cells_by_sheet, _ = audit_xlsx.parse_xlsx(str(xp))
            self.assertIn("可比估值", sheets)
            formula_count = sum(
                1 for sh in sheets for info in cells_by_sheet[sh].values() if info["formula"] is not None
            )
            self.assertGreater(formula_count, 0)
            self.assertEqual(audit_xlsx.detect_cycles(sheets, cells_by_sheet), [])

    @unittest.skipUnless(audit_xlsx.find_soffice(), "未检测到 LibreOffice (soffice)，跳过重算审计")
    def test_07b_excel_libreoffice_recalc(self):
        m = _load_fixture("dcf_composite_streams.json")
        with tempfile.TemporaryDirectory() as td:
            mp = Path(td) / "model.json"
            rp = Path(td) / "dcf_result.json"
            xp = Path(td) / "model.xlsx"
            man = Path(td) / "manifest.json"
            mp.write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
            subprocess.run([sys.executable, str(SCRIPTS_DIR / "dcf_engine.py"), str(mp), "-o", str(rp), "--strict-variant"], check=True)
            subprocess.run([sys.executable, str(SCRIPTS_DIR / "build_dcf_xlsx.py"), str(mp), "-o", str(xp), "--manifest", str(man)], check=True)
            # Run audit_xlsx with LibreOffice recalc
            aud = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "audit_xlsx.py"), str(xp), "--recalc", "--sanitize", "--mirror", str(rp), "--manifest", str(man), "--strict-variant"],
                capture_output=True,
                text=True,
            )
            self.assertEqual(aud.returncode, 0, f"audit_xlsx failed:\n{aud.stdout}\n{aud.stderr}")

    def test_08_doctor_and_backtest(self):
        env_rows = doctor.check_env()
        self.assertTrue(any(lbl == "Python 版本" and st == "OK" for st, lbl, _ in env_rows))
        with tempfile.TemporaryDirectory() as td:
            ws = Path(td)
            lp = ws / "_ratings_ledger.csv"
            (ws / "示例平台科技" / "_data").mkdir(parents=True)
            (ws / "示例平台科技" / "_data" / "kline.json").write_text(
                json.dumps({"dates": ["2026-12-21", "2026-12-22"], "closes": [30.0, 33.0]}), encoding="utf-8"
            )
            lp.write_text(
                "price_date,code,name,schema_version,rating,company,size,strategy,confidence,current_price,anchor_value,anchor_source,bear_vps,bull_vps,upside_pct,support_downside_pct,resonance_score,k_passed,tv_share_pgm,r8_triggered,r8_passed,action_signal\n"
                "2026-12-21,09991.HK,示例平台科技,4.0,S5M,S,5,M,medium,30.0,36.0,weighted_pgm,24.0,45.0,20.0,20.0,3.0,False,0.70,False,True,看多/逢低关注\n",
                encoding="utf-8-sig",
            )
            bt = backtest_ratings.run_backtest(lp, ws)
            self.assertEqual(bt["total_records"], 1)
            self.assertEqual(bt["overall_interval_hit_rate_pct"], 100.0)
            html_out = backtest_ratings.render_html_report(bt)
            self.assertIn("stock-rating v4.0", html_out)

    def test_09_datasheet_gate_detects_shrunken_file(self):
        m = _load_fixture("dcf_composite_streams.json")
        with tempfile.TemporaryDirectory() as td:
            ds = Path(td) / "数字底稿.md"
            ds.write_text("# 简短底稿\n只有 S1 一条信源\n", encoding="utf-8")
            errs = consistency_check.check_datasheet_gate(ds, m)
            self.assertGreater(len(errs), 0)

    def test_10_external_review_regressions(self):
        # 1) WorkBuddy/ZCode: alternative K rating must NOT bypass catalyst_momentum_ok=False
        r_alt = rating_engine.evaluate_rating(
            company="S", size=5, strategy="M", confidence="high",
            resonance_dims={"valuation": 1.0, "sector": 1.0, "catalyst": 0.0, "momentum": 0.0},
            support_downside_pct=5.0, upside_pct=60.0, catalyst_ok=True,
        )
        for alt in r_alt["alternative_ratings"]:
            if alt["rating"].endswith("K"):
                self.assertNotEqual(alt["action_signal"], "强烈看多/核心关注")

        # 2) WorkBuddy: <60 bars in kline must return neutral momentum=0.5 and ma60=None
        with tempfile.TemporaryDirectory() as td:
            kp = Path(td) / "short_kline.json"
            closes = [10.0 + i * 0.2 for i in range(40)]
            kp.write_text(json.dumps({"dates": [f"2026-01-{(i%28)+1:02d}" for i in range(40)], "closes": closes}), encoding="utf-8")
            km = rating_engine.compute_kline_metrics(str(kp))
            self.assertEqual(km["momentum_score"], 0.5)
            self.assertIsNone(km["ma60"])

        # 3) ZCode: single-metric liquidity score must NOT default missing ADV20 to size=1
        self.assertEqual(rating_engine._liquidity_score_from_metrics(500.0, None), 5)
        self.assertEqual(rating_engine._liquidity_score_from_metrics(None, 0.5), 4)
        self.assertIsNone(rating_engine._liquidity_score_from_metrics(None, None))

        # 4) ZCode: _classify_source_category word boundaries (no false positive on "Vietnam"/"second-quarter"/"company")
        self.assertEqual(dcf_engine._classify_source_category("", "Vietnam manufacturing report"), "其他")
        self.assertEqual(dcf_engine._classify_source_category("", "Second-quarter earnings"), "其他")
        self.assertEqual(dcf_engine._classify_source_category("", "Company overview"), "其他")
        self.assertEqual(dcf_engine._classify_source_category("", "Peer comps table"), "竞品/同业")

        # 5) Explicit D2=A net-cash haircut sign test: debt=100, cash=500 -> raw_nd=-400, 20% haircut=80 -> nd=-320
        m_hc = _load_fixture("dcf_composite_streams.json")
        m_hc["capital_structure"] = {"cash": 500.0, "short_debt": 100.0}
        m_hc["governance_scorecard"] = {
            "total_score": 5,
            "cash_haircut_override": 0.20,
            "override_rationale": "单测验证净现金折价20%口径",
        }
        cap = dcf_engine.compute_wacc_and_net_debt(m_hc)
        self.assertAlmostEqual(cap["raw_net_debt"], -400.0, places=2)
        self.assertAlmostEqual(cap["cash_haircut_amount"], 80.0, places=2)
        self.assertAlmostEqual(cap["net_debt"], -320.0, places=2)


if __name__ == "__main__":
    unittest.main()
