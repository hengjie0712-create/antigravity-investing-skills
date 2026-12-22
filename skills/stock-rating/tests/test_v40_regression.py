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
sys.path.insert(0, str(REV_DCF_SCRIPT.parent))
import audit_xlsx  # noqa: E402
import dcf_engine  # noqa: E402
import rating_engine  # noqa: E402
import render_core_html  # noqa: E402
import consistency_check  # noqa: E402
import backtest_ratings  # noqa: E402
import doctor  # noqa: E402
import reverse_dcf_engine  # noqa: E402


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
        # v4.0.2 orthogonal C/M/D: company C with M stays M (signal=不入池/观察, in_pool=False)
        r_c = rating_engine.evaluate_rating(company="C", size=3, strategy="M", confidence="medium")
        self.assertEqual(r_c["strategy"], "M")
        self.assertEqual(r_c["action_signal"], "不入池/观察")
        self.assertFalse(r_c["in_pool"])
        # company C requesting K must be downgraded to M (never K)
        r_ck = rating_engine.evaluate_rating(
            company="C", size=3, strategy="K", confidence="medium",
            support_downside_pct=5.0, upside_pct=60.0, catalyst_ok=True,
        )
        self.assertEqual(r_ck["strategy"], "M")
        self.assertTrue(r_ck["strategy_downgraded"])
        # company C with severe overvaluation still forced to D
        r_cd = rating_engine.evaluate_rating(company="C", size=3, strategy="M", confidence="medium", upside_pct=-25.0)
        self.assertEqual(r_cd["strategy"], "D")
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
        # Batch 3: DCF HTML renders comps markArea & v4.0.2 chart anti-clipping
        m_dcf = _load_fixture("dcf_composite_streams.json")
        r_dcf = dcf_engine.run_model(m_dcf)
        h_dcf = render_core_html.render_html(m_dcf, r_dcf, {"rating": "S5M", "company": "S", "size": 5, "strategy": "M"}, {}, None, tpl_path, ec_path, False)
        self.assertIn("同业 P25–P75", h_dcf)
        self.assertIn("containLabel: true", h_dcf)
        self.assertIn("showMaxLabel: false", h_dcf)
        self.assertIn("type: 'custom'", h_dcf)
        # Missing four_vars[].impact must fail self-check
        bad_c = {
            "one_line_thesis": "测试主逻辑",
            "fin_date": "FY2025",
            "narrative": [{"title": "n", "body": "b"}],
            "narrative_mapping": [{"title": "m", "body": "b"}],
            "four_vars": [{"name": "空间", "badge": "warn", "verdict": "合理", "evidence": "依据"}],
            "resonance": [{"dim": "估值", "badge": "warn", "verdict": "合理", "evidence": "依据"}],
            "catalysts": [{"title": "c", "body": "b"}],
            "risks": [{"title": "r", "body": "b"}],
        }
        probs, _, _ = render_core_html.self_check(h_dcf, bad_c, {"rating": "S5M", "company": "S", "size": 5, "strategy": "M"}, {"dates": ["2026-12-21"]}, False)
        self.assertTrue(any("impact" in p for p in probs), probs)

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

    def test_11_v402_kmd_tier_and_evidence_alignment(self):
        # 1) severe_asymmetry threshold: upside=-5% keeps M; upside=-12% forces D; override>=6 chars allows M
        r_mid = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=40.0, upside_pct=-5.0,
        )
        self.assertEqual(r_mid["strategy"], "M")
        self.assertFalse(r_mid["strategy_downgraded"])

        r_asym = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=40.0, upside_pct=-12.0,
        )
        self.assertEqual(r_asym["strategy"], "D")
        self.assertTrue(r_asym["strategy_downgraded"])

        r_asym_ov = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=40.0, upside_pct=-12.0,
            override_rationale="高股息与回购托底保留观察",
        )
        self.assertEqual(r_asym_ov["strategy"], "M")
        self.assertFalse(r_asym_ov["strategy_downgraded"])

        # 2) K-tier downside limits: S/A <= 20%, B <= 15%
        for comp in ("S", "A"):
            r_k_ok = rating_engine.evaluate_rating(
                company=comp, size=4, strategy="K", confidence="medium",
                support_downside_pct=18.0, upside_pct=55.0, catalyst_ok=True,
            )
            self.assertEqual(r_k_ok["strategy"], "K", comp)
            self.assertEqual(r_k_ok["k_criteria_check"]["downside_threshold_pct"], 20.0)
            r_k_fail = rating_engine.evaluate_rating(
                company=comp, size=4, strategy="K", confidence="medium",
                support_downside_pct=21.0, upside_pct=55.0, catalyst_ok=True,
            )
            self.assertEqual(r_k_fail["strategy"], "M", comp)

        r_b_fail = rating_engine.evaluate_rating(
            company="B", size=3, strategy="K", confidence="medium",
            support_downside_pct=18.0, upside_pct=55.0, catalyst_ok=True,
        )
        self.assertEqual(r_b_fail["strategy"], "M")
        self.assertEqual(r_b_fail["k_criteria_check"]["downside_threshold_pct"], 15.0)

        # Alternative ratings must enforce B-tier 15% cap when main rating is A+K at 18% downside
        r_ak_alt = rating_engine.evaluate_rating(
            company="A", size=4, strategy="K", confidence="medium",
            support_downside_pct=18.0, upside_pct=55.0, catalyst_ok=True,
        )
        alt_codes = {a["rating"] for a in r_ak_alt["alternative_ratings"]}
        self.assertNotIn("B4K", alt_codes)
        self.assertIn("B4M", alt_codes)

        # 3) Evidence derivation alignment: standalone G3>0 must NOT make good_track=True
        m_g3 = {
            "archetype": "consumer_retail",
            "rating_evidence": {
                "max_single_segment_share": 0.62,
                "dual_axis_split": False,
                "track": {
                    "G1_industry_cagr": 0.052,
                    "G2_cyclical_uptrend": False,
                    "G3_growth_delta_pct": 1.5,
                    "G4_low_penetration_accelerating": False,
                },
                "company": {
                    "C1_leader": False,
                    "C1_niche_leader_share_gaining": True,
                    "C2_approaching_leader": False,
                    "C3_rev_growth": -0.04,
                    "C3_roe": 0.135,
                    "C4_ni_yoy": -0.10,
                },
                "size": {"tam_tier_score": 4, "float_mcap_cny_b": 8.0, "adv20_cny_b": 0.17},
            },
        }
        ev = rating_engine.derive_rating_from_evidence(m_g3)
        self.assertFalse(ev["good_track"])
        self.assertTrue(ev["good_company"])
        self.assertEqual(ev["derived_company"], "B")
        self.assertEqual(ev["derived_size"], 3)

    def test_12_v41_hardening_and_html_football_field(self):
        # 1) _normalize_kline_input handles list-of-dicts and passes self_check
        raw_list = [
            {"date": f"2026-12-{i + 1:02d}", "close": 10.0 + i * 0.1, "volume": 1000 + i * 10}
            for i in range(5)
        ]
        norm = render_core_html._normalize_kline_input(raw_list)
        self.assertEqual(len(norm["dates"]), 5)
        self.assertEqual(len(norm["closes"]), 5)
        self.assertEqual(len(norm["volumes"]), 5)
        self.assertEqual(norm["events"], [])
        self.assertEqual(render_core_html._normalize_kline_input([{"date": "2026-12-01"}]), {})

        # 2) Chart 1 reference lines use position="start" on RI / SOTP / net-cash DCF & plain peer label
        tpl_path = str(SKILL_DIR / "resources" / "core-conclusion-template.html")
        ec_path = str(SKILL_DIR / "resources" / "echarts.min.js")

        m_ri = _load_fixture("ri_bank.json")
        r_ri = dcf_engine.run_model(m_ri)
        h_ri = render_core_html.render_html(m_ri, r_ri, {"rating": "A4M", "company": "A", "size": 4, "strategy": "M"}, {}, raw_list, tpl_path, ec_path, False)
        self.assertNotIn('"position": "end"', h_ri.split("chart-kline")[0])
        self.assertIn('"position": "start"', h_ri)

        m_so = _load_fixture("sotp_holding.json")
        r_so = dcf_engine.run_model(m_so)
        h_so = render_core_html.render_html(m_so, r_so, {"rating": "B3M", "company": "B", "size": 3, "strategy": "M"}, {}, raw_list, tpl_path, ec_path, False)
        self.assertNotIn('"position": "end"', h_so.split("chart-kline")[0])

        m_dcf = _load_fixture("dcf_composite_streams.json")
        m_dcf["capital_structure"] = {"cash": 5000.0, "short_debt": 100.0}
        r_dcf = dcf_engine.run_model(m_dcf)
        h_dcf = render_core_html.render_html(m_dcf, r_dcf, {"rating": "S5M", "company": "S", "size": 5, "strategy": "M"}, {}, raw_list, tpl_path, ec_path, False)
        self.assertIn("可比同行估值", h_dcf)
        self.assertIn("可比同行核心区间", h_dcf)
        self.assertIn("每股净现金", h_dcf)
        self.assertNotIn('"position": "end"', h_dcf.split("chart-kline")[0])

        # self_check accepts list-format kline without raising kline.dates missing
        good_c = {
            "one_line_thesis": "测试主逻辑",
            "fin_date": "FY2025",
            "narrative": [{"title": "n", "body": "b"}],
            "narrative_mapping": [{"title": "m", "body": "b"}],
            "four_vars": [{"name": "空间", "badge": "warn", "verdict": "合理", "evidence": "依据", "impact": "中性"}],
            "resonance": [{"dim": "估值", "badge": "warn", "verdict": "合理", "evidence": "依据"}],
            "catalysts": [{"title": "c", "body": "b"}],
            "risks": [{"title": "r", "body": "b"}],
        }
        probs, _, _ = render_core_html.self_check(h_dcf, good_c, {"rating": "S5M", "company": "S", "size": 5, "strategy": "M"}, raw_list, False)
        self.assertFalse(any("kline.dates" in p for p in probs), probs)

        # 3) d_override_rationale isolation: numeric/axis overrides must NOT silently waive D guardrails
        r_blocked = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=40.0, upside_pct=-15.0,
            overrides=[{"field": "upside_pct", "derived": -18.0, "used": -15.0, "rationale": "口径微调理由足够长"}],
            override_rationale="口径微调理由足够长",
        )
        self.assertEqual(r_blocked["strategy"], "D")
        self.assertTrue(r_blocked["strategy_downgraded"])

        r_waived = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=40.0, upside_pct=-15.0,
            overrides=[{"field": "upside_pct", "derived": -18.0, "used": -15.0, "rationale": "口径微调理由足够长"}],
            override_rationale="口径微调理由足够长",
            d_override_rationale="高股息托底且现金充裕保留观察",
        )
        self.assertEqual(r_waived["strategy"], "M")
        self.assertFalse(r_waived["strategy_downgraded"])
        self.assertTrue(any("已豁免盈亏比失衡" in w for w in r_waived["warnings"]), r_waived["warnings"])

        r_overval_waived = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=20.0, upside_pct=-25.0,
            d_override_rationale="短期周期底部静态高估暂留观察",
        )
        self.assertEqual(r_overval_waived["strategy"], "M")
        self.assertTrue(any("已豁免严重高估" in w for w in r_overval_waived["warnings"]), r_overval_waived["warnings"])

        # 4) check_directory_hygiene detects leftover _data/qa/
        with tempfile.TemporaryDirectory() as td:
            cdir = Path(td)
            (cdir / "_data" / "qa").mkdir(parents=True)
            hy_errs = consistency_check.check_directory_hygiene(cdir)
            self.assertTrue(any("_data/qa/" in e for e in hy_errs), hy_errs)

        # 5) reverse_dcf_engine hedged_operating_short_debt keeps total_debt/net_debt/market_ev intact
        base_inp = {
            "current_price": 10.0,
            "shares": 100.0,
            "rf": 0.025,
            "erp": 0.06,
            "beta": 1.0,
            "tax_rate": 0.25,
            "capital_structure": {
                "cash": 1500.0,
                "short_debt": 2000.0,
                "long_debt": 100.0,
            },
        }
        hedged_inp = json.loads(json.dumps(base_inp))
        hedged_inp["capital_structure"]["hedged_operating_short_debt"] = 1200.0
        hedged_inp["capital_structure"]["hedged_operating_short_debt_note"] = "黄金租赁负债"
        b_raw = reverse_dcf_engine.compute_wacc_and_bridge(base_inp)
        b_hdg = reverse_dcf_engine.compute_wacc_and_bridge(hedged_inp)
        self.assertAlmostEqual(b_raw["total_debt"], b_hdg["total_debt"], places=6)
        self.assertAlmostEqual(b_raw["net_debt"], b_hdg["net_debt"], places=6)
        self.assertAlmostEqual(b_raw["market_ev"], b_hdg["market_ev"], places=6)
        cf_hdg = reverse_dcf_engine.compute_asset_floor_and_cashflow(hedged_inp, b_hdg)
        c1 = cf_hdg["checks"][0]
        self.assertEqual(c1["value"], "1.88x")
        self.assertEqual(cf_hdg["cash_to_short_debt"], 1.88)
        self.assertIn("黄金租赁负债", c1["detail"])
        self.assertIn("0.75x", c1["detail"])

        # 6) Review Round-1 fixes: kline sort/NaN/MA20, alt-K upside floor, regex guards
        with tempfile.TemporaryDirectory() as td:
            kp_rev = Path(td) / "kline_rev.json"
            rev_rows = [
                {"date": "2026-01-03", "close": 12.0},
                {"date": "2026-01-01", "close": 10.0},
                {"date": "2026-01-02", "close": float("nan")},
                {"date": "2026-01-04", "close": -5.0},
                {"date": "2026-01-05", "close": 15.0},
            ]
            kp_rev.write_text(json.dumps(rev_rows, allow_nan=True), encoding="utf-8")
            km_rev = rating_engine.compute_kline_metrics(str(kp_rev))
            self.assertEqual(km_rev["last_date"], "2026-01-05")
            self.assertEqual(km_rev["last_close"], 15.0)
            self.assertEqual(km_rev["sample_days"], 3)
            self.assertIsNone(km_rev["ma20"])
            self.assertIsNone(km_rev["ma60"])
            self.assertEqual(km_rev["momentum_score"], 0.5)

        r_low_up = rating_engine.evaluate_rating(
            company="A", size=4, strategy="M", confidence="medium",
            support_downside_pct=10.0, upside_pct=20.0, catalyst_ok=True,
        )
        self.assertFalse(any(a["rating"].endswith("K") for a in r_low_up["alternative_ratings"]))

        self.assertIsNone(consistency_check.LABELED_VALMID_RE.search("估值中枢为 12.5%"))
        self.assertIsNone(consistency_check.LABELED_PRICE_RE.search("现价对应 2026E PE 25x"))
        m_px = consistency_check.LABELED_PRICE_RE.search("行情基准收盘价（2026年12月19日，前复权） 9.28 元")
        self.assertIsNotNone(m_px)
        self.assertEqual(m_px.group(1) + (("." + m_px.group(2)) if m_px.group(2) else ""), "9.28")

        # 7) None confidence renders em-dash, English confidence maps to Chinese, year int has no .00
        tbl_html = render_core_html._render_dict_list_table(
            [{"year": 2026, "count": 1200, "confidence": None}, {"year": 2027, "count": 1500, "confidence": "high"}],
            "测试表",
            {"year": "年份", "count": "数量", "confidence": "置信度"},
        )
        self.assertNotIn(">None<", tbl_html)
        self.assertIn(">高<", tbl_html)
        self.assertIn(">2026<", tbl_html)
        self.assertIn(">1,200<", tbl_html)

        # 8) Round-2 review assertions
        # 8a) major_veto + d_override_rationale must stay D and NOT emit misleading 已豁免 warning
        r_mv = rating_engine.evaluate_rating(
            company="B", size=3, strategy="M", confidence="medium",
            support_downside_pct=40.0, upside_pct=-25.0,
            veto=["重大财务造假立案"], veto_severity="major",
            d_override_rationale="尝试豁免但重大否决不应被跳过",
        )
        self.assertEqual(r_mv["strategy"], "D")
        self.assertFalse(any("已豁免" in w for w in r_mv["warnings"]), r_mv["warnings"])

        # 8b) build_alternative_ratings blocks K when upside_pct or support_downside_pct is None
        r_none_k = rating_engine.evaluate_rating(
            company="A", size=4, strategy="M", confidence="medium",
            support_downside_pct=None, upside_pct=60.0, catalyst_ok=True,
        )
        self.assertFalse(any(a["rating"].endswith("K") for a in r_none_k["alternative_ratings"]))
        r_none_up = rating_engine.evaluate_rating(
            company="A", size=4, strategy="M", confidence="medium",
            support_downside_pct=10.0, upside_pct=None, catalyst_ok=True,
        )
        self.assertFalse(any(a["rating"].endswith("K") for a in r_none_up["alternative_ratings"]))

        # 8c) check_directory_hygiene detects _data/_tmp/ and nested .DS_Store
        with tempfile.TemporaryDirectory() as td:
            cdir = Path(td)
            (cdir / "_data" / "_tmp" / "sub").mkdir(parents=True)
            (cdir / "_data" / "_tmp" / "sub" / ".DS_Store").write_text("junk", encoding="utf-8")
            hy_errs2 = consistency_check.check_directory_hygiene(cdir)
            self.assertTrue(any("_data/_tmp/" in e for e in hy_errs2), hy_errs2)
            self.assertTrue(any(".DS_Store" in e for e in hy_errs2), hy_errs2)

        # 8d) sentence-ending price regex still matches "收盘价 12.5."
        m_dot = consistency_check.LABELED_PRICE_RE.search("收盘价 12.5.")
        self.assertIsNotNone(m_dot)
        self.assertEqual(m_dot.group(1) + "." + m_dot.group(2), "12.5")

        # 8e) reverse_dcf_engine hedged_operating_short_debt > short_debt clamps & discloses
        over_inp = json.loads(json.dumps(base_inp))
        over_inp["capital_structure"]["hedged_operating_short_debt"] = 2500.0
        over_inp["capital_structure"]["hedged_operating_short_debt_note"] = "黄金租赁负债"
        b_ov = reverse_dcf_engine.compute_wacc_and_bridge(over_inp)
        cf_ov = reverse_dcf_engine.compute_asset_floor_and_cashflow(over_inp, b_ov)
        c1_ov = cf_ov["checks"][0]
        self.assertEqual(c1_ov["status"], "剔除对冲短债后无短债")
        self.assertIn("已按上限截断", c1_ov["detail"])
        self.assertEqual(c1_ov["cash_to_short_debt_raw"], 0.75)
        self.assertEqual(c1_ov["hedged_operating_short_debt"], 2000.0)

        # 8f) render_core_html Football Field layout + descending/dirty kline list normalizer
        self.assertIn("right: 148", h_dcf)
        self.assertIn("encode: { x: [1, 2], y: [0] }", h_dcf)
        dirty_desc = [
            {"date": "2026-12-03", "close": 12.0, "volume": 300},
            {"date": "2026-12-02", "close": float("nan"), "volume": 200},
            {"date": "2026-12-01", "close": 10.0},
            {"date": "2026-12-04", "close": -1.0, "volume": 400},
        ]
        norm_dd = render_core_html._normalize_kline_input(dirty_desc)
        self.assertEqual(norm_dd["dates"], ["2026-12-01", "2026-12-03"])
        self.assertEqual(norm_dd["closes"], [10.0, 12.0])
        self.assertEqual(norm_dd["volumes"], [None, 300.0])


if __name__ == "__main__":
    unittest.main()
