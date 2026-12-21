"""Automated tests for clean-room FP&A Autopilot Demo."""

from __future__ import annotations

import copy
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "src"))

from audit_and_extract import audit_workbook, extract_baseline_mart, verify_balance_sheet_tieout
from generate_synthetic_workbook import build_workbook
from model_math import SCENARIOS, run_model
from narrative_coherence import build_verified_executive_claims, check_narrative_coherence
from scenario_engine import build_delta_table, run_all_scenarios


def test_workbook_formulas_and_no_errors(tmp_path: Path) -> None:
    xlsx = build_workbook(tmp_path / "model.xlsx")
    audit = audit_workbook(xlsx)
    assert audit["workbook_audit_status"] == "PASS"
    assert audit["missing_sheets"] == []
    assert audit["formula_error_count"] == 0
    assert audit["total_formula_cells"] >= 150


def test_all_scenarios_tie_out_exactly() -> None:
    for name, params in SCENARIOS.items():
        mart = run_model(params)
        ok, max_diff = verify_balance_sheet_tieout(mart, tol=0.001)
        assert ok, f"Scenario {name} BS mismatch: {max_diff}"
        assert mart["audit"]["cross_table_max_diff"] < 0.001
        assert mart["audit"]["status"] == "PASS"


def test_bs_tieout_catches_injected_mismatch() -> None:
    mart = run_model(SCENARIOS["Base_Case"])
    broken = copy.deepcopy(mart)
    broken["balance_sheet"][2]["total_assets"] += 42.5
    ok, max_diff = verify_balance_sheet_tieout(broken, tol=0.01)
    assert not ok
    assert max_diff >= 42.4


def test_narrative_coherence_pass_and_catch_contradiction() -> None:
    mart = run_model(SCENARIOS["Base_Case"])
    claims = build_verified_executive_claims(mart)
    res_ok = check_narrative_coherence(claims, mart)
    assert res_ok["status"] == "PASS"
    assert res_ok["violation_count"] == 0

    bad_claims = [
        {
            "text": "Consolidated revenue declined sharply in 2027P to IDR 100.0 billion.",
            "metric_path": ("income_statement", 2, "revenue"),
            "compare_idx": 1,
            "quoted_value": 100.0,
            "unit": "idr_b",
        }
    ]
    res_bad = check_narrative_coherence(bad_claims, mart)
    assert res_bad["status"] == "FAIL"
    types = {v["type"] for v in res_bad["violations"]}
    assert "DIRECTION_MISMATCH" in types
    assert "NUMERIC_DRIFT" in types


def test_delta_bridge_ordering() -> None:
    base = run_model(SCENARIOS["Base_Case"])
    up = run_model(SCENARIOS["Expansion_Upside"])
    stress = run_model(SCENARIOS["Macro_Stress"])
    b_up = build_delta_table(base, up, year_idx=2)
    b_st = build_delta_table(base, stress, year_idx=2)
    rev_up_delta = next(r["delta"] for r in b_up if r["metric"] == "Revenue (IDR B)")
    rev_st_delta = next(r["delta"] for r in b_st if r["metric"] == "Revenue (IDR B)")
    assert rev_up_delta > 0
    assert rev_st_delta < 0


def test_generated_artifacts_exist_and_nonempty() -> None:
    xlsx = REPO_ROOT / "data" / "NSFT_Financial_Model_2027_SYNTHETIC.xlsx"
    docx = REPO_ROOT / "output" / "NSFT_Executive_Plan_2027.docx"
    html = REPO_ROOT / "output" / "NSFT_Executive_Plan_2027.html"
    mart = REPO_ROOT / "output" / "financial_mart_baseline.json"
    bridge = REPO_ROOT / "output" / "delta_bridge.md"
    for p in (xlsx, docx, html, mart, bridge):
        assert p.exists(), f"Missing artifact: {p}"
        assert p.stat().st_size > 500, f"Artifact unexpectedly small: {p}"
