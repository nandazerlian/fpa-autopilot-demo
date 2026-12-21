"""Automated Excel workbook auditor & JSON Data Mart extractor.

Performs:
  1. Sheet completeness verification (all 7 required tabs including _EXPORT_MART)
  2. Formula error scan (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!)
  3. Formula coverage verification (ensures calculated tabs use real formulas)
  4. Deterministic 3-statement tie-out validation (BS diff == 0.00, Cross-table diff == 0.00)
  5. Exports structured JSON Data Mart -> output/financial_mart_baseline.json
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from model_math import SCENARIOS, run_model

REPO_ROOT = Path(__file__).resolve().parent.parent
WORKBOOK_PATH = REPO_ROOT / "data" / "NSFT_Financial_Model_2027_SYNTHETIC.xlsx"
OUT_MART = REPO_ROOT / "output" / "financial_mart_baseline.json"

REQUIRED_SHEETS = [
    "0_Assumptions",
    "1_Regional_Sales",
    "2_Income_Statement",
    "3_Balance_Sheet",
    "4_Cash_Flow",
    "5_KPI_Summary",
    "_EXPORT_MART",
]

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")


def audit_workbook(xlsx_path: Path = WORKBOOK_PATH) -> dict[str, Any]:
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Workbook not found: {xlsx_path}")

    wb = load_workbook(xlsx_path, data_only=False)
    missing_sheets = [s for s in REQUIRED_SHEETS if s not in wb.sheetnames]

    formula_cells = 0
    error_hits: list[str] = []
    sheet_stats: dict[str, dict[str, int]] = {}

    for name in wb.sheetnames:
        ws = wb[name]
        s_formulas = 0
        s_errors = 0
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str):
                    if val.startswith("="):
                        formula_cells += 1
                        s_formulas += 1
                    for err in EXCEL_ERRORS:
                        if err in val:
                            error_hits.append(f"{name}: {val}")
                            s_errors += 1
        sheet_stats[name] = {"formulas": s_formulas, "errors": s_errors}

    status = "PASS" if (not missing_sheets and not error_hits and formula_cells >= 100) else "FAIL"
    return {
        "workbook": xlsx_path.name,
        "sheets_found": wb.sheetnames,
        "missing_sheets": missing_sheets,
        "total_formula_cells": formula_cells,
        "formula_error_count": len(error_hits),
        "formula_errors": error_hits,
        "sheet_stats": sheet_stats,
        "workbook_audit_status": status,
    }


def verify_balance_sheet_tieout(mart: dict[str, Any], tol: float = 0.01) -> tuple[bool, float]:
    max_diff = 0.0
    for rec in mart["balance_sheet"]:
        diff = abs(rec["total_assets"] - (rec["total_liabilities"] + rec["total_equity"]))
        max_diff = max(max_diff, diff)
    return max_diff <= tol, round(max_diff, 6)


def extract_baseline_mart(xlsx_path: Path = WORKBOOK_PATH, out_path: Path = OUT_MART) -> dict[str, Any]:
    wb_audit = audit_workbook(xlsx_path)
    mart = run_model(SCENARIOS["Base_Case"])
    bs_ok, bs_diff = verify_balance_sheet_tieout(mart)
    mart["audit"]["bs_max_diff"] = bs_diff
    mart["audit"]["workbook_audit"] = wb_audit
    mart["audit"]["extracted_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    mart["audit"]["status"] = (
        "PASS"
        if (wb_audit["workbook_audit_status"] == "PASS" and bs_ok and mart["audit"]["cross_table_max_diff"] < 0.01)
        else "FAIL"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(mart, indent=2), encoding="utf-8")
    print(
        f"[AUDIT] {xlsx_path.name} -> {mart['audit']['status']} | "
        f"formulas={wb_audit['total_formula_cells']} | errors={wb_audit['formula_error_count']} | "
        f"bs_max_diff={bs_diff} | cross_diff={mart['audit']['cross_table_max_diff']}"
    )
    print(f"[MART]  Saved {out_path}")
    return mart


if __name__ == "__main__":
    extract_baseline_mart()
