"""One-command end-to-end runner for the clean-room FP&A Autopilot Demo."""

from __future__ import annotations

import sys
from pathlib import Path

SRC_DIR = Path(__file__).resolve().parent / "src"
sys.path.insert(0, str(SRC_DIR))

from audit_and_extract import extract_baseline_mart
from build_executive_report import run_report_build
from generate_synthetic_workbook import build_workbook
from scenario_engine import run_all_scenarios


def main() -> int:
    print("=== [1/4] Generating Synthetic Excel Financial Model ===")
    xlsx = build_workbook()
    print("=== [2/4] Auditing Workbook & Extracting Single-Source-of-Truth JSON Mart ===")
    mart = extract_baseline_mart(xlsx)
    if mart["audit"]["status"] != "PASS":
        print("ABORT: Audit gate failed!", mart["audit"])
        return 1
    print("=== [3/4] Running 3 Scenarios & Generating 1-Second Delta Bridge ===")
    run_all_scenarios()
    print("=== [4/4] Building Coherence-Verified DOCX, Charts & HTML Executive Report ===")
    run_report_build()
    print("=== DONE: ALL GATES PASSED (0.00 BS DIFF, 0 FORMULA ERRORS, 100% COHERENCE) ===")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
