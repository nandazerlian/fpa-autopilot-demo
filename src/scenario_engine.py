"""Multi-scenario stress engine & 1-second executive delta bridge generator.

Runs Base_Case, Expansion_Upside, and Macro_Stress, verifies 0.00 Balance Sheet tie-out
on every single scenario, and exports:
  - output/scenarios_all.json
  - output/delta_bridge.md
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from model_math import SCENARIOS, run_model

REPO_ROOT = Path(__file__).resolve().parent.parent
OUT_JSON = REPO_ROOT / "output" / "scenarios_all.json"
OUT_BRIDGE = REPO_ROOT / "output" / "delta_bridge.md"


def build_delta_table(base: dict[str, Any], other: dict[str, Any], year_idx: int = 2) -> list[dict[str, Any]]:
    """Compare Base vs scenario at a given year index (default idx=2 -> 2027P)."""
    metrics = [
        ("Revenue (IDR B)", base["income_statement"][year_idx]["revenue"], other["income_statement"][year_idx]["revenue"], "B"),
        ("EBITDA (IDR B)", base["income_statement"][year_idx]["ebitda"], other["income_statement"][year_idx]["ebitda"], "B"),
        ("EBITDA Margin (%)", base["kpis"][year_idx]["ebitda_margin_pct"], other["kpis"][year_idx]["ebitda_margin_pct"], "pp"),
        ("Net Income (IDR B)", base["income_statement"][year_idx]["net_income"], other["income_statement"][year_idx]["net_income"], "B"),
        ("Free Cash Flow (IDR B)", base["kpis"][year_idx]["free_cash_flow"], other["kpis"][year_idx]["free_cash_flow"], "B"),
        ("Ending Cash (IDR B)", base["balance_sheet"][year_idx]["cash"], other["balance_sheet"][year_idx]["cash"], "B"),
        ("ROE (%)", base["kpis"][year_idx]["roe_pct"], other["kpis"][year_idx]["roe_pct"], "pp"),
        ("Debt / Equity (x)", base["kpis"][year_idx]["debt_to_equity"], other["kpis"][year_idx]["debt_to_equity"], "x"),
    ]
    rows = []
    for label, b, o, unit in metrics:
        delta = o - b
        pct = ((o / b) - 1.0) * 100.0 if (unit == "B" and b != 0) else None
        rows.append(
            {
                "metric": label,
                "base": round(b, 3),
                "scenario": round(o, 3),
                "delta": round(delta, 3),
                "delta_pct": round(pct, 2) if pct is not None else None,
                "unit": unit,
            }
        )
    return rows


def run_all_scenarios(out_json: Path = OUT_JSON, out_bridge: Path = OUT_BRIDGE) -> dict[str, Any]:
    results = {name: run_model(params) for name, params in SCENARIOS.items()}

    for name, mart in results.items():
        if mart["audit"]["status"] != "PASS":
            raise RuntimeError(f"Balance sheet / cross-table tie-out FAILED in scenario {name}: {mart['audit']}")

    base = results["Base_Case"]
    bridges = {
        "Expansion_Upside": build_delta_table(base, results["Expansion_Upside"], year_idx=2),
        "Macro_Stress": build_delta_table(base, results["Macro_Stress"], year_idx=2),
    }

    payload = {
        "company": base["company"],
        "currency": base["currency"],
        "focus_period": "2027P",
        "scenarios": results,
        "bridges_2027P": bridges,
    }
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    md = [
        "# NSFT 2027P Scenario Delta Bridge (Automated Audit Passed)",
        "**Company:** PT Nusantara Sejahtera Fiktif Tbk (100% Synthetic Demo) | **Focus Period:** `2027P`",
        "",
        "## Quality Gate Status Across All Scenarios",
        "| Scenario | BS Max Diff | Cross-Table Diff | Gate |",
        "| :--- | :---: | :---: | :---: |",
    ]
    for name, mart in results.items():
        a = mart["audit"]
        md.append(f"| `{name}` | `{a['bs_max_diff']:.4f}` | `{a['cross_table_max_diff']:.4f}` | **{a['status']}** |")

    for sc_name, rows in bridges.items():
        md.extend(
            [
                "",
                f"## 2027P Bridge: `Base_Case` vs `{sc_name}`",
                "| Metric | Base_Case | " + sc_name + " | Delta | Delta % |",
                "| :--- | :---: | :---: | :---: | :---: |",
            ]
        )
        for r in rows:
            pct_str = f"{r['delta_pct']:+.2f}%" if r["delta_pct"] is not None else "—"
            unit_sfx = " pp" if r["unit"] == "pp" else ("x" if r["unit"] == "x" else "")
            md.append(
                f"| {r['metric']} | {r['base']:,.2f} | {r['scenario']:,.2f} | {r['delta']:+,.2f}{unit_sfx} | {pct_str} |"
            )

    out_bridge.write_text("\n".join(md) + "\n", encoding="utf-8")
    print(f"[SCENARIOS] Saved {out_json} & {out_bridge} (3/3 PASS)")
    return payload


if __name__ == "__main__":
    run_all_scenarios()
