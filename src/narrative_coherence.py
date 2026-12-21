"""Automated Narrative Coherence Gate (verifies executive prose against JSON Data Mart).

Catches two common executive reporting bugs before PDF/Word distribution:
  1. Directional contradictions (e.g., claiming "revenue declined" when revenue actually grew)
  2. Numeric drift (e.g., quoting a percentage or IDR-Billion figure that diverges from the Data Mart)
"""

from __future__ import annotations

import re
from typing import Any

GROWTH_WORDS = ("grew", "increased", "expanded", "rose", "growth", "higher", "climbed", "surged")
DECLINE_WORDS = ("declined", "decreased", "contracted", "fell", "dropped", "lower", "shrank", "weakened")


def check_narrative_coherence(
    claims: list[dict[str, Any]],
    mart: dict[str, Any],
    pct_tolerance: float = 0.25,
    abs_tolerance: float = 1.5,
) -> dict[str, Any]:
    """Validate structured management claims against the authoritative JSON Data Mart.

    Each claim dict supports:
      - text: prose sentence shown in executive report
      - metric_path: tuple e.g. ("income_statement", 2, "revenue") or ("kpis", 2, "ebitda_margin_pct")
      - compare_idx: optional prior index for directional checks
      - expected_value: optional float quoted in text
      - unit: "pct" | "idr_b" | "ratio"
    """
    violations: list[dict[str, Any]] = []
    checked = 0

    for c in claims:
        checked += 1
        text = c["text"]
        low = text.lower()
        section, idx, key = c["metric_path"]
        actual = float(mart[section][idx][key])

        # 1. Directional check when compare_idx is supplied
        if "compare_idx" in c and c["compare_idx"] is not None:
            prior = float(mart[section][c["compare_idx"]][key])
            delta = actual - prior
            claims_growth = any(re.search(rf"\b{w}\b", low) for w in GROWTH_WORDS)
            claims_decline = any(re.search(rf"\b{w}\b", low) for w in DECLINE_WORDS)
            if delta > 0 and claims_decline and not claims_growth:
                violations.append(
                    {
                        "type": "DIRECTION_MISMATCH",
                        "text": text,
                        "detail": f"{section}[{idx}].{key} actually INCREASED ({prior:.2f} -> {actual:.2f}), prose claims decline.",
                    }
                )
            elif delta < 0 and claims_growth and not claims_decline:
                violations.append(
                    {
                        "type": "DIRECTION_MISMATCH",
                        "text": text,
                        "detail": f"{section}[{idx}].{key} actually DECLINED ({prior:.2f} -> {actual:.2f}), prose claims growth.",
                    }
                )

        # 2. Numeric reconciliation check
        if "quoted_value" in c and c["quoted_value"] is not None:
            quoted = float(c["quoted_value"])
            unit = c.get("unit", "idr_b")
            tol = pct_tolerance if unit == "pct" else abs_tolerance
            if abs(quoted - actual) > tol:
                violations.append(
                    {
                        "type": "NUMERIC_DRIFT",
                        "text": text,
                        "detail": f"Prose quotes {quoted:.2f} vs Data Mart {actual:.2f} (tol={tol}).",
                    }
                )

    return {
        "status": "PASS" if len(violations) == 0 else "FAIL",
        "claims_checked": checked,
        "violation_count": len(violations),
        "violations": violations,
    }


def build_verified_executive_claims(mart: dict[str, Any]) -> list[dict[str, Any]]:
    """Build executive narrative paragraphs directly from the JSON Data Mart (guaranteed single source of truth)."""
    rev_26 = mart["income_statement"][1]["revenue"]
    rev_27 = mart["income_statement"][2]["revenue"]
    rev_yoy_27 = mart["kpis"][2]["rev_yoy_pct"]
    ebitda_27 = mart["income_statement"][2]["ebitda"]
    ebitda_m_27 = mart["kpis"][2]["ebitda_margin_pct"]
    ni_27 = mart["income_statement"][2]["net_income"]
    fcf_27 = mart["kpis"][2]["free_cash_flow"]
    roe_27 = mart["kpis"][2]["roe_pct"]
    cash_29 = mart["balance_sheet"][4]["cash"]
    de_27 = mart["kpis"][2]["debt_to_equity"]

    return [
        {
            "text": f"Consolidated revenue is projected to grow {rev_yoy_27:.1f}% YoY in 2027P to IDR {rev_27:,.1f} billion (up from IDR {rev_26:,.1f} billion in 2026F), led by disciplined expansion across Java and outer-island cold-chain hubs.",
            "metric_path": ("income_statement", 2, "revenue"),
            "compare_idx": 1,
            "quoted_value": rev_27,
            "unit": "idr_b",
        },
        {
            "text": f"Operating profitability remains resilient with 2027P EBITDA reaching IDR {ebitda_27:,.1f} billion, representing an EBITDA margin of {ebitda_m_27:.1f}%.",
            "metric_path": ("kpis", 2, "ebitda_margin_pct"),
            "quoted_value": ebitda_m_27,
            "unit": "pct",
        },
        {
            "text": f"Net income for 2027P reaches IDR {ni_27:,.1f} billion, translating into Return on Equity (ROE) of {roe_27:.1f}% while maintaining conservative leverage at {de_27:.2f}x Debt/Equity.",
            "metric_path": ("income_statement", 2, "net_income"),
            "compare_idx": 1,
            "quoted_value": ni_27,
            "unit": "idr_b",
        },
        {
            "text": f"Cash generation stays healthy with 2027P Free Cash Flow of IDR {fcf_27:,.1f} billion, supporting gradual deleveraging and lifting ending cash balances to IDR {cash_29:,.1f} billion by 2029P.",
            "metric_path": ("balance_sheet", 4, "cash"),
            "compare_idx": 2,
            "quoted_value": cash_29,
            "unit": "idr_b",
        },
    ]
