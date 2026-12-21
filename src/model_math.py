"""Deterministic 3-statement financial model engine for PT Nusantara Sejahtera Fiktif Tbk (NSFT).

100% synthetic demonstration data for portfolio & educational purposes.
Guarantees exact Balance Sheet tie-out (Assets == Liabilities + Equity) to 0.00 across
every historical, forecast, and scenario period without requiring Microsoft Excel COM.
"""

from __future__ import annotations

from dataclasses import dataclass, asdict
from typing import Any

PERIODS = ["2025A", "2026F", "2027P", "2028P", "2029P"]
REGIONS = ["Jabodetabek", "Jawa Barat", "Jawa Tengah", "Jawa Timur", "Luar Jawa"]

# Base 2025A regional revenue (IDR Billions)
BASE_2025_REGIONAL_REV: dict[str, float] = {
    "Jabodetabek": 620.0,
    "Jawa Barat": 390.0,
    "Jawa Tengah": 265.0,
    "Jawa Timur": 345.0,
    "Luar Jawa": 230.0,
}  # Total 2025A = 1,850.0B

# Regional growth multipliers relative to consolidated volume growth
REGIONAL_GROWTH_SPREAD: dict[str, float] = {
    "Jabodetabek": -0.010,
    "Jawa Barat": 0.005,
    "Jawa Tengah": 0.000,
    "Jawa Timur": 0.005,
    "Luar Jawa": 0.025,
}

# 2025A Opening Balance Sheet anchor (IDR Billions) — ties out exactly:
# Assets = 310 (Cash) + 215 (AR) + 190 (Inv) + 885 (Net PPE) = 1,600.0
# Liab   = 160 (AP) + 460 (Debt) = 620.0
# Equity = 480 (Share Capital) + 500 (Retained Earnings) = 980.0
# Check: 1,600.0 - (620.0 + 980.0) = 0.00
OPENING_2025_BS = {
    "cash": 310.0,
    "ar": 215.0,
    "inventory": 190.0,
    "net_ppe": 885.0,
    "ap": 160.0,
    "debt": 460.0,
    "share_capital": 480.0,
    "retained_earnings": 500.0,
}


@dataclass(frozen=True)
class ScenarioParams:
    name: str
    description: str
    volume_growth: float          # Annual base volume growth (e.g., 0.085 = +8.5%)
    asp_mix_growth: float         # Annual ASP / product mix uplift (e.g., 0.025 = +2.5%)
    cogs_pct_rev: float           # COGS as % of revenue
    opex_pct_rev: float           # Operating expenses (excl. D&A) as % of revenue
    depr_pct_beg_ppe: float       # Depreciation as % of beginning net PPE
    capex_pct_rev: float          # Capex as % of revenue
    cost_of_debt: float           # Effective annual interest rate on beginning debt
    tax_rate: float               # Effective corporate tax rate
    dividend_payout: float        # Dividend payout ratio on positive net income
    ar_days: float                # Days sales outstanding (365-day basis)
    inv_days: float               # Days inventory outstanding
    ap_days: float                # Days payable outstanding
    annual_debt_draw_net: float   # Net debt issuance (+) or repayment (-) in IDR B per forecast year


SCENARIOS: dict[str, ScenarioParams] = {
    "Base_Case": ScenarioParams(
        name="Base_Case",
        description="Steady organic cold-chain expansion across Java & outer islands with disciplined margin execution.",
        volume_growth=0.085,
        asp_mix_growth=0.025,
        cogs_pct_rev=0.695,
        opex_pct_rev=0.145,
        depr_pct_beg_ppe=0.095,
        capex_pct_rev=0.065,
        cost_of_debt=0.075,
        tax_rate=0.220,
        dividend_payout=0.300,
        ar_days=40.0,
        inv_days=50.0,
        ap_days=42.0,
        annual_debt_draw_net=-20.0,
    ),
    "Expansion_Upside": ScenarioParams(
        name="Expansion_Upside",
        description="Faster outer-island hub rollout, premium mix shift, and operating leverage on fulfillment costs.",
        volume_growth=0.125,
        asp_mix_growth=0.035,
        cogs_pct_rev=0.680,
        opex_pct_rev=0.135,
        depr_pct_beg_ppe=0.095,
        capex_pct_rev=0.085,
        cost_of_debt=0.072,
        tax_rate=0.220,
        dividend_payout=0.250,
        ar_days=38.0,
        inv_days=46.0,
        ap_days=44.0,
        annual_debt_draw_net=25.0,
    ),
    "Macro_Stress": ScenarioParams(
        name="Macro_Stress",
        description="Slower consumer demand, input-cost inflation, tighter credit conditions, and higher working capital days.",
        volume_growth=0.030,
        asp_mix_growth=0.015,
        cogs_pct_rev=0.725,
        opex_pct_rev=0.160,
        depr_pct_beg_ppe=0.095,
        capex_pct_rev=0.045,
        cost_of_debt=0.092,
        tax_rate=0.220,
        dividend_payout=0.200,
        ar_days=48.0,
        inv_days=60.0,
        ap_days=36.0,
        annual_debt_draw_net=-40.0,
    ),
}


def r2(val: float) -> float:
    return round(float(val), 4)


def run_model(params: ScenarioParams) -> dict[str, Any]:
    """Run deterministic 5-year 3-statement model (IDR Billions)."""
    regional: dict[str, list[float]] = {reg: [] for reg in REGIONS}
    income_statement: list[dict[str, float]] = []
    balance_sheet: list[dict[str, float]] = []
    cash_flow: list[dict[str, float]] = []
    kpis: list[dict[str, float]] = []

    prev_bs: dict[str, float] | None = None

    for idx, period in enumerate(PERIODS):
        if idx == 0:
            # 2025A Base Year (calibrated actuals)
            total_rev = 0.0
            for reg in REGIONS:
                v = BASE_2025_REGIONAL_REV[reg]
                regional[reg].append(r2(v))
                total_rev += v
            cogs = total_rev * 0.700
            opex = total_rev * 0.148
            depr = 80.0
            interest = 36.0
            ebitda = total_rev - cogs - opex
            ebit = ebitda - depr
            ebt = ebit - interest
            tax = max(0.0, ebt * 0.22)
            net_income = ebt - tax
            dividends = max(0.0, net_income * 0.30)

            bs = dict(OPENING_2025_BS)
            total_assets = bs["cash"] + bs["ar"] + bs["inventory"] + bs["net_ppe"]
            total_liab = bs["ap"] + bs["debt"]
            total_eq = bs["share_capital"] + bs["retained_earnings"]
            bs_diff = total_assets - (total_liab + total_eq)

            bs_rec = {
                "cash": r2(bs["cash"]),
                "ar": r2(bs["ar"]),
                "inventory": r2(bs["inventory"]),
                "current_assets": r2(bs["cash"] + bs["ar"] + bs["inventory"]),
                "net_ppe": r2(bs["net_ppe"]),
                "total_assets": r2(total_assets),
                "ap": r2(bs["ap"]),
                "debt": r2(bs["debt"]),
                "total_liabilities": r2(total_liab),
                "share_capital": r2(bs["share_capital"]),
                "retained_earnings": r2(bs["retained_earnings"]),
                "total_equity": r2(total_eq),
                "total_liab_and_equity": r2(total_liab + total_eq),
                "bs_check_diff": r2(bs_diff),
            }
            cf_rec = {
                "net_income": r2(net_income),
                "depreciation": r2(depr),
                "delta_ar": 0.0,
                "delta_inventory": 0.0,
                "delta_ap": 0.0,
                "cfo": r2(net_income + depr),
                "capex": -95.0,
                "cfi": -95.0,
                "net_debt_change": 0.0,
                "dividends": r2(-dividends),
                "cff": r2(-dividends),
                "net_cash_change": r2(net_income + depr - 95.0 - dividends),
                "ending_cash": r2(bs["cash"]),
            }
        else:
            assert prev_bs is not None
            total_rev = 0.0
            for reg in REGIONS:
                reg_growth = (1.0 + params.volume_growth + REGIONAL_GROWTH_SPREAD[reg]) * (1.0 + params.asp_mix_growth) - 1.0
                v = regional[reg][-1] * (1.0 + reg_growth)
                regional[reg].append(r2(v))
                total_rev += v

            cogs = total_rev * params.cogs_pct_rev
            opex = total_rev * params.opex_pct_rev
            ebitda = total_rev - cogs - opex
            depr = prev_bs["net_ppe"] * params.depr_pct_beg_ppe
            ebit = ebitda - depr
            interest = prev_bs["debt"] * params.cost_of_debt
            ebt = ebit - interest
            tax = max(0.0, ebt * params.tax_rate)
            net_income = ebt - tax
            dividends = max(0.0, net_income * params.dividend_payout)

            capex = total_rev * params.capex_pct_rev
            ar = total_rev * (params.ar_days / 365.0)
            inv = cogs * (params.inv_days / 365.0)
            ap = cogs * (params.ap_days / 365.0)
            net_ppe = prev_bs["net_ppe"] + capex - depr
            debt = max(0.0, prev_bs["debt"] + params.annual_debt_draw_net)
            actual_debt_change = debt - prev_bs["debt"]

            delta_ar = -(ar - prev_bs["ar"])
            delta_inv = -(inv - prev_bs["inventory"])
            delta_ap = ap - prev_bs["ap"]

            cfo = net_income + depr + delta_ar + delta_inv + delta_ap
            cfi = -capex
            cff = actual_debt_change - dividends
            net_cash_change = cfo + cfi + cff
            cash = prev_bs["cash"] + net_cash_change

            share_capital = prev_bs["share_capital"]
            retained_earnings = prev_bs["retained_earnings"] + net_income - dividends
            total_assets = cash + ar + inv + net_ppe
            total_liab = ap + debt
            total_eq = share_capital + retained_earnings
            bs_diff = total_assets - (total_liab + total_eq)

            bs_rec = {
                "cash": r2(cash),
                "ar": r2(ar),
                "inventory": r2(inv),
                "current_assets": r2(cash + ar + inv),
                "net_ppe": r2(net_ppe),
                "total_assets": r2(total_assets),
                "ap": r2(ap),
                "debt": r2(debt),
                "total_liabilities": r2(total_liab),
                "share_capital": r2(share_capital),
                "retained_earnings": r2(retained_earnings),
                "total_equity": r2(total_eq),
                "total_liab_and_equity": r2(total_liab + total_eq),
                "bs_check_diff": r2(bs_diff),
            }
            cf_rec = {
                "net_income": r2(net_income),
                "depreciation": r2(depr),
                "delta_ar": r2(delta_ar),
                "delta_inventory": r2(delta_inv),
                "delta_ap": r2(delta_ap),
                "cfo": r2(cfo),
                "capex": r2(-capex),
                "cfi": r2(cfi),
                "net_debt_change": r2(actual_debt_change),
                "dividends": r2(-dividends),
                "cff": r2(cff),
                "net_cash_change": r2(net_cash_change),
                "ending_cash": r2(cash),
            }

        is_rec = {
            "revenue": r2(total_rev),
            "cogs": r2(cogs),
            "gross_profit": r2(total_rev - cogs),
            "opex": r2(opex),
            "ebitda": r2(ebitda),
            "depreciation": r2(depr),
            "ebit": r2(ebit),
            "interest": r2(interest),
            "ebt": r2(ebt),
            "tax": r2(tax),
            "net_income": r2(net_income),
        }

        prev_rev = income_statement[-1]["revenue"] if income_statement else None
        rev_yoy = ((total_rev / prev_rev) - 1.0) if prev_rev else 0.0
        fcf = cf_rec["cfo"] + cf_rec["capex"]
        roe = (net_income / bs_rec["total_equity"]) if bs_rec["total_equity"] else 0.0
        de_ratio = (bs_rec["debt"] / bs_rec["total_equity"]) if bs_rec["total_equity"] else 0.0

        kpi_rec = {
            "rev_yoy_pct": round(rev_yoy * 100.0, 2),
            "gross_margin_pct": round(((total_rev - cogs) / total_rev) * 100.0, 2),
            "ebitda_margin_pct": round((ebitda / total_rev) * 100.0, 2),
            "net_margin_pct": round((net_income / total_rev) * 100.0, 2),
            "roe_pct": round(roe * 100.0, 2),
            "debt_to_equity": round(de_ratio, 3),
            "free_cash_flow": r2(fcf),
        }

        income_statement.append(is_rec)
        balance_sheet.append(bs_rec)
        cash_flow.append(cf_rec)
        kpis.append(kpi_rec)
        prev_bs = {
            "cash": bs_rec["cash"],
            "ar": bs_rec["ar"],
            "inventory": bs_rec["inventory"],
            "net_ppe": bs_rec["net_ppe"],
            "ap": bs_rec["ap"],
            "debt": bs_rec["debt"],
            "share_capital": bs_rec["share_capital"],
            "retained_earnings": bs_rec["retained_earnings"],
        }

    bs_max_diff = max(abs(b["bs_check_diff"]) for b in balance_sheet)
    # Cross-table tie-out: CF ending cash == BS cash, CF net_income == IS net_income
    cross_diffs = []
    for i in range(1, len(PERIODS)):
        cross_diffs.append(abs(cash_flow[i]["ending_cash"] - balance_sheet[i]["cash"]))
        cross_diffs.append(abs(cash_flow[i]["net_income"] - income_statement[i]["net_income"]))
        cross_diffs.append(abs(sum(regional[r][i] for r in REGIONS) - income_statement[i]["revenue"]))
    cross_max_diff = max(cross_diffs) if cross_diffs else 0.0

    return {
        "company": "PT Nusantara Sejahtera Fiktif Tbk (NSFT)",
        "currency": "IDR Billions",
        "disclaimer": "100% synthetic demonstration data for engineering & portfolio showcase.",
        "scenario": params.name,
        "description": params.description,
        "params": asdict(params),
        "periods": PERIODS,
        "regions": REGIONS,
        "regional_sales": regional,
        "income_statement": income_statement,
        "balance_sheet": balance_sheet,
        "cash_flow": cash_flow,
        "kpis": kpis,
        "audit": {
            "bs_max_diff": round(bs_max_diff, 6),
            "cross_table_max_diff": round(cross_max_diff, 6),
            "status": "PASS" if (bs_max_diff < 0.01 and cross_max_diff < 0.01) else "FAIL",
        },
    }
