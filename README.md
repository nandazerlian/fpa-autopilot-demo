# FP&A Autopilot Demo — Automated 3-Statement Reporting & Quality Gates

![100% Synthetic Clean-Room](https://img.shields.io/badge/data-100%25%20Synthetic%20Clean--Room-0e7c7b) ![Python 3.11+](https://img.shields.io/badge/python-3.11%2B-3776ab) ![pytest Verified](https://img.shields.io/badge/tests-pytest%20verified-10b981)

A **100% synthetic, clean-room engineering showcase** demonstrating how Finance & Corporate Planning teams can automate multi-tab Excel reporting into audited, executive-ready Word/PDF plans and interactive scenario simulators — **without Excel COM lock-in**.

> **Live Interactive Demo:** [https://begalborsky-ux.github.io/fpa-autopilot-demo/](https://begalborsky-ux.github.io/fpa-autopilot-demo/) (launches `web/boardroom_simulator.html` — zero server, zero external CDN). Also view the generated [Executive Plan HTML](output/NSFT_Executive_Plan_2027.html).

> **Disclaimer:** *PT Nusantara Sejahtera Fiktif Tbk (NSFT)* is a completely fictional company. All numbers, regions, and scenarios are synthetically generated for portfolio & educational purposes.

![CFO Boardroom Simulator Preview](assets/boardroom_simulator_preview.png)

## Architecture

```
0_Assumptions → 1_Regional_Sales → 2_Income_Statement / 3_Balance_Sheet / 4_Cash_Flow → 5_KPI_Summary → _EXPORT_MART
                                                                                                               │
                 ┌─────────────────────────────────────────────────────────────────────────────────────────────┘
                 ▼
       audit_and_extract.py  ──►  JSON Data Mart (Single Source of Truth)
                 │                  • Sheet completeness & formula-error scan
                 │                  • Balance Sheet tie-out gate (Assets - L&E == 0.00)
                 │                  • Cross-table reconciliation gate
                 ▼
       scenario_engine.py    ──►  Base / Upside / Stress + 1-Second Delta Bridge
                 │
                 ▼
     narrative_coherence.py  ──►  Catches directional contradictions & numeric drift in prose
                 │
                 ▼
    build_executive_report.py ──► Charts + Formatted .DOCX + Executive .HTML
                                  + Offline Interactive web/boardroom_simulator.html
```

## Quick Start

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt

# Run full end-to-end pipeline
python run_all.py

# Run automated audit & coherence test suite
pytest -v
```

Open `web/boardroom_simulator.html` directly in any browser (zero server or CDN required) to explore the live 6-lever CFO Boardroom Simulator with real-time Balance Sheet tie-out verification and tornado sensitivity charts.

## Key Engineering Highlights
- **Single Source of Truth (`_EXPORT_MART`):** Eliminates copy-paste drift between spreadsheet tabs and management narrative.
- **Automated Quality Gates:** Fails loudly if `#REF!`/`#DIV/0!`/`#VALUE!` errors appear or if Assets ≠ Liabilities + Equity across any scenario.
- **Narrative Coherence Checker:** Automatically catches mismatches between executive prose ("revenue declined") and the underlying data mart ("revenue grew +11.2%").
- **1-Second Scenario Bridge:** Quantifies exact delta & percentage swings across Revenue, EBITDA, Net Income, Free Cash Flow, ROE, and Debt/Equity.
