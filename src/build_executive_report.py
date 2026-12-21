r"""Generate executive charts, DOCX report, and sleek HTML executive plan for NSFT.

Depends on:
  - output/financial_mart_baseline.json
  - output/scenarios_all.json
Verifies all management prose through narrative_coherence.check_narrative_coherence()
before exporting final artifacts.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor

from narrative_coherence import build_verified_executive_claims, check_narrative_coherence

REPO_ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = REPO_ROOT / "output"
CHARTS_DIR = OUT_DIR / "charts"
DOCX_OUT = OUT_DIR / "NSFT_Executive_Plan_2027.docx"
HTML_OUT = OUT_DIR / "NSFT_Executive_Plan_2027.html"

NAVY = "#14213D"
TEAL = "#0E7C7B"
GOLD = "#D97706"
CORAL = "#C0392B"
SLATE = "#475569"


def generate_charts(base: dict[str, Any], scenarios_payload: dict[str, Any]) -> dict[str, Path]:
    CHARTS_DIR.mkdir(parents=True, exist_ok=True)
    periods = base["periods"]
    x = np.arange(len(periods))

    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.edgecolor": "#CBD5E1",
        "grid.color": "#E2E8F0",
    })

    # Chart 1: Revenue & EBITDA Trend
    rev = [r["revenue"] for r in base["income_statement"]]
    ebitda = [r["ebitda"] for r in base["income_statement"]]
    ebitda_m = [k["ebitda_margin_pct"] for k in base["kpis"]]

    fig, ax1 = plt.subplots(figsize=(8.6, 4.3), dpi=180)
    w = 0.36
    b1 = ax1.bar(x - w / 2, rev, width=w, color=NAVY, label="Revenue (IDR B)")
    b2 = ax1.bar(x + w / 2, ebitda, width=w, color=TEAL, label="EBITDA (IDR B)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(periods, fontsize=10, fontweight="bold")
    ax1.set_ylabel("IDR Billions", fontsize=10, color=NAVY, fontweight="bold")
    ax1.grid(axis="y", linestyle="--", alpha=0.7)
    ax1.set_ylim(0, max(rev) * 1.50)
    for bar in b1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + max(rev) * 0.02, f"{h:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    for bar in b2:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + max(rev) * 0.02, f"{h:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)

    ax2 = ax1.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.plot(x, ebitda_m, color=GOLD, marker="o", linewidth=2.4, markersize=6, label="EBITDA Margin (%)")
    ax2.set_ylabel("EBITDA Margin (%)", fontsize=10, color=GOLD, fontweight="bold")
    ax2.set_ylim(-18, max(ebitda_m) * 1.32)
    ax2.set_yticks([0, 5, 10, 15, 20])
    for xi, yi in zip(x, ebitda_m):
        ax2.text(xi, yi + 1.0, f"{yi:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color="#9A5200")

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, ncol=3, fontsize=8.5)
    ax1.set_title("NSFT Consolidated Revenue, EBITDA & Margin (2025A–2029P Base Case)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    p1 = CHARTS_DIR / "rev_ebitda_trend.png"
    fig.tight_layout()
    fig.savefig(p1)
    plt.close(fig)

    # Chart 2: Regional Revenue Mix (Stacked)
    regions = base["regions"]
    colors = [NAVY, TEAL, "#3B82F6", GOLD, "#64748B"]
    fig, ax = plt.subplots(figsize=(8.6, 4.2), dpi=180)
    bottom = np.zeros(len(periods))
    for reg, col in zip(regions, colors):
        vals = np.array(base["regional_sales"][reg])
        ax.bar(x, vals, bottom=bottom, width=0.58, label=reg, color=col)
        bottom += vals
    ax.set_xticks(x)
    ax.set_xticklabels(periods, fontsize=10, fontweight="bold")
    ax.set_ylabel("Revenue (IDR Billions)", fontsize=10, fontweight="bold", color=NAVY)
    ax.grid(axis="y", linestyle="--", alpha=0.6)
    ax.set_ylim(0, max(bottom) * 1.18)
    for xi, tot in zip(x, bottom):
        ax.text(xi, tot + max(bottom) * 0.02, f"{tot:,.0f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.legend(loc="upper left", frameon=False, ncol=3, fontsize=8.5)
    ax.set_title("Regional Revenue Contribution (IDR Billions, Synthetic)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    p2 = CHARTS_DIR / "regional_revenue_mix.png"
    fig.tight_layout()
    fig.savefig(p2)
    plt.close(fig)

    # Chart 3: Scenario Sensitivity 2027P
    sc_names = ["Macro_Stress", "Base_Case", "Expansion_Upside"]
    sc_labels = ["Macro Stress", "Base Case", "Expansion Upside"]
    sc_rev = [scenarios_payload["scenarios"][s]["income_statement"][2]["revenue"] for s in sc_names]
    sc_ebitda = [scenarios_payload["scenarios"][s]["income_statement"][2]["ebitda"] for s in sc_names]
    sc_ni = [scenarios_payload["scenarios"][s]["income_statement"][2]["net_income"] for s in sc_names]

    fig, ax = plt.subplots(figsize=(8.6, 4.0), dpi=180)
    sx = np.arange(len(sc_names))
    bw = 0.25
    ax.bar(sx - bw, sc_rev, width=bw, color=NAVY, label="Revenue")
    ax.bar(sx, sc_ebitda, width=bw, color=TEAL, label="EBITDA")
    ax.bar(sx + bw, sc_ni, width=bw, color=GOLD, label="Net Income")
    ax.set_xticks(sx)
    ax.set_xticklabels(sc_labels, fontsize=10, fontweight="bold")
    ax.set_ylabel("2027P IDR Billions", fontsize=10, fontweight="bold", color=NAVY)
    ax.grid(axis="y", linestyle="--", alpha=0.6)
    ax.set_ylim(0, max(sc_rev) * 1.2)
    for offset, vals, col in [(-bw, sc_rev, NAVY), (0, sc_ebitda, TEAL), (bw, sc_ni, "#9A5200")]:
        for xi, v in zip(sx, vals):
            ax.text(xi + offset, v + max(sc_rev) * 0.02, f"{v:,.0f}", ha="center", fontsize=8, fontweight="bold", color=col)
    ax.legend(loc="upper left", frameon=False, ncol=3, fontsize=9)
    ax.set_title("2027P Scenario Sensitivity Comparison (IDR Billions)", fontsize=11.5, fontweight="bold", color=NAVY, pad=12)
    p3 = CHARTS_DIR / "scenario_sensitivity.png"
    fig.tight_layout()
    fig.savefig(p3)
    plt.close(fig)

    return {"trend": p1, "mix": p2, "sensitivity": p3}


def build_docx(
    base: dict[str, Any],
    scenarios_payload: dict[str, Any],
    charts: dict[str, Path],
    claims: list[dict[str, Any]],
    coherence: dict[str, Any],
) -> Path:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

    # Title block
    t = doc.add_paragraph()
    r = t.add_run("PT Nusantara Sejahtera Fiktif Tbk (NSFT)")
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(0x14, 0x21, 0x3D)

    sub = doc.add_paragraph()
    rs = sub.add_run("2027 Executive Financial Plan & Scenario Report  |  100% Synthetic Clean-Room Demo")
    rs.font.size = Pt(11)
    rs.font.color.rgb = RGBColor(0x0E, 0x7C, 0x7B)
    rs.bold = True

    badge = doc.add_paragraph()
    rb = badge.add_run(
        f"QUALITY GATE: {base['audit']['status']}  •  "
        f"BS Tie-Out Max Diff: {base['audit']['bs_max_diff']:.4f}  •  "
        f"Cross-Table Diff: {base['audit']['cross_table_max_diff']:.4f}  •  "
        f"Narrative Coherence: {coherence['status']} ({coherence['claims_checked']}/{coherence['claims_checked']} verified)"
    )
    rb.font.size = Pt(8.8)
    rb.font.color.rgb = RGBColor(0x11, 0x61, 0x49)
    rb.bold = True

    doc.add_heading("1. Executive Summary (Coherence-Verified Narrative)", level=1)
    for cl in claims:
        p = doc.add_paragraph(cl["text"])
        p.paragraph_format.space_after = Pt(6)
        p.runs[0].font.size = Pt(10)

    doc.add_heading("2. Consolidated Financial Summary (IDR Billions)", level=1)
    headers = ["Line Item"] + base["periods"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        if i > 0:
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    summary_rows = [
        ("Revenue", [f"{x['revenue']:,.1f}" for x in base["income_statement"]]),
        ("Gross Profit", [f"{x['gross_profit']:,.1f}" for x in base["income_statement"]]),
        ("EBITDA", [f"{x['ebitda']:,.1f}" for x in base["income_statement"]]),
        ("EBITDA Margin (%)", [f"{x['ebitda_margin_pct']:.1f}%" for x in base["kpis"]]),
        ("Net Income", [f"{x['net_income']:,.1f}" for x in base["income_statement"]]),
        ("Total Assets", [f"{x['total_assets']:,.1f}" for x in base["balance_sheet"]]),
        ("Total Liabilities", [f"{x['total_liabilities']:,.1f}" for x in base["balance_sheet"]]),
        ("Total Equity", [f"{x['total_equity']:,.1f}" for x in base["balance_sheet"]]),
        ("BS Check Diff", [f"{x['bs_check_diff']:.2f}" for x in base["balance_sheet"]]),
        ("Free Cash Flow", [f"{x['free_cash_flow']:,.1f}" for x in base["kpis"]]),
        ("Ending Cash", [f"{x['cash']:,.1f}" for x in base["balance_sheet"]]),
        ("ROE (%)", [f"{x['roe_pct']:.1f}%" for x in base["kpis"]]),
    ]
    for label, vals in summary_rows:
        row_cells = table.add_row().cells
        row_cells[0].text = label
        row_cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row_cells[0].paragraphs[0].runs[0].bold = label in ("Revenue", "EBITDA", "Net Income", "Total Assets", "Total Equity", "BS Check Diff")
        for i, v in enumerate(vals, start=1):
            row_cells[i].text = v
            row_cells[i].paragraphs[0].runs[0].font.size = Pt(9)
            row_cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_heading("3. Visual Analysis", level=1)
    doc.add_picture(str(charts["trend"]), width=Inches(6.9))
    doc.add_picture(str(charts["mix"]), width=Inches(6.9))

    doc.add_page_break()
    doc.add_heading("4. 2027P Scenario Sensitivity & Delta Bridge", level=1)
    doc.add_picture(str(charts["sensitivity"]), width=Inches(6.9))

    for sc_name in ("Expansion_Upside", "Macro_Stress"):
        doc.add_heading(f"Bridge: Base_Case vs {sc_name} (2027P)", level=2)
        b_rows = scenarios_payload["bridges_2027P"][sc_name]
        bt = doc.add_table(rows=1, cols=5)
        bt.style = "Table Grid"
        for i, h in enumerate(["Metric", "Base Case", sc_name.replace("_", " "), "Delta", "Delta %"]):
            bt.rows[0].cells[i].text = h
            bt.rows[0].cells[i].paragraphs[0].runs[0].bold = True
            bt.rows[0].cells[i].paragraphs[0].runs[0].font.size = Pt(8.8)
        for br in b_rows:
            rc = bt.add_row().cells
            rc[0].text = br["metric"]
            rc[1].text = f"{br['base']:,.2f}"
            rc[2].text = f"{br['scenario']:,.2f}"
            rc[3].text = f"{br['delta']:+,.2f}"
            rc[4].text = f"{br['delta_pct']:+.2f}%" if br["delta_pct"] is not None else "—"
            for c_i in range(5):
                rc[c_i].paragraphs[0].runs[0].font.size = Pt(8.8)
                if c_i > 0:
                    rc[c_i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

    disc = doc.add_paragraph()
    disc.paragraph_format.space_before = Pt(14)
    rd = disc.add_run("Disclaimer: This report uses 100% synthetic data for a fictional company (NSFT) solely to demonstrate automated FP&A engineering, single-source-of-truth reporting, and quality-gate verification.")
    rd.italic = True
    rd.font.size = Pt(8.5)
    rd.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)

    doc.save(DOCX_OUT)
    print(f"[DOCX] Saved {DOCX_OUT}")
    return DOCX_OUT


def build_html_report(
    base: dict[str, Any],
    scenarios_payload: dict[str, Any],
    charts: dict[str, Path],
    claims: list[dict[str, Any]],
    coherence: dict[str, Any],
) -> Path:
    periods_th = "".join(f'<th class="num">{p}</th>' for p in base["periods"])
    def row_tr(label: str, vals: list[str], bold: bool = False) -> str:
        cls = ' class="bold-row"' if bold else ""
        tds = "".join(f'<td class="num">{v}</td>' for v in vals)
        return f"<tr{cls}><td>{label}</td>{tds}</tr>"

    tbl_rows = "\n".join([
        row_tr("Revenue (IDR B)", [f"{x['revenue']:,.1f}" for x in base["income_statement"]], True),
        row_tr("EBITDA (IDR B)", [f"{x['ebitda']:,.1f}" for x in base["income_statement"]], True),
        row_tr("EBITDA Margin", [f"{x['ebitda_margin_pct']:.1f}%" for x in base["kpis"]]),
        row_tr("Net Income (IDR B)", [f"{x['net_income']:,.1f}" for x in base["income_statement"]], True),
        row_tr("Total Assets (IDR B)", [f"{x['total_assets']:,.1f}" for x in base["balance_sheet"]]),
        row_tr("Total Equity (IDR B)", [f"{x['total_equity']:,.1f}" for x in base["balance_sheet"]]),
        row_tr("BS Check Diff", [f"{x['bs_check_diff']:.2f}" for x in base["balance_sheet"]], True),
        row_tr("Free Cash Flow (IDR B)", [f"{x['free_cash_flow']:,.1f}" for x in base["kpis"]]),
        row_tr("Ending Cash (IDR B)", [f"{x['cash']:,.1f}" for x in base["balance_sheet"]]),
        row_tr("ROE", [f"{x['roe_pct']:.1f}%" for x in base["kpis"]]),
    ])

    k27 = base["kpis"][2]
    is27 = base["income_statement"][2]
    narrative_html = "".join(f"<p>{c['text']}</p>" for c in claims)

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>NSFT 2027 Executive Plan — Clean-Room FP&amp;A Autopilot Demo</title>
<style>
  @page {{ size: A4 portrait; margin: 12mm; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: "Segoe UI", "Inter", system-ui, sans-serif; color: #0f172a; background: #fff; line-height: 1.48; }}
  .hero {{ background: linear-gradient(120deg, #14213d 0%, #1e3a5f 65%, #0e7c7b 100%); color: #fff; padding: 24px 28px; border-radius: 12px; }}
  .hero .tag {{ font-size: 10px; letter-spacing: 0.14em; text-transform: uppercase; color: #a7f3d0; font-weight: 700; }}
  .hero h1 {{ font-size: 24px; margin-top: 6px; letter-spacing: -0.02em; }}
  .hero p {{ font-size: 12px; color: #dbeafe; margin-top: 4px; }}
  .gate-bar {{ margin-top: 12px; display: flex; gap: 10px; flex-wrap: wrap; }}
  .gate {{ background: #e3f5ec; color: #116149; border: 1px solid #86efac; border-radius: 999px; padding: 4px 12px; font-size: 10.5px; font-weight: 800; }}
  .kpi-row {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 16px 0; }}
  .kpi {{ border: 1px solid #cbd5e1; border-radius: 10px; padding: 12px; background: #f8fafc; }}
  .kpi .lbl {{ font-size: 9.5px; text-transform: uppercase; color: #475569; font-weight: 700; letter-spacing: 0.05em; }}
  .kpi .val {{ font-size: 20px; font-weight: 900; color: #14213d; margin-top: 4px; }}
  .kpi .sub {{ font-size: 10px; color: #0e7c7b; font-weight: 700; }}
  h2 {{ font-size: 14px; color: #14213d; border-bottom: 2px solid #0e7c7b; padding-bottom: 4px; margin: 16px 0 8px 0; }}
  .narrative p {{ font-size: 10.5px; color: #334155; margin-bottom: 6px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 10px; margin-top: 6px; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 5px 7px; text-align: left; }}
  th {{ background: #1e293b; color: #fff; font-size: 9.5px; }}
  td.num, th.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
  tr.bold-row td {{ font-weight: 800; background: #f1f5f9; }}
  .charts {{ display: grid; grid-template-columns: 1fr; gap: 10px; margin-top: 10px; }}
  .charts img {{ width: 100%; border: 1px solid #e2e8f0; border-radius: 8px; }}
  .page-break {{ page-break-before: always; }}
  footer {{ margin-top: 14px; padding-top: 8px; border-top: 1px solid #cbd5e1; font-size: 9px; color: #64748b; }}
</style>
</head>
<body>
  <div class="hero">
    <div class="tag">Clean-Room FP&amp;A Autopilot Demo • 100% Synthetic Data</div>
    <h1>PT Nusantara Sejahtera Fiktif Tbk (NSFT) — 2027 Executive Plan</h1>
    <p>Auto-generated directly from Single-Source-of-Truth JSON Data Mart with Automated Tie-Out &amp; Narrative Coherence Gates.</p>
  </div>
  <div class="gate-bar">
    <span class="gate">QUALITY GATE: {base['audit']['status']}</span>
    <span class="gate">BS TIE-OUT DIFF: {base['audit']['bs_max_diff']:.4f}</span>
    <span class="gate">CROSS-TABLE DIFF: {base['audit']['cross_table_max_diff']:.4f}</span>
    <span class="gate">COHERENCE: {coherence['claims_checked']}/{coherence['claims_checked']} VERIFIED</span>
  </div>
  <div class="kpi-row">
    <div class="kpi"><div class="lbl">2027P Revenue</div><div class="val">IDR {is27['revenue']:,.0f}B</div><div class="sub">+{k27['rev_yoy_pct']:.1f}% YoY</div></div>
    <div class="kpi"><div class="lbl">2027P EBITDA</div><div class="val">IDR {is27['ebitda']:,.0f}B</div><div class="sub">{k27['ebitda_margin_pct']:.1f}% Margin</div></div>
    <div class="kpi"><div class="lbl">2027P Net Profit</div><div class="val">IDR {is27['net_income']:,.0f}B</div><div class="sub">ROE {k27['roe_pct']:.1f}%</div></div>
    <div class="kpi"><div class="lbl">2027P Free Cash Flow</div><div class="val">IDR {k27['free_cash_flow']:,.0f}B</div><div class="sub">D/E {k27['debt_to_equity']:.2f}x</div></div>
  </div>
  <h2>1. Executive Narrative (Coherence-Checked)</h2>
  <div class="narrative">{narrative_html}</div>
  <h2>2. 5-Year Consolidated Financial Summary</h2>
  <table><thead><tr><th>Line Item</th>{periods_th}</tr></thead><tbody>{tbl_rows}</tbody></table>
  <div class="charts"><img src="{charts['trend'].resolve().as_uri()}" alt="Revenue EBITDA Trend"></div>

  <div class="page-break"></div>
  <h2>3. Regional Revenue Mix &amp; Scenario Sensitivity</h2>
  <div class="charts">
    <img src="{charts['mix'].resolve().as_uri()}" alt="Regional Mix">
    <img src="{charts['sensitivity'].resolve().as_uri()}" alt="Scenario Sensitivity">
  </div>
  <footer>100% synthetic demonstration data for fictional company PT Nusantara Sejahtera Fiktif Tbk (NSFT). Built solely to showcase automated FP&amp;A reporting architecture. No real corporate data is included.</footer>
</body>
</html>
"""
    HTML_OUT.write_text(html, encoding="utf-8")
    print(f"[HTML] Saved {HTML_OUT}")
    return HTML_OUT


def run_report_build() -> dict[str, Any]:
    base = json.loads((OUT_DIR / "financial_mart_baseline.json").read_text(encoding="utf-8"))
    scenarios_payload = json.loads((OUT_DIR / "scenarios_all.json").read_text(encoding="utf-8"))

    claims = build_verified_executive_claims(base)
    coherence = check_narrative_coherence(claims, base)
    if coherence["status"] != "PASS":
        raise RuntimeError(f"Narrative Coherence Gate FAILED: {coherence}")

    charts = generate_charts(base, scenarios_payload)
    build_docx(base, scenarios_payload, charts, claims, coherence)
    build_html_report(base, scenarios_payload, charts, claims, coherence)

    print(f"[COHERENCE] {coherence['status']} ({coherence['claims_checked']} claims checked, 0 violations)")
    return {"coherence": coherence, "docx": str(DOCX_OUT), "html": str(HTML_OUT)}


if __name__ == "__main__":
    run_report_build()
