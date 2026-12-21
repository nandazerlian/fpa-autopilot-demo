r"""Generate styled synthetic 7-tab Excel financial model using real dynamic Excel formulas.

Outputs:
    D:\nanda-growth-hub\fpa-autopilot-demo\data\NSFT_Financial_Model_2027_SYNTHETIC.xlsx
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from model_math import (
    BASE_2025_REGIONAL_REV,
    OPENING_2025_BS,
    PERIODS,
    REGIONAL_GROWTH_SPREAD,
    REGIONS,
    SCENARIOS,
)

REPO_ROOT = Path(__file__).resolve().parent.parent
OUT_XLSX = REPO_ROOT / "data" / "NSFT_Financial_Model_2027_SYNTHETIC.xlsx"

NAVY = "14213D"
SLATE = "2B3A55"
TEAL = "0E7C7B"
LIGHT_BG = "F3F6FA"
TOTAL_BG = "E6EEF8"
INPUT_BLUE = "0038A8"
OK_BG = "E3F5EC"
OK_FG = "116149"

thin = Side(border_style="thin", color="CBD5E1")
med_navy = Side(border_style="medium", color=NAVY)
BORDER_CELL = Border(left=thin, right=thin, top=thin, bottom=thin)
BORDER_TOTAL = Border(top=thin, bottom=med_navy)

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUB = Font(name="Calibri", size=9.5, italic=True, color="D6E2F0")
FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
FONT_REG = Font(name="Calibri", size=10, color="1E293B")
FONT_INPUT = Font(name="Calibri", size=10, color=INPUT_BLUE, bold=False)

FILL_TITLE = PatternFill("solid", fgColor=NAVY)
FILL_HDR = PatternFill("solid", fgColor=SLATE)
FILL_SUBHDR = PatternFill("solid", fgColor=TEAL)
FILL_LIGHT = PatternFill("solid", fgColor=LIGHT_BG)
FILL_TOTAL = PatternFill("solid", fgColor=TOTAL_BG)
FILL_OK = PatternFill("solid", fgColor=OK_BG)


def style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c2 = ws.cell(2, 1, subtitle)
    c1.font = FONT_TITLE
    c1.fill = FILL_TITLE
    c1.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    c2.font = FONT_SUB
    c2.fill = FILL_TITLE
    c2.alignment = Alignment(vertical="center", horizontal="left", indent=1)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 18
    ws.views.sheetView[0].showGridLines = True


def style_header_row(ws, row: int, headers: list[str]) -> None:
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row, col_idx, h)
        cell.font = FONT_HDR
        cell.fill = FILL_HDR
        cell.alignment = Alignment(horizontal="left" if col_idx == 1 else "right", vertical="center")
        cell.border = BORDER_CELL
    ws.row_dimensions[row].height = 22


def set_widths(ws, widths: list[float]) -> None:
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def build_workbook(out_path: Path = OUT_XLSX) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    p = SCENARIOS["Base_Case"]
    wb = Workbook()

    # ------------------------------------------------------------------
    # TAB 0: 0_Assumptions
    # ------------------------------------------------------------------
    ws0 = wb.active
    ws0.title = "0_Assumptions"
    style_banner(
        ws0,
        4,
        "PT NUSANTARA SEJAHTERA FIKTIF TBK (NSFT) — 2027 MODEL ASSUMPTIONS",
        "100% Synthetic FMCG & Cold-Chain Distribution Data | Currency: IDR Billions | Blue cells = editable drivers",
    )
    style_header_row(ws0, 4, ["Driver / Parameter", "Value", "Unit", "Notes"])

    assumptions_rows = [
        ("Consolidated Volume Growth", p.volume_growth, "0.0%", "Annual base case unit growth"),
        ("ASP / Product Mix Uplift", p.asp_mix_growth, "0.0%", "Pricing & cold-chain mix effect"),
        ("COGS % of Revenue", p.cogs_pct_rev, "0.0%", "Forecast gross cost ratio"),
        ("Opex (excl. D&A) % of Revenue", p.opex_pct_rev, "0.0%", "Distribution & SG&A ratio"),
        ("Depreciation % of Beg. Net PPE", p.depr_pct_beg_ppe, "0.0%", "Straight-line proxy"),
        ("Capex % of Revenue", p.capex_pct_rev, "0.0%", "Fleet & warehouse reinvestment"),
        ("Effective Cost of Debt", p.cost_of_debt, "0.0%", "On beginning debt balance"),
        ("Effective Corporate Tax Rate", p.tax_rate, "0.0%", "Statutory rate proxy"),
        ("Dividend Payout Ratio", p.dividend_payout, "0.0%", "Applied on positive net income"),
        ("AR Days (DSO)", p.ar_days, "0.0", "365-day revenue basis"),
        ("Inventory Days (DIO)", p.inv_days, "0.0", "365-day COGS basis"),
        ("AP Days (DPO)", p.ap_days, "0.0", "365-day COGS basis"),
        ("Net Annual Debt Draw/(Repay)", p.annual_debt_draw_net, "#,##0.0", "IDR Billions per forecast year"),
    ]
    for i, (label, val, fmt, note) in enumerate(assumptions_rows, start=5):
        ws0.cell(i, 1, label).font = FONT_REG
        c_val = ws0.cell(i, 2, val)
        c_val.font = FONT_INPUT
        c_val.number_format = fmt
        c_val.alignment = Alignment(horizontal="right")
        ws0.cell(i, 3, "Ratio" if "%" in fmt else ("Days" if "Days" in label else "IDR B")).alignment = Alignment(horizontal="center")
        ws0.cell(i, 4, note).font = Font(name="Calibri", size=9.5, color="475569")
        for col in range(1, 5):
            ws0.cell(i, col).border = BORDER_CELL
            if i % 2 == 0:
                ws0.cell(i, col).fill = FILL_LIGHT

    # Regional spread table starting row 20
    ws0.cell(19, 1, "Regional Growth Spread vs. Consolidated Volume Growth").font = FONT_BOLD
    style_header_row(ws0, 20, ["Region", "2025A Rev (IDR B)", "Growth Spread", "Role"])
    for idx, reg in enumerate(REGIONS, start=21):
        ws0.cell(idx, 1, reg).font = FONT_REG
        c_base = ws0.cell(idx, 2, BASE_2025_REGIONAL_REV[reg])
        c_base.font = FONT_INPUT
        c_base.number_format = "#,##0.0"
        c_spr = ws0.cell(idx, 3, REGIONAL_GROWTH_SPREAD[reg])
        c_spr.font = FONT_INPUT
        c_spr.number_format = "+0.0%;-0.0%;0.0%"
        ws0.cell(idx, 4, "Synthetic region").font = Font(name="Calibri", size=9.5, color="475569")
        for col in range(1, 5):
            ws0.cell(idx, col).border = BORDER_CELL
    ws0.cell(26, 1, "Total 2025A Revenue").font = FONT_BOLD
    c_tot = ws0.cell(26, 2, "=SUM(B21:B25)")
    c_tot.font = FONT_BOLD
    c_tot.number_format = "#,##0.0"
    for col in range(1, 5):
        ws0.cell(26, col).fill = FILL_TOTAL
        ws0.cell(26, col).border = BORDER_TOTAL
    set_widths(ws0, [36, 16, 14, 38])

    # ------------------------------------------------------------------
    # TAB 1: 1_Regional_Sales
    # ------------------------------------------------------------------
    ws1 = wb.create_sheet("1_Regional_Sales")
    style_banner(ws1, 6, "REGIONAL REVENUE BUILD (IDR Billions)", "Formula-linked to 0_Assumptions | 5 Synthetic Operating Regions")
    style_header_row(ws1, 4, ["Region"] + PERIODS)
    for i, reg in enumerate(REGIONS, start=5):
        ws1.cell(i, 1, reg).font = FONT_REG
        ws1.cell(i, 1).border = BORDER_CELL
        # 2025A link
        c0 = ws1.cell(i, 2, f"='0_Assumptions'!B{21 + (i - 5)}")
        c0.number_format = "#,##0.0"
        c0.font = FONT_REG
        c0.border = BORDER_CELL
        for col in range(3, 7):
            prev_col = get_column_letter(col - 1)
            spread_ref = f"'0_Assumptions'!$C${21 + (i - 5)}"
            cell = ws1.cell(
                i,
                col,
                f"={prev_col}{i}*(1+'0_Assumptions'!$B$5+{spread_ref})*(1+'0_Assumptions'!$B$6)",
            )
            cell.number_format = "#,##0.0"
            cell.font = FONT_REG
            cell.border = BORDER_CELL
    ws1.cell(10, 1, "Total Consolidated Revenue").font = FONT_BOLD
    ws1.cell(10, 1).fill = FILL_TOTAL
    ws1.cell(10, 1).border = BORDER_TOTAL
    for col in range(2, 7):
        cl = get_column_letter(col)
        c = ws1.cell(10, col, f"=SUM({cl}5:{cl}9)")
        c.font = FONT_BOLD
        c.fill = FILL_TOTAL
        c.border = BORDER_TOTAL
        c.number_format = "#,##0.0"
    set_widths(ws1, [30, 14, 14, 14, 14, 14])

    # ------------------------------------------------------------------
    # TAB 2: 2_Income_Statement
    # ------------------------------------------------------------------
    ws2 = wb.create_sheet("2_Income_Statement")
    style_banner(ws2, 6, "CONSOLIDATED INCOME STATEMENT (IDR Billions)", "Formula-driven P&L linked to 1_Regional_Sales & 0_Assumptions")
    style_header_row(ws2, 4, ["Line Item"] + PERIODS)
    is_labels = [
        (5, "Revenue", True),
        (6, "COGS", False),
        (7, "Gross Profit", True),
        (8, "Operating Expenses (excl. D&A)", False),
        (9, "EBITDA", True),
        (10, "Depreciation & Amortization", False),
        (11, "EBIT", True),
        (12, "Interest Expense", False),
        (13, "EBT", True),
        (14, "Corporate Income Tax", False),
        (15, "Net Income", True),
        (16, "Dividends Declared", False),
    ]
    for r, lbl, bold in is_labels:
        c = ws2.cell(r, 1, lbl)
        c.font = FONT_BOLD if bold else FONT_REG
        c.fill = FILL_TOTAL if bold else PatternFill(fill_type=None)
        c.border = BORDER_TOTAL if r in (7, 9, 11, 13, 15) else BORDER_CELL

    for col in range(2, 7):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        ws2.cell(5, col, f"='1_Regional_Sales'!{cl}10")
        if col == 2:
            ws2.cell(6, col, f"={cl}5*0.7")
            ws2.cell(8, col, f"={cl}5*0.148")
            ws2.cell(10, col, 80.0)
            ws2.cell(12, col, 36.0)
            ws2.cell(14, col, f"=MAX(0,{cl}13*0.22)")
            ws2.cell(16, col, f"=MAX(0,{cl}15*0.30)")
        else:
            ws2.cell(6, col, f"={cl}5*'0_Assumptions'!$B$7")
            ws2.cell(8, col, f"={cl}5*'0_Assumptions'!$B$8")
            ws2.cell(10, col, f"='3_Balance_Sheet'!{pcl}9*'0_Assumptions'!$B$9")
            ws2.cell(12, col, f"='3_Balance_Sheet'!{pcl}13*'0_Assumptions'!$B$11")
            ws2.cell(14, col, f"=MAX(0,{cl}13*'0_Assumptions'!$B$12)")
            ws2.cell(16, col, f"=MAX(0,{cl}15*'0_Assumptions'!$B$13)")

        ws2.cell(7, col, f"={cl}5-{cl}6")
        ws2.cell(9, col, f"={cl}7-{cl}8")
        ws2.cell(11, col, f"={cl}9-{cl}10")
        ws2.cell(13, col, f"={cl}11-{cl}12")
        ws2.cell(15, col, f"={cl}13-{cl}14")

        for r, _, bold in is_labels:
            cell = ws2.cell(r, col)
            cell.number_format = "#,##0.0"
            cell.font = FONT_BOLD if bold else FONT_REG
            cell.fill = FILL_TOTAL if bold else PatternFill(fill_type=None)
            cell.border = BORDER_TOTAL if r in (7, 9, 11, 13, 15) else BORDER_CELL
    set_widths(ws2, [32, 14, 14, 14, 14, 14])

    # ------------------------------------------------------------------
    # TAB 3: 3_Balance_Sheet
    # ------------------------------------------------------------------
    ws3 = wb.create_sheet("3_Balance_Sheet")
    style_banner(ws3, 6, "CONSOLIDATED BALANCE SHEET (IDR Billions)", "Automated tie-out check row guarantees Assets = Liabilities + Equity")
    style_header_row(ws3, 4, ["Account"] + PERIODS)
    bs_rows = [
        (5, "Cash & Equivalents", False),
        (6, "Accounts Receivable", False),
        (7, "Inventory", False),
        (8, "Total Current Assets", True),
        (9, "Net PPE", False),
        (10, "TOTAL ASSETS", True),
        (12, "Accounts Payable", False),
        (13, "Total Debt", False),
        (14, "TOTAL LIABILITIES", True),
        (15, "Share Capital", False),
        (16, "Retained Earnings", False),
        (17, "TOTAL EQUITY", True),
        (18, "TOTAL LIAB & EQUITY", True),
        (20, "TIE-OUT CHECK (Assets - L&E)", True),
    ]
    for r, lbl, bold in bs_rows:
        c = ws3.cell(r, 1, lbl)
        c.font = FONT_BOLD if bold else FONT_REG
        c.fill = FILL_OK if r == 20 else (FILL_TOTAL if bold else PatternFill(fill_type=None))
        c.border = BORDER_TOTAL if r in (10, 14, 17, 18, 20) else BORDER_CELL

    for col in range(2, 7):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        if col == 2:
            ws3.cell(5, col, OPENING_2025_BS["cash"])
            ws3.cell(6, col, OPENING_2025_BS["ar"])
            ws3.cell(7, col, OPENING_2025_BS["inventory"])
            ws3.cell(9, col, OPENING_2025_BS["net_ppe"])
            ws3.cell(12, col, OPENING_2025_BS["ap"])
            ws3.cell(13, col, OPENING_2025_BS["debt"])
            ws3.cell(15, col, OPENING_2025_BS["share_capital"])
            ws3.cell(16, col, OPENING_2025_BS["retained_earnings"])
        else:
            ws3.cell(5, col, f"={pcl}5+'4_Cash_Flow'!{cl}15")
            ws3.cell(6, col, f"='2_Income_Statement'!{cl}5*'0_Assumptions'!$B$14/365")
            ws3.cell(7, col, f"='2_Income_Statement'!{cl}6*'0_Assumptions'!$B$15/365")
            ws3.cell(9, col, f"={pcl}9+('2_Income_Statement'!{cl}5*'0_Assumptions'!$B$10)-'2_Income_Statement'!{cl}10")
            ws3.cell(12, col, f"='2_Income_Statement'!{cl}6*'0_Assumptions'!$B$16/365")
            ws3.cell(13, col, f"=MAX(0,{pcl}13+'0_Assumptions'!$B$17)")
            ws3.cell(15, col, f"={pcl}15")
            ws3.cell(16, col, f"={pcl}16+'2_Income_Statement'!{cl}15-'2_Income_Statement'!{cl}16")

        ws3.cell(8, col, f"=SUM({cl}5:{cl}7)")
        ws3.cell(10, col, f"={cl}8+{cl}9")
        ws3.cell(14, col, f"={cl}12+{cl}13")
        ws3.cell(17, col, f"={cl}15+{cl}16")
        ws3.cell(18, col, f"={cl}14+{cl}17")
        ws3.cell(20, col, f"=ROUND({cl}10-{cl}18,4)")

        for r, _, bold in bs_rows:
            cell = ws3.cell(r, col)
            cell.number_format = "#,##0.00" if r == 20 else "#,##0.0"
            cell.font = Font(name="Calibri", size=10, bold=True, color=OK_FG) if r == 20 else (FONT_BOLD if bold else FONT_REG)
            cell.fill = FILL_OK if r == 20 else (FILL_TOTAL if bold else PatternFill(fill_type=None))
            cell.border = BORDER_TOTAL if r in (10, 14, 17, 18, 20) else BORDER_CELL
    set_widths(ws3, [32, 14, 14, 14, 14, 14])

    # ------------------------------------------------------------------
    # TAB 4: 4_Cash_Flow
    # ------------------------------------------------------------------
    ws4 = wb.create_sheet("4_Cash_Flow")
    style_banner(ws4, 6, "CONSOLIDATED CASH FLOW STATEMENT (IDR Billions)", "Indirect method — feeds ending cash directly to 3_Balance_Sheet")
    style_header_row(ws4, 4, ["Cash Flow Line"] + PERIODS)
    cf_rows = [
        (5, "Net Income", False),
        (6, "Depreciation & Amortization", False),
        (7, "Change in Accounts Receivable", False),
        (8, "Change in Inventory", False),
        (9, "Change in Accounts Payable", False),
        (10, "Cash from Operations (CFO)", True),
        (11, "Capital Expenditures (Capex)", False),
        (12, "Net Debt Issuance / (Repayment)", False),
        (13, "Dividends Paid", False),
        (14, "Cash from Financing (CFF)", True),
        (15, "Net Change in Cash", True),
        (16, "Ending Cash Balance", True),
    ]
    for r, lbl, bold in cf_rows:
        c = ws4.cell(r, 1, lbl)
        c.font = FONT_BOLD if bold else FONT_REG
        c.fill = FILL_TOTAL if bold else PatternFill(fill_type=None)
        c.border = BORDER_TOTAL if r in (10, 14, 15, 16) else BORDER_CELL

    for col in range(2, 7):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        ws4.cell(5, col, f"='2_Income_Statement'!{cl}15")
        ws4.cell(6, col, f"='2_Income_Statement'!{cl}10")
        if col == 2:
            ws4.cell(7, col, 0.0)
            ws4.cell(8, col, 0.0)
            ws4.cell(9, col, 0.0)
            ws4.cell(11, col, -95.0)
            ws4.cell(12, col, 0.0)
            ws4.cell(13, col, f"=-'2_Income_Statement'!{cl}16")
            ws4.cell(16, col, f"='3_Balance_Sheet'!{cl}5")
        else:
            ws4.cell(7, col, f"=-('3_Balance_Sheet'!{cl}6-'3_Balance_Sheet'!{pcl}6)")
            ws4.cell(8, col, f"=-('3_Balance_Sheet'!{cl}7-'3_Balance_Sheet'!{pcl}7)")
            ws4.cell(9, col, f"='3_Balance_Sheet'!{cl}12-'3_Balance_Sheet'!{pcl}12")
            ws4.cell(11, col, f"=-'2_Income_Statement'!{cl}5*'0_Assumptions'!$B$10")
            ws4.cell(12, col, f"='3_Balance_Sheet'!{cl}13-'3_Balance_Sheet'!{pcl}13")
            ws4.cell(13, col, f"=-'2_Income_Statement'!{cl}16")
            ws4.cell(16, col, f"='3_Balance_Sheet'!{pcl}5+{cl}15")
        ws4.cell(10, col, f"=SUM({cl}5:{cl}9)")
        ws4.cell(14, col, f"={cl}12+{cl}13")
        ws4.cell(15, col, f"={cl}10+{cl}11+{cl}14")
        for r, _, bold in cf_rows:
            cell = ws4.cell(r, col)
            cell.number_format = "#,##0.0"
            cell.font = FONT_BOLD if bold else FONT_REG
            cell.fill = FILL_TOTAL if bold else PatternFill(fill_type=None)
            cell.border = BORDER_TOTAL if r in (10, 14, 15, 16) else BORDER_CELL
    set_widths(ws4, [32, 14, 14, 14, 14, 14])

    # ------------------------------------------------------------------
    # TAB 5: 5_KPI_Summary
    # ------------------------------------------------------------------
    ws5 = wb.create_sheet("5_KPI_Summary")
    style_banner(ws5, 6, "EXECUTIVE KPI SUMMARY", "Key profitability, growth, return & leverage metrics")
    style_header_row(ws5, 4, ["KPI Metric"] + PERIODS)
    kpi_rows = [
        (5, "Revenue YoY Growth %", "0.0%"),
        (6, "Gross Margin %", "0.0%"),
        (7, "EBITDA Margin %", "0.0%"),
        (8, "Net Profit Margin %", "0.0%"),
        (9, "Return on Equity (ROE) %", "0.0%"),
        (10, "Debt / Equity (x)", "0.00\"x\""),
        (11, "Free Cash Flow (IDR B)", "#,##0.0"),
    ]
    for r, lbl, _ in kpi_rows:
        c = ws5.cell(r, 1, lbl)
        c.font = FONT_BOLD
        c.border = BORDER_CELL
        c.fill = FILL_LIGHT if r % 2 == 0 else PatternFill(fill_type=None)

    for col in range(2, 7):
        cl = get_column_letter(col)
        pcl = get_column_letter(col - 1)
        ws5.cell(5, col, 0.0 if col == 2 else f"=IFERROR('2_Income_Statement'!{cl}5/'2_Income_Statement'!{pcl}5-1,0)")
        ws5.cell(6, col, f"=IFERROR('2_Income_Statement'!{cl}7/'2_Income_Statement'!{cl}5,0)")
        ws5.cell(7, col, f"=IFERROR('2_Income_Statement'!{cl}9/'2_Income_Statement'!{cl}5,0)")
        ws5.cell(8, col, f"=IFERROR('2_Income_Statement'!{cl}15/'2_Income_Statement'!{cl}5,0)")
        ws5.cell(9, col, f"=IFERROR('2_Income_Statement'!{cl}15/'3_Balance_Sheet'!{cl}17,0)")
        ws5.cell(10, col, f"=IFERROR('3_Balance_Sheet'!{cl}13/'3_Balance_Sheet'!{cl}17,0)")
        ws5.cell(11, col, f"='4_Cash_Flow'!{cl}10+'4_Cash_Flow'!{cl}11")
        for r, _, fmt in kpi_rows:
            cell = ws5.cell(r, col)
            cell.number_format = fmt
            cell.font = FONT_REG
            cell.border = BORDER_CELL
            cell.fill = FILL_LIGHT if r % 2 == 0 else PatternFill(fill_type=None)
    set_widths(ws5, [30, 14, 14, 14, 14, 14])

    # ------------------------------------------------------------------
    # TAB 6: _EXPORT_MART (Single Source of Truth Staging Sheet)
    # ------------------------------------------------------------------
    ws6 = wb.create_sheet("_EXPORT_MART")
    style_banner(ws6, 6, "SINGLE SOURCE OF TRUTH — _EXPORT_MART", "Machine-readable staging table consumed by Python audit, JSON mart & executive report pipeline")
    style_header_row(ws6, 4, ["metric_key"] + PERIODS)
    export_links = [
        ("revenue_total", "'2_Income_Statement'!{c}5"),
        ("gross_profit", "'2_Income_Statement'!{c}7"),
        ("ebitda", "'2_Income_Statement'!{c}9"),
        ("net_income", "'2_Income_Statement'!{c}15"),
        ("total_assets", "'3_Balance_Sheet'!{c}10"),
        ("total_liabilities", "'3_Balance_Sheet'!{c}14"),
        ("total_equity", "'3_Balance_Sheet'!{c}17"),
        ("ending_cash", "'3_Balance_Sheet'!{c}5"),
        ("total_debt", "'3_Balance_Sheet'!{c}13"),
        ("bs_check_diff", "'3_Balance_Sheet'!{c}20"),
        ("cfo", "'4_Cash_Flow'!{c}10"),
        ("free_cash_flow", "'5_KPI_Summary'!{c}11"),
        ("ebitda_margin_pct", "'5_KPI_Summary'!{c}7"),
        ("roe_pct", "'5_KPI_Summary'!{c}9"),
    ]
    for r, (key, expr) in enumerate(export_links, start=5):
        kc = ws6.cell(r, 1, key)
        kc.font = FONT_BOLD
        kc.border = BORDER_CELL
        for col in range(2, 7):
            cl = get_column_letter(col)
            cell = ws6.cell(r, col, "=" + expr.format(c=cl))
            cell.font = FONT_REG
            cell.border = BORDER_CELL
            cell.number_format = "0.0%" if key.endswith("_pct") else ("#,##0.00" if key == "bs_check_diff" else "#,##0.0")
    set_widths(ws6, [26, 14, 14, 14, 14, 14])

    wb.save(out_path)
    print(f"[XLSX] Generated {out_path} ({len(wb.sheetnames)} tabs)")
    return out_path


if __name__ == "__main__":
    build_workbook()
