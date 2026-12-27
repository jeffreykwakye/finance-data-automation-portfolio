"""
Bond, Duration & Rate-Shock Risk Calculator Pack (Educational MVP — Live Excel Formulas!)
Buyers can change Coupon, Yield, Par, Term, or Frequency directly in Excel — zero Python needed.
Disclaimer: Educational software only — not financial or investment advice.
"""
from __future__ import annotations

import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation


def build_live_workbook(out_path: str) -> None:
    wb = Workbook()

    navy = PatternFill("solid", fgColor="0B1224")
    emerald = PatternFill("solid", fgColor="064E3B")
    input_fill = PatternFill("solid", fgColor="FEF3C7")  # Soft amber marks editable inputs
    soft = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- TAB 1: How to Use ---
    wh = wb.active
    wh.title = "How to Use"
    wh.merge_cells("A1:B1")
    wh["A1"] = "Bond, Duration & Rate-Shock Calculator — Guide"
    wh["A1"].fill = navy
    wh["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    wh["A1"].alignment = Alignment(horizontal="left", vertical="center")
    wh.row_dimensions[1].height = 30

    guide_rows = [
        ("1. Edit Amber Cells Only", "Go to 'Rate-Shock Calculator' and change any amber input cell (Par, Coupon, YTM, Years, Frequency)."),
        ("2. All Outputs Auto-Update", "Bond Price, Macaulay Duration, Modified Duration, Convexity, and the entire Shock Table use live Excel formulas — no Python required."),
        ("3. Frequency Input", "Use 1 for annual coupons, 2 for semi-annual (standard Treasury/corporate bonds), or 4 for quarterly."),
        ("4. Worked Check (Ex. 1)", "Set Par=1000, Coupon=4%, YTM=6%, Years=2, Frequency=1 -> Price = $963.33."),
        ("5. Worked Check (Ex. 2)", "Default inputs: Par=1000, Coupon=3.5%, YTM=4.0%, Years=10, Frequency=2 -> Price = $959.12, Mod Dur = 8.3185, Convexity = 80.83."),
        ("Disclaimer", "Educational software only — NOT financial, investment, tax, or legal advice."),
    ]
    for i, (k, v) in enumerate(guide_rows, start=3):
        c1 = wh.cell(row=i, column=1, value=k)
        c2 = wh.cell(row=i, column=2, value=v)
        c1.font = Font(bold=True)
        c2.alignment = Alignment(wrap_text=True)
        c1.border = c2.border = border
        wh.row_dimensions[i].height = 32
    wh.column_dimensions["A"].width = 28
    wh.column_dimensions["B"].width = 78

    # --- TAB 2: Rate-Shock Calculator (LIVE FORMULAS) ---
    ws = wb.create_sheet("Rate-Shock Calculator")
    ws.merge_cells("A1:G1")
    ws["A1"] = "Bond, Duration & Rate-Shock Risk Calculator (Live Formulas)"
    ws["A1"].fill = navy
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    ws["A2"] = "EDITABLE INPUTS (amber cells)"
    ws["A2"].font = Font(bold=True, color="92400E")
    ws["D2"] = "CALCULATED OUTPUTS (live formulas)"
    ws["D2"].font = Font(bold=True, color="065F46")

    inputs = [
        (3, "Par Value ($)", 1000, "$#,##0.00"),
        (4, "Annual Coupon Rate", 0.035, "0.00%"),
        (5, "Starting Yield (YTM)", 0.04, "0.00%"),
        (6, "Maturity (Years)", 10, "0"),
        (7, "Payments / Year (1, 2, 4)", 2, "0"),
    ]
    for r, label, val, fmt in inputs:
        ws.cell(row=r, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=r, column=2, value=val)
        c.fill = input_fill
        c.number_format = fmt
        c.font = Font(bold=True, color="0000FF")
        c.border = border

    # Helper schedule starts at row 28 (supports up to 120 periods = 30 yrs quarterly / 60 yrs semi-annual!)
    sched_header_row = 27
    sched_start = 28
    max_periods = 120

    # Data validation: whole years only, freq in {1, 2, 4}, total periods <= 120
    dv_freq = DataValidation(type="list", formula1='"1,2,4"', allow_blank=False)
    dv_freq.error = "Payments/Year must be 1 (annual), 2 (semi-annual), or 4 (quarterly)."
    dv_freq.errorTitle = "Invalid Frequency"
    ws.add_data_validation(dv_freq)
    dv_freq.add("B7")

    dv_years = DataValidation(type="custom", formula1="=AND(B6=INT(B6),B6>=1,B6*B7<=120)", allow_blank=False)
    dv_years.error = "Use whole years only, with Maturity * Payments/Year <= 120 periods."
    dv_years.errorTitle = "Invalid Maturity"
    ws.add_data_validation(dv_years)
    dv_years.add("B6")

    # Live summary outputs referencing the cash-flow schedule
    outputs = [
        (3, "Bond Price ($)", f"=IF(OR(B6<>INT(B6),E7>120),\"ERR: whole yrs & <=120 pds\",SUM(D{sched_start}:D{sched_start + max_periods - 1}))", "$#,##0.00"),
        (4, "Macaulay Duration (yrs)", f"=IF(OR(NOT(ISNUMBER(E3)),E3=0),\"ERR\",SUM(E{sched_start}:E{sched_start + max_periods - 1})/E3)", "0.0000"),
        (5, "Modified Duration (yrs)", "=IF(OR(NOT(ISNUMBER(E4)),B7=0),\"ERR\",E4/(1+B5/B7))", "0.0000"),
        (6, "Convexity", f"=IF(OR(NOT(ISNUMBER(E3)),E3=0),\"ERR\",SUM(F{sched_start}:F{sched_start + max_periods - 1})/(E3*(1+B5/B7)^2))", "0.00"),
        (7, "Total Periods (n)", "=B6*B7", "0"),
    ]
    for r, label, formula, fmt in outputs:
        ws.cell(row=r, column=4, value=label).font = Font(bold=True)
        c = ws.cell(row=r, column=5, value=formula)
        c.fill = soft
        c.number_format = fmt
        c.font = Font(bold=True)
        c.border = border

    # Audit Check Cell: compares schedule sum vs native Excel PV()
    ws.cell(row=8, column=4, value="PV() Cross-Check").font = Font(bold=True)
    chk = ws.cell(
        row=8,
        column=5,
        value="=IF(OR(B6<>INT(B6),E7>120),\"ERR: invalid term\",IF(ABS(E3-(-PV(B5/B7,E7,B3*B4/B7,B3)))<0.02,\"OK — matches PV()\",\"ERR: mismatch vs PV()\"))",
    )
    chk.fill = PatternFill("solid", fgColor="DCFCE7")
    chk.font = Font(bold=True, color="065F46")
    chk.border = border

    # Shock comparison table (rows 10–19)
    sh_hdr = 10
    sh_headers = [
        "Yield Shock (bps)",
        "New YTM",
        "Exact Price ($)",
        "Exact % Change",
        "Linear Duration Est.",
        "Dur. + Convexity Est.",
        "Dollar P&L ($)",
    ]
    for col, h in enumerate(sh_headers, start=1):
        cell = ws.cell(row=sh_hdr, column=col, value=h)
        cell.fill = emerald
        cell.font = Font(color="FFFFFF", bold=True, size=10)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[sh_hdr].height = 28

    shocks_bps = [-200, -100, -50, 0, 50, 100, 200, 300, 400]
    for i, bps in enumerate(shocks_bps, start=sh_hdr + 1):
        ws.cell(row=i, column=1, value=bps).number_format = "+0;-0;0"
        ws.cell(row=i, column=2, value=f"=$B$5+(A{i}/10000)").number_format = "0.00%"
        # Excel native PV(rate, nper, pmt, fv) returns negative present value; negate for positive price
        ws.cell(row=i, column=3, value=f"=-PV(B{i}/$B$7,$B$6*$B$7,$B$3*$B$4/$B$7,$B$3)").number_format = "$#,##0.00"
        ws.cell(row=i, column=4, value=f"=IF($E$3=0,0,(C{i}-$E$3)/$E$3)").number_format = "+0.00%;-0.00%;0.00%"
        ws.cell(row=i, column=5, value=f"=-$E$5*(A{i}/10000)").number_format = "+0.00%;-0.00%;0.00%"
        ws.cell(row=i, column=6, value=f"=-$E$5*(A{i}/10000)+0.5*$E$6*((A{i}/10000)^2)").number_format = "+0.00%;-0.00%;0.00%"
        ws.cell(row=i, column=7, value=f"=C{i}-$E$3").number_format = "+$#,##0.00;-$#,##0.00;$0.00"
        for col in range(1, 8):
            ws.cell(row=i, column=col).border = border

    ws.cell(row=22, column=1, value="Disclaimer: Educational software only — not financial or investment advice.").font = Font(italic=True, color="64748B")

    # Cash-Flow Schedule (drives live Price, Duration, Convexity!)
    ws.cell(row=26, column=1, value="CASH-FLOW SCHEDULE (auto-calculated, up to 120 periods)").font = Font(bold=True, color="475569")
    cf_headers = ["Period (t)", "Time (yrs)", "Cash Flow ($)", "PV ($)", "t * PV ($)", "t*(t+1)/f^2 * PV"]
    for col, h in enumerate(cf_headers, start=1):
        cell = ws.cell(row=sched_header_row, column=col, value=h)
        cell.fill = PatternFill("solid", fgColor="1E293B")
        cell.font = Font(color="FFFFFF", bold=True, size=10)
        cell.alignment = Alignment(horizontal="center")

    for p in range(1, max_periods + 1):
        r = sched_start + p - 1
        ws.cell(row=r, column=1, value=p)
        ws.cell(row=r, column=2, value=f"=IF(A{r}<=$E$7,A{r}/$B$7,0)").number_format = "0.00"
        ws.cell(row=r, column=3, value=f"=IF(A{r}<=$E$7,($B$3*$B$4/$B$7)+IF(A{r}=$E$7,$B$3,0),0)").number_format = "$#,##0.00"
        ws.cell(row=r, column=4, value=f"=IF(A{r}<=$E$7,C{r}/((1+$B$5/$B$7)^A{r}),0)").number_format = "$#,##0.00"
        ws.cell(row=r, column=5, value=f"=IF(A{r}<=$E$7,B{r}*D{r},0)").number_format = "$#,##0.00"
        ws.cell(row=r, column=6, value=f"=IF(A{r}<=$E$7,(A{r}*(A{r}+1)/($B$7^2))*D{r},0)").number_format = "0.00"

    widths = [24, 15, 16, 22, 24, 20, 16]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + col)].width = w

    # Clean print area & hide unused schedule rows (beyond default 20 periods)
    ws.print_area = "A1:G23"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    for p in range(21, max_periods + 1):
        ws.row_dimensions[sched_start + p - 1].hidden = True

    # --- TAB 3: Formula Sheet ---
    wf = wb.create_sheet("Formula Sheet")
    wf.merge_cells("A1:B1")
    wf["A1"] = "Key Fixed-Income Formulas (Educational Reference)"
    wf["A1"].fill = navy
    wf["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    wf.row_dimensions[1].height = 28

    formulas = [
        ("Bond Price (PV)", "PV = Sum_{t=1..n} [ CF_t / (1 + y/f)^t ]"),
        ("Macaulay Duration", "D_mac = Sum [ (t/f) * PV(CF_t) ] / PV"),
        ("Modified Duration", "D* = D_mac / (1 + y/f)"),
        ("Convexity", "Conv = Sum [ t*(t+1)/f^2 * PV(CF_t) ] / [ PV * (1 + y/f)^2 ]"),
        ("Rate-Shock Approx.", "%ΔP ≈ -D* * Δy + 0.5 * Conv * (Δy)^2"),
    ]
    for i, (name, expr) in enumerate(formulas, start=3):
        c1, c2 = wf.cell(row=i, column=1, value=name), wf.cell(row=i, column=2, value=expr)
        c1.font = Font(bold=True)
        c2.font = Font(name="Consolas", size=11)
        c1.border = c2.border = border
        wf.row_dimensions[i].height = 24
    wf.column_dimensions["A"].width = 24
    wf.column_dimensions["B"].width = 62

    wb.save(out_path)
    print(f"LIVE_XLSX_SAVED={out_path}")


if __name__ == "__main__":
    out_dir = os.path.dirname(os.path.abspath(__file__))
    build_live_workbook(os.path.join(out_dir, "bond_rate_shock_calculator.xlsx"))
