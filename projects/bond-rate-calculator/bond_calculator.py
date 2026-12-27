"""
Bond, Duration & Rate-Shock Risk Calculator Pack (Educational MVP)
All calculations are 100% original implementations of standard textbook fixed-income math.
Disclaimer: Educational software only — not financial or investment advice.
"""
from __future__ import annotations

import csv
import os
from dataclasses import dataclass


@dataclass
class BondMetrics:
    par: float
    coupon_rate: float
    ytm: float
    years: int
    freq: int
    price: float
    macaulay_duration: float
    modified_duration: float
    convexity: float


def analyze_bond(par: float, coupon_rate: float, ytm: float, years: int, freq: int = 1) -> BondMetrics:
    n_periods = years * freq
    c = par * coupon_rate / freq
    r = ytm / freq

    price = 0.0
    mac_num = 0.0
    conv_num = 0.0

    for t in range(1, n_periods + 1):
        cf = c + (par if t == n_periods else 0.0)
        df = (1.0 + r) ** t
        pv = cf / df
        price += pv
        mac_num += (t / freq) * pv
        conv_num += (t * (t + 1) / (freq ** 2)) * pv

    mac_dur = mac_num / price
    mod_dur = mac_dur / (1.0 + r)
    convexity = conv_num / (price * ((1.0 + r) ** 2))
    return BondMetrics(par, coupon_rate, ytm, years, freq, price, mac_dur, mod_dur, convexity)


def shock_comparison(m: BondMetrics, shocks_bps: list[int]) -> list[dict]:
    rows = []
    for bps in shocks_bps:
        dy = bps / 10_000.0
        exact_price = analyze_bond(m.par, m.coupon_rate, m.ytm + dy, m.years, m.freq).price
        exact_pct = (exact_price - m.price) / m.price * 100.0
        linear_pct = (-m.modified_duration * dy) * 100.0
        conv_pct = (-m.modified_duration * dy + 0.5 * m.convexity * (dy ** 2)) * 100.0
        rows.append(
            {
                "shock_bps": bps,
                "new_ytm_pct": round((m.ytm + dy) * 100.0, 2),
                "exact_price": round(exact_price, 2),
                "exact_change_pct": round(exact_pct, 2),
                "linear_est_pct": round(linear_pct, 2),
                "dur_plus_conv_est_pct": round(conv_pct, 2),
                "dollar_pnl": round(exact_price - m.price, 2),
            }
        )
    return rows


def export_excel(metrics: BondMetrics, rows: list[dict], out_path: str) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = Workbook()
    ws = wb.active
    ws.title = "Rate-Shock Calculator"

    navy = PatternFill("solid", fgColor="0B1224")
    emerald = PatternFill("solid", fgColor="064E3B")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    title_font = Font(color="FFFFFF", bold=True, size=14)

    ws.merge_cells("A1:G1")
    ws["A1"] = "Bond, Duration & Rate-Shock Risk Calculator (Educational Only)"
    ws["A1"].fill = navy
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 28

    summary = [
        ("Par Value ($)", round(metrics.par, 2)),
        ("Coupon Rate (%)", round(metrics.coupon_rate * 100, 2)),
        ("Starting Yield / YTM (%)", round(metrics.ytm * 100, 2)),
        ("Maturity (Years)", metrics.years),
        ("Payments / Year", metrics.freq),
        ("Calculated Price ($)", round(metrics.price, 2)),
        ("Macaulay Duration (yrs)", round(metrics.macaulay_duration, 4)),
        ("Modified Duration (yrs)", round(metrics.modified_duration, 4)),
        ("Convexity", round(metrics.convexity, 2)),
    ]
    for i, (label, val) in enumerate(summary, start=3):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        ws.cell(row=i, column=2, value=val)

    start_row = 14
    headers = [
        "Yield Shock (bps)",
        "New YTM (%)",
        "Exact Price ($)",
        "Exact % Change",
        "Linear Duration Est (%)",
        "Duration + Convexity Est (%)",
        "Dollar P&L ($)",
    ]
    for col, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col, value=h)
        cell.fill = emerald
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.row_dimensions[start_row].height = 30

    for idx, r in enumerate(rows, start=start_row + 1):
        vals = [
            r["shock_bps"],
            r["new_ytm_pct"],
            r["exact_price"],
            r["exact_change_pct"],
            r["linear_est_pct"],
            r["dur_plus_conv_est_pct"],
            r["dollar_pnl"],
        ]
        for col, v in enumerate(vals, start=1):
            ws.cell(row=idx, column=col, value=v)

    widths = [24, 16, 16, 16, 22, 24, 16]
    for col, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + col)].width = w

    ws.cell(row=start_row + len(rows) + 2, column=1, value="Disclaimer: Educational tool only — not financial advice.").font = Font(italic=True, color="64748B")
    wb.save(out_path)


if __name__ == "__main__":
    out_dir = os.path.dirname(os.path.abspath(__file__))

    # Worked Example 1 (matches Short #1 exact check: 2-yr, $1,000, 4% annual coupon, 6% YTM -> $963.33)
    ex1 = analyze_bond(1000, 0.04, 0.06, 2, freq=1)
    assert abs(ex1.price - 963.3321) < 0.01, f"Ex1 mismatch: {ex1.price}"

    # Worked Example 2 (10-yr Treasury-style bond, $1,000, 3.5% coupon, 4.0% starting YTM, semi-annual)
    ex2 = analyze_bond(1000, 0.035, 0.04, 10, freq=2)
    shocks = shock_comparison(ex2, [-200, -100, -50, 0, 50, 100, 200, 300, 400])

    csv_path = os.path.join(out_dir, "sample_rate_shock_table.csv")
    with open(csv_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(shocks[0].keys()))
        w.writeheader()
        w.writerows(shocks)

    xlsx_path = os.path.join(out_dir, "bond_rate_shock_calculator.xlsx")
    export_excel(ex2, shocks, xlsx_path)

    print(f"CHECK_EX1_2YR_PRICE={ex1.price:.4f} (expected 963.3321) PASS")
    print(f"CHECK_EX2_10YR_PRICE={ex2.price:.2f} mod_dur={ex2.modified_duration:.4f} conv={ex2.convexity:.2f}")
    print(f"SAVED_CSV={csv_path}")
    print(f"SAVED_XLSX={xlsx_path}")
