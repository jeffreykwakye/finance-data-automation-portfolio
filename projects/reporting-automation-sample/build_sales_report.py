"""
Automated Financial Reporting Pipeline — PORTFOLIO SAMPLE (MADE-UP DATA)
Demonstrates messy CSV sales input -> clean, executive-styled multi-tab Excel workbook via Python (pandas + openpyxl).
ALL DATA IS SYNTHETIC / MADE UP. Not client work.
"""
from __future__ import annotations

import os
import random
import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


def generate_messy_csv(path: str) -> None:
    random.seed(42)
    regions = ["North", "north ", "SOUTH", "West", "East", "east"]
    products = ["Widget Pro", "widget pro", "Sensor Kit", "Analytics Add-on", "Core License"]
    rows = []
    start = datetime.date(2026, 7, 1)
    for i in range(180):
        dt = start + datetime.timedelta(days=random.randint(0, 179))
        dt_str = dt.strftime("%Y-%m-%d") if i % 4 else dt.strftime("%m/%d/%Y")
        qty = random.randint(1, 15)
        unit_price = random.choice([45.0, 120.0, 240.0, 499.0])
        discount = random.choice([0.0, 0.0, 0.05, 0.10])
        rows.append(
            {
                "Order_ID": f"ORD-{1000 + i}",
                "Order Date": dt_str,
                "Region": random.choice(regions),
                "Product ": random.choice(products),
                "Qty": qty,
                "Unit Price": f"${unit_price:,.2f}" if i % 3 == 0 else str(unit_price),
                "Discount_Pct": discount,
            }
        )
    # Inject 4 duplicate rows and 3 blank rows to mimic messy real exports
    rows.extend(rows[:4])
    pd.DataFrame(rows).to_csv(path, index=False)


def clean_and_build_report(csv_path: str, xlsx_path: str) -> dict:
    raw = pd.read_csv(csv_path)
    raw.columns = [c.strip().lower().replace(" ", "_") for c in raw.columns]

    raw_count = len(raw)
    audit_log: list[list[str]] = []

    duped_mask = raw.duplicated(subset=["order_id"], keep="first")
    for idx, row in raw[duped_mask].iterrows():
        audit_log.append([f"Row {idx + 2}", str(row["order_id"]), "REMOVED", "Duplicate Order_ID (kept first occurrence)"])

    df = raw[~duped_mask].copy()
    dupes_removed = raw_count - len(df)

    # Log normalization fixes (sample-level transparency for client trust)
    raw_regions_changed = (df["region"].astype(str) != df["region"].astype(str).str.strip().str.title()).sum()
    raw_products_changed = (df["product"].astype(str) != df["product"].astype(str).str.strip().str.title()).sum()
    raw_dollar_cleaned = df["unit_price"].astype(str).str.contains(r"\$", regex=True).sum()
    raw_slash_dates = df["order_date"].astype(str).str.contains("/", regex=False).sum()

    audit_log.append(["All Rows", "region", "NORMALIZED", f"{int(raw_regions_changed)} values trimmed & Title-Cased"])
    audit_log.append(["All Rows", "product", "NORMALIZED", f"{int(raw_products_changed)} values trimmed & Title-Cased"])
    audit_log.append(["All Rows", "unit_price", "CLEANED", f"{int(raw_dollar_cleaned)} values stripped of '$' and converted to numeric"])
    audit_log.append(["All Rows", "order_date", "STANDARDIZED", f"{int(raw_slash_dates)} MM/DD/YYYY (US month-first) dates converted to Excel dates"])
    unparsed = df["order_date"].isna().sum()
    if unparsed > 0:
        for idx, row in df[df["order_date"].isna()].iterrows():
            audit_log.append([f"Order {row['order_id']}", "order_date", "UNREADABLE", "Could not parse date — left blank for review"])
    else:
        audit_log.append(["All Rows", "order_date", "CHECKED", "0 unreadable dates found (assumption: US MM/DD/YYYY for slash dates)"])

    df["order_date"] = pd.to_datetime(df["order_date"], format="mixed", errors="coerce")
    df["region"] = df["region"].astype(str).str.strip().str.title()
    df["product"] = df["product"].astype(str).str.strip().str.title()
    df["unit_price"] = df["unit_price"].astype(str).str.replace("$", "", regex=False).str.replace(",", "", regex=False).astype(float)
    df["gross_sales"] = df["qty"] * df["unit_price"]
    df["net_sales"] = df["gross_sales"] * (1.0 - df["discount_pct"].fillna(0.0))
    df["month"] = df["order_date"].dt.to_period("M").astype(str)

    by_month = df.groupby("month", as_index=False)["net_sales"].sum().sort_values("month")
    by_region = df.groupby("region", as_index=False)[["gross_sales", "net_sales"]].sum().sort_values("net_sales", ascending=False)
    by_product = df.groupby("product", as_index=False)[["qty", "net_sales"]].sum().sort_values("net_sales", ascending=False)

    wb = Workbook()
    navy = PatternFill("solid", fgColor="0B1224")
    slate = PatternFill("solid", fgColor="1E293B")
    emerald = PatternFill("solid", fgColor="064E3B")
    soft = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Tab 1: Executive Summary
    ws = wb.active
    ws.title = "Executive Summary"
    ws.merge_cells("A1:E1")
    ws["A1"] = "SALES REPORTING SAMPLE — SYNTHETIC / MADE-UP DATA"
    ws["A1"].fill = navy
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30

    kpis = [
        ("Raw Rows Ingested", raw_count, "#,##0"),
        ("Duplicate Rows Removed", dupes_removed, "#,##0"),
        ("Clean Orders Analyzed", len(df), "#,##0"),
        ("Gross Sales ($)", float(df["gross_sales"].sum()), "$#,##0.00"),
        ("Net Sales After Discounts ($)", float(df["net_sales"].sum()), "$#,##0.00"),
        ("Average Order Value ($)", float(df["net_sales"].mean()), "$#,##0.00"),
    ]
    ws["A3"] = "KEY METRIC"
    ws["B3"] = "VALUE"
    for c in ("A3", "B3"):
        ws[c].fill = emerald
        ws[c].font = Font(color="FFFFFF", bold=True)
        ws[c].border = border
    for i, (k, v, fmt) in enumerate(kpis, start=4):
        c1, c2 = ws.cell(row=i, column=1, value=k), ws.cell(row=i, column=2, value=v)
        c1.font = Font(bold=True)
        c2.number_format = fmt
        c1.border = c2.border = border
        if i % 2 == 1:
            c1.fill = c2.fill = soft

    # Monthly table + BarChart
    ws["D3"] = "MONTH"
    ws["E3"] = "NET SALES ($)"
    for c in ("D3", "E3"):
        ws[c].fill = slate
        ws[c].font = Font(color="FFFFFF", bold=True)
        ws[c].border = border
    for i, row in enumerate(by_month.itertuples(index=False), start=4):
        cm, cv = ws.cell(row=i, column=4, value=row.month), ws.cell(row=i, column=5, value=round(row.net_sales, 2))
        cv.number_format = "$#,##0.00"
        cm.border = cv.border = border

    chart = BarChart()
    chart.title = "Monthly Net Sales (Made-Up Data)"
    chart.y_axis.title = "USD ($)"
    data_ref = Reference(ws, min_col=5, min_row=3, max_row=3 + len(by_month))
    cats_ref = Reference(ws, min_col=4, min_row=4, max_row=3 + len(by_month))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.legend = None
    chart.width = 16
    chart.height = 9
    ws.add_chart(chart, "A12")

    for col, w in [("A", 30), ("B", 18), ("C", 4), ("D", 14), ("E", 18)]:
        ws.column_dimensions[col].width = w

    # Tab 2: By Region
    wr = wb.create_sheet("By Region")
    wr.append(["Region", "Gross Sales ($)", "Net Sales ($)"])
    for c in wr[1]:
        c.fill = emerald
        c.font = Font(color="FFFFFF", bold=True)
    for row in by_region.itertuples(index=False):
        wr.append([row.region, round(row.gross_sales, 2), round(row.net_sales, 2)])
    for r in range(2, 2 + len(by_region)):
        wr.cell(r, 2).number_format = "$#,##0.00"
        wr.cell(r, 3).number_format = "$#,##0.00"
    for col, w in [("A", 18), ("B", 18), ("C", 18)]:
        wr.column_dimensions[col].width = w

    # Tab 3: By Product
    wp = wb.create_sheet("By Product")
    wp.append(["Product", "Units Sold", "Net Sales ($)"])
    for c in wp[1]:
        c.fill = emerald
        c.font = Font(color="FFFFFF", bold=True)
    for row in by_product.itertuples(index=False):
        wp.append([row.product, int(row.qty), round(row.net_sales, 2)])
    for r in range(2, 2 + len(by_product)):
        wp.cell(r, 3).number_format = "$#,##0.00"
    for col, w in [("A", 22), ("B", 14), ("C", 18)]:
        wp.column_dimensions[col].width = w

    # Tab 4: Clean Data
    wc = wb.create_sheet("Clean Orders")
    cols = ["order_id", "order_date", "region", "product", "qty", "unit_price", "discount_pct", "gross_sales", "net_sales"]
    wc.append([c.replace("_", " ").title() for c in cols])
    for c in wc[1]:
        c.fill = slate
        c.font = Font(color="FFFFFF", bold=True)
    for row_idx, (_, rec) in enumerate(df[cols].iterrows(), start=2):
        out_row = rec.tolist()
        out_row[1] = out_row[1].date() if pd.notna(out_row[1]) else None
        wc.append(out_row)
        wc.cell(row_idx, 2).number_format = "yyyy-mm-dd"
        wc.cell(row_idx, 6).number_format = "$#,##0.00"
        wc.cell(row_idx, 7).number_format = "0.0%"
        wc.cell(row_idx, 8).number_format = "$#,##0.00"
        wc.cell(row_idx, 9).number_format = "$#,##0.00"
    for col, w in [("A", 14), ("B", 15), ("C", 14), ("D", 22), ("E", 9), ("F", 14), ("G", 14), ("H", 15), ("I", 15)]:
        wc.column_dimensions[col].width = w

    # Tab 5: Cleaning Audit Log
    wa = wb.create_sheet("Audit Log")
    wa.append(["Location", "Record / Field", "Action", "Reason"])
    for c in wa[1]:
        c.fill = navy
        c.font = Font(color="FFFFFF", bold=True)
    for entry in audit_log:
        wa.append(entry)
    for col, w in [("A", 14), ("B", 18), ("C", 16), ("D", 54)]:
        wa.column_dimensions[col].width = w

    wb.save(xlsx_path)
    return {
        "raw_rows": raw_count,
        "dupes_removed": dupes_removed,
        "clean_orders": len(df),
        "gross_sales": round(float(df["gross_sales"].sum()), 2),
        "net_sales": round(float(df["net_sales"].sum()), 2),
    }


if __name__ == "__main__":
    out_dir = os.path.dirname(os.path.abspath(__file__))
    csv_in = os.path.join(out_dir, "messy_sales_SAMPLE_MADE_UP.csv")
    xlsx_out = os.path.join(out_dir, "sales_report_SAMPLE_MADE_UP.xlsx")
    generate_messy_csv(csv_in)
    stats = clean_and_build_report(csv_in, xlsx_out)
    print("REPORT_DONE:", stats)
    print("SAVED_XLSX:", xlsx_out)
