"""
Automated Financial Reporting Pipeline — PORTFOLIO SAMPLE (MADE-UP DATA)
Demonstrates messy CSV sales input -> clean, executive-styled 6-tab Excel workbook via Python (pandas + openpyxl).
ALL DATA IS SYNTHETIC / MADE UP. Not client work.

Rules verified (per C-010, C-014, C-024):
- Strict YYYY-MM-DD dates are parsed as ISO. ISO-only files (zero slash dates) run cleanly without error.
- Slash dates (N1/N2/YYYY) use ONE consistent format per file (month-first vs day-first), inferred from the
  whole file with evidence recorded in the Audit Log. Raises ValueError only if slash dates exist and are ambiguous.
- Any date that is blank, unparseable ("not a date"), or violates the file's chosen slash order is logged in Audit Log
  and bucketed under "Undated" so NO dated or undated sales drop from totals.
- Duplicate removal only removes EXACT FULL-ROW duplicates (never distinct rows sharing a blank Order_ID).
  Rows sharing a non-blank Order_ID with differing values are kept and flagged as CONFLICT_ID in Audit Log.
- Unreadable Qty / Unit Price values (blank, "twelve", "n/a") are logged individually in Audit Log and surfaced
  prominently on the Reconciliation tab so the check sheet NEVER looks clean while numeric errors exist.
"""
from __future__ import annotations

import datetime
import math
import os
import random
import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ISO_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})$")
SLASH_RE = re.compile(r"^(\d{1,2})/(\d{1,2})/(\d{4})$")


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
    # Inject 4 exact duplicate rows to mimic messy real exports
    rows.extend(rows[:4])
    pd.DataFrame(rows).to_csv(path, index=False)


def detect_slash_format(raw_dates: pd.Series) -> tuple[str, str]:
    """Return ('iso_only' | 'month_first' | 'day_first', evidence_text)."""
    slash_total = 0
    first_gt_12 = 0
    second_gt_12 = 0
    for val in raw_dates:
        s = "" if pd.isna(val) else str(val).strip()
        m = SLASH_RE.match(s)
        if not m:
            continue
        slash_total += 1
        a, b = int(m.group(1)), int(m.group(2))
        if a > 12 and 1 <= b <= 12:
            first_gt_12 += 1
        elif b > 12 and 1 <= a <= 12:
            second_gt_12 += 1

    if slash_total == 0:
        return "iso_only", "ISO-only (YYYY-MM-DD): 0 slash dates found in file"
    if second_gt_12 > 0 and first_gt_12 == 0:
        return "month_first", f"month-first (MM/DD/YYYY): {second_gt_12} slash dates have a second number > 12 and 0 have a first number > 12"
    if first_gt_12 > 0 and second_gt_12 == 0:
        return "day_first", f"day-first (DD/MM/YYYY): {first_gt_12} slash dates have a first number > 12 and 0 have a second number > 12"
    if first_gt_12 > 0 and second_gt_12 > 0:
        if second_gt_12 > first_gt_12:
            return "month_first", f"month-first (MM/DD/YYYY): majority rule ({second_gt_12} second>12 vs {first_gt_12} first>12; violations logged as Undated)"
        return "day_first", f"day-first (DD/MM/YYYY): majority rule ({first_gt_12} first>12 vs {second_gt_12} second>12; violations logged as Undated)"
    raise ValueError("Cannot prove whether slash dates are DD/MM/YYYY or MM/DD/YYYY (no value > 12). Confirm format before running.")


def parse_single_date(val: object, slash_order: str) -> tuple[datetime.date | None, str | None]:
    """Parse one date strictly according to ISO or the file's single slash_order."""
    if pd.isna(val) or str(val).strip() == "":
        return None, "Blank date"
    s = str(val).strip()
    m_iso = ISO_RE.match(s)
    if m_iso:
        try:
            return datetime.date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))), None
        except ValueError:
            return None, f"Invalid calendar ISO date '{s}'"

    m_sl = SLASH_RE.match(s)
    if m_sl and slash_order in ("month_first", "day_first"):
        a, b, yr = int(m_sl.group(1)), int(m_sl.group(2)), int(m_sl.group(3))
        month, day = (a, b) if slash_order == "month_first" else (b, a)
        if not (1 <= month <= 12):
            return None, f"Violates file {slash_order} rule: '{s}'"
        try:
            return datetime.date(yr, month, day), None
        except ValueError:
            return None, f"Invalid calendar date '{s}' ({slash_order})"

    return None, f"Unrecognized date text '{s}'"


def parse_numeric(val: object, strip_currency: bool = False) -> float | None:
    if pd.isna(val):
        return None
    s = str(val).strip()
    if s == "":
        return None
    if strip_currency:
        s = s.replace("$", "").replace(",", "")
    try:
        num = float(s)
        return num if math.isfinite(num) else None
    except ValueError:
        return None


def clean_and_build_report(csv_path: str, xlsx_path: str) -> dict:
    raw = pd.read_csv(csv_path, dtype=str, keep_default_na=False)
    raw.columns = [c.strip().lower().replace(" ", "_") for c in raw.columns]

    raw_count = len(raw)
    audit_log: list[list[str]] = []

    # Fix 2 (C-024): Only remove EXACT FULL-ROW duplicates (never drop distinct orders sharing blank Order_ID)
    duped_mask = raw.duplicated(keep="first")
    for idx, row in raw[duped_mask].iterrows():
        oid = row["order_id"].strip() or "(blank)"
        audit_log.append([f"Row {idx + 2}", oid, "REMOVED", "Exact full-row duplicate (kept first occurrence)"])

    df = raw[~duped_mask].copy().reset_index(drop=True)
    dupes_removed = raw_count - len(df)

    # Flag non-blank Order_IDs that appear multiple times with differing row content
    non_blank_ids = df["order_id"].str.strip()
    conflict_mask = (non_blank_ids != "") & non_blank_ids.duplicated(keep=False)
    conflict_id_rows = int(conflict_mask.sum())
    for idx, row in df[conflict_mask].iterrows():
        audit_log.append([f"Order {row['order_id']}", "order_id", "CONFLICT_ID", "Duplicate non-blank Order_ID with differing row values — kept for review"])

    # Fix 3 (C-024): Detect ONE slash date format for the entire file (handles ISO-only files cleanly)
    slash_order, slash_evidence = detect_slash_format(df["order_date"])
    audit_log.append(["All Rows", "order_date", "FORMAT_RULE", slash_evidence])

    # Parse every date strictly; log every bad/violating/blank date and keep row in totals under "Undated"
    parsed_dates: list[datetime.date | None] = []
    months: list[str] = []
    undated_count = 0
    for idx, row in df.iterrows():
        oid_lbl = row["order_id"].strip() or f"Row {idx + 2}"
        dt, err = parse_single_date(row["order_date"], slash_order)
        parsed_dates.append(dt)
        if dt is None:
            undated_count += 1
            months.append("Undated")
            audit_log.append([f"Order {oid_lbl}", "order_date", "UNDATED", f"{err} — kept in totals as 'Undated'"])
        else:
            months.append(dt.strftime("%Y-%m"))

    df["order_date_clean"] = parsed_dates
    df["month"] = months

    # Fix 1 (C-024): Parse Qty, Unit Price, Discount strictly and log EVERY unreadable cell
    qty_vals: list[float] = []
    price_vals: list[float] = []
    disc_vals: list[float] = []
    bad_num_rows = 0
    for idx, row in df.iterrows():
        oid_lbl = row["order_id"].strip() or f"Row {idx + 2}"
        row_bad = False

        qv = parse_numeric(row["qty"])
        if qv is None:
            row_bad = True
            audit_log.append([f"Order {oid_lbl}", "qty", "UNREADABLE_NUM", f"Unreadable qty '{row['qty']}' — treated as 0 until client confirms"])
            qv = 0.0

        pv = parse_numeric(row["unit_price"], strip_currency=True)
        if pv is None:
            row_bad = True
            audit_log.append([f"Order {oid_lbl}", "unit_price", "UNREADABLE_NUM", f"Unreadable unit_price '{row['unit_price']}' — treated as 0 until client confirms"])
            pv = 0.0

        dv = parse_numeric(row["discount_pct"])
        if dv is None:
            if row["discount_pct"].strip() != "":
                row_bad = True
                audit_log.append([f"Order {oid_lbl}", "discount_pct", "UNREADABLE_NUM", f"Unreadable discount_pct '{row['discount_pct']}' — treated as 0 until client confirms"])
            dv = 0.0

        if row_bad:
            bad_num_rows += 1
        qty_vals.append(qv)
        price_vals.append(pv)
        disc_vals.append(dv)

    raw_regions_changed = int((df["region"] != df["region"].str.strip().str.title()).sum())
    raw_products_changed = int((df["product"] != df["product"].str.strip().str.title()).sum())
    raw_dollar_cleaned = int(df["unit_price"].str.contains(r"\$", regex=True).sum())

    audit_log.append(["All Rows", "region", "NORMALIZED", f"{raw_regions_changed} values trimmed & Title-Cased"])
    audit_log.append(["All Rows", "product", "NORMALIZED", f"{raw_products_changed} values trimmed & Title-Cased"])
    audit_log.append(["All Rows", "unit_price", "CLEANED", f"{raw_dollar_cleaned} values stripped of '$' and converted to numeric"])

    df["region"] = df["region"].str.strip().str.title()
    df["product"] = df["product"].str.strip().str.title()
    df["qty"] = qty_vals
    df["unit_price"] = price_vals
    df["discount_pct"] = disc_vals
    df["gross_sales"] = df["qty"] * df["unit_price"]
    df["net_sales"] = df["gross_sales"] * (1.0 - df["discount_pct"])

    # Source deduplicated totals (for Reconciliation cross-check)
    src_gross = round(float(df["gross_sales"].sum()), 2)
    src_net = round(float(df["net_sales"].sum()), 2)

    by_month = df.groupby("month", as_index=False)["net_sales"].sum()
    by_month["_sort"] = by_month["month"].apply(lambda m: "9999-99" if m == "Undated" else m)
    by_month = by_month.sort_values("_sort").drop(columns=["_sort"])

    by_region = df.groupby("region", as_index=False)[["gross_sales", "net_sales"]].sum().sort_values("net_sales", ascending=False)
    by_product = df.groupby("product", as_index=False)[["qty", "net_sales"]].sum().sort_values("net_sales", ascending=False)

    wb = Workbook()
    navy = PatternFill("solid", fgColor="0B1224")
    slate = PatternFill("solid", fgColor="1E293B")
    emerald = PatternFill("solid", fgColor="064E3B")
    soft = PatternFill("solid", fgColor="F1F5F9")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")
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
        ("Exact Duplicate Rows Removed", dupes_removed, "#,##0"),
        ("Clean Orders Analyzed", len(df), "#,##0"),
        ("Undated Orders (Kept in Totals)", undated_count, "#,##0"),
        ("Rows w/ Unreadable Qty/Price", bad_num_rows, "#,##0"),
        ("Gross Sales ($)", src_gross, "$#,##0.00"),
        ("Net Sales After Discounts ($)", src_net, "$#,##0.00"),
        ("Average Order Value ($)", round(float(df["net_sales"].mean()), 2), "$#,##0.00"),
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
        if k == "Rows w/ Unreadable Qty/Price" and bad_num_rows > 0:
            c2.fill = warn_fill
        elif i % 2 == 1:
            c1.fill = c2.fill = soft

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
    ws.add_chart(chart, "A14")

    for col, w in [("A", 34), ("B", 18), ("C", 4), ("D", 14), ("E", 18)]:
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
        wp.append([row.product, float(row.qty), round(row.net_sales, 2)])
    for r in range(2, 2 + len(by_product)):
        wp.cell(r, 3).number_format = "$#,##0.00"
    for col, w in [("A", 22), ("B", 14), ("C", 18)]:
        wp.column_dimensions[col].width = w

    # Tab 4: Clean Orders
    wc = wb.create_sheet("Clean Orders")
    cols = ["order_id", "order_date_clean", "month", "region", "product", "qty", "unit_price", "discount_pct", "gross_sales", "net_sales"]
    headers_clean = ["Order ID", "Order Date", "Month", "Region", "Product", "Qty", "Unit Price", "Discount Pct", "Gross Sales", "Net Sales"]
    wc.append(headers_clean)
    for c in wc[1]:
        c.fill = slate
        c.font = Font(color="FFFFFF", bold=True)
    for row_idx, (_, rec) in enumerate(df[cols].iterrows(), start=2):
        wc.append(rec.tolist())
        wc.cell(row_idx, 2).number_format = "yyyy-mm-dd"
        wc.cell(row_idx, 7).number_format = "$#,##0.00"
        wc.cell(row_idx, 8).number_format = "0.0%"
        wc.cell(row_idx, 9).number_format = "$#,##0.00"
        wc.cell(row_idx, 10).number_format = "$#,##0.00"
    for col, w in [("A", 14), ("B", 14), ("C", 11), ("D", 14), ("E", 22), ("F", 8), ("G", 14), ("H", 14), ("I", 15), ("J", 15)]:
        wc.column_dimensions[col].width = w

    # Tab 5: Reconciliation Check Sheet (LIVE EXCEL FORMULAS + DATA-QUALITY GATE!)
    wk = wb.create_sheet("Reconciliation")
    wk.merge_cells("A1:D1")
    wk["A1"] = "RECONCILIATION CHECK SHEET (Source vs. Output Tabs)"
    wk["A1"].fill = navy
    wk["A1"].font = Font(color="FFFFFF", bold=True, size=13)
    wk.row_dimensions[1].height = 28

    wk.append(["Check Item", "Source Value", "Output Value", "Difference / Status"])
    for c in wk[2]:
        c.fill = emerald
        c.font = Font(color="FFFFFF", bold=True)
        c.border = border

    m_end = 3 + len(by_month)
    r_end = 1 + len(by_region)
    p_end = 1 + len(by_product)
    c_end = 1 + len(df)

    checks = [
        ("Row Count (Raw - Exact Dupes = Clean Orders)", raw_count - dupes_removed, f"=COUNT('Clean Orders'!J2:J{c_end})", "#,##0"),
        ("Gross Sales: Source vs. Clean Orders", src_gross, f"=SUM('Clean Orders'!I2:I{c_end})", "$#,##0.00"),
        ("Net Sales: Source vs. Clean Orders", src_net, f"=SUM('Clean Orders'!J2:J{c_end})", "$#,##0.00"),
        ("Net Sales: Source vs. By Month (incl. Undated)", src_net, f"=SUM('Executive Summary'!E4:E{m_end})", "$#,##0.00"),
        ("Net Sales: Source vs. By Region", src_net, f"=SUM('By Region'!C2:C{r_end})", "$#,##0.00"),
        ("Net Sales: Source vs. By Product", src_net, f"=SUM('By Product'!C2:C{p_end})", "$#,##0.00"),
    ]
    for i, (label, src_val, out_formula, fmt) in enumerate(checks, start=3):
        c1 = wk.cell(i, 1, value=label)
        c2 = wk.cell(i, 2, value=src_val)
        c3 = wk.cell(i, 3, value=out_formula)
        c4 = wk.cell(i, 4, value=f"=ROUND(B{i}-C{i},2)")
        c1.font = Font(bold=True)
        c2.number_format = c3.number_format = c4.number_format = fmt
        c4.fill = ok_fill
        for cc in (c1, c2, c3, c4):
            cc.border = border

    # Explicit data-quality row: unreadable quantity/price/discount MUST be flagged (never silently look clean!)
    dq_row = 9
    wk.cell(dq_row, 1, value="Rows with unreadable quantity or price").font = Font(bold=True)
    wk.cell(dq_row, 2, value=bad_num_rows).number_format = "#,##0"
    wk.cell(dq_row, 3, value=0).number_format = "#,##0"
    status_cell = wk.cell(dq_row, 4, value=f'=IF(B{dq_row}=0,"OK","CHECK AUDIT LOG")')
    status_cell.fill = ok_fill if bad_num_rows == 0 else warn_fill
    status_cell.font = Font(bold=True, color="065F46" if bad_num_rows == 0 else "92400E")
    for col in range(1, 5):
        wk.cell(dq_row, col).border = border

    # Explicit data-quality row: conflicting non-blank Order_IDs with differing values
    cf_row = 10
    wk.cell(cf_row, 1, value="Rows sharing an ID with differing values").font = Font(bold=True)
    wk.cell(cf_row, 2, value=conflict_id_rows).number_format = "#,##0"
    wk.cell(cf_row, 3, value=0).number_format = "#,##0"
    cf_status = wk.cell(cf_row, 4, value=f'=IF(B{cf_row}=0,"OK","CHECK AUDIT LOG")')
    cf_status.fill = ok_fill if conflict_id_rows == 0 else warn_fill
    cf_status.font = Font(bold=True, color="065F46" if conflict_id_rows == 0 else "92400E")
    for col in range(1, 5):
        wk.cell(cf_row, col).border = border

    wk.column_dimensions["A"].width = 46
    wk.column_dimensions["B"].width = 18
    wk.column_dimensions["C"].width = 18
    wk.column_dimensions["D"].width = 24

    # Tab 6: Audit Log
    wa = wb.create_sheet("Audit Log")
    wa.append(["Location", "Record / Field", "Action", "Reason"])
    for c in wa[1]:
        c.fill = navy
        c.font = Font(color="FFFFFF", bold=True)
    for entry in audit_log:
        wa.append(entry)
    for col, w in [("A", 14), ("B", 18), ("C", 18), ("D", 76)]:
        wa.column_dimensions[col].width = w

    wb.save(xlsx_path)
    return {
        "raw_rows": raw_count,
        "dupes_removed": dupes_removed,
        "clean_orders": len(df),
        "undated_count": undated_count,
        "bad_num_rows": bad_num_rows,
        "conflict_id_rows": conflict_id_rows,
        "slash_order": slash_order,
        "gross_sales": src_gross,
        "net_sales": src_net,
        "sum_by_month": round(float(by_month["net_sales"].sum()), 2),
        "sum_by_region": round(float(by_region["net_sales"].sum()), 2),
        "sum_by_product": round(float(by_product["net_sales"].sum()), 2),
    }


if __name__ == "__main__":
    out_dir = os.path.dirname(os.path.abspath(__file__))
    csv_in = os.path.join(out_dir, "messy_sales_SAMPLE_MADE_UP.csv")
    xlsx_out = os.path.join(out_dir, "sales_report_SAMPLE_MADE_UP.xlsx")
    generate_messy_csv(csv_in)
    stats = clean_and_build_report(csv_in, xlsx_out)
    print("REPORT_DONE:", stats)
    print("SAVED_XLSX:", xlsx_out)
