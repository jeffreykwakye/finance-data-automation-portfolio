# Finance Data & Automation Portfolio

Public showcase of **original Python and Excel automation tools** for financial reporting, reconciliation, and fixed-income risk analysis.

> **Transparency & Compliance:** All datasets in this repository are **synthetic/made-up sample data** (explicitly labeled). Zero client data, credentials, third-party scraped feeds, or proprietary course materials are included. Everything here is educational software — **not** financial or investment advice.

## Projects

### 1. [Automated Sales Reporting Pipeline (6-Tab Excel + Audit Trail)](projects/reporting-automation-sample/)
- Turns a messy 184-row CSV export (mixed ISO + US slash date formats, inconsistent casing, `$` text prices, exact duplicates) into a styled **6-tab executive Excel workbook** (`sales_report_SAMPLE_MADE_UP.xlsx`).
- **Tabs:** `Executive Summary` (KPIs + embedded chart), `By Region`, `By Product`, `Clean Orders`, **`Reconciliation`** (live Excel formulas checking row counts, gross/net totals, and unreadable quantity/price flags), and **`Audit Log`** (every removed duplicate, ID conflict, date rule, and flagged row).
- Strict data-integrity rules: ISO-only files supported, single slash-date order inferred per file with evidence logged, exact full-row deduplication only (distinct orders with blank IDs are preserved), unreadable numbers logged explicitly.

### 2. [Bond, Duration & Rate-Shock Risk Calculator](projects/bond-rate-calculator/)
- **Live-formula Excel workbook** (`bond_rate_shock_calculator.xlsx`) — buyers edit amber input cells (`Par`, `Coupon`, `YTM`, `Years`, `Frequency`) and all metrics recalculate automatically via native Excel formulas (`PV()`, 120-period cash-flow schedule, Macaulay/Modified Duration, Convexity, and `-200..+400 bps` shock table).
- Includes Excel `DataValidation`, explicit error guards, a live `PV()` cross-check cell, `How to Use`, and `Formula Sheet` tabs.
- **Python verification engine** (`bond_calculator.py` & `bond_calculator_live_xlsx.py`) — cross-checked against worked examples (`2-yr 4% @ 6% = $963.3321`, `10-yr semi-annual 3.5% @ 4.0% = $959.12`).

## Tech Stack
- **Python** (`pandas`, `openpyxl`, standard library)
- **Excel** (live dynamic formulas, `DataValidation`, native charts, reconciliation & audit trails)
