# Finance Automation & Quantitative Analytics Portfolio

Public showcase of **original Python, Excel, and open-data automation tools** built for financial reporting, fixed-income risk analysis, and decision support.

> **Transparency & Compliance:** All datasets in this repository are either **synthetic/made-up sample data** (explicitly labeled) or **official open/public data** (see [data/DATA_SOURCES.md](data/DATA_SOURCES.md)). Zero client data, credentials, or proprietary course materials are included. Everything here is educational software — **not** financial or investment advice.

## Projects

### 1. [Bond, Duration & Rate-Shock Risk Calculator](projects/bond-rate-calculator/)
- **Live-formula Excel workbook** (`bond_rate_shock_calculator.xlsx`) — buyers change amber input cells (`Par`, `Coupon`, `YTM`, `Years`, `Frequency`) and all metrics update automatically via native Excel formulas (`PV()`, 120-period cash-flow schedule, Macaulay/Modified Duration, Convexity, and `-200..+400 bps` shock table).
- **Python verification engine** (`bond_calculator.py` & `bond_calculator_live_xlsx.py`) — cross-checked against worked examples (`2-yr 4% @ 6% = $963.3321`, `10-yr semi-annual 3.5% @ 4.0% = $959.12`).

### 2. [Automated Sales Reporting Pipeline (Synthetic Data)](projects/reporting-automation-sample/)
- Turns a messy 184-row CSV export (mixed date formats, inconsistent casing, `$` text prices, 4 duplicate IDs) into a styled **5-tab executive Excel workbook** (`sales_report_SAMPLE_MADE_UP.xlsx`).
- Includes `Executive Summary` (KPIs + embedded chart), `By Region`, `By Product`, `Clean Orders`, and a transparent **`Audit Log`** documenting every removed duplicate and normalized field.

### 3. [Automated Open-Data Pipeline (FRED)](data_pipeline/fetch_public_data.py)
- Zero-key Python fetcher pulling live **Federal Reserve Economic Data (FRED)** series (`FEDFUNDS`, `DGS2`, `DGS10`) with automated provenance documentation in `data/DATA_SOURCES.md`.

## Tech Stack
- **Python** (`pandas`, `openpyxl`, standard library)
- **Excel** (live dynamic formulas, native charts, audit trails)
- **Open Data** (FRED public CSV endpoints; Kaggle/World Bank/SEC EDGAR ready to extend)
