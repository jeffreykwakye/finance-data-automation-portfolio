"""
Zero-Key Public Economic Data Fetcher (FRED CSV endpoints)
Downloads live, officially published Federal Reserve Economic Data (FRED) series
for educational portfolio demos and quantitative finance analysis.
No API key required. Zero private/client data.
"""
from __future__ import annotations

import datetime
import os
import urllib.request

FRED_SERIES = {
    "FEDFUNDS": "Effective Federal Funds Rate (%)",
    "DGS2": "2-Year Treasury Constant Maturity Rate (%)",
    "DGS10": "10-Year Treasury Constant Maturity Rate (%)",
}

BASE_URL = "https://fred.stlouisfed.org/graph/fredgraph.csv?id={series_id}"


def fetch_series(series_id: str, out_dir: str) -> tuple[str, int, str, str]:
    url = BASE_URL.format(series_id=series_id)
    out_path = os.path.join(out_dir, f"{series_id}.csv")
    req = urllib.request.Request(url, headers={"User-Agent": "FinanceAutomationPortfolio/1.0"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = resp.read().decode("utf-8")
    with open(out_path, "w", encoding="utf-8", newline="") as f:
        f.write(data)

    lines = [ln.strip() for ln in data.splitlines() if ln.strip()]
    rows = max(0, len(lines) - 1)
    first_dt = lines[1].split(",")[0] if len(lines) > 1 else "n/a"
    last_dt = lines[-1].split(",")[0] if len(lines) > 1 else "n/a"
    return out_path, rows, first_dt, last_dt


def main() -> None:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    raw_dir = os.path.join(root, "data", "raw")
    os.makedirs(raw_dir, exist_ok=True)

    fetched = []
    for sid, desc in FRED_SERIES.items():
        path, rows, first_dt, last_dt = fetch_series(sid, raw_dir)
        fetched.append((sid, desc, rows, first_dt, last_dt))
        print(f"OK | {sid} | {rows} rows | {first_dt} -> {last_dt} | {path}")

    # Write automatic provenance / attribution file
    doc_path = os.path.join(root, "data", "DATA_SOURCES.md")
    ts = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    lines = [
        "# Public Data Sources & Attribution",
        "",
        f"Last fetched automatically: **{ts}**",
        "",
        "| Series ID | Description | Rows | Date Range | Source |",
        "| :--- | :--- | ---: | :--- | :--- |",
    ]
    for sid, desc, rows, first_dt, last_dt in fetched:
        lines.append(
            f"| `{sid}` | {desc} | {rows:,} | {first_dt} → {last_dt} | [FRED ({sid})](https://fred.stlouisfed.org/series/{sid}) |"
        )
    lines.extend([
        "",
        "> Public-domain/open-access economic data retrieved from the Federal Reserve Bank of St. Louis (FRED). Educational and portfolio analysis only — not financial advice.",
    ])
    with open(doc_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    print(f"WROTE_ATTRIBUTION={doc_path}")


if __name__ == "__main__":
    main()
