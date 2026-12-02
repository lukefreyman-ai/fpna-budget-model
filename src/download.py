"""Download the two public series the budget model is built on.

1. EIA Form 861M, "Sales and Revenue" (monthly retail electricity sales, revenue,
   customer counts and average price by state and customer class).
   https://www.eia.gov/electricity/data/eia861m/   file: xls/sales_revenue.xlsx
   Used for Florida residential, commercial and industrial volumes and revenue.

2. Henry Hub natural gas spot price, monthly average, from FRED series MHHNGSP
   (source: U.S. EIA). https://fred.stlouisfed.org/series/MHHNGSP
   Used as the fuel-cost driver for the cost-of-energy line.

Writes data/raw/ (gitignored; re-run to rebuild).
"""
import sys
from pathlib import Path
import requests

RAW = Path(__file__).resolve().parent.parent / "data" / "raw"
SOURCES = {
    "eia861m_sales_revenue.xlsx": "https://www.eia.gov/electricity/data/eia861m/xls/sales_revenue.xlsx",
    "fred_MHHNGSP.csv": "https://fred.stlouisfed.org/graph/fredgraph.csv?id=MHHNGSP",
}


def main() -> int:
    RAW.mkdir(parents=True, exist_ok=True)
    for name, url in SOURCES.items():
        r = requests.get(url, timeout=300, headers={"User-Agent": "portfolio-project"})
        r.raise_for_status()
        (RAW / name).write_bytes(r.content)
        print(f"{name:32s} {len(r.content):>12,} bytes")
    return 0


if __name__ == "__main__":
    sys.exit(main())
