"""Turn the two raw downloads into one tidy monthly actuals table.

Output: data/processed/fl_actuals.csv, one row per month per customer class, with
  revenue_usd, sales_mwh, customers, price_cents_kwh, usage_kwh_per_customer
plus the Henry Hub monthly gas price joined on month.

Source files are documented in src/download.py.
"""
import sys
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw"
OUT = ROOT / "data" / "processed"

STATE = "FL"
START_YEAR = 2022
SECTORS = {"residential": 4, "commercial": 8, "industrial": 12}


def read_eia() -> pd.DataFrame:
    wb = openpyxl.load_workbook(RAW / "eia861m_sales_revenue.xlsx",
                                read_only=True, data_only=True)
    ws = wb["Monthly-States"]
    recs = []
    for r in ws.iter_rows(min_row=4, values_only=True):
        if r[2] != STATE:
            continue
        try:
            year, month = int(r[0]), int(r[1])
        except (TypeError, ValueError):
            continue
        if year < START_YEAR:
            continue
        for sector, i in SECTORS.items():
            recs.append({
                "month": pd.Timestamp(year=year, month=month, day=1),
                "sector": sector,
                "data_status": r[3],
                "revenue_usd": float(r[i]) * 1000.0,      # file is thousand dollars
                "sales_mwh": float(r[i + 1]),
                "customers": float(r[i + 2]),
                "price_cents_kwh": float(r[i + 3]),
            })
    df = pd.DataFrame(recs)
    df["usage_kwh_per_customer"] = df["sales_mwh"] * 1000.0 / df["customers"]
    return df.sort_values(["month", "sector"]).reset_index(drop=True)


def read_gas() -> pd.DataFrame:
    g = pd.read_csv(RAW / "fred_MHHNGSP.csv")
    g.columns = ["month", "henry_hub_usd_mmbtu"]
    g["month"] = pd.to_datetime(g["month"])
    return g


def main() -> int:
    if not (RAW / "eia861m_sales_revenue.xlsx").exists():
        print("data/raw is empty. Run: python src/download.py", file=sys.stderr)
        return 1
    df = read_eia().merge(read_gas(), on="month", how="left")
    OUT.mkdir(parents=True, exist_ok=True)
    df.to_csv(OUT / "fl_actuals.csv", index=False)
    last = df["month"].max()
    print(f"wrote {OUT / 'fl_actuals.csv'}")
    print(f"months {df['month'].min():%Y-%m} to {last:%Y-%m}, "
          f"{df['month'].nunique()} months x {df['sector'].nunique()} sectors")
    print(df[df["month"] == last][
        ["sector", "revenue_usd", "sales_mwh", "customers", "price_cents_kwh",
         "usage_kwh_per_customer", "henry_hub_usd_mmbtu"]].to_string(index=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
