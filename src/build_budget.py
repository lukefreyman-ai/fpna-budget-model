"""Build the FY2026 budget, measure it against FY2026 actuals, and run the FY2027
plan under three scenarios. Writes results/*.csv and results/metrics.json.

The FY2026 budget is built only from data that existed at the budget cutoff in
config.yaml, so the variance that follows is a real forecast error, not hindsight.

Budget rules, per sector and per calendar month m:
  customers    = customers(m, prior year) * (1 + customer growth at cutoff)
  usage/cust   = mean usage/cust for month m over the three years before the cutoff
  price        = price(m, prior year) * (1 + trailing-12m price trend at cutoff)
  sales MWh    = customers * usage/cust / 1000
  revenue      = customers * usage/cust * price_cents / 100

Revenue variance is decomposed per sector into customer, usage and price effects,
which sum exactly to the total. At company level it is decomposed into volume,
mix and price effects, which also sum exactly to the total.
"""
import json
import sys
from pathlib import Path

import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parent.parent
ACTUALS = ROOT / "data" / "processed" / "fl_actuals.csv"
RESULTS = ROOT / "results"
SECTORS = ["residential", "commercial", "industrial"]


def load():
    cfg = yaml.safe_load((ROOT / "config.yaml").read_text())
    df = pd.read_csv(ACTUALS, parse_dates=["month"])
    return cfg, df


def growth_at_cutoff(df, cutoff, sector):
    """YoY customer growth and trailing-12m price trend as seen at the cutoff."""
    s = df[df.sector == sector].set_index("month").sort_index()
    cust_now = s.loc[cutoff, "customers"]
    cust_prior = s.loc[cutoff - pd.DateOffset(years=1), "customers"]
    cust_growth = cust_now / cust_prior - 1

    last12 = s.loc[cutoff - pd.DateOffset(months=11):cutoff]
    prior12 = s.loc[cutoff - pd.DateOffset(months=23):cutoff - pd.DateOffset(months=12)]
    # revenue-weighted average price, so a volume-heavy month is not over-counted
    p_now = last12.revenue_usd.sum() / (last12.sales_mwh.sum() * 10)
    p_prior = prior12.revenue_usd.sum() / (prior12.sales_mwh.sum() * 10)
    return cust_growth, p_now / p_prior - 1


def build_budget(df, cfg, year, cutoff, deltas=None):
    d = deltas or {}
    rows = []
    for sector in SECTORS:
        cust_growth, price_trend = growth_at_cutoff(df, cutoff, sector)
        cust_growth += d.get("customer_growth_delta_pct", 0.0) / 100
        price_trend += d.get("price_delta_pct", 0.0) / 100
        s = df[df.sector == sector].set_index("month").sort_index()
        for m in range(1, 13):
            # Base month: the most recent same-calendar-month actual at or before the
            # cutoff. For FY2026 that is always the prior year. For FY2027 the last
            # three months of 2026 are not published yet, so those fall back to 2025
            # and the growth rate is compounded over the extra year.
            candidates = [pd.Timestamp(year=y, month=m, day=1)
                          for y in range(year - 1, year - 4, -1)
                          if pd.Timestamp(year=y, month=m, day=1) in s.index
                          and pd.Timestamp(year=y, month=m, day=1) <= cutoff]
            if not candidates:
                continue
            prior = candidates[0]
            years_out = year - prior.year
            hist = [s.loc[pd.Timestamp(year=y, month=m, day=1), "usage_kwh_per_customer"]
                    for y in range(cutoff.year - 2, cutoff.year + 1)
                    if pd.Timestamp(year=y, month=m, day=1) in s.index
                    and pd.Timestamp(year=y, month=m, day=1) <= cutoff]
            usage = sum(hist) / len(hist)
            usage *= 1 + d.get("usage_per_customer_delta_pct", 0.0) / 100
            customers = s.loc[prior, "customers"] * (1 + cust_growth) ** years_out
            price = s.loc[prior, "price_cents_kwh"] * (1 + price_trend) ** years_out
            sales_mwh = customers * usage / 1000
            rows.append({
                "month": pd.Timestamp(year=year, month=m, day=1),
                "sector": sector,
                "customers": customers,
                "usage_kwh_per_customer": usage,
                "price_cents_kwh": price,
                "sales_mwh": sales_mwh,
                "revenue_usd": customers * usage * price / 100,
                "customer_growth_used": cust_growth,
                "price_trend_used": price_trend,
                "usage_months_averaged": len(hist),
                "base_month": prior,
                "years_compounded": years_out,
            })
    return pd.DataFrame(rows)


def cost_of_energy(sales_mwh, gas_price, cfg, gas_delta_pct=0.0):
    c = cfg["cost_of_energy"]
    gas = gas_price * (1 + gas_delta_pct / 100)
    per_mwh = (gas * c["heat_rate_mmbtu_per_mwh"] * c["gas_share_of_generation"]
               + c["non_gas_cost_usd_per_mwh"])
    return sales_mwh * per_mwh, per_mwh


def sector_variance(bud, act):
    """Customer / usage / price decomposition. The three sum to total variance."""
    j = bud.merge(act, on=["month", "sector"], suffixes=("_b", "_a"))
    j["customer_var"] = (j.customers_a - j.customers_b) * j.usage_kwh_per_customer_b * j.price_cents_kwh_b / 100
    j["usage_var"] = j.customers_a * (j.usage_kwh_per_customer_a - j.usage_kwh_per_customer_b) * j.price_cents_kwh_b / 100
    j["price_var"] = j.customers_a * j.usage_kwh_per_customer_a * (j.price_cents_kwh_a - j.price_cents_kwh_b) / 100
    j["total_var"] = j.revenue_usd_a - j.revenue_usd_b
    j["check"] = j.total_var - (j.customer_var + j.usage_var + j.price_var)
    return j


def company_variance(bud, act):
    """Volume / mix / price decomposition at company level, month by month."""
    out = []
    for m in sorted(set(act.month) & set(bud.month)):
        b = bud[bud.month == m].set_index("sector")
        a = act[act.month == m].set_index("sector")
        vb, va = b.sales_mwh.sum(), a.sales_mwh.sum()
        pb_bar = (b.sales_mwh * b.price_cents_kwh).sum() / vb
        price = (a.sales_mwh * (a.price_cents_kwh - b.price_cents_kwh)).sum() * 10
        volume = (va - vb) * pb_bar * 10
        mix = (va * ((a.sales_mwh / va - b.sales_mwh / vb) * b.price_cents_kwh).sum()) * 10
        total = a.revenue_usd.sum() - b.revenue_usd.sum()
        out.append({"month": m, "budget_revenue_usd": b.revenue_usd.sum(),
                    "actual_revenue_usd": a.revenue_usd.sum(),
                    "total_var_usd": total, "volume_var_usd": volume,
                    "mix_var_usd": mix, "price_var_usd": price,
                    "unexplained_usd": total - (volume + mix + price)})
    return pd.DataFrame(out)


def main() -> int:
    if not ACTUALS.exists():
        print("run src/build_actuals.py first", file=sys.stderr)
        return 1
    cfg, df = load()
    RESULTS.mkdir(exist_ok=True)
    cutoff = pd.Timestamp(cfg["budget_cutoff"])
    by, py = cfg["budget_year"], cfg["plan_year"]

    gas = df.groupby("month")["henry_hub_usd_mmbtu"].first()
    gas_budget = gas.loc[cutoff - pd.DateOffset(months=11):cutoff].mean()

    bud = build_budget(df, cfg, by, cutoff)
    act = df[df.month.dt.year == by][
        ["month", "sector", "customers", "usage_kwh_per_customer",
         "price_cents_kwh", "sales_mwh", "revenue_usd", "henry_hub_usd_mmbtu"]].copy()
    months_actual = sorted(act.month.unique())
    bud_ytd = bud[bud.month.isin(months_actual)]

    sv = sector_variance(bud_ytd, act)
    cv = company_variance(bud_ytd, act)

    # cost of energy and margin, budget vs actual, on the same months
    bud_cost, bud_per_mwh = cost_of_energy(bud_ytd.sales_mwh.sum(), gas_budget, cfg)
    act_gas = act.groupby("month")["henry_hub_usd_mmbtu"].first().mean()
    act_cost, act_per_mwh = cost_of_energy(act.sales_mwh.sum(), act_gas, cfg)

    # FY2027 plan, three scenarios
    plan_rows, plan_summary = [], []
    plan_cutoff = df.month.max()
    for name, d in cfg["scenarios"].items():
        p = build_budget(df, cfg, py, plan_cutoff, d)
        p["scenario"] = name
        cost, per_mwh = cost_of_energy(p.sales_mwh.sum(), gas.loc[
            plan_cutoff - pd.DateOffset(months=11):plan_cutoff].mean(), cfg,
            d.get("gas_price_delta_pct", 0.0))
        plan_rows.append(p)
        plan_summary.append({
            "scenario": name, "revenue_usd": p.revenue_usd.sum(),
            "sales_mwh": p.sales_mwh.sum(),
            "cost_of_energy_usd": cost, "cost_usd_per_mwh": per_mwh,
            "energy_margin_usd": p.revenue_usd.sum() - cost,
            "energy_margin_pct": 100 * (1 - cost / p.revenue_usd.sum()),
            "avg_customers": p.groupby("month").customers.sum().mean(),
        })
    plan = pd.concat(plan_rows, ignore_index=True)
    plan_sum = pd.DataFrame(plan_summary)

    bud.to_csv(RESULTS / "budget_fy2026.csv", index=False)
    sv.to_csv(RESULTS / "variance_by_sector.csv", index=False)
    cv.to_csv(RESULTS / "variance_company.csv", index=False)
    plan.to_csv(RESULTS / "plan_fy2027_monthly.csv", index=False)
    plan_sum.to_csv(RESULTS / "plan_fy2027_summary.csv", index=False)

    tot_b, tot_a = bud_ytd.revenue_usd.sum(), act.revenue_usd.sum()
    drivers = {s: dict(zip(["customer_growth", "price_trend"],
                           [round(x, 5) for x in growth_at_cutoff(df, cutoff, s)]))
               for s in SECTORS}
    metrics = {
        "actuals_window": [str(df.month.min().date()), str(df.month.max().date())],
        "budget_year": by,
        "budget_cutoff": str(cutoff.date()),
        "months_measured": len(months_actual),
        "budget_drivers_at_cutoff": drivers,
        "budget_revenue_usd": round(tot_b, 0),
        "budget_full_year_usd": round(bud.revenue_usd.sum(), 0),
        "actual_revenue_usd": round(tot_a, 0),
        "revenue_variance_usd": round(tot_a - tot_b, 0),
        "revenue_variance_pct": round(100 * (tot_a / tot_b - 1), 2),
        "sector_variance_usd": {s: round(sv[sv.sector == s].total_var.sum(), 0) for s in SECTORS},
        "decomposition_usd": {
            "customer": round(sv.customer_var.sum(), 0),
            "usage": round(sv.usage_var.sum(), 0),
            "price": round(sv.price_var.sum(), 0),
            "residual": round(sv.check.sum(), 2),
        },
        "company_decomposition_usd": {
            "volume": round(cv.volume_var_usd.sum(), 0),
            "mix": round(cv.mix_var_usd.sum(), 0),
            "price": round(cv.price_var_usd.sum(), 0),
            "unexplained": round(cv.unexplained_usd.sum(), 2),
        },
        "worst_month": {
            "month": str(cv.loc[cv.total_var_usd.idxmin(), "month"].date()),
            "variance_usd": round(cv.total_var_usd.min(), 0),
            "variance_pct": round(100 * cv.total_var_usd.min()
                                  / cv.loc[cv.total_var_usd.idxmin(), "budget_revenue_usd"], 2),
        },
        "best_month": {
            "month": str(cv.loc[cv.total_var_usd.idxmax(), "month"].date()),
            "variance_usd": round(cv.total_var_usd.max(), 0),
            "variance_pct": round(100 * cv.total_var_usd.max()
                                  / cv.loc[cv.total_var_usd.idxmax(), "budget_revenue_usd"], 2),
        },
        "months_within_2pct": int((cv.total_var_usd.abs()
                                   / cv.budget_revenue_usd < 0.02).sum()),
        "gas_price_budget_usd_mmbtu": round(gas_budget, 2),
        "gas_price_actual_usd_mmbtu": round(act_gas, 2),
        "cost_of_energy_budget_usd": round(bud_cost, 0),
        "cost_of_energy_actual_usd": round(act_cost, 0),
        "energy_margin_budget_pct": round(100 * (1 - bud_cost / tot_b), 1),
        "energy_margin_actual_pct": round(100 * (1 - act_cost / tot_a), 1),
        "plan_fy2027": {r["scenario"]: {
            "revenue_usd": round(r["revenue_usd"], 0),
            "energy_margin_usd": round(r["energy_margin_usd"], 0),
            "energy_margin_pct": round(r["energy_margin_pct"], 1)}
            for r in plan_summary},
    }
    (RESULTS / "metrics.json").write_text(json.dumps(metrics, indent=2, default=str) + "\n")
    print(json.dumps(metrics, indent=2, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main())
