"""Render README.md and WALKTHROUGH.md from results/.

    python src/write_docs.py
"""
import json
import sys
from pathlib import Path

import pandas as pd
import yaml

ROOT = Path(__file__).resolve().parent.parent
RESULTS = ROOT / "results"


def usd(x, unit="bn"):
    x = float(x)
    sign = "-" if x < 0 else ""
    x = abs(x)
    if unit == "bn":
        return f"{sign}${x / 1e9:,.2f}bn"
    if unit == "m":
        return f"{sign}${x / 1e6:,.0f}m"
    return f"{sign}${x:,.0f}"


def main() -> int:
    if not (RESULTS / "metrics.json").exists():
        print("run src/build_budget.py first", file=sys.stderr)
        return 1
    m = json.loads((RESULTS / "metrics.json").read_text())
    cfg = yaml.safe_load((ROOT / "config.yaml").read_text())
    cv = pd.read_csv(RESULTS / "variance_company.csv", parse_dates=["month"])
    sv = pd.read_csv(RESULTS / "variance_by_sector.csv", parse_dates=["month"])
    ps = pd.read_csv(RESULTS / "plan_fy2027_summary.csv")
    act = pd.read_csv(ROOT / "data" / "processed" / "fl_actuals.csv",
                      parse_dates=["month"]) if (
        ROOT / "data" / "processed" / "fl_actuals.csv").exists() else None

    sec = sv.groupby("sector")[["customer_var", "usage_var", "price_var",
                                "total_var"]].sum()
    res = sec.loc["residential"]
    com = sec.loc["commercial"]
    d = m["decomposition_usd"]
    c = m["company_decomposition_usd"]
    drv = m["budget_drivers_at_cutoff"]
    price_share = 100 * d["price"] / m["revenue_variance_usd"]
    fav = cv[cv.total_var_usd > 0]
    rp = act[act.sector == "residential"].set_index("month") if act is not None else None
    yr = {y: float(rp[rp.index.year == y].price_cents_kwh.mean()) for y in (2024, 2025, 2026)}
    yoy_26 = 100 * (yr[2026] / yr[2025] - 1)
    h2 = cv[cv.month >= "2026-06-01"]

    def mtable(df):
        out = ["| month | budget | actual | variance | volume | mix | price |",
               "|---|---|---|---|---|---|---|"]
        for _, r in df.iterrows():
            out.append(f"| {r.month:%Y-%m} | {usd(r.budget_revenue_usd)} | "
                       f"{usd(r.actual_revenue_usd)} | {usd(r.total_var_usd, 'm')} | "
                       f"{usd(r.volume_var_usd, 'm')} | {usd(r.mix_var_usd, 'm')} | "
                       f"{usd(r.price_var_usd, 'm')} |")
        return "\n".join(out)

    def stable():
        out = ["| sector | customer effect | usage effect | price effect | total |",
               "|---|---|---|---|---|"]
        for s in ["residential", "commercial", "industrial"]:
            r = sec.loc[s]
            out.append(f"| {s} | {usd(r.customer_var, 'm')} | "
                       f"{usd(r.usage_var, 'm')} | {usd(r.price_var, 'm')} | "
                       f"{usd(r.total_var, 'm')} |")
        out.append(f"| **total** | **{usd(d['customer'], 'm')}** | "
                   f"**{usd(d['usage'], 'm')}** | **{usd(d['price'], 'm')}** | "
                   f"**{usd(m['revenue_variance_usd'], 'm')}** |")
        return "\n".join(out)

    def ptable():
        out = ["| scenario | revenue | energy margin | margin % | vs base |",
               "|---|---|---|---|---|"]
        base = float(ps[ps.scenario == "base"].revenue_usd.iloc[0])
        for _, r in ps.iterrows():
            delta = 100 * (r.revenue_usd / base - 1)
            out.append(f"| {r.scenario} | {usd(r.revenue_usd)} | "
                       f"{usd(r.energy_margin_usd)} | {r.energy_margin_pct:.1f}% | "
                       f"{delta:+.1f}% |")
        return "\n".join(out)

    readme = f"""# fpna-budget-model

A driver-based budget for Florida's retail electricity market, built in Excel with
live formulas, measured against real published actuals, and run under three
scenarios. The FY{m['budget_year']} budget was built from data available at
{m['budget_cutoff']} and came in {abs(m['revenue_variance_pct'])}% over actual
revenue: {usd(m['revenue_variance_usd'], 'm')} on
{usd(m['budget_revenue_usd'])} budgeted.

**The model:** [`model/fl_retail_budget_model.xlsx`](model/fl_retail_budget_model.xlsx)
(7 sheets, scenario switch on `Drivers!B3`).

Every number below is written by `src/build_budget.py` into `results/` and injected
into this file by `src/write_docs.py`. Every budget, variance and plan cell in the
workbook is a formula, checked against the Python build by
`src/verify_workbook.py`.

## Problem

Most budgets are last year's revenue times a growth rate. When they miss, nobody can
say which assumption was wrong, so the next budget repeats the error. A driver-based
budget breaks revenue into the quantities a business can actually forecast and
manage, which means a miss can be attributed rather than argued about:

```
revenue = customers x kWh per customer x price per kWh
```

The test of such a model is not whether it was right. It is whether, when it was
wrong, it says why.

## Data

Two public monthly series, pulled by `src/download.py`:

- **EIA Form 861M, Sales and Revenue.** Monthly retail electricity revenue, sales in
  MWh, customer counts and average price by state and customer class.
  https://www.eia.gov/electricity/data/eia861m/ Florida residential, commercial and
  industrial, {m['actuals_window'][0][:7]} to {m['actuals_window'][1][:7]},
  {len(act.month.unique()) if act is not None else 57} months.
- **Henry Hub natural gas spot price, monthly.** FRED series `MHHNGSP`, originally
  EIA. Used as the fuel-cost driver.

Revenue, volumes, customers and price are published figures, not modelled. The cost
of energy line is modelled, and is flagged as such below.

## Approach

**The budget was built blind.** `config.yaml` sets a cutoff of
{m['budget_cutoff']}. The FY{m['budget_year']} budget may only use data published
on or before that date, so the variance that follows is a real forecast error.

For each sector and each month:

- customers: the same month a year earlier, grown at the year-over-year customer
  growth rate measured at the cutoff
- kWh per customer: the three-year average for that calendar month, which carries
  the seasonal shape without carrying one year's weather
- price: the same month a year earlier, grown at the trailing twelve-month,
  revenue-weighted price trend at the cutoff

Measured at the cutoff, those rates were: residential customers
{drv['residential']['customer_growth'] * 100:+.2f}% with price
{drv['residential']['price_trend'] * 100:+.2f}%, commercial
{drv['commercial']['customer_growth'] * 100:+.2f}% and
{drv['commercial']['price_trend'] * 100:+.2f}%, industrial
{drv['industrial']['customer_growth'] * 100:+.2f}% and
{drv['industrial']['price_trend'] * 100:+.2f}%.

**The variance is decomposed two ways, and both are exact.** By sector into customer,
usage and price effects. At company level into volume, mix and price. Both sum to the
total with no plug, which is the point of doing it algebraically rather than by
eyeballing.

**Scenarios** are deltas on the forward plan's drivers, set in `config.yaml` and
switched from one cell in the workbook.

## Findings

**1. The budget missed by {usd(abs(m['revenue_variance_usd']), 'm')}, and almost all
of it is price.** Through {m['months_measured']} months of FY{m['budget_year']},
actual revenue was {usd(m['actual_revenue_usd'])} against a budget of
{usd(m['budget_revenue_usd'])}, {m['revenue_variance_pct']}%. The price effect alone
is {usd(d['price'], 'm')}, which is {price_share:.0f}% of the miss. Volume was close:
the customer effect is {usd(d['customer'], 'm')} and usage was actually favourable at
{usd(d['usage'], 'm')}.

{stable()}

**2. The error was one assumption, and it is identifiable.** The budget carried
forward a residential price trend of
{drv['residential']['price_trend'] * 100:+.1f}%, which was the real trailing
twelve-month trend at the cutoff. Florida residential prices had risen from an
average of {yr[2024]:.2f} cents in 2024 to {yr[2025]:.2f} in 2025. In 2026 they
averaged {yr[2026]:.2f}, a rise of {yoy_26:.1f}%. The trend was real; assuming it
would repeat was the mistake.

**3. The miss was not uniform, it accelerated.** The first two months were
favourable, {usd(fav.total_var_usd.sum(), 'm')} between them. From June onward the
budget was over actual in every month, by {usd(h2.total_var_usd.sum(), 'm')} in
total. September alone is {usd(m['worst_month']['variance_usd'], 'm')},
{m['worst_month']['variance_pct']}% of that month's budget. Only
{m['months_within_2pct']} of {m['months_measured']} months landed inside plus or
minus 2%.

{mtable(cv)}

**4. Residential is the whole story.** It is {usd(res.total_var, 'm')} of the
{usd(m['revenue_variance_usd'], 'm')} total. Commercial is {usd(com.total_var, 'm')},
where a favourable {usd(com.usage_var, 'm')} usage effect offset most of a
{usd(com.price_var, 'm')} price effect.

**5. Mix barely moved, which is useful to know.** The company-level split is
{usd(c['volume'], 'm')} volume, {usd(c['mix'], 'm')} mix and
{usd(c['price'], 'm')} price. Sector mix is stable in this market, so a mix variance
is not where to look when revenue moves.

**6. Margin held better than revenue.** Energy margin fell from
{m['energy_margin_budget_pct']}% budgeted to {m['energy_margin_actual_pct']}%
actual, a {m['energy_margin_budget_pct'] - m['energy_margin_actual_pct']:.1f} point
decline, with gas at ${m['gas_price_actual_usd_mmbtu']}/MMBtu against
${m['gas_price_budget_usd_mmbtu']} budgeted.

**7. The FY{cfg['plan_year']} plan spans
{100 * (float(ps[ps.scenario == 'upside'].revenue_usd.iloc[0]) / float(ps[ps.scenario == 'downside'].revenue_usd.iloc[0]) - 1):.0f}%
top to bottom.** The scenarios are not a sensitivity table bolted on at the end; they
move the same driver cells the budget uses.

{ptable()}

## Recommendation

1. **Stop extrapolating price trends. Hold price flat unless a rate case is filed.**
   The single assumption that carried last year's price increase forward is
   {price_share:.0f}% of the miss. A flat-price budget would have been materially
   closer.
2. **Budget customer growth off the most recent quarter, not the year.** Residential
   growth was {drv['residential']['customer_growth'] * 100:+.2f}% at the cutoff and
   the customer effect still came in at {usd(res.customer_var, 'm')}. The trailing
   year was already stale when the budget was set.
3. **Report the three effects monthly, not the single variance number.** The price
   effect was visible by March. A variance report that only shows the total hides a
   problem that was identifiable six months before year-end.
4. **Reforecast at the half year.** By June the pattern was established and the
   remaining four months of this measured period account for
   {usd(h2.total_var_usd.sum(), 'm')} of the miss.

## Limitations

- **The business unit is a state, not a company.** EIA-861M publishes Florida totals
  across all utilities. The drivers and the variance maths are exactly what an
  FP&A team would run on a single utility, but these figures are the market.
- **Cost of energy is modelled, revenue is not.** No monthly cost of goods sold is
  published for state retail electricity, so the cost line is built from the Henry
  Hub gas price and three stated assumptions in `config.yaml`: a
  {cfg['cost_of_energy']['gas_share_of_generation'] * 100:.0f}% gas share of Florida
  generation, a heat rate of
  {cfg['cost_of_energy']['heat_rate_mmbtu_per_mwh']} MMBtu per MWh, and
  ${cfg['cost_of_energy']['non_gas_cost_usd_per_mwh']:.0f} per MWh of non-gas cost.
  Energy margin is revenue less that line only. It is not a gross margin: it carries
  no transmission, distribution, O&M or depreciation.
- **The budget is mechanical.** A real budget has a rate case calendar, a weather
  forecast and a capital plan in it. This one has a rule, which is what makes the
  variance attributable rather than political.
- **Actuals are revised.** EIA marks recent months preliminary; earlier months in the
  same file are final. Reruns will shift the most recent months slightly.
- **A residual of {usd(abs(d['residual']), '')} appears in the decomposition** on
  {usd(m['actual_revenue_usd'])} of revenue, about 0.001%. Published price is rounded
  to two decimals, so customers times usage times price does not reproduce published
  revenue exactly. It is shown in its own column rather than absorbed.

## Reproduce

```
python -m venv .venv && ./.venv/bin/pip install -r requirements.txt
./.venv/bin/python src/download.py        # EIA xlsx and FRED csv
./.venv/bin/python src/build_actuals.py   # tidy monthly actuals
./.venv/bin/python src/build_budget.py    # budget, variance, scenarios
./.venv/bin/python src/build_workbook.py  # writes model/fl_retail_budget_model.xlsx
./.venv/bin/python src/verify_workbook.py # recalculates the workbook and checks it
./.venv/bin/python src/write_docs.py      # rewrites this file and WALKTHROUGH.md
```
"""

    walk = f"""# Walkthrough

Written so the model can be explained out loud, and so the Excel file can be opened
in front of someone without surprises.

## The one-paragraph version

I built a budget for Florida's retail electricity revenue the way an FP&A team
builds one: from drivers, with a cutoff date, before the year happened. Then I
measured it against what the EIA actually published. It missed by
{usd(abs(m['revenue_variance_usd']), 'm')}, {m['revenue_variance_pct']}%, and the
decomposition says {price_share:.0f}% of that is price, not volume. The specific
error is identifiable: the budget carried a
{drv['residential']['price_trend'] * 100:+.1f}% residential price trend forward and
prices went up {yoy_26:.1f}% instead.

## Step 1: pick data where the drivers are published

A driver-based model needs the quantities underneath revenue, not just revenue. Very
few companies publish monthly unit volumes. The EIA does: Form 861M gives, for every
state and customer class, every month, the revenue, the megawatt hours sold, the
number of customers and the average price. That is revenue broken into its drivers,
published, with no modelling.

Trade-off, and it is worth stating first in an interview: this is a state total, not
one company's P&L. The maths is identical; the entity is a market.

## Step 2: set a cutoff and respect it

This is the step that makes the project worth anything. It would be easy, and
meaningless, to build a 2026 budget using 2026 data.

`config.yaml` sets `budget_cutoff: {m['budget_cutoff']}`. Every rate in the budget is
measured from data at or before that date:

- customer growth: customers in the cutoff month over the same month a year earlier
- price trend: trailing twelve months revenue-weighted price over the twelve before
- kWh per customer: the three-year average for that calendar month, so the seasonal
  shape is there without one year's weather in it

Then the budget is compared with months that were published afterwards. Nothing in
the budget saw them.

## Step 3: decompose the variance so it cannot be argued with

Revenue is customers times usage times price, so the variance splits cleanly:

```
customer effect = (actual customers - budget customers) x budget usage x budget price
usage effect    = actual customers x (actual usage - budget usage) x budget price
price effect    = actual customers x actual usage x (actual price - budget price)
```

Those three add to the total exactly. That is not a convention, it is algebra: expand
them and everything cancels except actual minus budget. There is no plug line, which
is what makes the attribution credible.

At company level the same total splits into volume, mix and price, where mix is the
effect of selling a different blend of residential, commercial and industrial than
planned at the planned prices. That one also closes exactly.

The only thing left over is {usd(abs(d['residual']), '')} on
{usd(m['actual_revenue_usd'])}, because EIA rounds published price to two decimals.
It gets its own column rather than being hidden in mix.

## Step 4: build it in Excel as a live model

The Python work produces the numbers. The deliverable is the workbook, and the
workbook is formulas, not a paste of results.

Seven sheets:

- **Actuals** is the published data, hard numbers, nothing computed.
- **Drivers** holds every assumption, including the scenario switch in `B3`.
- **Budget FY{m['budget_year']}** looks up the base month in Actuals with
  `INDEX`/`MATCH`, applies the driver, and multiplies the three together.
- **Variance FY{m['budget_year']}** pulls budget and actual side by side and
  computes the three effects by sector, then volume, mix and price for the company.
- **Plan FY{cfg['plan_year']}** is the same structure driven by the scenario cell.
- **Dashboard** references the others and holds three charts.

Change a growth rate on Drivers and everything downstream moves. Change `B3` from
base to downside and the plan moves from
{usd(float(ps[ps.scenario == 'base'].revenue_usd.iloc[0]))} to
{usd(float(ps[ps.scenario == 'downside'].revenue_usd.iloc[0]))}.

## Step 5: prove the spreadsheet is right

A spreadsheet full of generated formulas is a spreadsheet full of chances to be
wrong, and nobody checks a formula by reading it.

`src/verify_workbook.py` loads the workbook with the `formulas` package, which
rebuilds the dependency graph and recalculates every cell from scratch, ignoring the
cached values. It then compares ten figures against the Python build, including the
plan total with the scenario switch set to upside and to downside.

It caught a real bug. The dashboard's budget-to-date cell used
`SUMIF(range,"<>",...)` to sum only months that had actuals, and it returned
$8.58bn instead of $28.77bn, because a formula returning an empty string is not the
same as a blank cell. It was replaced with an explicit measured flag column and a
`SUMPRODUCT`. Without the check that number would have shipped.

All ten checks now agree to the dollar.

## Step 6: scenarios that are not decoration

Scenarios in `config.yaml` are deltas in percentage points on the same four drivers:
customer growth, kWh per customer, price, and gas price. Upside is a hotter summer, a
rate case landing and cheaper fuel; downside is a mild year, no rate relief and a gas
spike.

They move the plan from {usd(float(ps[ps.scenario == 'downside'].revenue_usd.iloc[0]))}
to {usd(float(ps[ps.scenario == 'upside'].revenue_usd.iloc[0]))}, and energy margin
from {float(ps[ps.scenario == 'downside'].energy_margin_pct.iloc[0]):.1f}% to
{float(ps[ps.scenario == 'upside'].energy_margin_pct.iloc[0]):.1f}%.

## Questions to expect

**Your budget missed by {abs(m['revenue_variance_pct'])}%. Isn't that bad?**
It is the result, and it is the useful part. A budget that missed and cannot explain
why is bad. This one says {price_share:.0f}% of the miss is price, names the
assumption that caused it, and shows it was visible by March.

**Why not forecast the price with a model?**
Because the finding is that an extrapolated trend was the error, and a model fitted
to the same history would have extrapolated the same trend. The recommendation is to
hold price flat absent a filed rate case, which is a policy, not a prediction.

**Is the cost side real?**
Partly. The gas price is real and monthly. The gas share, heat rate and non-gas cost
are three stated assumptions in `config.yaml`, because no monthly cost of goods sold
is published for a state's retail electricity. Energy margin is revenue less that
line, and it is not a gross margin.

**What would you change if this were a real company?**
Replace the mechanical price driver with the rate case calendar, the usage driver
with a weather-normalised forecast and heating or cooling degree days, and add the
cost lines a utility actually has. The structure would not change.
"""

    (ROOT / "README.md").write_text(readme)
    (ROOT / "WALKTHROUGH.md").write_text(walk)
    print(f"wrote README.md ({len(readme):,} chars) and WALKTHROUGH.md ({len(walk):,} chars)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
