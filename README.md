# fpna-budget-model

A driver-based budget for Florida's retail electricity market, built in Excel with
live formulas, measured against real published actuals, and run under three
scenarios. The FY2026 budget was built from data available at
2025-11-01 and came in 4.56% over actual
revenue: -$1,311m on
$28.77bn budgeted.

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
  industrial, 2022-01 to 2026-09,
  57 months.
- **Henry Hub natural gas spot price, monthly.** FRED series `MHHNGSP`, originally
  EIA. Used as the fuel-cost driver.

Revenue, volumes, customers and price are published figures, not modelled. The cost
of energy line is modelled, and is flagged as such below.

## Approach

**The budget was built blind.** `config.yaml` sets a cutoff of
2025-11-01. The FY2026 budget may only use data published
on or before that date, so the variance that follows is a real forecast error.

For each sector and each month:

- customers: the same month a year earlier, grown at the year-over-year customer
  growth rate measured at the cutoff
- kWh per customer: the three-year average for that calendar month, which carries
  the seasonal shape without carrying one year's weather
- price: the same month a year earlier, grown at the trailing twelve-month,
  revenue-weighted price trend at the cutoff

Measured at the cutoff, those rates were: residential customers
+2.84% with price
+6.72%, commercial
+0.97% and
+4.09%, industrial
-2.43% and
+3.56%.

**The variance is decomposed two ways, and both are exact.** By sector into customer,
usage and price effects. At company level into volume, mix and price. Both sum to the
total with no plug, which is the point of doing it algebraically rather than by
eyeballing.

**Scenarios** are deltas on the forward plan's drivers, set in `config.yaml` and
switched from one cell in the workbook.

## Findings

**1. The budget missed by $1,311m, and almost all
of it is price.** Through 9 months of FY2026,
actual revenue was $27.46bn against a budget of
$28.77bn, -4.56%. The price effect alone
is -$1,204m, which is 92% of the miss. Volume was close:
the customer effect is -$288m and usage was actually favourable at
$181m.

| sector | customer effect | usage effect | price effect | total |
|---|---|---|---|---|
| residential | -$288m | $48m | -$1,015m | -$1,256m |
| commercial | $49m | $95m | -$188m | -$43m |
| industrial | -$49m | $39m | -$1m | -$12m |
| **total** | **-$288m** | **$181m** | **-$1,204m** | **-$1,311m** |

**2. The error was one assumption, and it is identifiable.** The budget carried
forward a residential price trend of
+6.7%, which was the real trailing
twelve-month trend at the cutoff. Florida residential prices had risen from an
average of 14.22 cents in 2024 to 15.21 in 2025. In 2026 they
averaged 15.30, a rise of 0.6%. The trend was real; assuming it
would repeat was the mistake.

**3. The miss was not uniform, it accelerated.** The first two months were
favourable, $208m between them. From June onward the
budget was over actual in every month, by -$1,155m in
total. September alone is -$433m,
-11.72% of that month's budget. Only
1 of 9 months landed inside plus or
minus 2%.

| month | budget | actual | variance | volume | mix | price |
|---|---|---|---|---|---|---|
| 2026-01 | $2.69bn | $2.74bn | $46m | -$38m | -$16m | $101m |
| 2026-02 | $2.51bn | $2.67bn | $162m | $110m | $25m | $26m |
| 2026-03 | $2.63bn | $2.56bn | -$77m | $0m | -$3m | -$75m |
| 2026-04 | $2.75bn | $2.61bn | -$136m | -$46m | -$9m | -$81m |
| 2026-05 | $3.14bn | $2.99bn | -$151m | -$35m | -$13m | -$104m |
| 2026-06 | $3.53bn | $3.31bn | -$216m | $1m | -$7m | -$210m |
| 2026-07 | $3.86bn | $3.68bn | -$172m | $45m | -$7m | -$210m |
| 2026-08 | $3.97bn | $3.63bn | -$334m | -$44m | -$14m | -$276m |
| 2026-09 | $3.69bn | $3.26bn | -$433m | -$48m | -$7m | -$377m |

**4. Residential is the whole story.** It is -$1,256m of the
-$1,311m total. Commercial is -$43m,
where a favourable $95m usage effect offset most of a
-$188m price effect.

**5. Mix barely moved, which is useful to know.** The company-level split is
-$56m volume, -$51m mix and
-$1,204m price. Sector mix is stable in this market, so a mix variance
is not where to look when revenue moves.

**6. Margin held better than revenue.** Energy margin fell from
73.6% budgeted to 71.9%
actual, a 1.7 point
decline, with gas at $3.54/MMBtu against
$3.42 budgeted.

**7. The FY2027 plan spans
12%
top to bottom.** The scenarios are not a sensitivity table bolted on at the end; they
move the same driver cells the budget uses.

| scenario | revenue | energy margin | margin % | vs base |
|---|---|---|---|---|
| base | $36.56bn | $26.57bn | 72.7% | +0.0% |
| upside | $38.57bn | $29.04bn | 75.3% | +5.5% |
| downside | $34.47bn | $23.42bn | 67.9% | -5.7% |

## Recommendation

1. **Stop extrapolating price trends. Hold price flat unless a rate case is filed.**
   The single assumption that carried last year's price increase forward is
   92% of the miss. A flat-price budget would have been materially
   closer.
2. **Budget customer growth off the most recent quarter, not the year.** Residential
   growth was +2.84% at the cutoff and
   the customer effect still came in at -$288m. The trailing
   year was already stale when the budget was set.
3. **Report the three effects monthly, not the single variance number.** The price
   effect was visible by March. A variance report that only shows the total hides a
   problem that was identifiable six months before year-end.
4. **Reforecast at the half year.** By June the pattern was established and the
   remaining four months of this measured period account for
   -$1,155m of the miss.

## Limitations

- **The business unit is a state, not a company.** EIA-861M publishes Florida totals
  across all utilities. The drivers and the variance maths are exactly what an
  FP&A team would run on a single utility, but these figures are the market.
- **Cost of energy is modelled, revenue is not.** No monthly cost of goods sold is
  published for state retail electricity, so the cost line is built from the Henry
  Hub gas price and three stated assumptions in `config.yaml`: a
  74% gas share of Florida
  generation, a heat rate of
  7.6 MMBtu per MWh, and
  $18 per MWh of non-gas cost.
  Energy margin is revenue less that line only. It is not a gross margin: it carries
  no transmission, distribution, O&M or depreciation.
- **The budget is mechanical.** A real budget has a rate case calendar, a weather
  forecast and a capital plan in it. This one has a rule, which is what makes the
  variance attributable rather than political.
- **Actuals are revised.** EIA marks recent months preliminary; earlier months in the
  same file are final. Reruns will shift the most recent months slightly.
- **A residual of $294,692 appears in the decomposition** on
  $27.46bn of revenue, about 0.001%. Published price is rounded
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
