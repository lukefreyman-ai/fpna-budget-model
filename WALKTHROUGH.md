# Walkthrough

Written so the model can be explained out loud, and so the Excel file can be opened
in front of someone without surprises.

## The one-paragraph version

I built a budget for Florida's retail electricity revenue the way an FP&A team
builds one: from drivers, with a cutoff date, before the year happened. Then I
measured it against what the EIA actually published. It missed by
$1,311m, -4.56%, and the
decomposition says 92% of that is price, not volume. The specific
error is identifiable: the budget carried a
+6.7% residential price trend forward and
prices went up 0.6% instead.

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

`config.yaml` sets `budget_cutoff: 2025-11-01`. Every rate in the budget is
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

The only thing left over is $294,692 on
$27.46bn, because EIA rounds published price to two decimals.
It gets its own column rather than being hidden in mix.

## Step 4: build it in Excel as a live model

The Python work produces the numbers. The deliverable is the workbook, and the
workbook is formulas, not a paste of results.

Seven sheets:

- **Actuals** is the published data, hard numbers, nothing computed.
- **Drivers** holds every assumption, including the scenario switch in `B3`.
- **Budget FY2026** looks up the base month in Actuals with
  `INDEX`/`MATCH`, applies the driver, and multiplies the three together.
- **Variance FY2026** pulls budget and actual side by side and
  computes the three effects by sector, then volume, mix and price for the company.
- **Plan FY2027** is the same structure driven by the scenario cell.
- **Dashboard** references the others and holds three charts.

Change a growth rate on Drivers and everything downstream moves. Change `B3` from
base to downside and the plan moves from
$36.56bn to
$34.47bn.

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

They move the plan from $34.47bn
to $38.57bn, and energy margin
from 67.9% to
75.3%.

## Questions to expect

**Your budget missed by 4.56%. Isn't that bad?**
It is the result, and it is the useful part. A budget that missed and cannot explain
why is bad. This one says 92% of the miss is price, names the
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
