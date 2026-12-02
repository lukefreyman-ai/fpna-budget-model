"""Write model/fl_retail_budget_model.xlsx: a driver-based budget with live Excel
formulas, a three-way variance analysis and a scenario switch.

Only two kinds of cell carry hard numbers: the Actuals sheet (public data) and the
Drivers sheet (rates measured at the budget cutoff, plus the stated assumptions from
config.yaml). Every budget, plan, variance and margin cell is a formula, so changing
a driver or the scenario recalculates the whole model.
"""
import sys
from pathlib import Path

import pandas as pd
import yaml
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "model" / "fl_retail_budget_model.xlsx"
SECTORS = ["residential", "commercial", "industrial"]

INK = "1A1A1A"
RULE = Side(style="thin", color="D4D4D4")
H_FILL = PatternFill("solid", fgColor="1A1A1A")
SUB_FILL = PatternFill("solid", fgColor="F2F2F2")
MONEY = '#,##0'
USD = '$#,##0'
PCT = '0.0%'
NUM1 = '#,##0.0'
NUM2 = '0.00'


def title(ws, text, sub=""):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14, color=INK)
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(size=9, color="666666")


def header(ws, row, labels, start=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=lab)
        c.font = Font(bold=True, color="FFFFFF", size=9)
        c.fill = H_FILL
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")
        c.border = Border(bottom=RULE)


def section(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=10, color=INK)


def widths(ws, spec):
    for letter, w in spec.items():
        ws.column_dimensions[letter].width = w


def build(cfg, actuals, budget, plan, variance_sector, variance_company):
    wb = Workbook()

    # ---------------------------------------------------------------- Read me
    ws = wb.active
    ws.title = "Read me"
    title(ws, "Florida retail electricity - driver-based budget model")
    lines = [
        "",
        "What this is",
        "  A monthly revenue and energy-margin budget for Florida's retail electricity market,",
        "  built from drivers rather than from a growth rate on last year's revenue.",
        "",
        "Sheets",
        "  Actuals          Published monthly data. Customers, kWh per customer, price, revenue,",
        "                   natural gas price. Hard numbers, nothing computed.",
        "  Drivers          Every assumption in the model. The scenario switch is cell B3.",
        "  Budget FY2026    The FY2026 budget, built only from data available at the cutoff.",
        "  Variance FY2026  Budget against actual, split into customer, usage and price effects",
        "                   by sector, and into volume, mix and price effects for the company.",
        "  Plan FY2027      The forward plan. Recalculates when Drivers!B3 changes.",
        "  Dashboard        The summary and the charts.",
        "",
        "How revenue is built",
        "  revenue = customers x kWh per customer x price per kWh",
        "  Each of those three has its own driver, so a miss can be traced to the one that moved.",
        "",
        "Sources",
        "  EIA Form 861M, Sales and Revenue: https://www.eia.gov/electricity/data/eia861m/",
        "  Henry Hub natural gas spot price, monthly: FRED series MHHNGSP",
        "",
        "Rebuild",
        "  python src/download.py && python src/build_actuals.py && python src/build_budget.py",
        "  && python src/build_workbook.py",
    ]
    for i, line in enumerate(lines, start=3):
        ws.cell(row=i, column=1, value=line).font = Font(
            size=10, bold=line.strip() in {"What this is", "Sheets", "How revenue is built",
                                           "Sources", "Rebuild"})
    widths(ws, {"A": 100})

    # ---------------------------------------------------------------- Actuals
    wa = wb.create_sheet("Actuals")
    title(wa, "Monthly actuals - Florida retail electricity",
          "Source: EIA Form 861M Sales and Revenue; Henry Hub from FRED MHHNGSP. "
          "Values as published, converted from thousand dollars to dollars.")
    A_HDR = 4
    header(wa, A_HDR, ["key", "month", "sector", "customers", "kWh per customer",
                       "price cents/kWh", "sales MWh", "revenue USD",
                       "Henry Hub USD/MMBtu"])
    a = actuals.sort_values(["month", "sector"]).reset_index(drop=True)
    for i, r in a.iterrows():
        row = A_HDR + 1 + i
        wa.cell(row=row, column=1, value=f"{r.month:%Y-%m}|{r.sector}")
        wa.cell(row=row, column=2, value=r.month.date()).number_format = 'yyyy-mm'
        wa.cell(row=row, column=3, value=r.sector)
        wa.cell(row=row, column=4, value=float(r.customers)).number_format = MONEY
        wa.cell(row=row, column=5, value=float(r.usage_kwh_per_customer)).number_format = NUM1
        wa.cell(row=row, column=6, value=float(r.price_cents_kwh)).number_format = NUM2
        wa.cell(row=row, column=7, value=float(r.sales_mwh)).number_format = MONEY
        wa.cell(row=row, column=8, value=float(r.revenue_usd)).number_format = USD
        wa.cell(row=row, column=9, value=(None if pd.isna(r.henry_hub_usd_mmbtu)
                                          else float(r.henry_hub_usd_mmbtu))).number_format = NUM2
    A_FIRST, A_LAST = A_HDR + 1, A_HDR + len(a)
    wa.freeze_panes = f"A{A_HDR + 1}"
    widths(wa, {"A": 26, "B": 10, "C": 14, "D": 14, "E": 16, "F": 14, "G": 14,
                "H": 18, "I": 18})

    AK = f"Actuals!$A${A_FIRST}:$A${A_LAST}"
    ACUST = f"Actuals!$D${A_FIRST}:$D${A_LAST}"
    AUSE = f"Actuals!$E${A_FIRST}:$E${A_LAST}"
    APR = f"Actuals!$F${A_FIRST}:$F${A_LAST}"
    AMWH = f"Actuals!$G${A_FIRST}:$G${A_LAST}"
    AREV = f"Actuals!$H${A_FIRST}:$H${A_LAST}"

    # ---------------------------------------------------------------- Drivers
    wd = wb.create_sheet("Drivers")
    title(wd, "Drivers and assumptions",
          "Growth and price-trend rates are measured from the Actuals sheet by "
          "src/build_budget.py. Scenario deltas come from config.yaml.")
    wd["A3"] = "Scenario"
    wd["A3"].font = Font(bold=True, size=11)
    wd["B3"] = "base"
    wd["B3"].font = Font(bold=True, size=11, color="FFFFFF")
    wd["B3"].fill = PatternFill("solid", fgColor="1A1A1A")
    wd["B3"].alignment = Alignment(horizontal="center")
    dv = DataValidation(type="list", formula1='"base,upside,downside"', allow_blank=False)
    wd.add_data_validation(dv)
    dv.add(wd["B3"])
    wd["C3"] = "<- pick one; Plan FY2027 and the dashboard recalculate"
    wd["C3"].font = Font(size=9, color="666666")

    b = budget.drop_duplicates("sector").set_index("sector")
    p = plan[plan.scenario == "base"].drop_duplicates("sector").set_index("sector")

    section(wd, 5, f"FY2026 budget drivers, measured at the {cfg['budget_cutoff'][:7]} cutoff")
    header(wd, 6, ["sector", "customer growth", "price trend"])
    for i, s in enumerate(SECTORS):
        r = 7 + i
        wd.cell(row=r, column=1, value=s)
        wd.cell(row=r, column=2, value=float(b.loc[s, "customer_growth_used"])).number_format = PCT
        wd.cell(row=r, column=3, value=float(b.loc[s, "price_trend_used"])).number_format = PCT

    section(wd, 11, "FY2027 plan drivers, measured at the latest actual month")
    header(wd, 12, ["sector", "customer growth", "price trend"])
    for i, s in enumerate(SECTORS):
        r = 13 + i
        wd.cell(row=r, column=1, value=s)
        wd.cell(row=r, column=2, value=float(p.loc[s, "customer_growth_used"])).number_format = PCT
        wd.cell(row=r, column=3, value=float(p.loc[s, "price_trend_used"])).number_format = PCT

    section(wd, 17, "Scenario deltas, percentage points, applied to the FY2027 plan")
    header(wd, 18, ["driver", "base", "upside", "downside"])
    dr_keys = ["customer_growth_delta_pct", "usage_per_customer_delta_pct",
               "price_delta_pct", "gas_price_delta_pct"]
    dr_names = ["customer growth", "kWh per customer", "price", "natural gas price"]
    for i, (k, nm) in enumerate(zip(dr_keys, dr_names)):
        r = 19 + i
        wd.cell(row=r, column=1, value=nm)
        for j, sc in enumerate(["base", "upside", "downside"]):
            wd.cell(row=r, column=2 + j,
                    value=float(cfg["scenarios"][sc][k])).number_format = NUM1

    section(wd, 24, "Selected scenario")
    header(wd, 25, ["driver", "selected delta"])
    for i, nm in enumerate(dr_names):
        r = 26 + i
        wd.cell(row=r, column=1, value=nm)
        wd.cell(row=r, column=2,
                value=f"=INDEX($B${19 + i}:$D${19 + i},MATCH($B$3,$B$18:$D$18,0))"
                ).number_format = NUM1
    SEL = {nm: f"Drivers!$B${26 + i}" for i, nm in enumerate(dr_names)}

    def usage_block(first_row, label, frame):
        section(wd, first_row - 1, label)
        header(wd, first_row, ["sector"] + [f"{m:02d}" for m in range(1, 13)])
        piv = (frame.assign(m=frame.month.dt.month)
               .pivot_table(index="sector", columns="m",
                            values="usage_kwh_per_customer", aggfunc="mean"))
        for i, s in enumerate(SECTORS):
            r = first_row + 1 + i
            wd.cell(row=r, column=1, value=s)
            for m in range(1, 13):
                v = piv.loc[s, m] if m in piv.columns else None
                wd.cell(row=r, column=1 + m,
                        value=None if v is None else float(v)).number_format = NUM1
        return first_row + 1

    U26 = usage_block(31, "Normal kWh per customer by calendar month - FY2026 budget "
                          "(three-year average at the cutoff)", budget)
    U27 = usage_block(37, "Normal kWh per customer by calendar month - FY2027 plan "
                          "(three-year average at the latest actual month)",
                      plan[plan.scenario == "base"].assign(
                          usage_kwh_per_customer=lambda d: d.usage_kwh_per_customer
                          / (1 + cfg["scenarios"]["base"]["usage_per_customer_delta_pct"] / 100)))

    ce = cfg["cost_of_energy"]
    section(wd, 43, "Cost of energy")
    rows = [
        ("natural gas share of Florida generation", ce["gas_share_of_generation"], PCT),
        ("heat rate, MMBtu per MWh", ce["heat_rate_mmbtu_per_mwh"], NUM1),
        ("non-gas cost, USD per MWh", ce["non_gas_cost_usd_per_mwh"], NUM1),
        ("budget gas price, USD/MMBtu (12-month average to cutoff)", None, NUM2),
        ("plan gas price, USD/MMBtu (12-month average to latest actual)", None, NUM2),
    ]
    gas = actuals.groupby("month")["henry_hub_usd_mmbtu"].first()
    cutoff = pd.Timestamp(cfg["budget_cutoff"])
    latest = actuals.month.max()
    rows[3] = (rows[3][0], float(gas.loc[cutoff - pd.DateOffset(months=11):cutoff].mean()), NUM2)
    rows[4] = (rows[4][0], float(gas.loc[latest - pd.DateOffset(months=11):latest].mean()), NUM2)
    for i, (lab, val, fmt) in enumerate(rows):
        r = 44 + i
        wd.cell(row=r, column=1, value=lab).font = Font(size=10)
        wd.cell(row=r, column=2, value=val).number_format = fmt
    wd.cell(row=49, column=1, value="plan gas price after scenario delta").font = Font(size=10)
    wd.cell(row=49, column=2, value=f"=$B$48*(1+{SEL['natural gas price']}/100)"
            ).number_format = NUM2
    wd.cell(row=50, column=1, value="budget cost of energy, USD per MWh").font = Font(size=10)
    wd.cell(row=50, column=2, value="=$B$47*$B$45*$B$44+$B$46").number_format = NUM1
    wd.cell(row=51, column=1, value="plan cost of energy, USD per MWh").font = Font(size=10)
    wd.cell(row=51, column=2, value="=$B$49*$B$45*$B$44+$B$46").number_format = NUM1
    widths(wd, {"A": 58, "B": 16, "C": 16, "D": 16, **{col(i): 9 for i in range(5, 14)}})

    D_CUST26, D_PRICE26 = "Drivers!$B$7:$B$9", "Drivers!$C$7:$C$9"
    D_CUST27, D_PRICE27 = "Drivers!$B$13:$B$15", "Drivers!$C$13:$C$15"
    D_SEC = "Drivers!$A$7:$A$9"
    D_SEC27 = "Drivers!$A$13:$A$15"
    U26R = f"Drivers!$B${U26}:$M${U26 + 2}"
    U27R = f"Drivers!$B${U27}:$M${U27 + 2}"
    U26S = f"Drivers!$A${U26}:$A${U26 + 2}"
    U27S = f"Drivers!$A${U27}:$A${U27 + 2}"

    # ------------------------------------------------------------ Budget FY2026
    wbud = wb.create_sheet("Budget FY2026")
    title(wbud, f"FY{cfg['budget_year']} budget",
          "Every cell below is a formula. The base month in column C is the same "
          "calendar month of the prior year, chosen by src/build_budget.py.")
    header(wbud, 4, ["month", "sector", "base month", "customers", "kWh per customer",
                     "price cents/kWh", "sales MWh", "revenue USD"])
    bud = budget.sort_values(["month", "sector"]).reset_index(drop=True)
    B_FIRST = 5
    for i, r in bud.iterrows():
        row = B_FIRST + i
        wbud.cell(row=row, column=1, value=r.month.date()).number_format = 'yyyy-mm'
        wbud.cell(row=row, column=2, value=r.sector)
        wbud.cell(row=row, column=3, value=f"{r.base_month:%Y-%m}|{r.sector}")
        wbud.cell(row=row, column=4,
                  value=f"=INDEX({ACUST},MATCH($C{row},{AK},0))"
                        f"*(1+INDEX({D_CUST26},MATCH($B{row},{D_SEC},0)))^{int(r.years_compounded)}"
                  ).number_format = MONEY
        wbud.cell(row=row, column=5,
                  value=f"=INDEX({U26R},MATCH($B{row},{U26S},0),MONTH($A{row}))"
                  ).number_format = NUM1
        wbud.cell(row=row, column=6,
                  value=f"=INDEX({APR},MATCH($C{row},{AK},0))"
                        f"*(1+INDEX({D_PRICE26},MATCH($B{row},{D_SEC},0)))^{int(r.years_compounded)}"
                  ).number_format = NUM2
        wbud.cell(row=row, column=7, value=f"=D{row}*E{row}/1000").number_format = MONEY
        wbud.cell(row=row, column=8, value=f"=D{row}*E{row}*F{row}/100").number_format = USD
    B_LAST = B_FIRST + len(bud) - 1
    tr = B_LAST + 2
    wbud.cell(row=tr, column=1, value="FY total").font = Font(bold=True)
    for c in (7, 8):
        cell = wbud.cell(row=tr, column=c,
                         value=f"=SUM({col(c)}{B_FIRST}:{col(c)}{B_LAST})")
        cell.font = Font(bold=True)
        cell.number_format = MONEY if c == 7 else USD
        cell.fill = SUB_FILL
    wbud.freeze_panes = "A5"
    widths(wbud, {"A": 10, "B": 14, "C": 24, "D": 14, "E": 16, "F": 14, "G": 14, "H": 18})

    # ---------------------------------------------------------- Variance FY2026
    wv = wb.create_sheet("Variance FY2026")
    title(wv, f"FY{cfg['budget_year']} budget against actual",
          "Customer, usage and price effects sum to the total variance by "
          "construction. The company block splits the same total into volume, mix "
          "and price.")
    header(wv, 4, ["month", "sector", "key", "budget customers", "actual customers",
                   "budget kWh/cust", "actual kWh/cust", "budget price",
                   "actual price", "budget revenue", "actual revenue",
                   "total variance", "customer effect", "usage effect",
                   "price effect", "unexplained"])
    V_FIRST = 5
    for i, r in bud.iterrows():
        row = V_FIRST + i
        brow = B_FIRST + i
        wv.cell(row=row, column=1, value=r.month.date()).number_format = 'yyyy-mm'
        wv.cell(row=row, column=2, value=r.sector)
        wv.cell(row=row, column=3,
                value=f'=YEAR($A{row})&"-"&TEXT(MONTH($A{row}),"00")&"|"&$B{row}')
        wv.cell(row=row, column=4, value=f"='Budget FY2026'!D{brow}").number_format = MONEY
        wv.cell(row=row, column=5,
                value=f'=IFERROR(INDEX({ACUST},MATCH($C{row},{AK},0)),"")').number_format = MONEY
        wv.cell(row=row, column=6, value=f"='Budget FY2026'!E{brow}").number_format = NUM1
        wv.cell(row=row, column=7,
                value=f'=IFERROR(INDEX({AUSE},MATCH($C{row},{AK},0)),"")').number_format = NUM1
        wv.cell(row=row, column=8, value=f"='Budget FY2026'!F{brow}").number_format = NUM2
        wv.cell(row=row, column=9,
                value=f'=IFERROR(INDEX({APR},MATCH($C{row},{AK},0)),"")').number_format = NUM2
        wv.cell(row=row, column=10, value=f"='Budget FY2026'!H{brow}").number_format = USD
        wv.cell(row=row, column=11,
                value=f'=IFERROR(INDEX({AREV},MATCH($C{row},{AK},0)),"")').number_format = USD
        g = f'IF($E{row}="","",'
        wv.cell(row=row, column=12, value=f'={g}$K{row}-$J{row})').number_format = USD
        wv.cell(row=row, column=13,
                value=f'={g}($E{row}-$D{row})*$F{row}*$H{row}/100)').number_format = USD
        wv.cell(row=row, column=14,
                value=f'={g}$E{row}*($G{row}-$F{row})*$H{row}/100)').number_format = USD
        wv.cell(row=row, column=15,
                value=f'={g}$E{row}*$G{row}*($I{row}-$H{row})/100)').number_format = USD
        wv.cell(row=row, column=16,
                value=f'={g}$L{row}-$M{row}-$N{row}-$O{row})').number_format = USD
    V_LAST = V_FIRST + len(bud) - 1
    tr = V_LAST + 2
    wv.cell(row=tr, column=1, value="YTD total").font = Font(bold=True)
    for c in range(10, 17):
        cell = wv.cell(row=tr, column=c,
                       value=f"=SUM({col(c)}{V_FIRST}:{col(c)}{V_LAST})")
        cell.font = Font(bold=True)
        cell.number_format = USD
        cell.fill = SUB_FILL

    # company block: one row per month, three sector rows each
    CO_TITLE = tr + 3
    section(wv, CO_TITLE, "Company level: volume, mix and price")
    header(wv, CO_TITLE + 1, ["month", "budget revenue", "actual revenue",
                              "total variance", "volume effect", "mix effect",
                              "price effect", "unexplained", "budget MWh",
                              "actual MWh", "budget avg price", "measured"])
    CO_FIRST = CO_TITLE + 2
    months = sorted(bud.month.unique())
    for i, mth in enumerate(months):
        row = CO_FIRST + i
        s0 = V_FIRST + i * 3
        s1 = s0 + 2
        has = f'IF(COUNT($E{s0}:$E{s1})=0,"",'
        wv.cell(row=row, column=1, value=pd.Timestamp(mth).date()).number_format = 'yyyy-mm'
        wv.cell(row=row, column=2, value=f"=SUM($J{s0}:$J{s1})").number_format = USD
        wv.cell(row=row, column=3, value=f'={has}SUM($K{s0}:$K{s1}))').number_format = USD
        wv.cell(row=row, column=4, value=f'={has}$C{row}-$B{row})').number_format = USD
        wv.cell(row=row, column=9,
                value=f"=SUMPRODUCT($D{s0}:$D{s1},$F{s0}:$F{s1})/1000").number_format = MONEY
        wv.cell(row=row, column=10,
                value=f'={has}SUMPRODUCT($E{s0}:$E{s1},$G{s0}:$G{s1})/1000)'
                ).number_format = MONEY
        wv.cell(row=row, column=11,
                value=f"=SUMPRODUCT($D{s0}:$D{s1},$F{s0}:$F{s1},$H{s0}:$H{s1})"
                      f"/SUMPRODUCT($D{s0}:$D{s1},$F{s0}:$F{s1})").number_format = NUM2
        wv.cell(row=row, column=5,
                value=f'={has}($J{row}-$I{row})*$K{row}*10)').number_format = USD
        wv.cell(row=row, column=6,
                value=f'={has}$J{row}*10*SUMPRODUCT(($E{s0}:$E{s1}*$G{s0}:$G{s1}/1000/$J{row}'
                      f'-$D{s0}:$D{s1}*$F{s0}:$F{s1}/1000/$I{row}),$H{s0}:$H{s1}))'
                ).number_format = USD
        wv.cell(row=row, column=7,
                value=f'={has}SUMPRODUCT($E{s0}:$E{s1}*$G{s0}:$G{s1}/1000,'
                      f'($I{s0}:$I{s1}-$H{s0}:$H{s1}))*10)').number_format = USD
        wv.cell(row=row, column=8,
                value=f'={has}$D{row}-$E{row}-$F{row}-$G{row})').number_format = USD
        wv.cell(row=row, column=12, value=f"=IF(ISNUMBER($C{row}),1,0)")
    CO_LAST = CO_FIRST + len(months) - 1
    tr2 = CO_LAST + 2
    wv.cell(row=tr2, column=1, value="YTD total").font = Font(bold=True)
    for c in list(range(2, 11)) + [12]:
        cell = wv.cell(row=tr2, column=c,
                       value=f"=SUM({col(c)}{CO_FIRST}:{col(c)}{CO_LAST})")
        cell.font = Font(bold=True)
        cell.number_format = USD if c <= 8 else MONEY
        cell.fill = SUB_FILL
    wv.freeze_panes = "A5"
    widths(wv, {"A": 10, "B": 14, "C": 24, **{col(i): 15 for i in range(4, 17)}})
    wv.cell(row=CO_TITLE + 1, column=12).font = Font(bold=True, color="FFFFFF", size=9)

    # ------------------------------------------------------------- Plan FY2027
    wp = wb.create_sheet("Plan FY2027")
    title(wp, f"FY{cfg['plan_year']} plan",
          "Driven by Drivers!B3. The base month is the latest published same "
          "calendar month; the growth rate compounds when that is two years back.")
    header(wp, 4, ["month", "sector", "base month", "years compounded", "customers",
                   "kWh per customer", "price cents/kWh", "sales MWh", "revenue USD"])
    pl = (plan[plan.scenario == "base"].sort_values(["month", "sector"])
          .reset_index(drop=True))
    P_FIRST = 5
    for i, r in pl.iterrows():
        row = P_FIRST + i
        y = int(r.years_compounded)
        wp.cell(row=row, column=1, value=r.month.date()).number_format = 'yyyy-mm'
        wp.cell(row=row, column=2, value=r.sector)
        wp.cell(row=row, column=3, value=f"{r.base_month:%Y-%m}|{r.sector}")
        wp.cell(row=row, column=4, value=y)
        wp.cell(row=row, column=5,
                value=f"=INDEX({ACUST},MATCH($C{row},{AK},0))*(1+INDEX({D_CUST27},"
                      f"MATCH($B{row},{D_SEC27},0))+{SEL['customer growth']}/100)^$D{row}"
                ).number_format = MONEY
        wp.cell(row=row, column=6,
                value=f"=INDEX({U27R},MATCH($B{row},{U27S},0),MONTH($A{row}))"
                      f"*(1+{SEL['kWh per customer']}/100)").number_format = NUM1
        wp.cell(row=row, column=7,
                value=f"=INDEX({APR},MATCH($C{row},{AK},0))*(1+INDEX({D_PRICE27},"
                      f"MATCH($B{row},{D_SEC27},0))+{SEL['price']}/100)^$D{row}"
                ).number_format = NUM2
        wp.cell(row=row, column=8, value=f"=E{row}*F{row}/1000").number_format = MONEY
        wp.cell(row=row, column=9, value=f"=E{row}*F{row}*G{row}/100").number_format = USD
    P_LAST = P_FIRST + len(pl) - 1
    tr = P_LAST + 2
    wp.cell(row=tr, column=1, value="FY total").font = Font(bold=True)
    for c in (8, 9):
        cell = wp.cell(row=tr, column=c, value=f"=SUM({col(c)}{P_FIRST}:{col(c)}{P_LAST})")
        cell.font = Font(bold=True)
        cell.number_format = MONEY if c == 8 else USD
        cell.fill = SUB_FILL

    sm = tr + 3
    section(wp, sm, "Plan summary for the selected scenario")
    labels = [("revenue USD", f"=$I${tr}", USD),
              ("sales MWh", f"=$H${tr}", MONEY),
              ("cost of energy USD per MWh", "=Drivers!$B$51", NUM1),
              ("cost of energy USD", f"=$H${tr}*Drivers!$B$51", USD),
              ("energy margin USD", f"=$I${tr}-$H${tr}*Drivers!$B$51", USD),
              ("energy margin %", f"=1-($H${tr}*Drivers!$B$51)/$I${tr}", PCT)]
    for i, (lab, formula, fmt) in enumerate(labels):
        r = sm + 1 + i
        wp.cell(row=r, column=1, value=lab).font = Font(size=10)
        wp.cell(row=r, column=2, value=formula).number_format = fmt
    P_SUM = sm + 1
    wp.freeze_panes = "A5"
    widths(wp, {"A": 10, "B": 14, "C": 24, "D": 16, "E": 14, "F": 16, "G": 14,
                "H": 14, "I": 18})

    # -------------------------------------------------------------- Dashboard
    wk = wb.create_sheet("Dashboard")
    title(wk, "Dashboard", "Every figure is a reference to another sheet. "
                           "Change Drivers!B3 and the plan block moves.")
    section(wk, 4, f"FY{cfg['budget_year']} year to date, budget against actual")
    kpis = [
        ("months measured", f"=SUM('Variance FY2026'!$L${CO_FIRST}:$L${CO_LAST})",
         '#,##0'),
        ("budget revenue", f"=SUMPRODUCT('Variance FY2026'!$L${CO_FIRST}:$L${CO_LAST},"
                           f"'Variance FY2026'!$B${CO_FIRST}:$B${CO_LAST})", USD),
        ("actual revenue", f"=SUM('Variance FY2026'!$C${CO_FIRST}:$C${CO_LAST})", USD),
        ("total variance", f"=SUM('Variance FY2026'!$D${CO_FIRST}:$D${CO_LAST})", USD),
        ("variance %", f"=SUM('Variance FY2026'!$D${CO_FIRST}:$D${CO_LAST})"
                       f"/SUMPRODUCT('Variance FY2026'!$L${CO_FIRST}:$L${CO_LAST},"
                       f"'Variance FY2026'!$B${CO_FIRST}:$B${CO_LAST})", PCT),
        ("customer effect", f"='Variance FY2026'!$M${V_LAST + 2}", USD),
        ("usage effect", f"='Variance FY2026'!$N${V_LAST + 2}", USD),
        ("price effect", f"='Variance FY2026'!$O${V_LAST + 2}", USD),
        ("price share of the miss", f"='Variance FY2026'!$O${V_LAST + 2}"
                                    f"/'Variance FY2026'!$L${V_LAST + 2}", PCT),
    ]
    for i, (lab, formula, fmt) in enumerate(kpis):
        r = 5 + i
        wk.cell(row=r, column=1, value=lab).font = Font(size=10)
        wk.cell(row=r, column=2, value=formula).number_format = fmt
    section(wk, 16, f"FY{cfg['plan_year']} plan, selected scenario")
    wk.cell(row=17, column=1, value="scenario").font = Font(size=10)
    wk.cell(row=17, column=2, value="=Drivers!$B$3").font = Font(bold=True)
    for i, (lab, _, fmt) in enumerate(labels):
        r = 18 + i
        wk.cell(row=r, column=1, value=lab).font = Font(size=10)
        wk.cell(row=r, column=2, value=f"='Plan FY2027'!$B${P_SUM + i}").number_format = fmt
    widths(wk, {"A": 32, "B": 20})

    ch = LineChart()
    ch.title = "FY2026 revenue: budget against actual"
    ch.height, ch.width = 8, 18
    data = Reference(wv, min_col=2, max_col=3, min_row=CO_TITLE + 1, max_row=CO_LAST)
    cats = Reference(wv, min_col=1, min_row=CO_FIRST, max_row=CO_LAST)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    wk.add_chart(ch, "D4")

    ch2 = BarChart()
    ch2.title = "Where the FY2026 variance came from"
    ch2.height, ch2.width = 8, 18
    d2 = Reference(wv, min_col=13, max_col=15, min_row=4, max_row=V_LAST + 2)
    ch2.add_data(d2, titles_from_data=True, from_rows=False)
    wk.add_chart(ch2, "D22")

    ch3 = LineChart()
    ch3.title = "FY2027 plan revenue by month, selected scenario"
    ch3.height, ch3.width = 8, 18
    d3 = Reference(wp, min_col=9, min_row=4, max_row=P_LAST)
    c3 = Reference(wp, min_col=1, min_row=P_FIRST, max_row=P_LAST)
    ch3.add_data(d3, titles_from_data=True)
    ch3.set_categories(c3)
    wk.add_chart(ch3, "D40")

    return wb


def main() -> int:
    cfg = yaml.safe_load((ROOT / "config.yaml").read_text())
    res = ROOT / "results"
    need = ["budget_fy2026.csv", "variance_by_sector.csv", "variance_company.csv",
            "plan_fy2027_monthly.csv"]
    if not all((res / n).exists() for n in need):
        print("run src/build_budget.py first", file=sys.stderr)
        return 1
    actuals = pd.read_csv(ROOT / "data" / "processed" / "fl_actuals.csv",
                          parse_dates=["month"])
    budget = pd.read_csv(res / "budget_fy2026.csv", parse_dates=["month", "base_month"])
    plan = pd.read_csv(res / "plan_fy2027_monthly.csv", parse_dates=["month", "base_month"])
    vs = pd.read_csv(res / "variance_by_sector.csv", parse_dates=["month"])
    vc = pd.read_csv(res / "variance_company.csv", parse_dates=["month"])
    wb = build(cfg, actuals, budget, plan, vs, vc)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"wrote {OUT.relative_to(ROOT)}  sheets: {', '.join(wb.sheetnames)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
