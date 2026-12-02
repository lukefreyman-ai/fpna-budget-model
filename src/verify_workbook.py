"""Evaluate the workbook's own formulas and check them against the Python build.

Nothing here reads the cached values Excel stored; the `formulas` package rebuilds
the dependency graph and recalculates every cell, so a broken reference or a wrong
sign shows up as a mismatch. Exits non-zero if any check fails.

    python src/verify_workbook.py
"""
import json
import sys
from pathlib import Path

import formulas

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "model" / "fl_retail_budget_model.xlsx"
METRICS = json.loads((ROOT / "results" / "metrics.json").read_text())
TOL = 0.005   # 0.5 %


def main() -> int:
    if not XLSX.exists():
        print("run src/build_workbook.py first", file=sys.stderr)
        return 1
    xl = formulas.ExcelModel().loads(str(XLSX)).finish()
    sol = xl.calculate()
    book = XLSX.name

    def cell(sheet, ref):
        key = f"'[{book}]{sheet.upper()}'!{ref}"
        v = sol[key].value
        try:
            return float(v[0, 0])
        except (TypeError, IndexError):
            return float(v)

    checks = [
        ("budget revenue YTD", cell("Dashboard", "B6"),
         METRICS["budget_revenue_usd"]),
        ("actual revenue YTD", cell("Dashboard", "B7"),
         METRICS["actual_revenue_usd"]),
        ("total variance", cell("Dashboard", "B8"),
         METRICS["revenue_variance_usd"]),
        ("customer effect", cell("Dashboard", "B10"),
         METRICS["decomposition_usd"]["customer"]),
        ("usage effect", cell("Dashboard", "B11"),
         METRICS["decomposition_usd"]["usage"]),
        ("price effect", cell("Dashboard", "B12"),
         METRICS["decomposition_usd"]["price"]),
        ("plan revenue, base", cell("Dashboard", "B18"),
         METRICS["plan_fy2027"]["base"]["revenue_usd"]),
        ("plan energy margin, base", cell("Dashboard", "B22"),
         METRICS["plan_fy2027"]["base"]["energy_margin_usd"]),
    ]

    # the scenario switch must actually move the plan
    scen_checks = []
    for scenario in ("upside", "downside"):
        s2 = xl.calculate(inputs={f"'[{book}]DRIVERS'!B3": scenario})
        v = s2[f"'[{book}]PLAN FY2027'!I42"].value
        try:
            got = float(v[0, 0])
        except (TypeError, IndexError):
            got = float(v)
        scen_checks.append((f"plan revenue, {scenario}", got,
                            METRICS["plan_fy2027"][scenario]["revenue_usd"]))
    checks += scen_checks

    bad = 0
    print(f"{'check':28s} {'workbook':>18s} {'python':>18s} {'diff':>10s}")
    for name, got, want in checks:
        rel = abs(got - want) / max(abs(want), 1)
        ok = rel <= TOL
        bad += not ok
        print(f"{name:28s} {got:>18,.0f} {want:>18,.0f} {rel:>9.3%} "
              f"{'ok' if ok else 'MISMATCH'}")
    print("\nall checks passed" if not bad else f"\n{bad} check(s) failed")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
