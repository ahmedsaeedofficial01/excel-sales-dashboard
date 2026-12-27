"""Validate the Excel Sales Dashboard workbook against its documented claims.

Checks that the workbook opens, the expected sheets exist, the Data sheet
holds 1,316 fictional orders, revenue and profit recomputed from the raw
units/price/cost columns match the documented totals, live formulas are
present, and two genuine native PivotTable parts are embedded.

Usage:  python3 scripts/validate_workbook.py [path-to-workbook]
Requires openpyxl. Exits non-zero if any check fails.
"""

import sys
import zipfile
from pathlib import Path

import openpyxl

EXPECTED_SHEETS = ["README", "Dashboard", "Data", "Analysis", "PivotTables", "Insights"]
EXPECTED_ORDERS = 1316
EXPECTED_REVENUE = 38_483_254
EXPECTED_PROFIT = 14_774_221


def main() -> int:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent / "excel-sales-dashboard.xlsx"
    failures = []

    def check(label, ok, detail=""):
        print(f"{'PASS' if ok else 'FAIL'}  {label}" + (f" — {detail}" if detail else ""))
        if not ok:
            failures.append(label)

    # 1. Workbook opens and sheets are as documented.
    try:
        wb = openpyxl.load_workbook(path)
        check("Workbook opens", True, str(path))
    except Exception as error:  # noqa: BLE001 - report any open failure
        check("Workbook opens", False, str(error))
        return 1
    check("Sheet names", wb.sheetnames == EXPECTED_SHEETS, ", ".join(wb.sheetnames))

    # 2. Order count and recomputed totals from raw columns
    #    (H units, I unit price, J unit cost; K/L/M are formulas).
    data = wb["Data"]
    orders = revenue = profit = 0
    for row in data.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            continue
        orders += 1
        units, price, cost = row[7], row[8], row[9]
        revenue += units * price
        profit += units * (price - cost)
    check("Order count", orders == EXPECTED_ORDERS, f"{orders} orders")
    check("Revenue total (PKR)", revenue == EXPECTED_REVENUE, f"{revenue:,}")
    check("Profit total (PKR)", profit == EXPECTED_PROFIT, f"{profit:,}")
    margin = profit / revenue * 100 if revenue else 0
    check("Profit margin", round(margin, 1) == 38.4, f"{margin:.1f}%")

    # 3. Live formulas present where documented.
    formula_counts = {
        name: sum(
            1
            for row in wb[name].iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        )
        for name in wb.sheetnames
    }
    check("Data formulas", formula_counts["Data"] >= EXPECTED_ORDERS * 4, f"{formula_counts['Data']} formulas")
    check("Dashboard formulas", formula_counts["Dashboard"] > 0, f"{formula_counts['Dashboard']} formulas")
    check("Analysis formulas", formula_counts["Analysis"] > 0, f"{formula_counts['Analysis']} formulas")

    # 4. Genuine native PivotTable parts embedded in the package.
    with zipfile.ZipFile(path) as package:
        names = package.namelist()
    pivot_tables = [n for n in names if n.startswith("xl/pivotTables/pivotTable")]
    pivot_caches = [n for n in names if n.startswith("xl/pivotCache/pivotCacheDefinition")]
    check("Native PivotTables", len(pivot_tables) == 2, f"{len(pivot_tables)} pivotTable parts")
    check("Pivot cache", len(pivot_caches) == 1, f"{len(pivot_caches)} pivotCache definition")

    print()
    if failures:
        print(f"Validation FAILED: {len(failures)} check(s) failed.")
        return 1
    print("Validation passed: workbook matches its documented claims (fictional data).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
