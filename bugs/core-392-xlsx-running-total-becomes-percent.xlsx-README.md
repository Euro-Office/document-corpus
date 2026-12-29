# Running total in a pivot table becomes a percentage in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/392

New members of a club. The pivot table on the sheet "Summary" shows the new members per month and, in the column "New since January", the running total.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at the second `dataField` in the pivot table part below `xl/pivotTables`

- Expected: `showDataAs="runTotal"`
- Actual: `showDataAs="percentOfTotal"`. The numbers in the cells stay the same until the pivot table is refreshed. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back). The stored source data is lost there too, see core-169-xlsx-pivot-source-data-lost.xlsx
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-392-xlsx-running-total-becomes-percent.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
