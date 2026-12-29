# Cell shows the number format of its column (ODS)

Fixed in https://github.com/Euro-Office/core/pull/451

A shopping list. The column "Amount" has a number format without decimals. The changed amounts are yellow. Their cell style has no number format, so they show the number as it is.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the yellow cells

- Expected: 0.5 kg butter, 1.25 litres cream and 0.2 kg cinnamon
- Actual: the yellow cells show 1, 1 and 0. The values in the XLSX file are right, but the cells have the number format of the column. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-451-ods-cell-shows-column-format.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
