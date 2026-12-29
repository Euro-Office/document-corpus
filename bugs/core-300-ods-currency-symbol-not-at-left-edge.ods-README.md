# Euro signs of an accounting format are not at the left edge of the cell (ODS)

Fixed in https://github.com/Euro-Office/core/pull/300

A cash book. The number format puts the euro sign at the left edge of the cell and the amount at the right, the space between them is filled up.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the columns "In" and "Out"

- Expected: all euro signs stand below each other at the left edge
- Actual: each euro sign stands directly before its amount. The fill character is missing in the number format of the XLSX file, `"€"#,##0.00` instead of `"€"* #,##0.00`. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-300-ods-currency-symbol-not-at-left-edge.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
