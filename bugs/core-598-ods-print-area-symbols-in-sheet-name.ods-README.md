# Print area is ignored when the sheet name contains symbols (ODS)

Fixed in https://github.com/Euro-Office/core/pull/598

Shift plans on three sheets named `Week-05`, `Week-06` and `Week_07(draft)`. The print area of each sheet covers the plan in columns A to C, not the internal notes in column E.

## Steps

1. Convert the file to XLSX
2. Print the XLSX file or convert it to PDF with LibreOffice

- Expected: three pages, each with the plan only
- Actual: the internal notes are printed on all three pages. The print areas in the XLSX file are not valid because the sheet names stand without quotes, for example `Week-05!$A$1:$C$9`

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-598-ods-print-area-symbols-in-sheet-name.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
