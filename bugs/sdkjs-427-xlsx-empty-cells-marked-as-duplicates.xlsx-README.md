# Empty cells are marked as duplicates (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/427

The seating list of a concert. A conditional format with the formula `COUNTIF($B$5:$B$14,B5)>1` marks seats that are given twice. Three guests have no seat yet.

## Steps

1. Convert the file to PDF, or open it in the spreadsheet editor

- Expected: only the two cells with seat 13 are red
- Actual: the three empty cells are red too. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-427-xlsx-empty-cells-marked-as-duplicates.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
