# Text stored directly in the cells is lost when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/417

A price list as a shop system would export it. The text is stored in the cells themselves (inline strings), not in the shared list of strings that spreadsheet applications write.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and look at the table

- Expected: item, department and details are shown in every row
- Actual: only the first text of every row is kept. The columns "Item", "Department" and "Details" are empty, and the heading "Price" is missing too. The numbers are kept. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-417-xlsx-inline-text-cells-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
