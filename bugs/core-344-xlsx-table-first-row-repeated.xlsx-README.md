# Sheet with a table repeats row 1 on every page and moves the column widths when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/344

An equipment register on two pages. The list is a table (a range with a filter and a name). No rows or columns are set to repeat on every page.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and export it to PDF
3. Look at the column widths and at the top of page 2

- Expected: the column "Item" is wide enough for its text, and page 2 starts with the next item
- Actual: every column has the width of the column before it, so the names in "Item" are cut off and "Bought" is far too wide. Page 2 starts with the title "Equipment register" from row 1. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-344-xlsx-table-first-row-repeated.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
