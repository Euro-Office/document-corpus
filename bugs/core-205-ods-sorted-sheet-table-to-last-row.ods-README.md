# A sorted sheet prints 1500 pages (ODS)

Fixed in https://github.com/Euro-Office/core/pull/205

A book list with ten books. All columns were selected for sorting, so the file holds a sort range up to the last row of the sheet, as LibreOffice writes it.

## Steps

1. Convert the file to PDF or XLSX

- Expected: one page. The table in the XLSX file ends at the last book, `A1:D11`
- Actual: a PDF file with 1500 pages, almost all of them empty. The table in the XLSX file is `A1:D1048576`. The editor was not checked

The sort column in the XLSX is one column too far to the right (B instead of A) with both versions. That is a different problem and does not matter here.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-205-ods-sorted-sheet-table-to-last-row.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
