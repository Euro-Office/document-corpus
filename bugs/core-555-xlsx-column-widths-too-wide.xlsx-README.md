# Columns become wider when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/555

A phone duty table with one narrow column per hour. Its 15 columns just fit on an A4 page.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and export it to PDF

- Expected: one page with all hours from 7 to 20
- Actual: every column is 5 pixels wider, so the column "20" moves to a second page. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-555-xlsx-column-widths-too-wide.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
