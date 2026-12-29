# Landscape sheet comes out on an upright page when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/398

A cleaning plan with six columns, set to A4 landscape.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and print it or export it to PDF

- Expected: one A4 landscape page with all five weekdays
- Actual: two upright A4 pages. The second page has the columns that no longer fit. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-398-xlsx-landscape-sheet-on-upright-page.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
