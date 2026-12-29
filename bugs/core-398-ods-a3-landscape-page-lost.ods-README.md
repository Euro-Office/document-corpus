# A3 landscape page is printed on A4 (ODS)

Fixed in https://github.com/Euro-Office/core/pull/398

A year planner with twelve columns that fills one A3 page in landscape.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the page size

- Expected: one A3 page in landscape
- Actual: the PDF has four A4 pages, the last months and the last days of each month are on other pages than the rest. The XLSX file has no paper size that office programs know, LibreOffice makes a page of only a few millimetres from it. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-398-ods-a3-landscape-page-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
