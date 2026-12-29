# Scaling to one page in width is lost (ODS)

Fixed in https://github.com/Euro-Office/core/pull/283

Nights booked per room, a landscape table with 14 columns. The page style scales the sheet to one page in width.

## Steps

1. Convert the file to PDF, or to XLSX and look at the scaling in the page settings

- Expected: one page with all columns
- Actual: the table is not scaled. It takes two pages, the last months and the yearly total are on the second one. The XLSX file has no scaling. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-283-ods-fit-to-page-width-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
