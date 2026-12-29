# Setting "fit to one page" is lost when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/390

A packing list with 64 lines. The sheet is set to print on one page.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and print it or export it to PDF

- Expected: one page, the list is scaled down to fit
- Actual: four pages at full size, the column "Remarks" is on pages of its own. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-390-xlsx-fit-to-page-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
