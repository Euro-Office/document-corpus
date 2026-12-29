# Page order "across, then down" of a sheet is lost (ODS)

Fixed in https://github.com/Euro-Office/core/pull/576

A shift plan that is two pages wide and two pages high. Its page style prints across first, then down, so the pages for weeks 10 to 13 and 14 to 17 of the same people follow each other.

## Steps

1. Convert the file to XLSX
2. Print the XLSX file to PDF with LibreOffice and look at the order of the pages

- Expected: page 2 shows weeks 14 to 17 for the people of page 1
- Actual: page 2 shows weeks 10 to 13 for the next people. The XLSX file has no page order, so the default, down first, is used. A direct conversion of the ODS file to PDF has the right order in both versions. The same fix covers XLS files, they were not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-576-ods-page-order-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
