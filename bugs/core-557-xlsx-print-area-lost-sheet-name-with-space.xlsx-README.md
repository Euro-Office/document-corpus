# Print area is ignored when the sheet name has a space, after saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/557

A room booking plan on the sheet "Bookings (May)". The print area covers columns A to D and leaves out the internal notes in column F.

## Steps

1. Convert the file to ODS
2. Print the ODS file to PDF with LibreOffice

- Expected: one page without the internal notes
- Actual: two pages, the second one shows the internal notes. The print area is written as a formula, which LibreOffice does not read

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-557-xlsx-print-area-lost-sheet-name-with-space.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
