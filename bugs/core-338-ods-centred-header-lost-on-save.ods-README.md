# Centred page header and footer are lost when the file is saved (ODS)

Fixed in https://github.com/Euro-Office/core/pull/338

Swimming courses on three sheets. The header shows the name of the sheet and the footer the page number, both centred.

## Steps

1. Convert the file to XLSX and convert the result back to ODS
2. Print the new ODS file or convert it to PDF with LibreOffice

- Expected: each page has the name of the day at the top and the page number at the bottom
- Actual: the header and the footer are empty on all three pages. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and back to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-338-ods-centred-header-lost-on-save.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
