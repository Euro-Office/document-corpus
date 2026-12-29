# Default row height of a sheet is lost (XLSB)

Fixed in https://github.com/Euro-Office/core/pull/527

A tool loan list to fill in by hand. The default row height of the sheet is set to 18 pt. No row has a height of its own set by hand, and the empty lines for new entries are not stored in the file.

## Steps

1. Convert the file to PDF
2. Convert the file to XLSX and open the result in LibreOffice

- Expected: all rows are 18 pt high, the list takes one page
- Actual: the rows in the PDF are clearly lower. The XLSX file says 360 pt, 20 times too much, and LibreOffice shows rows almost half a page high on 5 pages. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-527-xlsb-default-row-height-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
