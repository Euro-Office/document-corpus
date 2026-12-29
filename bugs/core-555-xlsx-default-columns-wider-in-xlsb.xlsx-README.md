# Columns of the default width become wider when saved as XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/555

An egg count with ten columns. The file sets no column widths, so all columns have the default width of 8 characters. They just fit on an A4 page.

## Steps

1. Convert the file to XLSB
2. Open the result in LibreOffice and export it to PDF

- Expected: one page with all ten columns
- Actual: every column is wider, the default width is saved as 9 characters. The column "Total" moves to a second page. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release. Saving this file as ODS still takes two pages there, because the default columns come out about 2 pixels wider

## How the file was made

Written by `scripts/bugs/core-555-xlsx-default-columns-wider-in-xlsb.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
