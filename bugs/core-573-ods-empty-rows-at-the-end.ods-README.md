# Empty rows at the end of a sheet lose their height (ODS)

Fixed in https://github.com/Euro-Office/core/pull/573

A delivery note. Below the list, three rows of 1.8 cm leave room for signature and stamp. A box lies over them. The last two of these rows are empty, only unused rows follow.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the box, or at the height of rows 11 to 13

- Expected: rows 11 to 13 are 1.8 cm high, the box is 5 cm high
- Actual: only row 11 is 1.8 cm high. Rows 12 and 13 are missing in the XLSX file and get the default height. In the PDF the box is only about half as high. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-573-ods-empty-rows-at-the-end.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
