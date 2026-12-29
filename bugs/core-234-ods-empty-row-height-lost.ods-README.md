# Empty rows for handwriting lose their height (ODS)

Fixed in https://github.com/Euro-Office/core/pull/234

A damage report to print and fill in by hand. Six empty rows below "Sketch of the accident" and five below "What happened?" are 1.2 cm high.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the space below the two headings

- Expected: 7.2 cm for the sketch and 6 cm for the description
- Actual: only the first empty row of each block is 1.2 cm high, the others have the default height. About half of the space is gone, and the rows below move up. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-234-ods-empty-row-height-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
