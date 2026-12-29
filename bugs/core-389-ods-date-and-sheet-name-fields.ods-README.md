# Date and sheet name disappear from the text of a cell (ODS)

Fixed in https://github.com/Euro-Office/core/pull/389

Meter readings of two buildings, one sheet each. The lines "Building:" and "Date of the list:" contain fields for the name of the sheet and the date.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at rows 2 and 3

- Expected: "Building: North wing" and "Date of the list: 15/01/2026", the date stored in the file. LibreOffice shows the current date there
- Actual: the lines end after "Building:" and "Date of the list:". The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-389-ods-date-and-sheet-name-fields.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
