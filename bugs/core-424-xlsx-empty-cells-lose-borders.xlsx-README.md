# Empty cells lose their borders when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/424

An attendance list. The cells to tick are empty and have borders, below the names are six empty lines with borders for late registrations.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and look at the empty cells

- Expected: the table has borders in all seven columns, down to row 20
- Actual: next to the names only the first empty column has borders, the other five are plain. Of the six empty lines only the first cell of the first line has borders. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-424-xlsx-empty-cells-lose-borders.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
