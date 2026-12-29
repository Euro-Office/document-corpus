# Row height is lost inside row groups (ODS)

Fixed in https://github.com/Euro-Office/core/pull/600

An inspection form for a playground. The rows to fill in are 1.5 cm high to leave room for handwriting. The rows of each area are in a group, the last row of the form is not.

## Steps

1. Convert the file to XLSX, or open it in the spreadsheet editor
2. Compare the height of the rows

- Expected: all eight grouped rows and the last row are 1.5 cm high
- Actual: the eight grouped rows have the default height, only the last row, which is not in a group, is still 1.5 cm high. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-600-ods-group-row-height-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
