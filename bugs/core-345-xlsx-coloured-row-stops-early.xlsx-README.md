# Coloured row ends before the last column when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/345

A list of room bookings. The head row has a row format, so it is coloured over the whole width of the sheet, up to column XFD.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and follow row 3 to the right

- Expected: row 3 is coloured up to the last column, XFD
- Actual: the colour ends at column AMN, after 1028 of 16384 columns. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, checked in the content of the ODS file and by saving it as XLSX with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-345-xlsx-coloured-row-stops-early.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
