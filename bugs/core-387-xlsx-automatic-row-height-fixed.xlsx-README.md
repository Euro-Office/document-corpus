# Automatic row heights become fixed when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/387

Minutes of a meeting with wrapped text. The four rows of the table have a row format and a stored height, but the height was not set by hand.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and look at the height of rows 7 and 8, or add text to a decision

- Expected: the row heights are automatic. Rows 7 and 8 are two lines high, and a row grows with its text
- Actual: rows 5 to 8 have a fixed height of 38.25 pt. Rows 7 and 8 have an empty line at the end. Adding text was not tried, the fixed height is marked in the ODS file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-387-xlsx-automatic-row-height-fixed.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
