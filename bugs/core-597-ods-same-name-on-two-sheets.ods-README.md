# Name of a cell is renamed when another sheet has the same name (ODS)

Fixed in https://github.com/Euro-Office/core/pull/597

Quotes of a craftsman. The name `HourlyRate` exists three times: for the workbook (45 euros), for the sheet "Painting" (52) and for the sheet "Tiling" (60). The prices on each sheet are calculated with `HourlyRate`.

## Steps

1. Convert the file to XLSX
2. Look at the defined names, or recalculate the XLSX file in LibreOffice (Ctrl+Shift+F9)

- Expected: both sheets keep their own `HourlyRate`. The totals stay 936 on "Painting" and 1,260 on "Tiling"
- Actual: the names of the two sheets are now `HourlyRate_1` and `HourlyRate_2`, but the formulas still say `HourlyRate`. The stored results look right at first. After recalculating, both sheets use the 45 euros of the workbook, and the totals are 810 and 945. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, recalculated in LibreOffice after removing the stored results)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-597-ods-same-name-on-two-sheets.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
