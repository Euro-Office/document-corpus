# Print area is written twice or lost (ODS)

Fixed in https://github.com/Euro-Office/core/pull/597

Price lists on three sheets. The print area covers columns A to C, not the internal supplier in column E. As in ODS files that were saved from XLSX, each sheet has the print area as a named range `_xlnm.Print_Area` as well. The sheet "Trees" has it only there. LibreOffice does not read that name in an ODS file and prints the supplier on this sheet.

## Steps

1. Convert the file to XLSX
2. Look at the defined names of the XLSX file, or print it

- Expected: one print area per sheet, and no supplier on any printed page
- Actual: "Herbs" has the same print area twice, "Shrubs" has an extra name `_xlnm.Print_Area_1`. "Trees" has only `_xlnm.Print_Area_2`, which is no print area, so its supplier column is printed

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-597-ods-print-area-defined-twice.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
