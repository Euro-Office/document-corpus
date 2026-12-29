# Ranges that can be edited on a protected sheet are lost in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/468

A list for water meter readings. The sheet is protected without a password. The two yellow columns are set up as ranges that can still be edited, named "Readings" and "Remarks".

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look for `protectedRanges` in `xl/worksheets/sheet1.xml`

- Expected: both ranges are there: "Readings" for D5:D9 and "Remarks" for E5:E9
- Actual: both ranges are gone, so nothing can be filled in while the sheet is protected. The XLSB file still has them. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-468-xlsx-edit-ranges-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
