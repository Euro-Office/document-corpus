# Pivot table forgets that a field holds numbers when saved as XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/479

Volunteer hours on the sheet "Hours" and a pivot table with the sum per project and quarter on the sheet "Overview". The pivot table stores for the field "Hours" that it holds whole numbers.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at the field "Hours" in `xl/pivotCache/pivotCacheDefinition1.xml`

- Expected: the field still has `sharedItems` with `containsNumber="1"` and `containsString="0"`
- Actual: the field has no `sharedItems` at all, nothing says any more that it holds numbers. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-479-xlsx-pivot-number-field-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
