# Pivot value field is saved with an invalid base field and item (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/362

Harvest of an allotment garden with a pivot table per bed and month. It shows plain sums, so its value field names no base field and no base item.

## Steps

1. Open the file, change a cell on the sheet "Harvest" and save it as XLSX. This was done with Document Builder
2. Look at the `dataField` element in `xl/pivotTables/pivotTable1.xml` in the saved file

- Expected: no `baseField` and no `baseItem`, like in the original file
- Actual: the element has `baseField="-1"` and `baseItem="1048832"`. How Excel reacts to the saved file and the save from the editor were not checked

## Versions

- Reproduced with 9.3.1-beta.1 (Document Builder: open, change a cell, save as XLSX. A plain conversion to XLSX does not show it)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-362-xlsx-pivot-value-field-invalid-base.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
