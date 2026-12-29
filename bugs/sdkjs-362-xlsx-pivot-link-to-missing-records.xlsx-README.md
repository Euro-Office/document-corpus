# Pivot table is saved with a link to missing cache records (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/362

Visits to a health centre with a pivot table per service and quarter. The file is set to keep no copy of the source data for the pivot table, it is read again on opening. So there are no cache records in the file, and no link to any.

## Steps

1. Open the file, change a cell on the sheet "Data" and save it as XLSX. This was done with Document Builder
2. Look at `xl/pivotCache/pivotCacheDefinition1.xml` in the saved file

- Expected: no `r:id` on `pivotCacheDefinition`, like in the original file
- Actual: the element has `r:id="rId1"`, but the saved file has neither a relationship with that name nor a records part. How Excel reacts to the saved file and the save from the editor were not checked

## Versions

- Reproduced with 9.3.1-beta.1 (Document Builder: open, change a cell, save as XLSX. A plain conversion to XLSX does not show it)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-362-xlsx-pivot-link-to-missing-records.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
