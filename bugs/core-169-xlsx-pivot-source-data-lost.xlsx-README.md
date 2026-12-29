# Stored source data of a pivot table is lost in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/169

Loans of a library with three branches. The sheet "Summary" has a pivot table with the sum per branch. As usual, the file keeps a copy of the source data for the pivot table.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at `xl/pivotCache/pivotCacheRecords1.xml`

- Expected: nine records, as in the original
- Actual: the part is empty (`count="0"`), while the pivot table still says that there are nine. The table can only be used again after refreshing it. The values in the cells are still there. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- First fixed in 9.3.8, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-169-xlsx-pivot-source-data-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
