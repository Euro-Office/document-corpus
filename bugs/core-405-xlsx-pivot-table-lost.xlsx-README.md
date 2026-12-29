# Pivot table is lost when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/405

The sheet "Orders" lists 16 orders. The sheet "Summary" has a pivot table with the sum per region and quarter.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice, click into the table on the sheet "Summary" and look for the pivot table commands, or save it as XLSX and look for a pivot table in that file

- Expected: the table is still a pivot table with the source "Orders", regions as rows and quarters as columns
- Actual: only the values are left as plain cells. The ODS file has a pivot table entry without a source and without fields, and LibreOffice ignores it. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, checked in the content of the ODS file and by saving it as XLSX with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-405-xlsx-pivot-table-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
