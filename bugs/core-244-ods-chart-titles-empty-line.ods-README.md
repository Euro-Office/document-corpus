# Chart titles get an empty second line (ODS)

Fixed in https://github.com/Euro-Office/core/pull/244

Visitors of an open-air pool with a column chart. The chart has a title, and each axis has a title.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the space below the chart title and at the height of the columns

- Expected: the titles have one line, as in the file
- Actual: the chart title and both axis titles have an empty second line. It takes space from the chart, so the columns are clearly lower. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-244-ods-chart-titles-empty-line.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
