# All slices of a pie chart have the same colour (ODS)

Fixed in https://github.com/Euro-Office/core/pull/252

Household waste per person with a pie chart of five slices. The file does not give any colours for the slices, the application chooses them.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the pie chart

- Expected: each slice has its own colour, which the legend shows too
- Actual: all five slices and all legend entries are blue. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-252-ods-pie-chart-one-colour.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
