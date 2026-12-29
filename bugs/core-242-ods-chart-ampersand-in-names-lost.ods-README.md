# Chart is empty when a name contains an ampersand (ODS)

Fixed in https://github.com/Euro-Office/core/pull/242

Sales of a village shop with a column chart. The series "Phone & online" and the categories "Bread & cakes" and "Fruit & vegetables" contain an ampersand.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the chart

- Expected: a chart with four groups of two columns and a legend
- Actual: the chart has a title and an empty axis only, without columns, names and legend. The chart in the XLSX file is not valid XML. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX, XLSX file also checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-242-ods-chart-ampersand-in-names-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
