# Waterfall chart is lost when a name contains an ampersand (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/550

The budget of a research group with a waterfall chart. The sheet is called "R&D" and one label is "Travel & training".

## Steps

1. Convert the file to XLSB
2. Convert the result to PDF, or look at `xl/charts/chartEx1.xml` in the XLSB file

- Expected: the chart is still there
- Actual: the PDF shows only the table. The chart part in the XLSB file is not valid XML, the `&` is written as it is. Saving as XLSX through the internal editor format breaks the chart in the same way. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and from there to PDF, and to the internal editor format and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-550-xlsx-ampersand-in-waterfall-chart.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
