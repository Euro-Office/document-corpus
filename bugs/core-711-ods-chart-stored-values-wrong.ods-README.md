# Chart from an ODS file gets wrong stored names and values in XLSX when its table does not start in A1

Reported in https://github.com/Euro-Office/core/issues/711

The XLSX file keeps a copy of the names and values next to the cell references of a chart. This copy is taken from the wrong cells when the table on the sheet does not start in A1. Programs that read the copy, for example previews or a chart whose source is not available, show a wrong chart.

## Steps

1. The table is in B1:D5, the chart shows the series "In the shop" and "Phone orders" for Bread, Fruit, Drinks and Newspapers
2. Convert the file to XLSX
3. Compare the `strCache` and `numCache` parts in `xl/charts/chart1.xml` with the cells

- Expected: First series: name "In the shop", categories Bread, Fruit, Drinks, Newspapers, values 4210, 3150, 2890, 940
- Actual: First series: name "Phone orders", categories 4210, 3150, 2890, 940, values 1320, 2080 and so on. The second series has no stored name or values. The cell references are right, so the chart looks right in programs that calculate it again (PDF export, LibreOffice). With the table in C5 all stored values are missing

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
