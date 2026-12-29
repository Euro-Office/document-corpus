# Sort of an ODS table moves one column to the right in XLSX

Reported in https://github.com/Euro-Office/core/issues/709

A database range that is sorted by its first column is sorted by the second column after conversion to XLSX. Sorting the table again in Excel or the editor then uses the wrong column. It happens only when the range has `table:contains-header="true"` in the file.

## Steps

1. The range Books.A1:B3 has a header and is sorted by field 0, the column Title
2. Convert the file to XLSX
3. Look at `sortCondition` in `xl/tables/table1.xml`

- Expected: `<sortCondition ref="A1:A3"/>`
- Actual: `<sortCondition ref="B1:B3"/>`. When the range is sorted by its last column, the condition points to a column outside the table. Without the attribute `table:contains-header`, whose default is also true, the column is right

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
