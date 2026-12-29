# Query parameters of a data connection are lost when a workbook is saved

Reported in https://github.com/Euro-Office/core/issues/706

A database connection can take parameters, for example a region from a cell. After opening and saving the workbook the parameters are gone, so the query with its `?` placeholders can no longer be refreshed. Saving as XLSB also loses the query itself.

## Steps

1. The workbook has a connection with the command `SELECT * FROM orders WHERE region = ? AND year = ?` and two parameters
2. Open it in the spreadsheet editor and save it as XLSX (tested by converting to the editor format and back)
3. Look at `xl/connections.xml`
4. Convert the file to XLSB and back to XLSX and look again

- Expected: The `parameters` element with its two entries and the `command` are kept
- Actual: XLSX: `parameters` is missing. XLSB: `parameters` and `command` are missing, the query text is not in the XLSB file at all

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
