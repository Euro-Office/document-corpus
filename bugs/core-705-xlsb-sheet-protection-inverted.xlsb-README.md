# Sheet protection permissions are inverted when an XLSB file is opened or saved as XLSX

Reported in https://github.com/Euro-Office/core/issues/705

A protected sheet can allow single actions, such as sorting or formatting cells. When an XLSB file is read, every one of these permissions is turned around: what was allowed is locked, and what was locked is allowed. The sheet stays protected, but users can then delete rows and columns that should be locked.

## Steps

1. The sheet is protected and allows only three actions: format cells, sort and use the filter
2. Convert the file to XLSX, or open it in the spreadsheet editor and save it as XLSX
3. Look at `sheetProtection` in `xl/worksheets/sheet1.xml`

- Expected: `formatCells="0" sort="0" autoFilter="0"` (allowed), everything else locked. LibreOffice reads the same XLSB file this way, so the XLSB file is right and the reading is wrong
- Actual: `formatCells="1" sort="1" autoFilter="1"` (locked), and `deleteColumns="0" deleteRows="0" insertColumns="0" insertRows="0" formatColumns="0" formatRows="0" insertHyperlinks="0" pivotTables="0"` (allowed). `objects="1" scenarios="1"` and `password="0"` are added too. Converting through the editor format gives the same result

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Converted from `core-705-xlsx-xlsb-sheet-protection-inverted.xlsx`, which was written from scratch by a script (AI-assisted). All names and data are made up.
