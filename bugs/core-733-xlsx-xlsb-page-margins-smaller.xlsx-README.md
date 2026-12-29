# Page margins shrink when a workbook is saved as XLSB

Reported in https://github.com/Euro-Office/core/issues/733

All page margins are multiplied by 0.72 in the XLSB file, so more rows fit on a page and printouts change.

## Steps

1. The sheet has the margins 0.7 (left, right), 0.75 (top, bottom) and 0.3 inch (header, footer)
2. Convert the file to XLSB
3. Open the XLSB file in LibreOffice, or convert it back to XLSX

- Expected: 0.7, 0.75 and 0.3 inch
- Actual: 0.5, 0.54 and 0.22 inch. LibreOffice reads the same values from the XLSB file, so the writing is wrong. A margin of 2 inch becomes 1.44. Margins of an XLSB file from another program are read correctly

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
