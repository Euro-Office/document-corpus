# Numbers of row and column group levels are swapped when saved as XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/527

The budget of a sports club. The rows are grouped on two levels (items and subtotals), the four quarters are one group of columns.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at `sheetFormatPr` in `xl/worksheets/sheet1.xml`

- Expected: `outlineLevelRow="2" outlineLevelCol="1"`, as in the original
- Actual: `outlineLevelRow="1" outlineLevelCol="2"`. The XLSB file already has the two values in the wrong order. LibreOffice still reads the right levels from the XLSB file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-527-xlsx-group-levels-swapped-in-xlsb.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
