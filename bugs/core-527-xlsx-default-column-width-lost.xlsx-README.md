# Default column width is lost when saved as XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/527

The kitchen rota of a youth hostel. The default column width of the sheet is 15.7 characters, the base width stored next to it is 10. No column has a width of its own.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Open the result in LibreOffice, or look at `sheetFormatPr` in `xl/worksheets/sheet1.xml`

- Expected: `defaultColWidth="15.7109375"` as in the original, all names fit into their cells
- Actual: `defaultColWidth="10"`. The columns are much narrower and the names are cut off. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-527-xlsx-default-column-width-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
