# Pages of a wide sheet are printed in the wrong order (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/346

Climate log of a greenhouse for two months: the date and temperatures on the left, the humidity on the right. The sheet is two pages wide and two pages long and does not set a page order.

## Steps

1. Convert the file to PDF
2. Look at pages 2 and 3

- Expected: down, then across: page 2 continues the dates and temperatures, pages 3 and 4 show the humidity. LibreOffice prints the same order
- Actual: across, then down: page 2 shows the start of the humidity, page 3 the rest of the dates and temperatures. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-346-xlsx-page-order-of-wide-sheet.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
