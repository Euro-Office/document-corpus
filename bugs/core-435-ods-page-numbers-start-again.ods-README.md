# Page numbers start again on every sheet after saving (ODS)

Fixed in https://github.com/Euro-Office/core/pull/435

A library report on three sheets, one page each. The pages are numbered on from sheet to sheet, the number stands in the footer.

## Steps

1. Open the file in the spreadsheet editor, change a cell and save it as ODS
2. Print all sheets of the saved file with LibreOffice

- Expected: Page 1, Page 2, Page 3, as in the original file
- Actual: the saved page styles no longer say that the numbers continue, so LibreOffice starts every sheet with Page 1. With 9.3.1-beta.1 the footer itself is lost as well, which is another bug. The numbers were checked after repairing header and footer in the saved file by hand. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to the internal format of the editor and back to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27, without any repair (same conversion). The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-435-ods-page-numbers-start-again.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
