# COUNTIF over several sheets stops the conversion (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/373

Late deliveries of three months, one sheet per month. The last line of the summary counts with `COUNTIF(January:March!B4:B9,"late")`. COUNTIF does not accept a range over several sheets, but it is an easy mistake to make.

## Steps

1. Convert the file to PDF

- Expected: a PDF with the summary. The cell "All months, one formula" shows `#VALUE!`, all other results are normal (2, 1, 3 and 6). LibreOffice shows an error in that cell too
- Actual: the conversion fails and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-373-xlsx-countif-over-several-sheets.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
