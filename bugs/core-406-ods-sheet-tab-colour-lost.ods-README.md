# Colour of the sheet tabs is lost (ODS)

Fixed in https://github.com/Euro-Office/core/pull/406

Task lists of three teams, each on its own sheet. The sheet tabs are green, orange and purple. The colours are stored as in ODF 1.3, the format that LibreOffice writes by default.

## Steps

1. Convert the file to XLSX, or open it in the spreadsheet editor
2. Look at the sheet tabs

- Expected: "Garden" is green, "Kitchen" orange and "Events" purple
- Actual: no tab has a colour. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, colours compared in the file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-406-ods-sheet-tab-colour-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
