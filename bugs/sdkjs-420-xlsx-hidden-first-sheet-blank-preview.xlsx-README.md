# Preview is blank when the first sheet is hidden (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/420

Membership fees of a rowing club. The first sheet holds the settings and is hidden, the second sheet has the list of members.

## Steps

1. Convert the file to a PNG preview of the first page, or to PDF with the print option `onlyFirstPage`

- Expected: the picture shows the list "Membership fees 2026". A PDF without the option shows it too
- Actual: the picture and the PDF page are blank. Previews in Nextcloud were not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PNG and to PDF with `onlyFirstPage`)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-420-xlsx-hidden-first-sheet-blank-preview.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
