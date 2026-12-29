# Empty cells are counted as duplicates (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/444

A key register. A formula counts the lines with a key number that is entered twice: `SUMPRODUCT(--(COUNTIF(B5:B14,B5:B14)>1))`. Four rooms have no key number yet. The file has no stored result for this formula, so it is calculated on opening.

## Steps

1. Convert the file to PDF, or open it in the spreadsheet editor
2. Look at the result in B16

- Expected: 2, because only workshop and hall share a number. LibreOffice shows 2 as well
- Actual: 6, the four empty cells are counted too. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 and the development build of 2026-12-27 (conversion to PDF)
- Correct with the development build of 2026-12-29. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-444-xlsx-empty-cells-counted-as-duplicates.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
