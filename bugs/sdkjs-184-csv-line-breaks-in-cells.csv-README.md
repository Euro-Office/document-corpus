# Import splits cells with line breaks into several rows (CSV)

Fixed in https://github.com/Euro-Office/sdkjs/pull/184

Branch list of a library, UTF-8 with commas: a header line and four branches. Some addresses and opening hours have a line break inside a quoted cell. The file has no line break at the end, because of https://github.com/Euro-Office/core/issues/160.

## Steps

1. Open an empty spreadsheet in the editor
2. Data > Get Data > From Local TXT/CSV, choose the file
3. Set Unicode (UTF-8) and comma, then import

- Expected: 5 rows and 4 columns, the line breaks stay inside their cells
- Actual: according to the pull request, every line break inside a cell starts a new row

## Versions

- Not reproduced: the import dialog of the editor was not checked
- Converting the file to XLSX is not affected, it gives 5 rows with 9.3.1-beta.1 and with the development build of 2026-12-27
- The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-184-csv-line-breaks-in-cells.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
