# Page header and footer that are switched off are printed (ODS)

Fixed in https://github.com/Euro-Office/core/pull/337

A price list of a bicycle workshop. The page header and the page footer are switched off in the page style. Their text is still in the file, as LibreOffice keeps it.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the top and the bottom of the page, in the editor in the print preview

- Expected: the page shows the price list only
- Actual: "DRAFT, for internal use only" is printed at the top and "Purchase prices: ask Alice. Page 1" at the bottom. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-337-ods-hidden-header-printed.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
