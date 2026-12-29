# Rows coloured up to the last column print on extra pages (ODS)

Fixed in https://github.com/Euro-Office/core/pull/284

A cleaning rota. The title row and the rows between the floors have a background colour for the whole row, up to the last column of the sheet.

## Steps

1. Convert the file to PDF

- Expected: one page
- Actual: six pages, five of them show only pieces of the coloured rows. The XLSX file holds 20 extra coloured cells in each of these rows instead of a format for the row. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-284-ods-coloured-rows-print-extra-pages.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
