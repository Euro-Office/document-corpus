# Table is drawn on top of a floating table

Fixed in https://github.com/Euro-Office/sdkjs/pull/365

A duty roster with two tables, one for the morning and one for the afternoon. The first one has text wrapping switched on, the second one follows directly, without a paragraph in between.

## Steps

1. Open the file in the document editor, or convert it to PDF

- Expected: the afternoon table starts below the morning table, as in LibreOffice
- Actual: both tables are drawn at the same place, the names overlap and the heading of the first table is covered

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-365-docx-table-under-floating-table.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
