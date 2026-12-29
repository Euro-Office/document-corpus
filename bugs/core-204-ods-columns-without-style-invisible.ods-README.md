# Columns without a style are printed with no width (ODS)

Fixed in https://github.com/Euro-Office/core/pull/204

Results of a fun run, written like an export from another program: the columns have no style and so no width.

## Steps

1. Convert the file to PDF

- Expected: one page with the result table, the columns have the default width
- Actual: one blank page. The columns in the XLSX file have no width. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- First fixed in 9.3.9, checked with the development build of 2026-12-27 only

## How the file was made

Written by `scripts/bugs/core-204-ods-columns-without-style-invisible.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
