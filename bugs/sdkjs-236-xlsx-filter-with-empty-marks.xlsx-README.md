# FILTER with an empty condition column stops the conversion (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/236

Stock list of a first aid room. `FILTER(A5:A11,C5:C11,"nothing marked")` lists the articles marked in column C. Nobody has marked anything yet, the cells of column C were never filled in.

## Steps

1. Convert the file to PDF

- Expected: one page, the list "To order" shows "nothing marked". LibreOffice shows the same
- Actual: the conversion fails and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-236-xlsx-filter-with-empty-marks.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
