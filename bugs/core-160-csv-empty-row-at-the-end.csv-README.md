# UTF-8 file that ends with a line break gets an empty row (CSV)

Issue: https://github.com/Euro-Office/core/issues/160, fixed in https://github.com/Euro-Office/core/pull/170

Stock list of a seed library, UTF-8 with commas: one header line and 10 articles. The file ends with a line break, as most programs write it.

## Steps

1. Convert the file to XLSX with the encoding UTF-8 and the comma as separator
2. Count the rows in the sheet

- Expected: 11 rows
- Actual: 12 rows, the last one is empty. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX)
- First fixed in 9.3.8, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-160-csv-empty-row-at-the-end.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
