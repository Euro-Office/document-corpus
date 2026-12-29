# Workbook with a formatted result stored as rich value does not open (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/236

Inspection dates of fire extinguishers. The cell "Next date" stores its result the way newer programs do: as a number with a format of its own (a rich value), plus a plain fallback value for older programs.

## Steps

1. Convert the file to PDF

- Expected: one page with six dates and "Next date" 3/17/2026
- Actual: the conversion fails and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-236-xlsx-formatted-results-do-not-open.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
