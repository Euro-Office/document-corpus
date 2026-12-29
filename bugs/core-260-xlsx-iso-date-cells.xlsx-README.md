# Workbook with ISO 8601 dates cannot be saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/260

A list of tool loans. The dates are stored as text such as 2026-01-05 in cells of the type "date", which the file format allows, not as serial numbers.

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice

- Expected: the ODS file has the 12 dates, for example 5 Jan 2026
- Actual: the conversion stops with an error and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-260-xlsx-iso-date-cells.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
