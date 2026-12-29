# Dates become numbers when the page header uses the same date format (ODS)

Fixed in https://github.com/Euro-Office/core/pull/430

A maintenance plan. The page header shows the date of printing in the same format as the two date columns. The format is stored only once, together with the header, as LibreOffice does it.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the columns "Last check" and "Next check"

- Expected: dates such as 11/02/2025
- Actual: numbers such as 45699. The cells have lost their date format. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-430-ods-date-format-shared-with-header.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
