# Dates become numbers when the format has a part for text (ODS)

Fixed in https://github.com/Euro-Office/core/pull/429

A loan register. The date columns have the format `yyyy.mm.dd;@`: dates look like 2026.01.05, text such as "open" is shown as typed. Such formats come from files that started in Excel.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the columns "From" and "Returned"

- Expected: dates such as 2026.01.05, and "open" for two devices
- Actual: numbers such as 46027 in place of the dates, only "open" is right. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-429-ods-date-format-with-text-part.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
