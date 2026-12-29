# Newer functions show #NAME? (ODS)

Fixed in https://github.com/Euro-Office/core/pull/374

A delivery plan that uses `WORKDAY.INTL`, `XLOOKUP`, `IFS` and `TEXTJOIN`. The file stores them under the names that LibreOffice writes, such as `COM.MICROSOFT.XLOOKUP`.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the columns "Driver" and "Speed" and at "On duty" below the tables

- Expected: every order has a driver and a speed, "On duty" lists the four drivers
- Actual: the 13 cells with `XLOOKUP`, `IFS` and `TEXTJOIN` show `#NAME?`. The delivery dates (`WORKDAY.INTL`) still show the stored result, but the formula in the XLSX file has the wrong name as well. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-374-ods-newer-functions-name-error.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
