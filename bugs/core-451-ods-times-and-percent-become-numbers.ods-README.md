# Times and percentages are shown as plain numbers (ODS)

Fixed in https://github.com/Euro-Office/core/pull/451

A time sheet. The times are stored as date and time in cells that show only the time. The shares of the day are stored as plain numbers in cells with a percentage format. ODF allows both.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the columns "Start", "End" and "Share of the day"

- Expected: times such as 08:30 and shares such as 40%
- Actual: numbers such as 46034.35417 and 0.4. The cells have lost their number format. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-451-ods-times-and-percent-become-numbers.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
