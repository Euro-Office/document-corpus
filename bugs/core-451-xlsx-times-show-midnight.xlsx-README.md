# Times without a date show 0:00 after saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/451

A list of shifts. The cells hold plain times without a date, two of them are exactly midnight.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: the shifts run from 0:00 to 6:00, 0:00 to 8:00, 6:00 to 12:00, 12:00 to 18:00 and 18:00 to 21:00
- Actual: every time shows 0:00. The times are written as a time of day (`T06:00:00`) where ODS needs a duration (`PT06H00M00S`), and midnight has no time value at all, only the text "0"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-451-xlsx-times-show-midnight.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
