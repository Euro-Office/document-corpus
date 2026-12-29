# Minutes and seconds become one wrong number when saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/616

A log of water levels. The time stamps use the built-in number format 47, which shows minutes, seconds and tenths of a second.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: the first reading is at 01:15.0, the last at 50:46.0
- Actual: every reading shows 10.0. The seconds are missing in the format, and what is left is shown as the month of the date

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-616-xlsx-minutes-and-seconds-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
