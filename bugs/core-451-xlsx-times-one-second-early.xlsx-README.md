# Times are one second early after saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/451

A phone log. Date and time of each call are in one cell value, all calls start at a full minute. Such a value is often a tiny bit below the exact time.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice and look at the column "Time"

- Expected: all eight times end with :00, the first is 8:05:00 and the last 15:05:00
- Actual: five of the eight times are one second early: 8:04:59, 8:49:59, 10:34:59, 14:39:59 and 15:04:59. A format without seconds would show them a whole minute early

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-451-xlsx-times-one-second-early.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
