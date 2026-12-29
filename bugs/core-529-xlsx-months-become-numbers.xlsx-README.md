# Months and weekdays become numbers when saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/529

A list of magazine subscriptions. One column shows the month and year, three more show only the month, only the year or only the weekday of a date.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: the first row shows 3/18/2024, April 2024, March, 2024 and Monday
- Actual: the first row shows 3/18/2024, 4 2024, 45369, 45369 and 45369. The month name is lost, and formats with a single part of the date show the internal number of the day

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-529-xlsx-months-become-numbers.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
