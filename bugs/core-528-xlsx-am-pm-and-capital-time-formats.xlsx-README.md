# AM/PM, capital letters and words in time formats are written wrongly to ODS

Fixed in https://github.com/Euro-Office/core/pull/528

A bus timetable. The columns use the built-in format with AM/PM, the format `HH:MM:SS` in capital letters, and a format with the quoted letter "h" after the time.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: the first row shows 8:15 AM, 08:15:00 and 13:40 h
- Actual: the first row shows 8:15 AM/PM, HH:MM:SS and 13:40" 13"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-528-xlsx-am-pm-and-capital-time-formats.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
