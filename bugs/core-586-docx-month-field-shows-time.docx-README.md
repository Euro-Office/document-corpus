# Month and year fields of a DOCX show the time of day when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/586

A monthly report of a swimming pool. The month and the year in its first lines are time fields with the formats `MMMM` and `yyyy`. They show the current date, so the month changes with the day of the test.

## Steps

1. Convert the file to ODT and open the result in LibreOffice
2. Look at the lines "Month" and "Year"

- Expected: the current month and year, for example "December" and "2026"
- Actual: both fields show the time of day, for example "13:31:07"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-586-docx-month-field-shows-time.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
