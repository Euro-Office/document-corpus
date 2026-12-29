# Rows below a long gap are missing (ODS)

Fixed in https://github.com/Euro-Office/core/pull/599

A stock list with ten tools at the top and a second block, "Tools no longer lent out", that starts in row 5001. The rows between are empty.

## Steps

1. Convert the file to XLSX, or open it in the spreadsheet editor
2. Go to row 5001

- Expected: the second block with its head and three tools is in rows 5001 to 5005
- Actual: the sheet ends after row 12, the second block is gone. Saving the file loses it for good. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-599-ods-notes-after-long-gap-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
