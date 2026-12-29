# Rows of an open group inside a closed group are shown (ODS)

Fixed in https://github.com/Euro-Office/core/pull/600

A budget with row groups. The details of the stage, rows 5 to 10, are folded away. Inside them is a second group, rows 6 to 8, that is open itself but hidden together with the outer group.

## Steps

1. Convert the file to XLSX, or open it in the spreadsheet editor
2. Look at the rows between the table head and "Total stage"

- Expected: rows 5 to 10 are hidden, "Total stage" follows directly below the table head
- Actual: rows 6 to 8 are shown, the three lines that start with "Sound". The rows around them stay hidden. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-600-ods-nested-group-rows-shown.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
