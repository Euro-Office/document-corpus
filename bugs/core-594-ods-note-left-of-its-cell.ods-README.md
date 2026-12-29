# Note left of its cell moves far to the right (ODS)

Fixed in https://github.com/Euro-Office/core/pull/594

A room plan with the note "Closed for cleaning" over the free hours at 13:00 and 14:00. The note belongs to D8 but starts 1 cm left of and 0.2 cm above this cell. All columns have the same width and are stored as one run.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the note

- Expected: the note lies over the plan, from C7 to E9
- Actual: the note starts in column J, right of the plan, and ends in column E. In the PDF it is a line without width next to the plan, with one letter of its text per line. LibreOffice shows it on a second page when it opens the XLSX file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-29. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-594-ods-note-left-of-its-cell.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
