# Cell text is lost when the cell holds several pictures (ODS)

Fixed in https://github.com/Euro-Office/core/pull/235

Pitches of a campsite. The first cell of each row holds the name of the pitch and one to three small pictures.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the first column

- Expected: five names: Meadow, Forest edge, Terrace, Lakeside, Tent field
- Actual: Meadow, Terrace and Lakeside, the cells with two or three pictures, have no text. The two names next to a single picture are still there. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-235-ods-text-next-to-pictures-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
