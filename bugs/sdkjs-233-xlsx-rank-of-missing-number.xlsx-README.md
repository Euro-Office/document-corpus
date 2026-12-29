# RANK of a number that is not in the list (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/406, issue: https://github.com/Euro-Office/sdkjs/issues/233

Results of a reading competition. RANK, RANK.EQ and RANK.AVG look up the place of three guests in the list of class 6. Only the 82 points of Ivan are in that list. The file has no stored results, so they are calculated on opening.

## Steps

1. Convert the file to PDF
2. Look at the lines of Judy (70 points) and Mallory (95 points) in the lower table

- Expected: `#N/A` in all three columns for both. LibreOffice shows the same
- Actual: Judy gets place 7, and 8.5 with RANK.AVG. Mallory gets `#VALUE!`. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-233-xlsx-rank-of-missing-number.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
