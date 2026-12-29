# Red and cyan numbers become black and green (ODS)

Issue https://github.com/Euro-Office/core/issues/437, fixed in https://github.com/Euro-Office/core/pull/447

The budget of a street festival. The number format shows amounts below zero in red, and the numbers in the dark total row in cyan.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the column "Left" and at the last row

- Expected: -450, -15 and -380 are red, the totals are cyan
- Actual: the amounts below zero are black, the totals are green. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-437-ods-red-and-cyan-numbers.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
