# Numbers shown without decimals are cut off instead of rounded in CSV (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/612

Results of a visitor survey. The values have decimals, their number formats (`0 "people"`, `0%`, `0`, `0 "min"`) show none.

## Steps

1. Convert the file to CSV
2. Compare it with the sheet or with a PDF of it

- Expected: rounded values as in the sheet, the first line is `Exhibition,1058 people,26%,5,73 min`
- Actual: the decimals are cut off: `Exhibition,1057 people,25%,4,72 min`. The shares of the five areas add up to 97%. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to CSV)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-612-xlsx-rounded-numbers-cut-in-csv.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
