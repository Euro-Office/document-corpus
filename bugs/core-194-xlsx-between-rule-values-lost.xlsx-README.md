# Conditional format "between" loses its values in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/194

The temperature log of a cold store. A conditional format colours the readings from 2 to 7 degrees green.

## Steps

1. Convert the file to XLSB
2. Convert the result to PDF or back to XLSX

- Expected: the allowed readings are still green, the rule has the values 2 and 7
- Actual: no reading is coloured, both values of the rule are empty. The values are lost on reading: the development build reads the XLSB file written by 9.3.1-beta.1 correctly. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB, and from there to PDF and XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-194-xlsx-between-rule-values-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
