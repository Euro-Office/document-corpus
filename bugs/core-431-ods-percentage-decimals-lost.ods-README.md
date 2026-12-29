# Percentages lose their decimals (ODS)

Fixed in https://github.com/Euro-Office/core/pull/431

A comparison of savings accounts. The interest has one decimal, the fee has three.

## Steps

1. Convert the file to XLSX or PDF, or open it in the spreadsheet editor
2. Look at the columns "Interest per year" and "Fee per year"

- Expected: interest of 2.4%, 2.7%, 2.1% and 2.8%, fees of 0.099%, 0.125%, 0.045% and 0.150%
- Actual: interest of 2%, 3%, 2% and 3%, all fees are 0%. The number formats in the XLSX file have no decimals. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-431-ods-percentage-decimals-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
