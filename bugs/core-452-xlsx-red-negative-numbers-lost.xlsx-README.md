# Red and bracketed negative numbers are lost when saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/452

A cash book. The amounts show negative numbers in red, the balance shows them in brackets, and the last column shows a dash for zero.

## Steps

1. Convert the file to ODS
2. Open the ODS file in LibreOffice

- Expected: -480.00 is red, the last balance is (217.60), zeros in "Still open" are shown as "-"
- Actual: the negative amounts are black, the last balance is -217.60, zeros are shown as 0.00. Only the first part of each number format is written

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- Correct with the development build of 2026-12-29. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-452-xlsx-red-negative-numbers-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
