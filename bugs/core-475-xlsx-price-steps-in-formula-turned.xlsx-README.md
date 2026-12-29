# Rows and columns of a list in a formula are mixed up in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/475

A list of parcels. The postage comes from a formula with the price steps written into it, two rows with four values: `LOOKUP(C5,{0,2,5,10;4.9,6.9,9.9,14.9})`.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at the formulas in column D, or recalculate the file in LibreOffice (Ctrl+Shift+F9)

- Expected: the formulas are unchanged, the total stays 51.40
- Actual: the list has four rows with two values: `{0,2;5,10;4.9,6.9;9.9,14.9}`. The stored results look right at first. After recalculating, most prices are wrong (2.00 instead of 4.90 for the first parcel) and the total is 34.70. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back, recalculated in LibreOffice after removing the stored results)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-475-xlsx-price-steps-in-formula-turned.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
