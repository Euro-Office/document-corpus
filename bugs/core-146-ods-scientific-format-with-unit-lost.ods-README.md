# Unit after a number in scientific notation is lost (ODS)

Issue: https://github.com/Euro-Office/core/issues/146

Fixed in https://github.com/Euro-Office/core/pull/275

A water analysis. The number format of the amounts is scientific notation followed by the unit, for example "1.85E-03 mol/l".

## Steps

1. Convert the file to XLSX
2. Open the result in LibreOffice and look at the amounts

- Expected: all amounts have the unit "mol/l"
- Actual: the unit is gone from all 18 amounts, only "1.85E-03" is left. The number format was replaced by the built-in scientific format. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, result checked in LibreOffice)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-146-ods-scientific-format-with-unit-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
