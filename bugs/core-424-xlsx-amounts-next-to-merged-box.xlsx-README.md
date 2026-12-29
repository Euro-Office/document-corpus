# Amounts next to a merged box disappear when saved as ODS (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/424

An offer for a kitchen. To the right of the prices is a box for a sketch, merged over two columns and seven rows (C5:D11).

## Steps

1. Convert the file to ODS
2. Open the result in LibreOffice and look at the prices

- Expected: all seven prices are kept
- Actual: the five prices in rows 6 to 10 are gone, only the first and the last one are left. The total still shows 3,727.00, the value stored before. In the ODS file the last row of the box is also not marked as covered by it. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, result checked in LibreOffice)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-424-xlsx-amounts-next-to-merged-box.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
