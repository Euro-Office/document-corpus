# Formula with a space before a text in an array constant becomes #NAME? in XLSB

Reported in https://github.com/Euro-Office/core/issues/707

A formula such as `MATCH(A1,{"a", "b", "c"},0)` is replaced by `#NAME?` when the workbook is converted to XLSB. The formula is lost.

## Steps

1. B1 has `MATCH(A1,{"a", "b", "c"},0)`, B2 the same without spaces, B3 `MATCH(2,{1, 2, 3},0)`
2. Convert the file to XLSB
3. Open the XLSB file in LibreOffice, or convert it back to XLSX

- Expected: All three cells keep their formula and show 2
- Actual: B1 has the formula `#NAME?`. B2 and B3 are right, so spaces before numbers are no problem

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
