# Second limit of a "between" rule is lost in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/482

The temperature log of a greenhouse. A conditional format marks the readings between two limits. Both limits are on the sheet "Limits".

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at `x14:cfRule` in `xl/worksheets/sheet1.xml`

- Expected: two formulas, `Limits!$B$4` and `Limits!$B$5`
- Actual: the second formula is empty. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release. Two other things still go wrong there: the colours of the rule are lost on the way through XLSB, and the PDF of the original file does not show the green cells. LibreOffice shows them in the original file

## How the file was made

Written by `scripts/bugs/core-482-xlsx-second-limit-of-rule-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
