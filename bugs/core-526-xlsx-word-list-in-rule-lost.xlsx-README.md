# List of words in a conditional format is lost in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/526

Goods received by a kitchen. A conditional format marks dairy, fish and meat that arrived too warm. Its formula refers to the sheet "Limits" and has a list of three words: `AND($D5>Limits!$B$4,OR($C5={"Dairy","Fish","Meat"}))`.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Look at `x14:cfRule` in `xl/worksheets/sheet1.xml`

- Expected: the formula still has the list `{"Dairy","Fish","Meat"}`
- Actual: the list is gone, the formula ends with `OR($C5=))` and is not valid. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release. Two other things still go wrong there: the colours of the rule are lost on the way through XLSB, and the PDF of the original file does not show the red lines. LibreOffice shows them in the original file

## How the file was made

Written by `scripts/bugs/core-526-xlsx-word-list-in-rule-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
