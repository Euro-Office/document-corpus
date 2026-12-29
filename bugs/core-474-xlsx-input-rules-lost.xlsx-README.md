# Input rules of cells are lost in XLSB (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/474

A registration form for a summer camp. Five answers have a data validation with a message: age, T-shirt size (a list to choose from), swimming badge (a formula with a list of words), weeks and phone.

## Steps

1. Convert the file to XLSB
2. Convert the result back to XLSX
3. Open the result and click into B6 to B10, or look for `dataValidations` in `xl/worksheets/sheet1.xml`

- Expected: all five rules with their messages are there. The formula for B8 is `OR(B8={"None","Bronze","Silver","Gold"})`
- Actual: the result has no data validation at all. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSB and back)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release
- The pull request also fixes a second problem, lists of words inside such a formula. Cell B8 covers it. It cannot be seen on its own in 9.3.1-beta.1, because the whole rule is lost there

## How the file was made

Written by `scripts/bugs/core-474-xlsx-input-rules-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
