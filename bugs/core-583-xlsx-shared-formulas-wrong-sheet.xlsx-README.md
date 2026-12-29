# Filled-down formulas point to other sheets and functions after saving as ODS

Fixed in https://github.com/Euro-Office/core/pull/583

A sales overview that adds up the sheets "Q1 2026" and "Q2 2026". Its formulas are shared formulas, as spreadsheet programs write them after filling down.

## Steps

1. Convert the file to ODS
2. Look at the formulas in rows 5 to 9 of the sheet "Overview"

- Expected: all rows of a column use the same sheet, function and name: `'Q1 2026'`, `'Q2 2026'`, `Rate2026` and `LOG10`
- Actual: only row 4 is right. In the rows below, column B points to `'Q2 2026'`, `'Q3 2026'` up to `'Q6 2026'`, column C to `'Q3 2026'` up to `'Q7 2026'`, column E to names such as `RAIAK2036`, and column F uses `LOG11` to `LOG15`. In LibreOffice column F shows Err:509. The other columns still show the stored values, they are wrong once the sheet is calculated again

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODS, formulas checked in the content of the ODS file, view in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-583-xlsx-shared-formulas-wrong-sheet.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
