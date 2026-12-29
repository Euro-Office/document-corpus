# Highlighting unlocked cells with CELL("protect") breaks the sheet

Fixed in https://github.com/Euro-Office/sdkjs/pull/189

A travel budget template. The sheet is protected without a password, and a conditional format with the formula `NOT(CELL("protect",A4))` colours the cells that may be filled in. The rule also covers cells without a format of their own.

## Steps

1. Convert the file to PDF, or open it in the spreadsheet editor

- Expected: one page with the budget table. The input cells (trips, people, nights, prices and "Approved by") are yellow, all other cells are not
- Actual: the PDF conversion fails with "Maximum call stack size exceeded" and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- First fixed in 9.3.9, checked with 9.3.10 and the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-189-xlsx-unlocked-cell-rule-recursion.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
