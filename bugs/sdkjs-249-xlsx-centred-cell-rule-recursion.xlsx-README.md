# Highlighting centred cells with CELL("prefix") breaks the sheet (XLSX)

Fixed in https://github.com/Euro-Office/sdkjs/pull/249

Shift plan of a cafe. Swaps that still have to be confirmed are centred. A conditional format with the formula `CELL("prefix",B5)="^"` gives them a yellow background.

## Steps

1. Convert the file to PDF

- Expected: one page, the four centred names (Carol, Erin, Alice, Dan) are yellow. LibreOffice shows the same
- Actual: the conversion fails with "Maximum call stack size exceeded" and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-249-xlsx-centred-cell-rule-recursion.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
