# Rows cut off their text when the stored height is too small (ODS)

Fixed in https://github.com/Euro-Office/core/pull/385

The house rules of a tool library. The rows with the rules are set to fit their content, but the height stored in the file is enough for one line only. This happens when the file was saved with other fonts, or by a program that does not measure the text.

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the six rules

- Expected: the rows grow with their text, every rule can be read in full (two or three lines)
- Actual: the rows keep the stored height of 0.45 cm, only one line of each rule is visible. In the XLSX file the height is marked as set by hand, so other applications do not correct it either. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-385-ods-row-height-too-small.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
