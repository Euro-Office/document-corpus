# Captions of an ODT lose the space in front of the number

Fixed in https://github.com/Euro-Office/core/pull/614

A report on noise measurements with three tables. Each table has a caption with a label, a number field and a text, as Writer inserts it.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the captions above the tables

- Expected: "Table 1: Measuring points", "Table 2: Average level before and after the work" and "Table 3: Vehicles counted per hour"
- Actual: "Table1:", "Table2:" and "Table3:". Saving the file keeps the captions without the space

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-614-odt-caption-label-space-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
