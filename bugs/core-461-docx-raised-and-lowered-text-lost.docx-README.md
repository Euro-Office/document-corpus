# Raised and lowered text of a DOCX is lost when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/461

A lab sheet with chemical formulas and units. The numbers in them are lowered by 3 pt or raised by 4 pt and keep their size (character position, not subscript or superscript).

## Steps

1. Convert the file to ODT and open the result in LibreOffice
2. Look at the formulas, for example in the table

- Expected: the 2 in CO2 is lowered, the 3 in cm3 is raised
- Actual: all numbers stand on the line, the ODT has no text position

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-461-docx-raised-and-lowered-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
