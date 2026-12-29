# Formulas with a bar over a letter cannot be shown (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/243

A laboratory report with two formulas. Both contain the mean value of T, written as T with a bar over it.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Open the ODT in LibreOffice and look at the two formulas

- Expected: both formulas are shown, with the bar over the T
- Actual: a placeholder picture stands in place of each formula. The formulas in the ODT are damaged and cannot be read

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-243-docx-mean-value-formulas-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
