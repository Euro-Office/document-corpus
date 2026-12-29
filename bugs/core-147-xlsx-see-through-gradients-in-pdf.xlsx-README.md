# A see-through gradient breaks the next gradient in the PDF (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/602, issue: https://github.com/Euro-Office/core/issues/147

Poster of a summer fair. The green box "Food" has a gradient that ends almost transparent. The boxes "Music" and "Games" after it have ordinary gradients.

## Steps

1. Convert the file to PDF
2. Open the PDF in a viewer based on MuPDF, such as SumatraPDF

- Expected: three boxes with gradients, the programme table below them is readable
- Actual: the box "Music" is empty, its orange gradient is painted around it and covers the right column of the table. This was checked with MuPDF. Poppler-based viewers do not show this bug

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-147-xlsx-see-through-gradients-in-pdf.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
