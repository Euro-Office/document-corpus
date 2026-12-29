# Rectangle without width and height disappears

Fixed in https://github.com/Euro-Office/core/pull/391

A return form for parcels with a yellow box for a stamp. The box is an old VML rectangle that gives the position of its right and bottom edge (`margin-right`, `margin-bottom`) instead of a width and height.

## Steps

1. Convert the file to PDF or ODT
2. Look at the right side, next to "Your details"

- Expected: a yellow box, 140 by 80 points (4.94 by 2.82 cm)
- Actual: the box is missing in the PDF. In the ODT it is 0 cm wide and 0 cm high. LibreOffice does not show the box of the DOCX either

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and ODT, the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-391-docx-shape-without-width-and-height-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
