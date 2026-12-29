# Line in the header moves on pages that start with a table (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/367

A two-page course handout. Both pages use the same header with a drawn line below the text. The second page is a section of its own and starts directly with a table.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Compare the red line in the header of both pages

- Expected: the line is at the same place on both pages, directly below the header text
- Actual: on the second page the line is about 2 mm lower than on the first. In the ODT it is anchored to the character there and to the paragraph on the first page

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-367-docx-header-line-moves.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
