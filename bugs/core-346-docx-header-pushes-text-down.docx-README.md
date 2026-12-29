# Header and footer take room from the text (DOCX to ODT)

Fixed in https://github.com/Euro-Office/core/pull/346

Minutes of a meeting that just fit on one page. The page has a header and a footer, both 1.25 cm from the page edge. The text starts 2.3 cm from the top and ends 2 cm from the bottom.

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Look at the top of the page and at the number of pages

- Expected: the text starts 2.3 cm from the top and the document has one page
- Actual: header and text start about 1 cm lower, there is less room at the bottom too, and the line with the names moves to a second page

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, result checked in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-346-docx-header-pushes-text-down.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
