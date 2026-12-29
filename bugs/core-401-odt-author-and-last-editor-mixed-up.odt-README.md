# Author of an ODT is replaced by the last editor

Fixed in https://github.com/Euro-Office/core/pull/401

The inventory of a workshop. Alice Example created the document, Bob Example saved it last. The dates have no time zone and nine decimal places, as Writer stores them.

## Steps

1. Convert the file to DOCX and look at the document properties
2. Convert the DOCX back to ODT and look at the properties again

- Expected: author Alice Example, last changed by Bob Example, created on 12 January 2026 at 14:05:31, changed on 15 January 2026 at 9:00:12, in both files
- Actual: the DOCX has Bob Example as the author and the name of the converter as the last editor. Its dates are copied as they are, which is not a valid form in DOCX. The ODT saved from it has lost Alice Example and the date of the last change

The page looks the same with and without the bug.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and back to ODT)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-401-odt-author-and-last-editor-mixed-up.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
