# Check marks and crosses disappear from the lists of an ODT

Fixed in https://github.com/Euro-Office/core/pull/436

The result of a bicycle inspection. The bullets of the three lists are a check mark, a cross and an arrow in the font OpenSymbol.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the symbols in front of the list items

- Expected: a check mark in front of the five parts that are in order, a cross in front of the three faults, an arrow in front of the three suggestions
- Actual: there is no symbol in front of any item in the PDF, so the lists differ only in their headings. The DOCX has other characters as bullets

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-436-odt-checklist-symbols-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
