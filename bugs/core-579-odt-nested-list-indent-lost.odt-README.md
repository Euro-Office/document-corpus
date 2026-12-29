# Nested list items of an ODT are not indented

Fixed in https://github.com/Euro-Office/core/pull/579

The opening routine of a swimming pool as a numbered list with three levels. The list uses the older form of list indents (space before the label and label width), and the paragraphs of the list have a left margin of 0.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the levels a) and i.

- Expected: every level is indented by 0.9 cm more than the level above it
- Actual: all three levels start at the left page margin, so the list looks flat

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-579-odt-nested-list-indent-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
