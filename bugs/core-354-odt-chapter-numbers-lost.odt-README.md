# Chapter numbers of an ODT are lost when only the first level is numbered

Fixed in https://github.com/Euro-Office/core/pull/354

Operating instructions for a coffee machine. The outline numbers the chapters, the headings below them have no number.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the three chapter headings

- Expected: "1 Safety", "2 Daily use", "3 Cleaning"
- Actual: "Safety", "Daily use", "Cleaning" without a number, although the text refers to chapter 3

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-354-odt-chapter-numbers-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
