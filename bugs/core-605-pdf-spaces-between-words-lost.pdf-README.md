# Spaces between words are lost in the DOCX file (PDF)

Fixed in https://github.com/Euro-Office/core/pull/605

A flyer for a guided walk. The running text has no space characters, the words are placed with a gap a little smaller than a space, as typesetting programs do in tight lines. The headings have normal spaces.

## Steps

1. Convert the file to DOCX
2. Read the text below the headings

- Expected: "The walk starts at the old mill and follows the river"
- Actual: "Thewalkstartsattheoldmillandfollowstheriver", the same in all lines of running text

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release. Smaller gaps than in this file still get lost there

## How the file was made

Written by `scripts/bugs/core-605-pdf-spaces-between-words-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
