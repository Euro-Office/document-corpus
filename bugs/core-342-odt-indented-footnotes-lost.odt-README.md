# Footnotes of an indented ODT are lost

Fixed in https://github.com/Euro-Office/core/pull/342

An article about a railway line with three footnotes, the second one with two paragraphs. The XML inside the notes is indented, as generators write it.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the numbers in the text and at the bottom of the page

- Expected: three numbers in the text and three footnotes
- Actual: no numbers and no footnotes

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-342-odt-indented-footnotes-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
