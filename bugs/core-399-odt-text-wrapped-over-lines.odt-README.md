# Line breaks and indentation in the XML of an ODT change the text

Fixed in https://github.com/Euro-Office/core/pull/399

Rules of a swimming pool, written by a generator that wraps long paragraphs in `content.xml`. The text of two paragraphs is also indented there. In ODF a line break or a run of blanks counts as one space.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the paragraphs below the four headings

- Expected: normal running text with one space between words
- Actual: in "Opening hours" and "Children" wide gaps appear in the lines and in front of the first word. In "Before you swim" and "Safety" words run together, for example "notallowed" and "afterclosing"

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-399-odt-text-wrapped-over-lines.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
