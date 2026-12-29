# Centred heading stays alone at the bottom of the page

Fixed in https://github.com/Euro-Office/core/pull/246

A concert programme of two pages. The headings and the names of the musicians are centred and set to "keep with next paragraph". The description of the last piece does not fit on the first page.

## Steps

1. Open the file in the editor, or convert it to PDF
2. Look at the heading "Night train"

- Expected: the heading and the line below it move to page 2 together with the text
- Actual: the heading and the line "All musicians of the evening" stay at the bottom of page 1, the text starts on page 2. A converted DOCX has no "keep with next" at all

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-246-odt-centred-heading-left-behind.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
