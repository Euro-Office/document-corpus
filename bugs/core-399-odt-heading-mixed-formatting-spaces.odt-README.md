# Spaces between differently formatted words in ODT headings are lost

Fixed in https://github.com/Euro-Office/core/pull/399

A programme of guided walks. Each of the four headings has a bold number, an italic name and a coloured grade, with one space between them.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the four headings

- Expected: "Walk 1: Riverside path (easy)"
- Actual: "Walk 1:Riverside path(easy)", the same in all four headings

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-399-odt-heading-mixed-formatting-spaces.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
