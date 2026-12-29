# Three equal columns of an ODT are wider than the page

Fixed in https://github.com/Euro-Office/core/pull/285

A neighbourhood newsletter with a section of three equal columns. Their widths are relative numbers that add up to 65535, as word processors write them.

## Steps

1. Open the file in the editor, or convert it to PDF or DOCX
2. Look at the notices below the introduction

- Expected: three columns of the same width next to each other
- Actual: one very wide column. The lines run over the page edge and the notices after "Lost and found" are missing

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-285-odt-three-column-section.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
