# List levels are saved in the wrong order

Fixed in https://github.com/Euro-Office/core/pull/149

A checklist for an office move with a numbered list (1., a) and a bullet list, two levels each. The file itself is correct, the problem is in the DOCX that is written when it is saved.

## Steps

1. Convert the file to the format of the editor and back to DOCX, which is what opening and saving does
2. Look at the parts of a `w:lvl` element in `word/numbering.xml` of the result

- Expected: the order that the file format requires: `start`, `numFmt`, `suff`, `lvlText`, `lvlJc`, `pPr`, `rPr`
- Actual: the order is `lvlJc`, `lvlText`, `numFmt`, `pPr`, `rPr`, `start`, `suff`. According to the pull request, Microsoft 365 on the web then takes the lists for another kind of list. That was not checked here

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to the editor format and back to DOCX, the editor itself was not checked)
- First fixed in 9.3.5, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/core-149-docx-list-levels-out-of-order.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
