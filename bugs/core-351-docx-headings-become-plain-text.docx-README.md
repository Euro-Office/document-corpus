# Headings are no longer headings after saving as ODT

Fixed in https://github.com/Euro-Office/core/pull/351

An annual report with ten headings on two levels. As usual in Word, the level belongs to the styles "heading 1" and "heading 2".

## Steps

1. Convert the file to ODT, or open it in the editor and save it as ODT
2. Open the ODT and look at the headings in the navigator, or insert a table of contents

- Expected: all ten headings are there, five on level 1 and five on level 2
- Actual: the ODT has no headings at all, only paragraphs that look like headings. The pages look the same

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, checked in the content of the ODT file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-351-docx-headings-become-plain-text.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
