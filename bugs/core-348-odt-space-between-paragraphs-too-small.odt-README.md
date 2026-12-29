# Space between the paragraphs of an ODT is too small

Fixed in https://github.com/Euro-Office/core/pull/348

House rules of a youth hostel. Every paragraph has a space of 0.42 cm above and below. In this document the two add up, as in every ODT by default (setting `AddParaTableSpacing`).

## Steps

1. Open the file in the editor, or convert it to PDF

- Expected: 0.84 cm between two paragraphs. The text fills about three quarters of the page
- Actual: 0.42 cm between two paragraphs, the text ends about 5 cm higher. The converted DOCX does not have the setting `doNotUseHTMLParagraphAutoSpacing`

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-348-odt-space-between-paragraphs-too-small.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
