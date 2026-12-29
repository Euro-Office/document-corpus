# Space between the paragraphs of a DOCX doubles when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/348

A notice about roadworks. Every paragraph has a space of 14 pt before and after. Between two paragraphs only the larger one counts, as in every DOCX by default.

## Steps

1. Convert the file to ODT and open the result in LibreOffice

- Expected: 14 pt between two paragraphs
- Actual: 28 pt between two paragraphs, the text ends about 5 cm lower. The ODT does not have the setting `AddParaTableSpacing`, so the two spaces add up

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-348-docx-space-between-paragraphs-too-large.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
