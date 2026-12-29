# Endnote page of a DOCX turns into an empty page and one more when saved as ODT

Fixed in https://github.com/Euro-Office/core/pull/400

A report on a bird count with three endnotes. A section break after the text puts the endnotes on a page of their own.

## Steps

1. Convert the file to ODT and open the result in LibreOffice

- Expected: two pages: the report, then the endnotes
- Actual: three pages: the report, an empty page, then the endnotes

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to ODT, shown with LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-400-docx-endnote-page-gets-empty-page.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
