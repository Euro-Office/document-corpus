# Report with a table in a footnote cannot be converted

Fixed in https://github.com/Euro-Office/sdkjs/pull/344

A report about a village survey. The footnote on page 1 contains a table with the questions. Its last row is too long for the page: the left cell ends on page 1, the right cell continues on page 2.

## Steps

1. Convert the file to PDF, or open it in the document editor

- Expected: two pages, the table in the footnote continues at the bottom of page 2
- Actual: the PDF conversion fails and writes no file. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-344-docx-table-in-footnote-over-two-pages.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
