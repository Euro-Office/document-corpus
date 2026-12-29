# Empty pages are printed between the parts of an ODS sheet

Fixed in https://github.com/Euro-Office/sdkjs/pull/213 and https://github.com/Euro-Office/core/pull/364

Seed list of a community garden. The sheet has three small blocks: the list at the top left, the order far to the right and notes far below. The footer shows the page number.

## Steps

1. Convert the file to PDF

- Expected: three pages, one for each block, numbered 1 to 3, as in LibreOffice
- Actual: nine pages, six of them are empty except for the footer, numbered 1 to 9

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, printing from the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-213-ods-empty-pages-printed.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
