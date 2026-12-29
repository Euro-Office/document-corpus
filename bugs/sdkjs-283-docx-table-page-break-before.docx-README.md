# Table stays on the page although its first cell asks for a page break

Fixed in https://github.com/Euro-Office/sdkjs/pull/283

A safety walk report. The action list, a table, is meant to be handed out on its own sheet, so the first paragraph of its first cell has "Page break before" switched on.

## Steps

1. Open the file in the document editor, or convert it to PDF

- Expected: two pages. The report ends after "Next steps", the action list starts at the top of page 2, as in LibreOffice
- Actual: one page. The action list follows directly below the text

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- First fixed in 9.3.9, checked with 9.3.10 and the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-283-docx-table-page-break-before.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
