# PDF file has no outline of the headings

Fixed in https://github.com/Euro-Office/sdkjs/pull/343

A handbook for volunteers on two pages, with headings on three levels.

## Steps

1. Convert the file to PDF
2. Open the outline (bookmarks) in a PDF viewer

- Expected: the outline lists the headings on three levels, a click goes to the heading
- Actual: the PDF file has no outline

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, checked in the content of the PDF file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/sdkjs-343-docx-headings-missing-in-pdf-outline.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
