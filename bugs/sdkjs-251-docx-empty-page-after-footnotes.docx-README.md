# Empty page after a page with footnotes

Fixed in https://github.com/Euro-Office/sdkjs/pull/251

A guide to a village archive. The first page has two footnotes and ends with a section. The next section is continuous, and its first paragraph, the heading "What the archive holds", has "Page break before" set.

## Steps

1. Convert the file to PDF, or open it in the document editor

- Expected: two pages, "What the archive holds" is at the top of page 2
- Actual: three pages, page 2 is empty

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked)
- First fixed in 9.3.9, checked with the development build of 2026-12-27

## How the file was made

Written by `scripts/bugs/sdkjs-251-docx-empty-page-after-footnotes.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
