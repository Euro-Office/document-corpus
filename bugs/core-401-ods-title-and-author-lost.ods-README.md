# Title, author and other document properties of an ODS file are lost

Fixed in https://github.com/Euro-Office/core/pull/401

A reading list with a title, a subject, a description, an author, two dates and one property of its own, "Department: Library".

## Steps

1. Convert the file to XLSX
2. Look at the document properties of the XLSX file

- Expected: title "Reading list, spring 2026", subject "Book group", the description, author Alice Example, both dates of 15 January 2026 and the property "Department" are kept
- Actual: all of them are gone, the XLSX file holds only a revision number. The same fix covers ODP files, they were not checked. The editor was not checked

The sheet looks the same with and without the bug.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to XLSX, checked in the content of the XLSX file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-401-ods-title-and-author-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
