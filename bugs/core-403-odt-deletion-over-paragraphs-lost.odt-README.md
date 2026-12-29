# Tracked deletion over several paragraphs loses text when saving as ODT

Fixed in https://github.com/Euro-Office/core/pull/403

A job advertisement with tracked changes. One deletion starts at the end of a paragraph and takes the next two paragraphs with it.

## Steps

1. Convert the file to DOCX and the result back to ODT, or open it in the editor and save it as ODT
2. Open the saved ODT in LibreOffice and look at the deleted text under "Your work"

- Expected: one deletion with three paragraphs, from "You also work at the information desk" to "order the office supplies". Rejecting it brings all of them back
- Actual: the deletion is stored three times under the same id. LibreOffice shows only its last paragraph, "Every third month you order the office supplies.", the other two are lost

The editor was not checked.

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX and back to ODT, result shown in LibreOffice)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-403-odt-deletion-over-paragraphs-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
