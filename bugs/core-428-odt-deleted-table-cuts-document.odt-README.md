# Tracked deletion of a table cuts off the rest of an ODT

Fixed in https://github.com/Euro-Office/core/pull/428

The minutes of a parents' evening. Tracked changes are on, and the first draft of a cost table was deleted.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the text after "1. Class trip"

- Expected: the final cost table and the items 2 to 4 follow. The cells of the deleted table are shown as deleted text
- Actual: the document ends in front of the deleted table. The final table and the items 2 to 4 are missing. The converted DOCX is not valid XML

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to DOCX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-428-odt-deleted-table-cuts-document.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
