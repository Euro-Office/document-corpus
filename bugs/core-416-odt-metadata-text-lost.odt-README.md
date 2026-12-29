# Text with metadata disappears from an ODT

Fixed in https://github.com/Euro-Office/core/pull/416

A delivery note. The numbers and dates of the order are marked as text with metadata, and the header has a metadata field with a classification.

## Steps

1. Open the file in the editor, or convert it to DOCX or PDF
2. Look at the header, the title, the first sentence and the item numbers

- Expected: "Classification: For business partners", "Delivery note DN-2026-0117", "Order PO 88213 of 8 January 2026, delivered on 15 January 2026", four item numbers and the place of delivery
- Actual: all of these are missing: "Classification:", "Delivery note", "Order  of , delivered on  by our own van.", an empty column for the item numbers and an empty line for the place

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-416-odt-metadata-text-lost.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
