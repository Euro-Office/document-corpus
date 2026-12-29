# Pictures without a height end up in the DOCX file

Fixed in https://github.com/Euro-Office/core/pull/605

List of lost property with a photo per item. Three items have a photo. For the other two the PDF file draws a picture with a height of 0, which cannot be seen.

## Steps

1. Convert the file to DOCX
2. Count the pictures in the DOCX file, for example with the selection pane of a word processor

- Expected: three pictures
- Actual: five pictures. The two extra ones have a height of almost 0 and cannot be seen on the page

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to DOCX, checked in the content of the DOCX file)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-605-pdf-pictures-without-height-in-docx.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
