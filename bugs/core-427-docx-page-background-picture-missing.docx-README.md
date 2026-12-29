# Picture as page background is not shown

Fixed in https://github.com/Euro-Office/core/pull/427

An invitation to a garden party. A picture with sky, sun and meadow fills the background of the page.

## Steps

1. Open the file in the document editor, or convert it to PDF

- Expected: the picture covers the whole page behind the text, as in LibreOffice
- Actual: the page is white. Converting the file to the format of the editor and back to DOCX, which is what saving does, writes a file without the picture

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF, the editor was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-427-docx-page-background-picture-missing.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
