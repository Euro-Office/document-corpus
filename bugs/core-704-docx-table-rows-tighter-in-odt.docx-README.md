# DOCX to ODT: table rows become lower in LibreOffice, space below the text in cells is lost

Reported in https://github.com/Euro-Office/core/issues/704

After converting a Word document to ODT, table rows are lower than in the original when the paragraphs in the cells have space below them. The spacing values are still in the ODT, but LibreOffice no longer applies the space below the last paragraph of a cell. Long tables get shorter and the pages after them move.

## Steps

1. Convert the file to ODT
2. Open the ODT in LibreOffice and compare the row height with the DOCX

- Expected: five rows of about 29 pt each, as in the DOCX
- Actual: the rows are about 19 pt high. Opened in Euro-Office, the same ODT has the right height

## Versions

- Right in 9.3.1-beta.1, wrong in the development build of 2026-12-29 (file conversion)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
