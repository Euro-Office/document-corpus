# Text of an RTF drop-down form field loses its font and size

Reported in https://github.com/Euro-Office/core/issues/730

The chosen entry of a drop-down form field is shown in the default font at 12 pt instead of the font of the document.

## Steps

1. The document uses Liberation Sans 11 pt and has a text field and a drop-down field
2. Convert the file to DOCX or PDF

- Expected: "Watercolour" has the same font and size as the text around it, as in LibreOffice
- Actual: "Watercolour" is larger and in another font. In the DOCX file its text has no formatting. The text field above is right

## Versions

- Seen with the development build of 2026-12-29 (conversion to DOCX and PDF). 9.3.1-beta.1 cannot convert the file
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
