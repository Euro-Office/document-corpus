# DOCX to ODT: paragraphs that name no style lose the spacing of the default style in LibreOffice

Reported in https://github.com/Euro-Office/core/issues/714

Word leaves out the style of a paragraph when it is the default style ("Normal"). After converting to ODT, such paragraphs have no space after them and single line spacing in LibreOffice. Paragraphs that name the style are right.

## Steps

1. Convert the file to ODT
2. Open the ODT in LibreOffice
3. Compare the first two paragraphs with the last two

- Expected: the same spacing after all four paragraphs, as in the DOCX
- Actual: paragraphs one and two have no spacing, three and four have it. Opened in Euro-Office, the same ODT looks right

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
