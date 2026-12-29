# DOCX to ODT: paragraph spacing from the document defaults is lost

Reported in https://github.com/Euro-Office/core/issues/713

A DOCX can define the space after paragraphs and the line spacing in its document defaults (`w:docDefaults`), as Word does in many documents. The converted ODT has neither, so all paragraphs move together. The spacing is also gone when the ODT is opened in Euro-Office again.

## Steps

1. Convert the file to ODT
2. Open the ODT in LibreOffice

- Expected: 20 pt space after each paragraph and 1.5 line spacing, as in the DOCX
- Actual: no space between the paragraphs, single line spacing

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
