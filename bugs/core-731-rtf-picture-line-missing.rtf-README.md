# Line around an inline picture in an RTF file is not drawn

Reported in https://github.com/Euro-Office/core/issues/731

A picture in the text that has a coloured line around it is shown without the line.

## Steps

1. The third picture ("Shape line") has a red line of 3 pt
2. Convert the file to PDF

- Expected: A red line around the third picture, as in LibreOffice
- Actual: No line. The converted DOCX file still has the line settings

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
