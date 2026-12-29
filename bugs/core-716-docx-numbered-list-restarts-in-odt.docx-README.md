# DOCX to ODT: a numbered list starts again at 1 after another list in between

Reported in https://github.com/Euro-Office/core/issues/716

A numbered list that is interrupted by a bulleted list goes on counting in Word. In the converted ODT it starts again at 1 in LibreOffice. With a plain paragraph in between, the numbers are right.

## Steps

1. Convert the file to ODT
2. Open the ODT in LibreOffice

- Expected: 1, 2, two bullets, 3, 4
- Actual: 1, 2, two bullets, 1, 2

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
