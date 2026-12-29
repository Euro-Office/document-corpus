# PDF export: a page background with a gradient is painted in one colour

Reported in https://github.com/Euro-Office/sdkjs/issues/476

A page background with a colour gradient is painted in its first colour only. The gradient itself arrives in the converted DOCX, and that DOCX has the same problem when it is converted to PDF.

## Steps

1. Convert the file to PDF

- Expected: the page goes from blue at the top to white at the bottom
- Actual: the whole page is plain blue

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
