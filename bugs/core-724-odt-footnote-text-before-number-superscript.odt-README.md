# ODT: text before a footnote number becomes small and superscript

Reported in https://github.com/Euro-Office/core/issues/724

When the footnote settings of an ODT name no citation style (or the file has no footnote settings), the text directly before a footnote number is shown small and raised like the number itself. In the converted DOCX, the superscript formatting stands in the run that also holds the text, and after that text, so the run is not valid either.

## Steps

1. Convert the file to PDF
2. Look at the first line

- Expected: only the footnote number is superscript
- Actual: "Text before the number" is small and superscript too

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
