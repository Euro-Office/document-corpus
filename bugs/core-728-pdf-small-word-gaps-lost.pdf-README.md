# Words run together when a PDF with small gaps is converted to DOCX

Reported in https://github.com/Euro-Office/core/issues/728

Typesetting programs often place words with a small gap instead of a space character. Gaps of 0.2 of the font size and less are not seen as spaces, so whole lines become one word.

## Steps

1. The running text has gaps of 0.2 of the font size and no space characters
2. Convert the file to DOCX

- Expected: "The walk starts at the old mill and follows the river". Poppler (`pdftotext`) finds these words, also with a gap of 0.15
- Actual: "Thewalkstartsattheoldmillandfollowstheriver"

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
