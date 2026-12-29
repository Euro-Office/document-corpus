# PDF export: all underline styles are drawn as one single line in the text colour

Reported in https://github.com/Euro-Office/sdkjs/issues/477

Double, wavy, dotted and thick underlines are all drawn as a single plain line, and the colour of the underline is ignored. The converted DOCX has the right underline style (except thick) and colour, and that DOCX looks the same when it is converted to PDF.

## Steps

1. Convert the file to PDF

- Expected: six different red underlines: single, double, wave, double wave, dotted, thick
- Actual: six equal black lines

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked). 9.3.1-beta.1 leaves out double and wavy underlines
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
