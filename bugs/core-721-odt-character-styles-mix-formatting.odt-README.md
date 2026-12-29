# ODT: text with one character style gets the bold and underline of another character style

Reported in https://github.com/Euro-Office/core/issues/721

A document has two named character styles in use: "Alpha" is only red, "Beta" is bold with a double underline. After the conversion, text in "Alpha" is bold and underlined as well. The DOCX has this formatting directly on the text of both styles, so it stays after saving.

## Steps

1. Convert the file to PDF or DOCX
2. Look at the words "alpha is red only"

- Expected: red, not bold, no underline
- Actual: red, bold and underlined

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked). 9.3.1-beta.1 only adds the bold, it drops the double underline everywhere
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
