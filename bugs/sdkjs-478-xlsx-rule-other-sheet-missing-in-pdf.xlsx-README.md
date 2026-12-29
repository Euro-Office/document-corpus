# Conditional format that refers to another sheet is missing in the PDF

Reported in https://github.com/Euro-Office/sdkjs/issues/478

Cells with a conditional format are printed without it when the rule compares them with a cell on another sheet.

## Steps

1. Data!A1:A3 has the rule "greater than Limits!A1" (10) with white text on red
2. Convert the file to PDF

- Expected: 15 and 25 are white and bold on red, as in LibreOffice
- Actual: All cells are plain. The same rule with a cell on the same sheet works. The way Excel 2010 and later stores such a rule (`x14:conditionalFormatting`) gives the same result. The editor window was not checked

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
