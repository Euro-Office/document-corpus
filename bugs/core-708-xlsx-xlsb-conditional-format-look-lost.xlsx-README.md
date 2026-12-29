# Conditional formats lose their look when saved as XLSB and read again

Reported in https://github.com/Euro-Office/core/issues/708

A conditional format whose rule refers to another sheet loses all its formatting: the rule is there, but matching cells look like the others. Rules that stay on their own sheet keep their colours but lose bold text.

## Steps

1. A1:A3 has a rule "greater than 10", B1:B3 the rule "greater than Limits!A1" (also 10). Both use bold yellow text on blue
2. Convert the file to XLSB
3. Convert the XLSB file back to XLSX and open it in LibreOffice

- Expected: The two lower cells in both columns are blue with bold yellow text
- Actual: Column B has no formatting, its rule in the XLSX file points to a format but has no format of its own. Column A is blue and yellow, but not bold (`<b val="0"/>`)

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
