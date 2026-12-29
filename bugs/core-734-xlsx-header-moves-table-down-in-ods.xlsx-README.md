# Table starts too low on the page when an XLSX sheet with a header is saved as ODS

Reported in https://github.com/Euro-Office/core/issues/734

The ODS file does not say how far the header is from the cells. LibreOffice then adds its default distance and the first row starts 1.2 cm lower than in the XLSX file.

## Steps

1. The sheet has the top margin 0.75 inch and the header "Report"
2. Convert the file to ODS
3. Print the ODS file and the XLSX file to PDF with LibreOffice and compare the position of the first row

- Expected: Both start at the same height
- Actual: The first row starts 90 pt below the top of the page instead of 56 pt. With `fo:margin-bottom="0cm"` added to the header properties by hand it starts at 55 pt

## Versions

- Seen with 9.3.1-beta.1 and the development build of 2026-12-29 (file conversion, the editor was not checked)
- Not fixed yet

## How the file was made

Written from scratch by a script (AI-assisted), reduced to the bug. All names and data are made up.
