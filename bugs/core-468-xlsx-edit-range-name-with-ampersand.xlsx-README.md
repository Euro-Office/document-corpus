# Range named "Q&A" on a protected sheet breaks the saved file (XLSX)

Fixed in https://github.com/Euro-Office/core/pull/468

The agenda of an annual meeting. The sheet is protected without a password. The table for questions is set up as a range that can still be edited, its name is "Q&A".

## Steps

1. Convert the file to the format of the editor and back to XLSX, which is what opening and saving does
2. Open the result in LibreOffice, or check `xl/worksheets/sheet1.xml` with an XML parser

- Expected: the file opens normally, the range is still named "Q&A"
- Actual: the sheet is not valid XML, the parser stops at the name of the range. LibreOffice still shows the text, but colours, borders and column widths are gone

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to the editor format and back to XLSX, the editor itself was not checked)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-468-xlsx-edit-range-name-with-ampersand.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
