# "R&D" in the page header turns into the date (ODS)

Fixed in https://github.com/Euro-Office/core/pull/340

An equipment list. The page header says "R&D department", the footer says "Loans & repairs".

## Steps

1. Convert the file to PDF or XLSX, or open it in the spreadsheet editor
2. Look at the page header and footer, in the editor in the print preview

- Expected: "R&D department" and "Loans & repairs: lab@example.org"
- Actual: the header shows the current date, for example "R12/29/2026 department". The footer reads "Loans repairs", the ampersand is gone. The editor was not checked

## Versions

- Reproduced with 9.3.1-beta.1 (conversion to PDF and to XLSX)
- Correct with the development build of 2026-12-27. The fix is on main and not in a 9.3 release

## How the file was made

Written by `scripts/bugs/core-340-ods-ampersand-in-header.py` (AI-assisted, Python standard library only, same bytes on every run). All names, addresses and data are made up.
